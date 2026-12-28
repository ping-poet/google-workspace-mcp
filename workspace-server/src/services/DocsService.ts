/**
 * @license
 * Copyright 2025 Google LLC
 * SPDX-License-Identifier: Apache-2.0
 */

import { google, docs_v1 } from 'googleapis';
import { AuthManager } from '../auth/AuthManager';
import { logToFile } from '../utils/logger';
import { extractDocId } from '../utils/IdUtils';
import { gaxiosOptions } from '../utils/GaxiosConfig';
import { extractDocumentId as validateAndExtractDocId } from '../utils/validation';

// Field mask for documents.get when reading tab content. Selects only the
// structural fields we use; broader masks like 'tabs' alone trigger
// "comment-specific fields" errors when combined with includeTabsContent.
export const TABS_FIELD_MASK =
  'tabs(tabProperties,documentTab(body,headers,footers,footnotes))';

interface BaseDocsSuggestion {
  text: string;
  startIndex?: number;
  endIndex?: number;
}

interface DocsInsertionSuggestion extends BaseDocsSuggestion {
  type: 'insertion';
  suggestionIds: string[];
}

interface DocsDeletionSuggestion extends BaseDocsSuggestion {
  type: 'deletion';
  suggestionIds: string[];
}

interface DocsStyleChangeSuggestion extends BaseDocsSuggestion {
  type: 'styleChange';
  suggestionIds: string[];
  textStyle?: docs_v1.Schema$TextStyle;
}

interface DocsParagraphStyleChangeSuggestion extends BaseDocsSuggestion {
  type: 'paragraphStyleChange';
  suggestionIds: string[];
  namedStyleType?: string;
}

type DocsSuggestion =
  | DocsInsertionSuggestion
  | DocsDeletionSuggestion
  | DocsStyleChangeSuggestion
  | DocsParagraphStyleChangeSuggestion;

// Docs API fields that googleapis 173 does not type yet. Names and enum values
// come from the docs/v1 discovery document (revision 20261006). Drop these
// once googleapis is upgraded to a version that includes them.
type DocsRequest = docs_v1.Schema$Request & {
  acceptSuggestion?: { suggestionId: string };
  rejectSuggestion?: { suggestionId: string };
  insertComment?: { content: string; range: docs_v1.Schema$Range };
};

interface DocsBatchUpdateRequest
  extends docs_v1.Schema$BatchUpdateDocumentRequest {
  requests: DocsRequest[];
  writeControl?: docs_v1.Schema$WriteControl & {
    writeMode?: 'EDIT' | 'SUGGEST';
  };
}

interface DocsBatchUpdateResponse
  extends docs_v1.Schema$BatchUpdateDocumentResponse {
  replies?: (docs_v1.Schema$Response & {
    insertComment?: {
      commentThread?: {
        commentId?: string | null;
        plainTextQuote?: string | null;
      };
    };
  })[];
  suggestionResponses?: {
    acceptedSuggestionIds?: string[] | null;
    createdSuggestionIds?: string[] | null;
    rejectedSuggestionIds?: string[] | null;
  }[];
  commentUpdateState?: string | null;
}

interface DocsStyledRun {
  startIndex?: number;
  endIndex?: number;
  text: string;
  bold?: true;
  italic?: true;
  underline?: true;
  strikethrough?: true;
  link?: string;
}

interface DocsParagraphStructure {
  startIndex?: number;
  endIndex?: number;
  text: string;
  namedStyle: string;
  bullet?: { listId?: string; nestingLevel: number };
  table?: { tableStartIndex?: number; row: number; column: number };
  styledRuns?: DocsStyledRun[];
}

interface IndexedText {
  text: string;
  // indices[i] is the document index of text[i], in UTF-16 code units.
  indices: number[];
}

// Stands in for non-text elements (chips, images) so a quote can't match
// across them.
const NON_TEXT_PLACEHOLDER = '\uFFFC';

export class DocsService {
  /**
   * Recursively flattens a tab tree into a single array,
   * so that nested (child) tabs are included alongside top-level ones.
   */
  private _flattenTabs(tabs: docs_v1.Schema$Tab[]): docs_v1.Schema$Tab[] {
    return tabs.flatMap((tab) => {
      const children = tab.childTabs ? this._flattenTabs(tab.childTabs) : [];
      return [tab, ...children];
    });
  }

  constructor(private authManager: AuthManager) {}

  private async getDocsClient(): Promise<docs_v1.Docs> {
    const auth = await this.authManager.getAuthenticatedClient();
    const options = { ...gaxiosOptions, auth };
    return google.docs({ version: 'v1', ...options });
  }

  /**
   * Sends a batchUpdate. With `suggest`, the edits are written as suggestions
   * (writeControl.writeMode SUGGEST); without it the request is unchanged.
   */
  private async _batchUpdate(
    docs: docs_v1.Docs,
    documentId: string,
    requests: DocsRequest[],
    suggest = false,
    requiredRevisionId?: string,
  ): Promise<DocsBatchUpdateResponse> {
    const requestBody: DocsBatchUpdateRequest = suggest
      ? {
          requests,
          writeControl: {
            writeMode: 'SUGGEST',
            ...(requiredRevisionId ? { requiredRevisionId } : {}),
          },
        }
      : {
          requests,
          ...(requiredRevisionId
            ? { writeControl: { requiredRevisionId } }
            : {}),
        };
    const res = await docs.documents.batchUpdate({ documentId, requestBody });
    return (res?.data ?? {}) as DocsBatchUpdateResponse;
  }

  private _createdSuggestionIds(data: DocsBatchUpdateResponse): string[] {
    return [
      ...new Set(
        (data.suggestionResponses ?? []).flatMap(
          (r) => r.createdSuggestionIds ?? [],
        ),
      ),
    ];
  }

  private _suggestionNote(
    suggest: boolean,
    data: DocsBatchUpdateResponse,
  ): string {
    if (!suggest) return '';
    const ids = this._createdSuggestionIds(data);
    return ids.length > 0
      ? ` as suggestions (suggestion IDs: ${ids.join(', ')})`
      : ' as suggestions';
  }

  public getSuggestions = async ({ documentId }: { documentId: string }) => {
    logToFile(
      `[DocsService] Starting getSuggestions for document: ${documentId}`,
    );
    try {
      const id = extractDocId(documentId) || documentId;
      const docs = await this.getDocsClient();
      const res = await docs.documents.get({
        documentId: id,
        suggestionsViewMode: 'SUGGESTIONS_INLINE',
        fields: 'title,body',
      });

      const suggestions: DocsSuggestion[] = this._extractSuggestions(
        res.data.body,
      );

      logToFile(
        `[DocsService] Found ${suggestions.length} suggestions for document: ${id}`,
      );

      return {
        content: [
          {
            type: 'text' as const,
            text: JSON.stringify(
              { title: res.data.title, suggestions },
              null,
              2,
            ),
          },
        ],
      };
    } catch (error) {
      const errorMessage =
        error instanceof Error ? error.message : String(error);
      logToFile(
        `[DocsService] Error during docs.getSuggestions: ${errorMessage}`,
      );
      return {
        isError: true,
        content: [
          {
            type: 'text' as const,
            text: JSON.stringify({ error: errorMessage }),
          },
        ],
      };
    }
  };

  private _extractSuggestions(
    body: docs_v1.Schema$Body | undefined | null,
  ): DocsSuggestion[] {
    const suggestions: DocsSuggestion[] = [];
    if (!body?.content) {
      return suggestions;
    }

    const processElements = (
      elements: docs_v1.Schema$StructuralElement[] | undefined,
    ) => {
      elements?.forEach((element) => {
        if (element.paragraph) {
          // Handle paragraph-level style suggestions
          if (element.paragraph.suggestedParagraphStyleChanges) {
            for (const [suggestionId, suggestion] of Object.entries(
              element.paragraph.suggestedParagraphStyleChanges,
            )) {
              suggestions.push({
                type: 'paragraphStyleChange',
                text: this._getParagraphText(element.paragraph),
                suggestionIds: [suggestionId],
                namedStyleType:
                  suggestion?.paragraphStyle?.namedStyleType ?? undefined,
                startIndex: element.startIndex ?? undefined,
                endIndex: element.endIndex ?? undefined,
              });
            }
          }

          // Handle text-run-level suggestions within the paragraph
          element.paragraph.elements?.forEach((pElement) => {
            if (pElement.textRun) {
              const baseSuggestion = {
                text: pElement.textRun.content || '',
                startIndex: pElement.startIndex ?? undefined,
                endIndex: pElement.endIndex ?? undefined,
              };

              if (pElement.textRun.suggestedInsertionIds) {
                suggestions.push({
                  ...baseSuggestion,
                  type: 'insertion' as const,
                  suggestionIds: pElement.textRun.suggestedInsertionIds,
                });
              }
              if (pElement.textRun.suggestedDeletionIds) {
                suggestions.push({
                  ...baseSuggestion,
                  type: 'deletion' as const,
                  suggestionIds: pElement.textRun.suggestedDeletionIds,
                });
              }
              if (pElement.textRun.suggestedTextStyleChanges) {
                suggestions.push({
                  ...baseSuggestion,
                  type: 'styleChange' as const,
                  suggestionIds: Object.keys(
                    pElement.textRun.suggestedTextStyleChanges,
                  ),
                  textStyle: pElement.textRun.textStyle,
                });
              }
            }
          });
        } else if (element.table) {
          element.table.tableRows?.forEach((row) => {
            row.tableCells?.forEach((cell) => {
              processElements(cell.content);
            });
          });
        }
      });
    };

    processElements(body.content);
    return suggestions;
  }

  private _getParagraphText(
    paragraph: docs_v1.Schema$Paragraph | undefined | null,
  ): string {
    if (!paragraph?.elements) {
      return '';
    }
    return paragraph.elements
      .map((pElement) => pElement.textRun?.content || '')
      .join('');
  }

  public create = async ({
    title,
    content,
    parentFolderId,
  }: {
    title: string;
    content?: string;
    parentFolderId?: string;
  }) => {
    logToFile(
      `[DocsService] Starting create with title: ${title}, content: ${content ? 'true' : 'false'}`,
    );
    try {
      logToFile('[DocsService] Calling docs.documents.create');
      const docs = await this.getDocsClient();
      // The Docs API cannot set a parent, so a create in a folder goes through Drive.
      let documentId: string;
      let docTitle: string;
      if (parentFolderId) {
        const drive = google.drive({
          version: 'v3',
          ...gaxiosOptions,
          auth: await this.authManager.getAuthenticatedClient(),
        });
        const file = await drive.files.create({
          requestBody: {
            name: title,
            mimeType: 'application/vnd.google-apps.document',
            parents: [parentFolderId],
          },
          fields: 'id, name',
          supportsAllDrives: true,
        });
        documentId = file.data.id!;
        docTitle = file.data.name!;
      } else {
        const doc = await docs.documents.create({
          requestBody: { title },
        });
        documentId = doc.data.documentId!;
        docTitle = doc.data.title!;
      }
      logToFile('[DocsService] document created');

      // Insert content if provided
      if (content) {
        logToFile('[DocsService] Inserting content into new doc');
        await docs.documents.batchUpdate({
          documentId,
          requestBody: {
            requests: [
              {
                insertText: {
                  location: { index: 1 },
                  text: content,
                },
              },
            ],
          },
        });
        logToFile('[DocsService] Content insertion finished');
      }

      return {
        content: [
          {
            type: 'text' as const,
            text: JSON.stringify({
              documentId,
              title: docTitle,
            }),
          },
        ],
      };
    } catch (error) {
      const errorMessage =
        error instanceof Error ? error.message : String(error);
      logToFile(`Error during docs.create: ${errorMessage}`);
      return {
        content: [
          {
            type: 'text' as const,
            text: JSON.stringify({ error: errorMessage }),
          },
        ],
      };
    }
  };

  public writeText = async ({
    documentId,
    text,
    position = 'end',
    tabId,
    suggest = false,
  }: {
    documentId: string;
    text: string;
    position?: string;
    tabId?: string;
    suggest?: boolean;
  }) => {
    logToFile(
      `[DocsService] Starting writeText for document: ${documentId}, position: ${position}, tabId: ${tabId}, suggest: ${suggest}`,
    );
    try {
      const id = extractDocId(documentId) || documentId;
      const docs = await this.getDocsClient();
      let result: DocsBatchUpdateResponse;

      // Optimize: when appending to the main body, omit location to skip
      // an extra documents.get API call — the Docs API auto-appends.
      if (position === 'end' && !tabId) {
        result = await this._batchUpdate(
          docs,
          id,
          [{ insertText: { text } }],
          suggest,
        );
      } else {
        let index: number;

        if (position === 'beginning') {
          index = 1;
        } else if (position === 'end') {
          // Discover the end index by reading the document (required for tabs)
          const res = await docs.documents.get({
            documentId: id,
            fields: TABS_FIELD_MASK,
            includeTabsContent: true,
          });

          const tabs = this._flattenTabs(res.data.tabs || []);
          let content: docs_v1.Schema$StructuralElement[] | undefined;

          if (tabId) {
            const tab = tabs.find((t) => t.tabProperties?.tabId === tabId);
            if (!tab) {
              throw new Error(`Tab with ID ${tabId} not found.`);
            }
            content = tab.documentTab?.body?.content;
          } else if (tabs.length > 0) {
            content = tabs[0].documentTab?.body?.content;
          }

          const lastElement = content?.[content.length - 1];
          const endIndex = lastElement?.endIndex || 1;
          index = Math.max(1, endIndex - 1);
        } else {
          // Treat as a numeric index
          index = parseInt(position, 10);
          if (isNaN(index) || index < 1) {
            throw new Error(
              `Invalid position: "${position}". Use "beginning", "end", or a positive integer index.`,
            );
          }
        }

        result = await this._batchUpdate(
          docs,
          id,
          [
            {
              insertText: {
                location: {
                  index,
                  tabId: tabId,
                },
                text,
              },
            },
          ],
          suggest,
        );
      }

      logToFile(`[DocsService] Finished writeText for document: ${id}`);
      return {
        content: [
          {
            type: 'text' as const,
            text: `Successfully wrote text to document ${id} at position ${position}${this._suggestionNote(suggest, result)}`,
          },
        ],
      };
    } catch (error) {
      const errorMessage =
        error instanceof Error ? error.message : String(error);
      logToFile(`[DocsService] Error during docs.writeText: ${errorMessage}`);
      return {
        content: [
          {
            type: 'text' as const,
            text: JSON.stringify({ error: errorMessage }),
          },
        ],
      };
    }
  };

  private static readonly HEADING_STYLES: Record<string, string> = {
    heading1: 'HEADING_1',
    heading2: 'HEADING_2',
    heading3: 'HEADING_3',
    heading4: 'HEADING_4',
    heading5: 'HEADING_5',
    heading6: 'HEADING_6',
    normalText: 'NORMAL_TEXT',
  };

  private static readonly TEXT_STYLES: Record<string, object> = {
    bold: { bold: true },
    italic: { italic: true },
    underline: { underline: true },
    strikethrough: { strikethrough: true },
  };

  private static readonly BULLET_PRESETS: Record<string, string> = {
    bullets: 'BULLET_DISC_CIRCLE_SQUARE',
    numberedlist: 'NUMBERED_DECIMAL_ALPHA_ROMAN',
  };

  public formatText = async ({
    documentId,
    formats,
    tabId,
    suggest = false,
  }: {
    documentId: string;
    formats: {
      startIndex: number;
      endIndex: number;
      style: string;
      url?: string;
    }[];
    tabId?: string;
    suggest?: boolean;
  }) => {
    logToFile(
      `[DocsService] Starting formatText for document: ${documentId}, ${formats.length} format(s), suggest: ${suggest}`,
    );
    try {
      const id = extractDocId(documentId) || documentId;
      const requests: docs_v1.Schema$Request[] = [];

      for (const format of formats) {
        const range = {
          startIndex: format.startIndex,
          endIndex: format.endIndex,
          tabId: tabId,
        };

        const headingStyle =
          DocsService.HEADING_STYLES[format.style.toLowerCase()];
        if (headingStyle) {
          requests.push({
            updateParagraphStyle: {
              range,
              paragraphStyle: {
                namedStyleType: headingStyle,
              },
              fields: 'namedStyleType',
            },
          });
          continue;
        }

        const textStyle = DocsService.TEXT_STYLES[format.style.toLowerCase()];
        if (textStyle) {
          requests.push({
            updateTextStyle: {
              range,
              textStyle,
              fields: Object.keys(textStyle).join(','),
            },
          });
          continue;
        }

        const bulletPreset =
          DocsService.BULLET_PRESETS[format.style.toLowerCase()];
        if (bulletPreset) {
          requests.push({
            createParagraphBullets: { range, bulletPreset },
          });
          continue;
        }

        if (format.style.toLowerCase() === 'removebullets') {
          requests.push({ deleteParagraphBullets: { range } });
          continue;
        }

        if (format.style.toLowerCase() === 'code') {
          requests.push({
            updateTextStyle: {
              range,
              textStyle: {
                weightedFontFamily: {
                  fontFamily: 'Courier New',
                },
              },
              fields: 'weightedFontFamily',
            },
          });
          continue;
        }

        if (format.style.toLowerCase() === 'link' && format.url) {
          requests.push({
            updateTextStyle: {
              range,
              textStyle: {
                link: {
                  url: format.url,
                },
              },
              fields: 'link',
            },
          });
          continue;
        }

        logToFile(`[DocsService] Unknown format style: ${format.style}`);
      }

      if (requests.length === 0) {
        return {
          content: [
            {
              type: 'text' as const,
              text: 'No valid formatting requests to apply.',
            },
          ],
        };
      }

      const docs = await this.getDocsClient();
      const result = await this._batchUpdate(docs, id, requests, suggest);

      logToFile(
        `[DocsService] Finished formatText for document: ${id}, applied ${requests.length} format(s)`,
      );
      return {
        content: [
          {
            type: 'text' as const,
            text: `Successfully applied ${requests.length} formatting change(s) to document ${id}${this._suggestionNote(suggest, result)}`,
          },
        ],
      };
    } catch (error) {
      const errorMessage =
        error instanceof Error ? error.message : String(error);
      logToFile(`[DocsService] Error during docs.formatText: ${errorMessage}`);
      return {
        content: [
          {
            type: 'text' as const,
            text: JSON.stringify({ error: errorMessage }),
          },
        ],
      };
    }
  };

  public getText = async ({
    documentId,
    tabId,
  }: {
    documentId: string;
    tabId?: string;
  }) => {
    logToFile(
      `[DocsService] Starting getText for document: ${documentId}, tabId: ${tabId}`,
    );
    try {
      // Validate and extract document ID
      const id = validateAndExtractDocId(documentId);
      const docs = await this.getDocsClient();
      const res = await docs.documents.get({
        documentId: id,
        fields: `title,${TABS_FIELD_MASK}`,
        includeTabsContent: true,
        suggestionsViewMode: 'PREVIEW_WITHOUT_SUGGESTIONS',
      });

      const docTitle = res.data.title;
      const tabs = this._flattenTabs(res.data.tabs || []);

      // If tabId is provided, try to find it
      if (tabId) {
        const tab = tabs.find((t) => t.tabProperties?.tabId === tabId);
        if (!tab) {
          throw new Error(`Tab with ID ${tabId} not found.`);
        }

        const content = tab.documentTab?.body?.content;
        if (!content) {
          return {
            content: [
              {
                type: 'text' as const,
                text: '',
              },
            ],
          };
        }

        let text = '';
        if (docTitle) {
          text += `Document Title: ${docTitle}\n\n`;
        }
        content.forEach((element) => {
          text += this._readStructuralElement(element);
        });

        return {
          content: [
            {
              type: 'text' as const,
              text: text,
            },
          ],
        };
      }

      // If no tabId provided
      if (tabs.length === 0) {
        return {
          content: [
            {
              type: 'text' as const,
              text: '',
            },
          ],
        };
      }

      // If only 1 tab, return plain text (backward compatibility)
      if (tabs.length === 1) {
        const tab = tabs[0];
        let text = '';
        if (docTitle) {
          text += `Document Title: ${docTitle}\n\n`;
        }
        if (tab.documentTab?.body?.content) {
          tab.documentTab.body.content.forEach((element) => {
            text += this._readStructuralElement(element);
          });
        }
        return {
          content: [
            {
              type: 'text' as const,
              text: text,
            },
          ],
        };
      }

      // If multiple tabs, return JSON
      const tabsData = tabs.map((tab, index) => {
        let tabText = '';
        if (tab.documentTab?.body?.content) {
          tab.documentTab.body.content.forEach((element) => {
            tabText += this._readStructuralElement(element);
          });
        }
        return {
          tabId: tab.tabProperties?.tabId,
          title: tab.tabProperties?.title,
          content: tabText,
          index: index,
        };
      });

      return {
        content: [
          {
            type: 'text' as const,
            text: JSON.stringify({ title: docTitle, tabs: tabsData }, null, 2),
          },
        ],
      };
    } catch (error) {
      const errorMessage =
        error instanceof Error ? error.message : String(error);
      logToFile(`[DocsService] Error during docs.getText: ${errorMessage}`);
      return {
        content: [
          {
            type: 'text' as const,
            text: JSON.stringify({ error: errorMessage }),
          },
        ],
      };
    }
  };

  private _readStructuralElement(
    element: docs_v1.Schema$StructuralElement,
  ): string {
    let text = '';
    if (element.paragraph) {
      element.paragraph.elements?.forEach((pElement) => {
        if (pElement.textRun && pElement.textRun.content) {
          text += pElement.textRun.content;
        } else if (pElement.person?.personProperties) {
          text += this._renderPersonChip(pElement.person.personProperties);
        } else if (pElement.richLink?.richLinkProperties) {
          text += this._renderRichLinkChip(
            pElement.richLink.richLinkProperties,
          );
        } else if (pElement.dateElement?.dateElementProperties) {
          text += this._renderDateChip(
            pElement.dateElement.dateElementProperties,
          );
        }
      });
    } else if (element.table) {
      element.table.tableRows?.forEach((row) => {
        row.tableCells?.forEach((cell) => {
          cell.content?.forEach((cellContent) => {
            text += this._readStructuralElement(cellContent);
          });
        });
      });
    }
    return text;
  }

  public getStructure = async ({
    documentId,
    tabId,
  }: {
    documentId: string;
    tabId?: string;
  }) => {
    logToFile(
      `[DocsService] Starting getStructure for document: ${documentId}, tabId: ${tabId}`,
    );
    try {
      const id = validateAndExtractDocId(documentId);
      const docs = await this.getDocsClient();
      // Inline suggestions, so the indices match the ones batchUpdate uses.
      const res = await docs.documents.get({
        documentId: id,
        fields: `title,revisionId,${TABS_FIELD_MASK}`,
        includeTabsContent: true,
        suggestionsViewMode: 'SUGGESTIONS_INLINE',
      });

      let tabs = this._flattenTabs(res.data.tabs || []);
      if (tabId) {
        tabs = tabs.filter((t) => t.tabProperties?.tabId === tabId);
        if (tabs.length === 0) {
          throw new Error(`Tab with ID ${tabId} not found.`);
        }
      }

      return {
        content: [
          {
            type: 'text' as const,
            text: JSON.stringify({
              title: res.data.title,
              revisionId: res.data.revisionId,
              tabs: tabs.map((tab) => ({
                tabId: tab.tabProperties?.tabId,
                title: tab.tabProperties?.title,
                paragraphs: this._paragraphStructure(
                  tab.documentTab?.body?.content,
                ),
              })),
            }),
          },
        ],
      };
    } catch (error) {
      return this._errorResult('docs.getStructure', error);
    }
  };

  public batchUpdate = async ({
    documentId,
    requests,
    requiredRevisionId,
    suggest = false,
  }: {
    documentId: string;
    requests: DocsRequest[];
    requiredRevisionId?: string;
    suggest?: boolean;
  }) => {
    try {
      const id = validateAndExtractDocId(documentId);
      const docs = await this.getDocsClient();
      const result = await this._batchUpdate(
        docs,
        id,
        requests,
        suggest,
        requiredRevisionId,
      );
      return {
        content: [
          {
            type: 'text' as const,
            text: JSON.stringify({
              replies: result.replies?.map((reply) => {
                if (!reply.replaceAllText) return reply;
                const { occurrencesChanged: _, ...replaceAllText } =
                  reply.replaceAllText;
                return { ...reply, replaceAllText };
              }),
              revisionId: result.writeControl?.requiredRevisionId,
              ...(suggest
                ? { suggestionIds: this._createdSuggestionIds(result) }
                : {}),
            }),
          },
        ],
      };
    } catch (error) {
      return this._errorResult(
        'docs.batchUpdate',
        this.staleRevisionError(error),
      );
    }
  };

  private staleRevisionError(error: unknown): unknown {
    const response = (error as { response?: { status?: number } })?.response;
    const message = error instanceof Error ? error.message : String(error);
    if (response?.status === 400 && /revision/i.test(message)) {
      return new Error(
        'The file changed since the revision this batch was built from. Nothing was changed. Read it again with slides_getMetadata (or docs_getStructure), rebuild the batch from what it says now, and send it with the new revision ID.',
      );
    }
    return error;
  }

  private _paragraphStructure(
    content: docs_v1.Schema$StructuralElement[] | undefined | null,
    table?: DocsParagraphStructure['table'],
    out: DocsParagraphStructure[] = [],
  ): DocsParagraphStructure[] {
    content?.forEach((element) => {
      if (element.paragraph) {
        const { paragraphStyle, bullet, elements } = element.paragraph;
        const styledRuns: DocsStyledRun[] = [];
        let text = '';
        elements?.forEach((pElement) => {
          const run = pElement.textRun;
          if (!run?.content) {
            text += NON_TEXT_PLACEHOLDER;
            return;
          }
          text += run.content;
          const style = run.textStyle;
          const link = style?.link
            ? (style.link.url ?? 'internal link')
            : undefined;
          if (
            style?.bold ||
            style?.italic ||
            style?.underline ||
            style?.strikethrough ||
            link
          ) {
            styledRuns.push({
              startIndex: pElement.startIndex ?? undefined,
              endIndex: pElement.endIndex ?? undefined,
              text: run.content,
              ...(style?.bold && { bold: true }),
              ...(style?.italic && { italic: true }),
              ...(style?.underline && { underline: true }),
              ...(style?.strikethrough && { strikethrough: true }),
              ...(link && { link }),
            });
          }
        });
        out.push({
          startIndex: element.startIndex ?? undefined,
          endIndex: element.endIndex ?? undefined,
          text,
          namedStyle: paragraphStyle?.namedStyleType ?? 'NORMAL_TEXT',
          ...(bullet && {
            bullet: {
              listId: bullet.listId ?? undefined,
              nestingLevel: bullet.nestingLevel ?? 0,
            },
          }),
          ...(table && { table }),
          ...(styledRuns.length > 0 && { styledRuns }),
        });
      } else if (element.table) {
        element.table.tableRows?.forEach((row, r) => {
          row.tableCells?.forEach((cell, c) => {
            this._paragraphStructure(
              cell.content,
              {
                tableStartIndex: element.startIndex ?? undefined,
                row: r,
                column: c,
              },
              out,
            );
          });
        });
      }
    });
    return out;
  }

  private _renderPersonChip(props: docs_v1.Schema$PersonProperties): string {
    const { name, email } = props;
    if (email) {
      return `[${name || email}](mailto:${email})`;
    }
    return name || '';
  }

  private _renderRichLinkChip(
    props: docs_v1.Schema$RichLinkProperties,
  ): string {
    const { title, uri } = props;
    if (uri) {
      return `[${title || uri}](${uri})`;
    }
    return title || '';
  }

  private _renderDateChip(props: docs_v1.Schema$DateElementProperties): string {
    const { displayText, timestamp } = props;
    return displayText || timestamp || '';
  }

  public replaceText = async ({
    documentId,
    findText,
    replaceText,
    tabId,
    suggest = false,
  }: {
    documentId: string;
    findText: string;
    replaceText: string;
    tabId?: string;
    suggest?: boolean;
  }) => {
    logToFile(
      `[DocsService] Starting replaceText for document: ${documentId}, tabId: ${tabId}, suggest: ${suggest}`,
    );
    try {
      const id = extractDocId(documentId) || documentId;
      const docs = await this.getDocsClient();

      // Get the document to find where the text will be replaced.
      // Suggestions must be computed against the inline-suggestions view.
      const docBefore = await docs.documents.get({
        documentId: id,
        fields: TABS_FIELD_MASK,
        includeTabsContent: true,
        ...(suggest && { suggestionsViewMode: 'SUGGESTIONS_INLINE' }),
      });

      const tabs = this._flattenTabs(docBefore.data.tabs || []);

      const requests: docs_v1.Schema$Request[] = [];

      if (tabId) {
        const tab = tabs.find((t) => t.tabProperties?.tabId === tabId);
        if (!tab) {
          throw new Error(`Tab with ID ${tabId} not found.`);
        }
        const content = tab.documentTab?.body?.content;

        const tabRequests = this._generateReplacementRequests(
          content,
          tabId,
          findText,
          replaceText,
        );
        requests.push(...tabRequests);
      } else {
        for (const tab of tabs) {
          const currentTabId = tab.tabProperties?.tabId;
          const content = tab.documentTab?.body?.content;

          const tabRequests = this._generateReplacementRequests(
            content,
            currentTabId,
            findText,
            replaceText,
          );
          requests.push(...tabRequests);
        }
      }

      let result: DocsBatchUpdateResponse = {};
      if (requests.length > 0) {
        result = await this._batchUpdate(docs, id, requests, suggest);
      }

      logToFile(`[DocsService] Finished replaceText for document: ${id}`);
      return {
        content: [
          {
            type: 'text' as const,
            text: `Successfully replaced text in document ${id}${this._suggestionNote(suggest, result)}`,
          },
        ],
      };
    } catch (error) {
      const errorMessage =
        error instanceof Error ? error.message : String(error);
      logToFile(`[DocsService] Error during docs.replaceText: ${errorMessage}`);
      return {
        content: [
          {
            type: 'text' as const,
            text: JSON.stringify({ error: errorMessage }),
          },
        ],
      };
    }
  };

  public deleteText = async ({
    documentId,
    range,
    findText,
    tabId,
    suggest = false,
  }: {
    documentId: string;
    range?: { startIndex: number; endIndex: number; tabId?: string };
    findText?: string;
    tabId?: string;
    suggest?: boolean;
  }) => {
    logToFile(
      `[DocsService] Starting deleteText for document: ${documentId}, suggest: ${suggest}`,
    );
    try {
      if (!!range === !!findText) {
        throw new Error(
          'docs.deleteText needs exactly one of range or findText. Nothing was deleted.',
        );
      }
      if (range && range.startIndex < 1) {
        throw new Error(
          'docs.deleteText range.startIndex must be 1 or more. Nothing was deleted.',
        );
      }
      if (range && range.endIndex <= range.startIndex) {
        throw new Error(
          'docs.deleteText range.endIndex must be greater than range.startIndex. Nothing was deleted.',
        );
      }

      const id = extractDocId(documentId) || documentId;
      const docs = await this.getDocsClient();
      let requests: DocsRequest[] = [];

      if (range) {
        requests = [
          {
            deleteContentRange: {
              range: {
                startIndex: range.startIndex,
                endIndex: range.endIndex,
                tabId: range.tabId,
              },
            },
          },
        ];
      } else {
        const docBefore = await docs.documents.get({
          documentId: id,
          fields: TABS_FIELD_MASK,
          includeTabsContent: true,
          ...(suggest && { suggestionsViewMode: 'SUGGESTIONS_INLINE' }),
        });
        const tabs = this._flattenTabs(docBefore.data.tabs || []);
        const targetTabs = tabId
          ? tabs.filter((tab) => tab.tabProperties?.tabId === tabId)
          : tabs;
        if (tabId && targetTabs.length === 0) {
          throw new Error(`Tab with ID ${tabId} not found.`);
        }
        for (const tab of targetTabs) {
          requests.push(
            ...this._generateDeletionRequests(
              tab.documentTab?.body?.content,
              tab.tabProperties?.tabId,
              findText!,
            ),
          );
        }
      }

      let result: DocsBatchUpdateResponse = {};
      if (requests.length > 0) {
        result = await this._batchUpdate(docs, id, requests, suggest);
      }
      const suggestionIds = this._createdSuggestionIds(result);
      return {
        content: [
          {
            type: 'text' as const,
            text: JSON.stringify({
              documentId: id,
              deletedCount: range ? 1 : requests.length,
              suggestionIds,
            }),
          },
        ],
      };
    } catch (error) {
      return this._errorResult('docs.deleteText', error);
    }
  };

  private _generateReplacementRequests(
    content: docs_v1.Schema$StructuralElement[] | undefined,
    tabId: string | undefined | null,
    findText: string,
    newText: string,
  ): docs_v1.Schema$Request[] {
    const requests: docs_v1.Schema$Request[] = [];
    // Match against the indexed text so each hit maps to its real document
    // range. Inline images, chips and table structure occupy indices that the
    // rendered text does not show.
    const { text: documentText, indices } = this._indexText(content);
    const occurrences: number[] = [];
    let searchIndex = 0;
    while (
      findText.length > 0 &&
      (searchIndex = documentText.indexOf(findText, searchIndex)) !== -1
    ) {
      const first = indices[searchIndex];
      const last = indices[searchIndex + findText.length - 1];
      // A match that spans an image, chip or cell boundary has no single
      // contiguous document range, so it is left alone.
      if (first >= 0 && last - first === findText.length - 1) {
        occurrences.push(first);
        searchIndex += findText.length;
      } else {
        searchIndex += 1;
      }
    }

    const lengthDiff = newText.length - findText.length;
    let cumulativeOffset = 0;

    for (let i = 0; i < occurrences.length; i++) {
      const occurrence = occurrences[i];
      const adjustedPosition = occurrence + cumulativeOffset;

      // Delete old text
      requests.push({
        deleteContentRange: {
          range: {
            tabId: tabId,
            startIndex: adjustedPosition,
            endIndex: adjustedPosition + findText.length,
          },
        },
      });

      // Insert new text
      requests.push({
        insertText: {
          location: {
            tabId: tabId,
            index: adjustedPosition,
          },
          text: newText,
        },
      });

      cumulativeOffset += lengthDiff;
    }
    return requests;
  }

  private _generateDeletionRequests(
    content: docs_v1.Schema$StructuralElement[] | undefined,
    tabId: string | undefined | null,
    findText: string,
  ): DocsRequest[] {
    const { text, indices } = this._indexText(content);
    const requests: DocsRequest[] = [];
    const occurrences: number[] = [];
    let searchIndex = 0;
    while ((searchIndex = text.indexOf(findText, searchIndex)) !== -1) {
      occurrences.push(searchIndex);
      searchIndex += findText.length;
    }
    for (const pos of occurrences.reverse()) {
      const last = pos + findText.length - 1;
      for (let i = pos; i < last; i++) {
        if (indices[i + 1] !== indices[i] + 1) {
          throw new Error(
            `docs.deleteText: the match for "${findText}" is not contiguous in the document (it spans a table cell, smart chip or image). Nothing was deleted.`,
          );
        }
      }
      requests.push({
        deleteContentRange: {
          range: {
            tabId,
            startIndex: indices[pos],
            endIndex: indices[last] + 1,
          },
        },
      });
    }
    return requests;
  }

  private _getFullDocumentText(
    content: docs_v1.Schema$StructuralElement[] | undefined,
  ): string {
    let text = '';
    if (content) {
      content.forEach((element) => {
        text += this._readStructuralElement(element);
      });
    }
    return text;
  }

  /**
   * Flattens body text and records the document index of every character,
   * so a match in the text maps back to an exact document range.
   */
  private _indexText(
    content: docs_v1.Schema$StructuralElement[] | undefined | null,
    out: IndexedText = { text: '', indices: [] },
  ): IndexedText {
    content?.forEach((element) => {
      if (element.paragraph) {
        element.paragraph.elements?.forEach((pElement) => {
          const run = pElement.textRun?.content;
          if (run && pElement.startIndex != null) {
            for (let i = 0; i < run.length; i++) {
              out.text += run[i];
              out.indices.push(pElement.startIndex + i);
            }
          } else {
            out.text += NON_TEXT_PLACEHOLDER;
            out.indices.push(pElement.startIndex ?? -1);
          }
        });
      } else if (element.table) {
        element.table.tableRows?.forEach((row) => {
          row.tableCells?.forEach((cell) => {
            this._indexText(cell.content, out);
          });
        });
      }
    });
    return out;
  }

  private _errorResult(tool: string, error: unknown) {
    const errorMessage = error instanceof Error ? error.message : String(error);
    logToFile(`[DocsService] Error during ${tool}: ${errorMessage}`);
    return {
      isError: true,
      content: [
        {
          type: 'text' as const,
          text: JSON.stringify({ error: errorMessage }),
        },
      ],
    };
  }

  public addComment = async ({
    documentId,
    content,
    quotedText,
    occurrence = 1,
    startIndex,
    endIndex,
    tabId,
  }: {
    documentId: string;
    content: string;
    quotedText?: string;
    occurrence?: number;
    startIndex?: number;
    endIndex?: number;
    tabId?: string;
  }) => {
    logToFile(
      `[DocsService] Starting addComment for document: ${documentId}, tabId: ${tabId}`,
    );
    try {
      if (!content.trim()) {
        throw new Error(
          'Comment content is empty, so no comment was added. Pass the comment text in content.',
        );
      }
      const id = extractDocId(documentId) || documentId;
      const docs = await this.getDocsClient();

      let range: docs_v1.Schema$Range;
      if (quotedText) {
        const res = await docs.documents.get({
          documentId: id,
          fields: TABS_FIELD_MASK,
          includeTabsContent: true,
          suggestionsViewMode: 'SUGGESTIONS_INLINE',
        });
        const tabs = this._flattenTabs(res.data.tabs || []);
        const tab = tabId
          ? tabs.find((t) => t.tabProperties?.tabId === tabId)
          : tabs[0];
        if (!tab) {
          throw new Error(
            tabId ? `Tab with ID ${tabId} not found.` : 'Document has no tabs.',
          );
        }

        const { text, indices } = this._indexText(
          tab.documentTab?.body?.content,
        );
        let pos = -1;
        for (let n = 0; n < occurrence; n++) {
          pos = text.indexOf(quotedText, pos + 1);
          if (pos === -1) break;
        }
        if (pos === -1) {
          throw new Error(
            `Could not find occurrence ${occurrence} of the quoted text in the document body. The quote must match the body text exactly and cannot span a smart chip, image or table cell boundary. No comment was added. Copy the passage from docs.getText, or pass startIndex and endIndex instead.`,
          );
        }
        range = {
          startIndex: indices[pos],
          endIndex: indices[pos + quotedText.length - 1] + 1,
          tabId,
        };
      } else if (startIndex !== undefined && endIndex !== undefined) {
        range = { startIndex, endIndex, tabId };
      } else {
        throw new Error(
          'Provide quotedText, or both startIndex and endIndex. The Docs API anchors every comment to a range of text.',
        );
      }

      const result = await this._batchUpdate(docs, id, [
        { insertComment: { content, range } },
      ]);
      if (result.commentUpdateState === 'ALL_FAILED_UNKNOWN_REASON') {
        throw new Error(
          'The Docs API reported that the comment was not saved. Check that you can comment on this document, then retry.',
        );
      }
      const thread = result.replies?.[0]?.insertComment?.commentThread;

      logToFile(`[DocsService] Finished addComment for document: ${id}`);
      return {
        content: [
          {
            type: 'text' as const,
            text: JSON.stringify({
              documentId: id,
              commentId: thread?.commentId,
              quotedText: thread?.plainTextQuote ?? quotedText,
              startIndex: range.startIndex,
              endIndex: range.endIndex,
            }),
          },
        ],
      };
    } catch (error) {
      return this._errorResult('docs.addComment', error);
    }
  };

  public acceptSuggestion = async ({
    documentId,
    suggestionId,
  }: {
    documentId: string;
    suggestionId: string;
  }) => this._resolveSuggestion('accept', documentId, suggestionId);

  public rejectSuggestion = async ({
    documentId,
    suggestionId,
  }: {
    documentId: string;
    suggestionId: string;
  }) => this._resolveSuggestion('reject', documentId, suggestionId);

  private async _resolveSuggestion(
    action: 'accept' | 'reject',
    documentId: string,
    suggestionId: string,
  ) {
    logToFile(
      `[DocsService] Starting ${action}Suggestion for document: ${documentId}, suggestionId: ${suggestionId}`,
    );
    try {
      const id = extractDocId(documentId) || documentId;
      const docs = await this.getDocsClient();
      const request: DocsRequest =
        action === 'accept'
          ? { acceptSuggestion: { suggestionId } }
          : { rejectSuggestion: { suggestionId } };
      const result = await this._batchUpdate(docs, id, [request]);
      const response = result.suggestionResponses?.[0];
      const resolvedIds =
        (action === 'accept'
          ? response?.acceptedSuggestionIds
          : response?.rejectedSuggestionIds) ?? [];

      logToFile(
        `[DocsService] Finished ${action}Suggestion for document: ${id}`,
      );
      return {
        content: [
          {
            type: 'text' as const,
            text: JSON.stringify({
              documentId: id,
              suggestionId,
              [`${action}edSuggestionIds`]: resolvedIds,
            }),
          },
        ],
      };
    } catch (error) {
      return this._errorResult(`docs.${action}Suggestion`, error);
    }
  }
}
