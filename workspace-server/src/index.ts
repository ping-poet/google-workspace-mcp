#!/usr/bin/env node

/**
 * @license
 * Copyright 2025 Google LLC
 * SPDX-License-Identifier: Apache-2.0
 */

import { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js';
import { z } from 'zod';
import { AuthManager } from './auth/AuthManager';
import { DocsService } from './services/DocsService';
import { DriveService } from './services/DriveService';
import { CalendarService } from './services/CalendarService';
import { ChatService } from './services/ChatService';
import { GmailService } from './services/GmailService';
import {
  gmailSearchOutputSchema,
  gmailGetOutputSchema,
  gmailDownloadAttachmentOutputSchema,
  gmailModifyOutputSchema,
  gmailSendOutputSchema,
  gmailCreateDraftOutputSchema,
  gmailSendDraftOutputSchema,
  gmailListLabelsOutputSchema,
  gmailCreateLabelOutputSchema,
} from './services/gmail-schemas';
import {
  calendarListOutputSchema,
  calendarListEventsOutputSchema,
  calendarGetEventOutputSchema,
  calendarCreateEventOutputSchema,
  calendarUpdateEventOutputSchema,
  calendarDeleteEventOutputSchema,
  calendarRespondOutputSchema,
  calendarFindFreeTimeOutputSchema,
} from './services/calendar-schemas';
import { TimeService } from './services/TimeService';
import { PeopleService } from './services/PeopleService';
import {
  SlidesService,
  PREDEFINED_LAYOUTS,
  THUMBNAIL_SIZES,
} from './services/SlidesService';
import { SheetsService } from './services/SheetsService';
import { TasksService } from './services/TasksService';
import { GMAIL_SEARCH_MAX_RESULTS } from './utils/constants';
import {
  driveUpdateFileSchema,
  driveUploadFileSchema,
  gmailAttachmentSchema,
} from './utils/validation';

import { setLoggingEnabled, logToFile } from './utils/logger';
import { applyToolNameNormalization } from './utils/tool-normalization';
import { applyToolErrorResults } from './utils/tool-errors';
import { SCOPES } from './auth/scopes';
import { resolveFeatures } from './features/index';

// Shared schemas for calendar event tools
const eventDateInputSchema = (fieldName: string) =>
  z
    .object({
      dateTime: z
        .string()
        .optional()
        .describe(
          'Time in strict ISO 8601 format with seconds and timezone (e.g., 2024-01-15T10:30:00Z or 2024-01-15T10:30:00-05:00).',
        ),
      date: z
        .string()
        .optional()
        .describe('Date in YYYY-MM-DD format. Use for all-day events.'),
    })
    .refine(({ dateTime, date }) => Number(!!dateTime) + Number(!!date) === 1, {
      message: `${fieldName} must have exactly one of "dateTime" (for timed events) or "date" (for all-day events)`,
    });

const eventMeetAndAttachmentsSchema = {
  addGoogleMeet: z
    .boolean()
    .optional()
    .describe(
      "Whether to create a Google Meet link for the event. The Meet URL will be available in the response's hangoutLink field.",
    ),
  attachments: z
    .array(
      z.object({
        fileUrl: z
          .string()
          .url()
          .describe(
            'Google Drive file URL (e.g., https://drive.google.com/file/d/...)',
          ),
        title: z
          .string()
          .optional()
          .describe('Display title for the attachment.'),
        mimeType: z
          .string()
          .optional()
          .describe('MIME type of the attachment.'),
      }),
    )
    .optional()
    .describe(
      'Google Drive file attachments. IMPORTANT: Providing attachments fully REPLACES any existing attachments on the event (not appended). On updates, pass an empty array to clear all attachments.',
    ),
};

// Shared schema for Google Slides text-range parameters.
// A discriminated union on `type` makes the missing-index case unrepresentable:
// FIXED_RANGE requires both startIndex and endIndex, FROM_START_INDEX requires
// startIndex, and ALL has no positional fields. Callers cannot construct
// e.g. { type: 'FIXED_RANGE' } without indices.
const slidesTextRangeSchema = z
  .discriminatedUnion('type', [
    z
      .object({ type: z.literal('ALL') })
      .describe('Operate on the entire text content of the object.'),
    z
      .object({
        type: z.literal('FIXED_RANGE'),
        startIndex: z
          .number()
          .describe('Inclusive 0-based start index of the range.'),
        endIndex: z
          .number()
          .describe('Exclusive 0-based end index of the range.'),
      })
      .describe('Operate on a specific [startIndex, endIndex) range.'),
    z
      .object({
        type: z.literal('FROM_START_INDEX'),
        startIndex: z
          .number()
          .describe(
            'Inclusive 0-based start index; the range extends to the end of the text.',
          ),
      })
      .describe('Operate from startIndex to the end of the text.'),
  ])
  .describe(
    'Text range to operate on. One of: { type: "ALL" }, { type: "FIXED_RANGE", startIndex, endIndex }, or { type: "FROM_START_INDEX", startIndex }.',
  );

// Shared schemas for Gmail tools
const emailComposeSchema = {
  to: z
    .union([z.string(), z.array(z.string())])
    .describe('Recipient email address(es).'),
  subject: z.string().describe('Email subject.'),
  body: z.string().describe('Email body content.'),
  cc: z
    .union([z.string(), z.array(z.string())])
    .optional()
    .describe('CC recipient email address(es).'),
  bcc: z
    .union([z.string(), z.array(z.string())])
    .optional()
    .describe('BCC recipient email address(es).'),
  replyTo: z
    .string()
    .optional()
    .describe('The email address to which replies should be sent.'),
  isHtml: z
    .boolean()
    .optional()
    .describe('Whether the body is HTML (default: false).'),
};

// Dynamically import version from package.json
import { version } from '../package.json';

async function main() {
  // Handle 'login' subcommand for headless OAuth flow
  if (process.argv.includes('login')) {
    await import('./cli/headless-login');
    return;
  }

  // 1. Initialize services
  if (process.argv.includes('--debug')) {
    setLoggingEnabled(true);
  }

  const readOnlyToolProps = {
    annotations: {
      readOnlyHint: true,
    },
  };

  // Resolve enabled features from defaults + env overrides
  const { enabledTools } = resolveFeatures(
    undefined,
    process.env['WORKSPACE_FEATURE_OVERRIDES'],
  );

  logToFile(
    `[features] ${enabledTools.size} tools enabled. Disabled: ${
      process.env['WORKSPACE_FEATURE_OVERRIDES'] || '(none)'
    }`,
  );

  const authManager = new AuthManager(SCOPES);

  // 2. Create the server instance
  const server = new McpServer({
    name: 'google-workspace-server',
    version,
  });

  authManager.setOnStatusUpdate((message) => {
    server
      .sendLoggingMessage({
        level: 'info',
        data: message,
      })
      .catch((err) => {
        console.error('Failed to send logging message:', err);
      });
  });

  const driveService = new DriveService(authManager);
  const docsService = new DocsService(authManager);
  const peopleService = new PeopleService(authManager);
  const calendarService = new CalendarService(authManager);
  const chatService = new ChatService(authManager);
  const gmailService = new GmailService(authManager);
  const timeService = new TimeService();
  const slidesService = new SlidesService(authManager);
  const sheetsService = new SheetsService(authManager);
  const tasksService = new TasksService(authManager);

  // 3. Register tools directly on the server
  // Handle tool name normalization (dots to underscores) by default, or use dots if --use-dot-names is passed.
  const useDotNames = process.argv.includes('--use-dot-names');
  const separator = useDotNames ? '.' : '_';
  applyToolNameNormalization(server, useDotNames);
  applyToolErrorResults(server);

  // Wrap registerTool to skip tools disabled by feature config.
  // Auth tools are always registered (not gated by features).
  const originalRegisterTool = server.registerTool.bind(server);
  const registerTool: typeof server.registerTool = ((
    name: string,
    config: unknown,
    handler: unknown,
  ) => {
    if (!enabledTools.has(name) && !name.startsWith('auth.')) {
      logToFile(`[features] Skipping disabled tool: ${name}`);
      return server;
    }
    return originalRegisterTool(name, config as never, handler as never);
  }) as typeof server.registerTool;

  registerTool(
    'auth.clear',
    {
      description:
        'Clears the authentication credentials, forcing a re-login on the next request.',
      inputSchema: {},
    },
    async () => {
      await authManager.clearAuth();
      return {
        content: [
          {
            type: 'text',
            text: 'Authentication credentials cleared. You will be prompted to log in again on the next request.',
          },
        ],
      };
    },
  );

  registerTool(
    'auth.refreshToken',
    {
      description: 'Manually triggers the token refresh process.',
      inputSchema: {},
    },
    async () => {
      await authManager.refreshToken();
      return {
        content: [
          {
            type: 'text',
            text: 'Token refresh process triggered successfully.',
          },
        ],
      };
    },
  );

  registerTool(
    'docs.getSuggestions',
    {
      description: 'Retrieves suggested edits from a Google Doc.',
      inputSchema: {
        documentId: z
          .string()
          .describe('The ID of the document to retrieve suggestions from.'),
      },
    },
    docsService.getSuggestions,
  );

  registerTool(
    'drive.getComments',
    {
      description:
        'Retrieves all comments from a Google Drive file (Docs, Sheets, Slides, etc.). Each comment has its id, content, author, createdTime, resolved, quotedFileContent.value (the text the comment is anchored to, absent for unanchored comments) and replies (each with id, content, author, createdTime and action, which is "resolve" or "reopen" when the reply changed the thread\'s state). Pass a comment id to drive.replyToComment or drive.resolveComment.',
      inputSchema: {
        fileId: z
          .string()
          .describe('The ID of the file to retrieve comments from.'),
      },
    },
    driveService.getComments,
  );

  registerTool(
    'docs.create',
    {
      description:
        'Creates a new Google Doc. Can be blank or with initial text content.',
      inputSchema: {
        title: z.string().describe('The title for the new Google Doc.'),
        content: z
          .string()
          .optional()
          .describe('The text content to create the document with.'),
        parentFolderId: z
          .string()
          .optional()
          .describe(
            'The ID of the Drive folder to create it in (default: My Drive).',
          ),
      },
    },
    docsService.create,
  );

  registerTool(
    'docs.writeText',
    {
      description: 'Writes text to a Google Doc at a specified position.',
      inputSchema: {
        documentId: z.string().describe('The ID of the document to modify.'),
        text: z.string().describe('The text to write to the document.'),
        position: z
          .string()
          .optional()
          .describe(
            'Where to insert the text. Use "beginning" for the start, "end" for the end (default), or a numeric index for a specific position.',
          ),
        tabId: z
          .string()
          .optional()
          .describe(
            'The ID of the tab to modify. If not provided, modifies the first tab.',
          ),
        suggest: z
          .boolean()
          .optional()
          .describe(
            'If true, writes the edit as a suggestion that the document owner can accept or reject, instead of editing directly. Defaults to false.',
          ),
      },
    },
    docsService.writeText,
  );

  registerTool(
    'drive.findFolder',
    {
      description: 'Finds a folder by name in Google Drive.',
      inputSchema: {
        folderName: z.string().describe('The name of the folder to find.'),
      },
      ...readOnlyToolProps,
    },
    driveService.findFolder,
  );

  registerTool(
    'drive.createFolder',
    {
      description: 'Creates a new folder in Google Drive.',
      inputSchema: {
        name: z.string().trim().min(1).describe('The name of the new folder.'),
        parentId: z
          .string()
          .trim()
          .min(1)
          .optional()
          .describe(
            'The ID of the parent folder. If not provided, creates in the root directory.',
          ),
      },
    },
    driveService.createFolder,
  );

  registerTool(
    'docs.getText',
    {
      description: 'Retrieves the text content of a Google Doc.',
      inputSchema: {
        documentId: z.string().describe('The ID of the document to read.'),
        tabId: z
          .string()
          .optional()
          .describe(
            'The ID of the tab to read. If not provided, returns all tabs.',
          ),
      },
      ...readOnlyToolProps,
    },
    docsService.getText,
  );

  registerTool(
    'docs.getStructure',
    {
      description:
        'Reads the paragraph structure and formatting of a Google Doc, so you can find the range to format and check the result. For each paragraph, including those in table cells, returns startIndex, endIndex (exclusive), text, namedStyle (NORMAL_TEXT, TITLE, HEADING_1 to HEADING_6), bullet (listId and nestingLevel, starting at 0) if it is a list item, table (row and column, from 0) if it is in a table cell, and styledRuns: the runs with bold, italic, underline, strikethrough or a link set directly on the text. Styles a paragraph gets from its named style, such as bold headings, are not listed. Smart chips and images appear in text as U+FFFC, one index each. Indices include pending suggestions, so they match the indices docs.formatText and docs.addComment take.',
      inputSchema: {
        documentId: z
          .string()
          .describe('The ID or URL of the document to read.'),
        tabId: z
          .string()
          .optional()
          .describe(
            'The ID of the tab to read. If not provided, returns all tabs.',
          ),
      },
      ...readOnlyToolProps,
    },
    docsService.getStructure,
  );

  registerTool(
    'docs.replaceText',
    {
      description:
        'Replaces all occurrences of a given text with new text in a Google Doc.',
      inputSchema: {
        documentId: z.string().describe('The ID of the document to modify.'),
        findText: z.string().describe('The text to find in the document.'),
        replaceText: z
          .string()
          .describe('The text to replace the found text with.'),
        tabId: z
          .string()
          .optional()
          .describe(
            'The ID of the tab to modify. If not provided, replaces in all tabs (legacy behavior).',
          ),
        suggest: z
          .boolean()
          .optional()
          .describe(
            'If true, writes the edit as a suggestion that the document owner can accept or reject, instead of editing directly. Defaults to false.',
          ),
      },
    },
    docsService.replaceText,
  );

  registerTool(
    'docs.batchUpdate',
    {
      description:
        'Applies a batch of Google Docs API requests in one call. Send requests built from a recent docs.getStructure result and optionally provide its revisionId as requiredRevisionId. Cell values, images and other requests may be refused by the gateway.',
      inputSchema: {
        documentId: z.string().describe('The ID or URL of the document.'),
        requests: z
          .array(z.record(z.string(), z.unknown()))
          .describe('Google Docs API batchUpdate request objects.'),
        requiredRevisionId: z
          .string()
          .optional()
          .describe('Revision ID from docs.getStructure.'),
        suggest: z
          .boolean()
          .optional()
          .describe('Write the edits as suggestions instead of direct edits.'),
      },
    },
    docsService.batchUpdate,
  );

  registerTool(
    'docs.deleteText',
    {
      description:
        "Deletes a range or all occurrences of matched text from a Google Doc. Give exactly one of range or findText. deletedCount 0 means findText had no match and nothing was deleted; for range, deletedCount is 1 (requests sent, not characters). For range, the range's own tabId is used and the top-level tabId is ignored. A findText match that spans a table cell, smart chip or image is rejected.",
      inputSchema: {
        documentId: z.string().describe('The ID of the document to modify.'),
        range: z
          .object({
            startIndex: z
              .number()
              .int()
              .describe('The start index of the range.'),
            endIndex: z.number().int().describe('The exclusive end index.'),
            tabId: z
              .string()
              .optional()
              .describe('The tab containing the range.'),
          })
          .optional(),
        findText: z
          .string()
          .min(1)
          .optional()
          .describe('Deletes every occurrence of this text.'),
        tabId: z
          .string()
          .optional()
          .describe('Limits matched text deletion to this tab.'),
        suggest: z
          .boolean()
          .optional()
          .describe(
            'If true, writes the deletion as a suggestion instead of editing directly.',
          ),
      },
    },
    docsService.deleteText,
  );

  registerTool(
    'docs.formatText',
    {
      description:
        'Applies formatting (bold, italic, headings, bullets, etc.) to text ranges in a Google Doc. Use after inserting text to apply rich formatting. Text inserted after a bulleted paragraph inherits its bullets; use removeBullets on that range to clear them. Use docs.getStructure to find ranges and check the result.',
      inputSchema: {
        documentId: z.string().describe('The ID of the document to format.'),
        formats: z
          .array(
            z.object({
              startIndex: z
                .number()
                .describe('The start index of the text range (1-based).'),
              endIndex: z
                .number()
                .describe(
                  'The end index of the text range (exclusive, 1-based).',
                ),
              style: z
                .string()
                .describe(
                  'The formatting style to apply. Supported: bold, italic, underline, strikethrough, code, link, heading1, heading2, heading3, heading4, heading5, heading6, normalText, bullets, numberedList, removeBullets. bullets, numberedList and removeBullets apply to every paragraph the range touches; leading tabs in a paragraph set its nesting level.',
                ),
              url: z
                .string()
                .optional()
                .describe(
                  'The URL for link formatting. Required when style is "link".',
                ),
            }),
          )
          .describe('The formatting instructions to apply.'),
        tabId: z
          .string()
          .optional()
          .describe(
            'The ID of the tab to format. If not provided, formats the first tab.',
          ),
        suggest: z
          .boolean()
          .optional()
          .describe(
            'If true, writes the edit as a suggestion that the document owner can accept or reject, instead of editing directly. Defaults to false.',
          ),
      },
    },
    docsService.formatText,
  );

  registerTool(
    'docs.addComment',
    {
      description:
        'Adds a comment to a Google Doc, anchored to a passage of text. Anchor it with quotedText (an exact passage from the document body) or with startIndex and endIndex. Limits: every comment needs an anchor, so a comment on the whole document is not possible; quotedText is matched exactly (case and whitespace) against the body of one tab only, not headers, footers or footnotes; and it cannot span a smart chip, image or table cell boundary. Use startIndex/endIndex (from docs.getStructure) when quotedText cannot match.',
      inputSchema: {
        documentId: z
          .string()
          .describe('The ID or URL of the document to comment on.'),
        content: z.string().min(1).describe('The text of the comment.'),
        quotedText: z
          .string()
          .optional()
          .describe(
            'The exact passage in the document to anchor the comment to.',
          ),
        occurrence: z
          .number()
          .int()
          .min(1)
          .optional()
          .describe(
            'Which match of quotedText to anchor to, counting from 1 (default 1).',
          ),
        startIndex: z
          .number()
          .int()
          .optional()
          .describe(
            'Start index of the range to anchor to. Used with endIndex when quotedText is not given.',
          ),
        endIndex: z
          .number()
          .int()
          .optional()
          .describe('End index (exclusive) of the range to anchor to.'),
        tabId: z
          .string()
          .optional()
          .describe(
            'The ID of the tab to comment on. If not provided, uses the first tab.',
          ),
      },
    },
    docsService.addComment,
  );

  registerTool(
    'docs.acceptSuggestion',
    {
      description:
        'Accepts a suggested edit in a Google Doc by suggestion ID (from docs.getSuggestions). Requires edit access to the document.',
      inputSchema: {
        documentId: z.string().describe('The ID or URL of the document.'),
        suggestionId: z
          .string()
          .describe('The ID of the suggestion to accept.'),
      },
    },
    docsService.acceptSuggestion,
  );

  registerTool(
    'docs.rejectSuggestion',
    {
      description:
        'Rejects a suggested edit in a Google Doc by suggestion ID (from docs.getSuggestions). Requires edit access to the document, or being the author of the suggestion.',
      inputSchema: {
        documentId: z.string().describe('The ID or URL of the document.'),
        suggestionId: z
          .string()
          .describe('The ID of the suggestion to reject.'),
      },
    },
    docsService.rejectSuggestion,
  );

  // Slides tools
  registerTool(
    'slides.getText',
    {
      description:
        'Retrieves the text content of a Google Slides presentation.',
      inputSchema: {
        presentationId: z
          .string()
          .describe('The ID or URL of the presentation to read.'),
      },
      ...readOnlyToolProps,
    },
    slidesService.getText,
  );

  registerTool(
    'slides.getMetadata',
    {
      description: 'Gets metadata about a Google Slides presentation.',
      inputSchema: {
        presentationId: z
          .string()
          .describe('The ID or URL of the presentation.'),
      },
      ...readOnlyToolProps,
    },
    slidesService.getMetadata,
  );

  registerTool(
    'slides.getImages',
    {
      description:
        'Downloads all images embedded in a Google Slides presentation to a local directory.',
      inputSchema: {
        presentationId: z
          .string()
          .describe(
            'The ID or URL of the presentation to extract images from.',
          ),
        localPath: z
          .string()
          .describe(
            'The absolute local directory path to download the images to (e.g., "/Users/name/downloads/images").',
          ),
      },
    },
    slidesService.getImages,
  );

  registerTool(
    'slides.batchUpdate',
    {
      description:
        'Applies a batch of Google Slides API requests in one call. Send requests built from a recent slides.getMetadata result and optionally provide its revisionId as requiredRevisionId. Image requests may be refused by the gateway.',
      inputSchema: {
        presentationId: z
          .string()
          .describe('The ID or URL of the presentation.'),
        requests: z
          .array(z.record(z.string(), z.unknown()))
          .describe('Google Slides API batchUpdate request objects.'),
        requiredRevisionId: z
          .string()
          .optional()
          .describe('Revision ID from slides.getMetadata.'),
      },
    },
    slidesService.batchUpdate,
  );

  registerTool(
    'slides.getSlideThumbnail',
    {
      description:
        'Downloads a thumbnail image for a specific slide in a Google Slides presentation to a local path.',
      inputSchema: {
        presentationId: z
          .string()
          .describe('The ID or URL of the presentation.'),
        slideObjectId: z
          .string()
          .describe(
            'The object ID of the slide (can be found via slides.getMetadata or slides.getText).',
          ),
        localPath: z
          .string()
          .describe(
            'The absolute local file path to download the thumbnail to (e.g., "/Users/name/downloads/slide1.png").',
          ),
      },
    },
    slidesService.getSlideThumbnail,
  );

  registerTool(
    'slides.listElements',
    {
      description:
        'Lists the page elements on each slide of a Google Slides presentation: objectId, type, position and size in points, and for text, each paragraph with its startIndex and endIndex, its bullet and its links. Use the objectId and indexes with slides.insertText, slides.deleteText and slides.updateTextStyle. A group lists its elements under children.',
      inputSchema: {
        presentationId: z
          .string()
          .describe('The ID or URL of the presentation.'),
        slideObjectId: z
          .string()
          .optional()
          .describe(
            'Only list this slide. If not provided, lists every slide.',
          ),
      },
      ...readOnlyToolProps,
    },
    slidesService.listElements,
  );

  registerTool(
    'slides.getSlideImage',
    {
      description:
        'Renders one slide of a Google Slides presentation as a PNG and returns the image itself, so it can be looked at. Unlike slides.getSlideThumbnail, it writes no file.',
      inputSchema: {
        presentationId: z
          .string()
          .describe('The ID or URL of the presentation.'),
        slideObjectId: z
          .string()
          .describe(
            'The object ID of the slide (can be found via slides.getMetadata or slides.listElements).',
          ),
        size: z
          .enum(THUMBNAIL_SIZES)
          .optional()
          .describe(
            'SMALL is 200 px wide, MEDIUM 800 px and LARGE 1600 px. Defaults to MEDIUM.',
          ),
      },
      ...readOnlyToolProps,
    },
    slidesService.getSlideImage,
  );

  registerTool(
    'slides.create',
    {
      description:
        'Creates a new Google Slides presentation. Returns the presentation ID and URL.',
      inputSchema: {
        title: z.string().describe('The title for the new presentation.'),
      },
    },
    slidesService.create,
  );

  registerTool(
    'slides.addSlide',
    {
      description:
        'Adds a new slide to a Google Slides presentation. Optionally specify position and layout. Returns the new slideObjectId, which can be used to chain follow-up calls such as slides.addShape or slides.insertText.',
      inputSchema: {
        presentationId: z
          .string()
          .describe('The ID or URL of the presentation.'),
        insertionIndex: z
          .number()
          .optional()
          .describe(
            'The 0-based index where the slide should be inserted. If not specified, the slide is added at the end.',
          ),
        layoutId: z
          .string()
          .optional()
          .describe(
            'The ID of a specific layout to use. Use slides.getMetadata to find available layouts.',
          ),
        predefinedLayout: z
          .enum(PREDEFINED_LAYOUTS)
          .optional()
          .describe('A predefined layout type for the new slide.'),
        objectId: z
          .string()
          .optional()
          .describe(
            'A user-supplied object ID for the new slide. If not specified, a unique ID is generated.',
          ),
      },
    },
    slidesService.addSlide,
  );

  registerTool(
    'slides.deleteSlide',
    {
      description: 'Deletes a slide from a Google Slides presentation.',
      inputSchema: {
        presentationId: z
          .string()
          .describe('The ID or URL of the presentation.'),
        slideObjectId: z
          .string()
          .describe(
            'The object ID of the slide to delete (can be found via slides.getMetadata).',
          ),
      },
    },
    slidesService.deleteSlide,
  );

  registerTool(
    'slides.duplicateSlide',
    {
      description:
        'Duplicates (clones) a slide in a Google Slides presentation. The duplicate is placed immediately after the original.',
      inputSchema: {
        presentationId: z
          .string()
          .describe('The ID or URL of the presentation.'),
        slideObjectId: z
          .string()
          .describe(
            'The object ID of the slide to duplicate (can be found via slides.getMetadata).',
          ),
      },
    },
    slidesService.duplicateSlide,
  );

  registerTool(
    'slides.reorderSlides',
    {
      description:
        'Moves one or more slides to a new position in a Google Slides presentation.',
      inputSchema: {
        presentationId: z
          .string()
          .describe('The ID or URL of the presentation.'),
        slideObjectIds: z
          .array(z.string())
          .describe('The object IDs of the slides to move.'),
        insertionIndex: z
          .number()
          .describe('The 0-based index where the slides should be moved to.'),
      },
    },
    slidesService.reorderSlides,
  );

  registerTool(
    'slides.getSpeakerNotes',
    {
      description:
        'Retrieves the speaker notes for all slides in a Google Slides presentation.',
      inputSchema: {
        presentationId: z
          .string()
          .describe('The ID or URL of the presentation.'),
      },
      ...readOnlyToolProps,
    },
    slidesService.getSpeakerNotes,
  );

  registerTool(
    'slides.updateSpeakerNotes',
    {
      description:
        'Updates (replaces) the speaker notes for a specific slide in a Google Slides presentation.',
      inputSchema: {
        presentationId: z
          .string()
          .describe('The ID or URL of the presentation.'),
        slideObjectId: z
          .string()
          .describe(
            'The object ID of the slide whose speaker notes to update.',
          ),
        notes: z
          .string()
          .describe(
            'The new speaker notes text. Pass an empty string to clear the notes.',
          ),
      },
    },
    slidesService.updateSpeakerNotes,
  );

  registerTool(
    'slides.replaceAllText',
    {
      description:
        'Replaces all occurrences of a given text with new text across the entire Google Slides presentation. Useful for template variable replacement. Note: matchCase defaults to true here, which is the opposite of the underlying Google Slides API default — pass matchCase: false explicitly for case-insensitive search.',
      inputSchema: {
        presentationId: z
          .string()
          .describe('The ID or URL of the presentation.'),
        findText: z.string().describe('The text to find in the presentation.'),
        replaceText: z
          .string()
          .describe('The text to replace the found text with.'),
        matchCase: z
          .boolean()
          .optional()
          .describe(
            'Whether the search should be case-sensitive (default: true; note this differs from the Google API default of false).',
          ),
      },
    },
    slidesService.replaceAllText,
  );

  registerTool(
    'slides.insertText',
    {
      description:
        'Inserts text into a shape or table cell in a Google Slides presentation.',
      inputSchema: {
        presentationId: z
          .string()
          .describe('The ID or URL of the presentation.'),
        objectId: z
          .string()
          .describe(
            'The object ID of the shape or table cell to insert text into.',
          ),
        text: z.string().describe('The text to insert.'),
        insertionIndex: z
          .number()
          .optional()
          .describe(
            'The 0-based index where the text should be inserted (default: 0, the beginning).',
          ),
      },
    },
    slidesService.insertText,
  );

  registerTool(
    'slides.deleteText',
    {
      description:
        'Deletes text from a shape or table cell in a Google Slides presentation.',
      inputSchema: {
        presentationId: z
          .string()
          .describe('The ID or URL of the presentation.'),
        objectId: z
          .string()
          .describe(
            'The object ID of the shape or table cell to delete text from.',
          ),
        range: slidesTextRangeSchema.optional().default({ type: 'ALL' }),
      },
    },
    slidesService.deleteText,
  );

  registerTool(
    'slides.addShape',
    {
      description:
        'Adds a shape (e.g., text box, rectangle, ellipse) to a slide in a Google Slides presentation. Coordinates and dimensions are in points (PT).',
      inputSchema: {
        presentationId: z
          .string()
          .describe('The ID or URL of the presentation.'),
        slideObjectId: z
          .string()
          .describe('The object ID of the slide to add the shape to.'),
        shapeType: z
          .string()
          .describe(
            'The type of shape (e.g., "TEXT_BOX", "RECTANGLE", "ELLIPSE", "ROUND_RECTANGLE", "TRIANGLE", "ARROW_NORTH", "ARROW_EAST", "STAR_5", "CLOUD", "HEART").',
          ),
        x: z
          .number()
          .describe('The X coordinate of the shape position in points.'),
        y: z
          .number()
          .describe('The Y coordinate of the shape position in points.'),
        width: z.number().describe('The width of the shape in points.'),
        height: z.number().describe('The height of the shape in points.'),
        objectId: z
          .string()
          .optional()
          .describe(
            'A user-supplied object ID for the new shape. If not specified, a unique ID is generated.',
          ),
      },
    },
    slidesService.addShape,
  );

  registerTool(
    'slides.addImage',
    {
      description:
        'Adds an image from a URL to a slide in a Google Slides presentation. Coordinates and dimensions are in points (PT).',
      inputSchema: {
        presentationId: z
          .string()
          .describe('The ID or URL of the presentation.'),
        slideObjectId: z
          .string()
          .describe('The object ID of the slide to add the image to.'),
        imageUrl: z
          .string()
          .describe(
            'The URL of the image to insert. Must be publicly accessible over HTTPS. Google requires PNG, JPEG, or GIF format, at most 50MB in size, and at most 25 megapixels.',
          ),
        x: z
          .number()
          .describe('The X coordinate of the image position in points.'),
        y: z
          .number()
          .describe('The Y coordinate of the image position in points.'),
        width: z.number().describe('The width of the image in points.'),
        height: z.number().describe('The height of the image in points.'),
        objectId: z
          .string()
          .optional()
          .describe(
            'A user-supplied object ID for the new image. If not specified, a unique ID is generated.',
          ),
      },
    },
    slidesService.addImage,
  );

  registerTool(
    'slides.addTable',
    {
      description:
        'Adds a table to a slide in a Google Slides presentation. Coordinates and dimensions are in points (PT).',
      inputSchema: {
        presentationId: z
          .string()
          .describe('The ID or URL of the presentation.'),
        slideObjectId: z
          .string()
          .describe('The object ID of the slide to add the table to.'),
        rows: z.number().describe('The number of rows in the table.'),
        columns: z.number().describe('The number of columns in the table.'),
        x: z
          .number()
          .describe('The X coordinate of the table position in points.'),
        y: z
          .number()
          .describe('The Y coordinate of the table position in points.'),
        width: z.number().describe('The width of the table in points.'),
        height: z.number().describe('The height of the table in points.'),
        objectId: z
          .string()
          .optional()
          .describe(
            'A user-supplied object ID for the new table. If not specified, a unique ID is generated.',
          ),
      },
    },
    slidesService.addTable,
  );

  registerTool(
    'slides.updateTextStyle',
    {
      description:
        'Updates the text style (bold, italic, font size, color, etc.) of text in a shape or table cell in a Google Slides presentation.',
      inputSchema: {
        presentationId: z
          .string()
          .describe('The ID or URL of the presentation.'),
        objectId: z
          .string()
          .describe(
            'The object ID of the shape or table cell containing the text.',
          ),
        style: z
          .string()
          .describe(
            'A JSON string conforming to the Google Slides TextStyle schema (https://developers.google.com/workspace/slides/api/reference/rest/v1/presentations/request#TextStyle). Example: \'{"bold": true, "fontSize": {"magnitude": 18, "unit": "PT"}}\'.',
          ),
        fields: z
          .string()
          .describe(
            'A comma-separated field mask listing which TextStyle fields to update. Valid values include: bold, italic, underline, strikethrough, smallCaps, backgroundColor, foregroundColor, fontFamily, fontSize, baselineOffset, weightedFontFamily, link. Use "*" to update every field present in `style`. Any field listed here but absent from `style` is reset to its default.',
          ),
        range: slidesTextRangeSchema.optional().default({ type: 'ALL' }),
      },
    },
    slidesService.updateTextStyle,
  );

  registerTool(
    'slides.updateShapeProperties',
    {
      description:
        'Updates the properties of a shape (background fill, outline, shadow, etc.) in a Google Slides presentation.',
      inputSchema: {
        presentationId: z
          .string()
          .describe('The ID or URL of the presentation.'),
        objectId: z.string().describe('The object ID of the shape to update.'),
        shapeProperties: z
          .string()
          .describe(
            'A JSON string conforming to the Google Slides ShapeProperties schema (https://developers.google.com/workspace/slides/api/reference/rest/v1/presentations.pages/shape#ShapeProperties). Example: \'{"shapeBackgroundFill": {"solidFill": {"color": {"rgbColor": {"red": 1, "green": 0, "blue": 0}}}}}\'.',
          ),
        fields: z
          .string()
          .describe(
            'A comma-separated field mask listing which ShapeProperties fields to update. Valid values include: shapeBackgroundFill, outline, shadow, link, contentAlignment, autofit. Use "*" to update every field present in `shapeProperties`. Any field listed here but absent from `shapeProperties` is reset to its default.',
          ),
      },
    },
    slidesService.updateShapeProperties,
  );

  // Sheets tools
  registerTool(
    'sheets.getText',
    {
      description: 'Retrieves the content of a Google Sheets spreadsheet.',
      inputSchema: {
        spreadsheetId: z
          .string()
          .describe('The ID or URL of the spreadsheet to read.'),
        format: z
          .enum(['text', 'csv', 'json'])
          .optional()
          .describe('Output format (default: text).'),
      },
      ...readOnlyToolProps,
    },
    sheetsService.getText,
  );

  registerTool(
    'sheets.getRange',
    {
      description:
        'Gets values from a specific range in a Google Sheets spreadsheet.',
      inputSchema: {
        spreadsheetId: z.string().describe('The ID or URL of the spreadsheet.'),
        range: z
          .string()
          .describe('The A1 notation range to get (e.g., "Sheet1!A1:B10").'),
      },
      ...readOnlyToolProps,
    },
    sheetsService.getRange,
  );

  registerTool(
    'sheets.getMetadata',
    {
      description: 'Gets metadata about a Google Sheets spreadsheet.',
      inputSchema: {
        spreadsheetId: z.string().describe('The ID or URL of the spreadsheet.'),
      },
      ...readOnlyToolProps,
    },
    sheetsService.getMetadata,
  );

  registerTool(
    'sheets.batchUpdate',
    {
      description:
        'Applies a batch of Google Sheets API structure and formatting requests in one call. The Sheets API has no revision guard; read the range again before a change that depends on its contents. Cell values, formulas and other requests may be refused by the gateway.',
      inputSchema: {
        spreadsheetId: z.string().describe('The ID or URL of the spreadsheet.'),
        requests: z
          .array(z.record(z.string(), z.unknown()))
          .describe('Google Sheets API batchUpdate request objects.'),
      },
    },
    sheetsService.batchUpdate,
  );

  const cellValues = z
    .array(z.array(z.union([z.string(), z.number(), z.boolean()])))
    .describe(
      'Rows of cell values, e.g. [["Acme", "acme@example.com", 120]]. By default (valueInputOption USER_ENTERED) values are parsed as if typed into the UI: strings like "=SUM(A1:A3)" become formulas and "120" becomes a number.',
    );

  const valueInputOption = z
    .enum(['USER_ENTERED', 'RAW'])
    .optional()
    .describe(
      'How values are interpreted. USER_ENTERED (default) parses them as if typed into the UI, so formulas are evaluated and numeric strings become numbers. RAW stores strings as literal text.',
    );

  registerTool(
    'sheets.updateRange',
    {
      description:
        'Writes values to a range in a Google Sheets spreadsheet, replacing what is there. Values are parsed as if typed into the UI by default (formulas are evaluated); set valueInputOption to RAW to store strings as literal text.',
      inputSchema: {
        spreadsheetId: z.string().describe('The ID or URL of the spreadsheet.'),
        range: z
          .string()
          .describe(
            'The A1 notation range to write (e.g., "Sheet1!A2:C3"). Writing starts at its top-left cell.',
          ),
        values: cellValues,
        valueInputOption,
      },
    },
    sheetsService.updateRange,
  );

  registerTool(
    'sheets.appendRows',
    {
      description:
        'Appends rows after the last row of a table in a Google Sheets spreadsheet, inserting new rows rather than overwriting. Values are parsed as if typed into the UI by default (formulas are evaluated); set valueInputOption to RAW to store strings as literal text.',
      inputSchema: {
        spreadsheetId: z.string().describe('The ID or URL of the spreadsheet.'),
        range: z
          .string()
          .describe(
            'An A1 notation range in the table to append to (e.g., "Sheet1!A1"). The rows go after the last row of the table it finds there.',
          ),
        values: cellValues,
        valueInputOption,
      },
    },
    sheetsService.appendRows,
  );

  const sheetIdSchema = z
    .number()
    .int()
    .describe(
      'The numeric sheetId of the tab (from sheets.getMetadata or sheets.addSheet), not its title.',
    );

  registerTool(
    'sheets.addSheet',
    {
      description:
        "Adds a new tab to a Google Sheets spreadsheet. Returns the new tab's sheetId and title. Fails if a tab with that title already exists.",
      inputSchema: {
        spreadsheetId: z.string().describe('The ID or URL of the spreadsheet.'),
        title: z.string().min(1).describe('The title of the new tab.'),
        index: z
          .number()
          .int()
          .min(0)
          .optional()
          .describe('Zero-based position of the tab (default: the end).'),
        rowCount: z
          .number()
          .int()
          .min(1)
          .optional()
          .describe('Number of rows in the new tab (default: 1000).'),
        columnCount: z
          .number()
          .int()
          .min(1)
          .optional()
          .describe('Number of columns in the new tab (default: 26).'),
      },
    },
    sheetsService.addSheet,
  );

  registerTool(
    'sheets.deleteSheet',
    {
      description:
        'Deletes a tab, and all its data, from a Google Sheets spreadsheet. A spreadsheet must keep at least one tab.',
      inputSchema: {
        spreadsheetId: z.string().describe('The ID or URL of the spreadsheet.'),
        sheetId: sheetIdSchema,
      },
    },
    sheetsService.deleteSheet,
  );

  registerTool(
    'sheets.renameSheet',
    {
      description:
        'Renames a tab in a Google Sheets spreadsheet. Fails if another tab already has that title.',
      inputSchema: {
        spreadsheetId: z.string().describe('The ID or URL of the spreadsheet.'),
        sheetId: sheetIdSchema,
        title: z.string().min(1).describe('The new title of the tab.'),
      },
    },
    sheetsService.renameSheet,
  );

  registerTool(
    'sheets.updateSheetProperties',
    {
      description:
        'Updates properties of a tab in a Google Sheets spreadsheet: position, frozen rows and columns, hidden state and tab color. Only the properties you pass are changed.',
      inputSchema: {
        spreadsheetId: z.string().describe('The ID or URL of the spreadsheet.'),
        sheetId: sheetIdSchema,
        index: z
          .number()
          .int()
          .min(0)
          .optional()
          .describe('New zero-based position of the tab.'),
        frozenRowCount: z
          .number()
          .int()
          .min(0)
          .optional()
          .describe('Number of rows to freeze at the top (0 unfreezes).'),
        frozenColumnCount: z
          .number()
          .int()
          .min(0)
          .optional()
          .describe('Number of columns to freeze at the left (0 unfreezes).'),
        hidden: z.boolean().optional().describe('Whether the tab is hidden.'),
        tabColor: z
          .string()
          .optional()
          .describe('Tab color as a hex string, e.g. "#FF9900".'),
      },
    },
    sheetsService.updateSheetProperties,
  );

  const rangeSchema = z
    .string()
    .describe(
      'A1 range without the sheet name, e.g. "A1:C10", "A:B" (whole columns) or "2:5" (whole rows).',
    );
  const dimensionSchema = z
    .enum(['ROWS', 'COLUMNS'])
    .describe('Whether to act on rows or columns.');
  const countSchema = z.number().int().min(1).describe('How many to act on.');

  registerTool(
    'sheets.createSpreadsheet',
    {
      description:
        'Creates a new Google Sheets spreadsheet. Returns its spreadsheetId, URL and tabs.',
      inputSchema: {
        title: z.string().min(1).describe('The title of the spreadsheet.'),
        sheetTitles: z
          .array(z.string().min(1))
          .optional()
          .describe('Titles of the tabs to create (default: one "Sheet1").'),
        parentFolderId: z
          .string()
          .optional()
          .describe(
            'The ID of the Drive folder to create it in (default: My Drive).',
          ),
      },
    },
    sheetsService.createSpreadsheet,
  );

  registerTool(
    'sheets.duplicateSheet',
    {
      description:
        'Duplicates a tab, with its data and formatting, within the same spreadsheet. Returns the new sheetId.',
      inputSchema: {
        spreadsheetId: z.string().describe('The ID or URL of the spreadsheet.'),
        sheetId: sheetIdSchema,
        newTitle: z
          .string()
          .min(1)
          .optional()
          .describe('Title of the copy (default: "Copy of <title>").'),
        index: z
          .number()
          .int()
          .min(0)
          .optional()
          .describe('Zero-based position of the copy (default: the end).'),
      },
    },
    sheetsService.duplicateSheet,
  );

  registerTool(
    'sheets.clearRange',
    {
      description:
        'Clears the values in a range of a Google Sheets spreadsheet. Formatting is kept.',
      inputSchema: {
        spreadsheetId: z.string().describe('The ID or URL of the spreadsheet.'),
        range: z
          .string()
          .describe('A1 range including the tab name, e.g. "Sheet1!A2:D100".'),
      },
    },
    sheetsService.clearRange,
  );

  registerTool(
    'sheets.formatRange',
    {
      description:
        'Applies bold and/or a number format to a range. Only the properties you pass are changed.',
      inputSchema: {
        spreadsheetId: z.string().describe('The ID or URL of the spreadsheet.'),
        sheetId: sheetIdSchema,
        range: rangeSchema,
        bold: z.boolean().optional().describe('Make the text bold or not.'),
        numberFormat: z
          .object({
            type: z
              .enum([
                'TEXT',
                'NUMBER',
                'PERCENT',
                'CURRENCY',
                'DATE',
                'TIME',
                'DATE_TIME',
                'SCIENTIFIC',
              ])
              .describe('The kind of format.'),
            pattern: z
              .string()
              .optional()
              .describe('Optional pattern, e.g. "$#,##0.00" or "yyyy-mm-dd".'),
          })
          .optional()
          .describe('Number format to apply.'),
      },
    },
    sheetsService.formatRange,
  );

  registerTool(
    'sheets.setColumnWidth',
    {
      description: 'Sets the width, in pixels, of one or more columns.',
      inputSchema: {
        spreadsheetId: z.string().describe('The ID or URL of the spreadsheet.'),
        sheetId: sheetIdSchema,
        columns: z
          .string()
          .describe('A column letter or range, e.g. "B" or "A:C".'),
        pixelSize: z.number().int().min(1).describe('Width in pixels.'),
      },
    },
    sheetsService.setColumnWidth,
  );

  registerTool(
    'sheets.insertDimension',
    {
      description:
        'Inserts blank rows or columns. Existing ones from startIndex move down or right.',
      inputSchema: {
        spreadsheetId: z.string().describe('The ID or URL of the spreadsheet.'),
        sheetId: sheetIdSchema,
        dimension: dimensionSchema,
        startIndex: z
          .number()
          .int()
          .min(0)
          .describe('Zero-based index to insert at (row 1 / column A is 0).'),
        count: countSchema,
      },
    },
    sheetsService.insertDimension,
  );

  registerTool(
    'sheets.insertRows',
    {
      description:
        'Inserts blank rows at a position in a named tab of a Google Sheets spreadsheet, pushing existing rows down, and optionally writes values into them. New rows take the formatting of the row above. Values are parsed as if typed into the UI by default (formulas are evaluated); set valueInputOption to RAW to store strings as literal text. Returns the inserted range and counts, not cell contents.',
      inputSchema: {
        spreadsheetId: z.string().describe('The ID or URL of the spreadsheet.'),
        sheetName: z.string().min(1).describe('The title of the tab.'),
        row: z
          .number()
          .int()
          .min(1)
          .describe(
            '1-based row number the first new row will occupy; the row currently there moves down.',
          ),
        count: z
          .number()
          .int()
          .min(1)
          .optional()
          .describe('How many rows to insert. Defaults to 1.'),
        values: z
          .array(z.array(z.union([z.string(), z.number(), z.boolean()])))
          .optional()
          .describe(
            'Optional rows of cell values written into the new rows starting at column A, e.g. [["2026-11-01", "GoDaddy", 12.99]]. At most count rows.',
          ),
        valueInputOption,
      },
    },
    sheetsService.insertRows,
  );

  registerTool(
    'sheets.deleteDimension',
    {
      description:
        'Deletes rows or columns, and the data in them. Later ones move up or left.',
      inputSchema: {
        spreadsheetId: z.string().describe('The ID or URL of the spreadsheet.'),
        sheetId: sheetIdSchema,
        dimension: dimensionSchema,
        startIndex: z
          .number()
          .int()
          .min(0)
          .describe(
            'Zero-based index of the first to delete (row 1 / column A is 0).',
          ),
        count: countSchema,
      },
    },
    sheetsService.deleteDimension,
  );

  registerTool(
    'sheets.sortRange',
    {
      description:
        'Sorts the rows of a range by one column. Leave the header row out of the range.',
      inputSchema: {
        spreadsheetId: z.string().describe('The ID or URL of the spreadsheet.'),
        sheetId: sheetIdSchema,
        range: rangeSchema,
        sortColumn: z
          .string()
          .describe(
            'Letter of the column to sort by; must be inside the range.',
          ),
        descending: z.boolean().optional().describe('Sort Z–A (default: A–Z).'),
      },
    },
    sheetsService.sortRange,
  );

  registerTool(
    'drive.search',
    {
      description:
        'Searches for files and folders in Google Drive. The query can be a simple search term, a Google Drive URL, or a full query string. For more information on query strings see: https://developers.google.com/drive/api/guides/search-files',
      inputSchema: {
        query: z
          .string()
          .optional()
          .describe(
            'A simple search term (e.g., "Budget Q3"), a Google Drive URL, or a full query string (e.g., "name contains \'Budget\' and owners in \'user@example.com\'").',
          ),
        pageSize: z
          .number()
          .optional()
          .describe('The maximum number of results to return.'),
        pageToken: z
          .string()
          .optional()
          .describe('The token for the next page of results.'),
        corpus: z.string().optional().describe('Deprecated alias of corpora.'),
        corpora: z
          .enum(['user', 'domain', 'drive', 'allDrives'])
          .optional()
          .describe(
            'Where to search. Defaults to allDrives (My Drive and shared drives). "drive" requires driveId.',
          ),
        driveId: z
          .string()
          .optional()
          .describe('The shared drive to search when corpora is "drive".'),
        unreadOnly: z
          .boolean()
          .optional()
          .describe('Whether to filter for unread files only.'),
        sharedWithMe: z
          .boolean()
          .optional()
          .describe('Whether to search for files shared with the user.'),
      },
      ...readOnlyToolProps,
    },
    driveService.search,
  );

  registerTool(
    'drive.downloadFile',
    {
      description:
        'Downloads the content of a file from Google Drive to a local path. Note: Google Docs, Sheets, and Slides require specialized handling.',
      inputSchema: {
        fileId: z.string().describe('The ID of the file to download.'),
        localPath: z
          .string()
          .describe(
            'The local file path where the content should be saved (e.g., "downloads/report.pdf").',
          ),
      },
    },
    driveService.downloadFile,
  );

  registerTool(
    'drive.uploadFile',
    {
      description:
        'Uploads a file from the mcp-gateway upload store (POST /uploads) to Google Drive as a new file, without converting it to a Google Doc/Sheet/Slide. Returns the new file id, name, mimeType and webViewLink.',
      inputSchema: driveUploadFileSchema.shape,
    },
    driveService.uploadFile,
  );

  registerTool(
    'drive.updateFile',
    {
      description:
        'Replaces the content of an existing Drive file in place from the mcp-gateway upload store. Google Docs, Sheets, Slides, and folders require their specialized tools. Returns id, name, mimeType, modifiedTime, and webViewLink.',
      inputSchema: driveUpdateFileSchema.shape,
    },
    driveService.updateFile,
  );

  registerTool(
    'drive.moveFile',
    {
      description:
        'Moves a file or folder to a different folder in Google Drive.',
      inputSchema: {
        fileId: z.string().describe('The ID or URL of the file to move.'),
        folderId: z
          .string()
          .optional()
          .describe(
            'The ID of the destination folder. Either folderId or folderName must be provided.',
          ),
        folderName: z
          .string()
          .optional()
          .describe(
            'The name of the destination folder. Either folderId or folderName must be provided.',
          ),
      },
    },
    driveService.moveFile,
  );

  registerTool(
    'drive.trashFile',
    {
      description:
        'Moves a file or folder to the trash in Google Drive. This is a safe, reversible operation.',
      inputSchema: {
        fileId: z.string().describe('The ID or URL of the file to trash.'),
      },
    },
    driveService.trashFile,
  );

  registerTool(
    'drive.renameFile',
    {
      description: 'Renames a file or folder in Google Drive.',
      inputSchema: {
        fileId: z.string().describe('The ID or URL of the file to rename.'),
        newName: z
          .string()
          .trim()
          .min(1)
          .describe('The new name for the file.'),
      },
    },
    driveService.renameFile,
  );

  registerTool(
    'drive.replyToComment',
    {
      description:
        'Replies to an existing comment thread on a Google Drive file (Docs, Sheets, Slides, etc.). The reply appears under the comment, posted as the signed-in user, and notifies the people in the thread. Get the comment ID from drive.getComments. Returns the new reply ID.',
      inputSchema: {
        fileId: z
          .string()
          .describe('The ID or URL of the file the comment is on.'),
        commentId: z
          .string()
          .describe('The ID of the comment thread, from drive.getComments.'),
        content: z
          .string()
          .trim()
          .min(1)
          .describe('The text of the reply, as plain text.'),
      },
    },
    driveService.replyToComment,
  );

  registerTool(
    'drive.resolveComment',
    {
      description:
        'Resolves a comment thread on a Google Drive file (Docs, Sheets, Slides, etc.), the same as clicking Resolve in the Docs UI. It adds a reply that resolves the thread, with optional text. Get the comment ID from drive.getComments. Returns the ID of the resolving reply.',
      inputSchema: {
        fileId: z
          .string()
          .describe('The ID or URL of the file the comment is on.'),
        commentId: z
          .string()
          .describe('The ID of the comment thread, from drive.getComments.'),
        content: z
          .string()
          .optional()
          .describe(
            'Optional text to post with the resolution, such as what was changed.',
          ),
      },
    },
    driveService.resolveComment,
  );

  registerTool(
    'calendar.list',
    {
      description: "Lists all of the user's calendars.",
      inputSchema: {},
      outputSchema: calendarListOutputSchema,
      ...readOnlyToolProps,
    },
    calendarService.listCalendars,
  );

  registerTool(
    'calendar.createEvent',
    {
      description:
        "Creates a new event in a calendar. Supports regular events, focus time, out-of-office, and working location event types. Use 'date' for all-day events or 'dateTime' for timed events. Supports optional Google Meet link generation and Google Drive file attachments. When addGoogleMeet is true, the Meet URL will be in the response's hangoutLink field. Attachments fully replace any existing attachments.",
      outputSchema: calendarCreateEventOutputSchema,
      inputSchema: {
        calendarId: z
          .string()
          .optional()
          .describe(
            'The ID of the calendar to create the event in. Defaults to the primary calendar.',
          ),
        summary: z
          .string()
          .optional()
          .describe(
            'The summary or title of the event. Defaults based on eventType: "Focus Time", "Out of Office", "Working Location".',
          ),
        description: z
          .string()
          .optional()
          .describe('The description of the event.'),
        start: eventDateInputSchema('start'),
        end: eventDateInputSchema('end'),
        attendees: z
          .array(z.string())
          .optional()
          .describe('The email addresses of the attendees.'),
        sendUpdates: z
          .enum(['all', 'externalOnly', 'none'])
          .optional()
          .describe(
            'Whether to send notifications to attendees. Defaults to "all" if attendees are provided, otherwise "none".',
          ),
        ...eventMeetAndAttachmentsSchema,
        eventType: z
          .enum(['default', 'focusTime', 'outOfOffice', 'workingLocation'])
          .optional()
          .describe(
            'The type of event to create. Defaults to "default" (regular event).',
          ),
        focusTimeProperties: z
          .object({
            chatStatus: z
              .enum(['available', 'doNotDisturb'])
              .optional()
              .describe(
                'Chat status during focus time. Defaults to "doNotDisturb".',
              ),
            autoDeclineMode: z
              .enum([
                'declineNone',
                'declineAllConflictingInvitations',
                'declineOnlyNewConflictingInvitations',
              ])
              .optional()
              .describe(
                'How to handle conflicting meeting invitations. Defaults to "declineOnlyNewConflictingInvitations".',
              ),
            declineMessage: z
              .string()
              .optional()
              .describe('Message to send when auto-declining meetings.'),
          })
          .optional()
          .describe(
            'Focus time properties. Only used when eventType is "focusTime".',
          ),
        outOfOfficeProperties: z
          .object({
            autoDeclineMode: z
              .enum([
                'declineNone',
                'declineAllConflictingInvitations',
                'declineOnlyNewConflictingInvitations',
              ])
              .optional()
              .describe(
                'How to handle conflicting meeting invitations. Defaults to "declineOnlyNewConflictingInvitations".',
              ),
            declineMessage: z
              .string()
              .optional()
              .describe('Message to send when auto-declining meetings.'),
          })
          .optional()
          .describe(
            'Out-of-office properties. Only used when eventType is "outOfOffice".',
          ),
        workingLocationProperties: z
          .object({
            type: z
              .enum(['homeOffice', 'officeLocation', 'customLocation'])
              .describe('The type of working location.'),
            officeLocation: z
              .object({
                buildingId: z
                  .string()
                  .optional()
                  .describe('The building ID from the directory.'),
                label: z
                  .string()
                  .optional()
                  .describe('Label for the office location.'),
              })
              .optional()
              .describe(
                'Office location details. Required when type is "officeLocation".',
              ),
            customLocation: z
              .object({
                label: z.string().describe('Label for the custom location.'),
              })
              .optional()
              .describe(
                'Custom location details. Required when type is "customLocation".',
              ),
          })
          .optional()
          .describe(
            'Working location properties. Only used when eventType is "workingLocation".',
          ),
      },
    },
    calendarService.createEvent,
  );

  registerTool(
    'calendar.listEvents',
    {
      description: 'Lists events from a calendar. Defaults to upcoming events.',
      outputSchema: calendarListEventsOutputSchema,
      inputSchema: {
        calendarId: z
          .string()
          .describe('The ID of the calendar to list events from.'),
        timeMin: z
          .string()
          .optional()
          .describe(
            'The start time for the event search. Defaults to the current time.',
          ),
        timeMax: z
          .string()
          .optional()
          .describe('The end time for the event search.'),
        attendeeResponseStatus: z
          .array(z.string())
          .optional()
          .describe('The response status of the attendee.'),
        eventTypes: z
          .array(
            z.enum([
              'default',
              'focusTime',
              'outOfOffice',
              'workingLocation',
              'birthday',
              'fromGmail',
            ]),
          )
          .optional()
          .describe(
            'Filter by event types. Possible values: default, focusTime, outOfOffice, workingLocation, birthday, fromGmail.',
          ),
      },
      ...readOnlyToolProps,
    },
    calendarService.listEvents,
  );

  registerTool(
    'calendar.getEvent',
    {
      description: 'Gets the details of a specific calendar event.',
      outputSchema: calendarGetEventOutputSchema,
      inputSchema: {
        eventId: z.string().describe('The ID of the event to retrieve.'),
        calendarId: z
          .string()
          .optional()
          .describe(
            'The ID of the calendar the event belongs to. Defaults to the primary calendar.',
          ),
      },
      ...readOnlyToolProps,
    },
    calendarService.getEvent,
  );

  registerTool(
    'calendar.findFreeTime',
    {
      description: 'Finds a free time slot for multiple people to meet.',
      outputSchema: calendarFindFreeTimeOutputSchema,
      inputSchema: {
        attendees: z
          .array(z.string())
          .describe('The email addresses of the attendees.'),
        timeMin: z
          .string()
          .describe(
            'The start time for the search in strict ISO 8601 format with seconds and timezone (e.g., 2024-01-15T09:00:00Z or 2024-01-15T09:00:00-05:00).',
          ),
        timeMax: z
          .string()
          .describe(
            'The end time for the search in strict ISO 8601 format with seconds and timezone (e.g., 2024-01-15T18:00:00Z or 2024-01-15T18:00:00-05:00).',
          ),
        duration: z
          .number()
          .describe('The duration of the meeting in minutes.'),
      },
      ...readOnlyToolProps,
    },
    calendarService.findFreeTime,
  );

  registerTool(
    'calendar.updateEvent',
    {
      description:
        "Updates an existing event in a calendar while preserving unspecified fields. Supports both timed events (`dateTime`) and all-day events (`date`), along with Google Meet links and Google Drive file attachments. When addGoogleMeet is true, the Meet URL will be in the response's hangoutLink field. Attachments fully replace any existing attachments (not appended), and an empty attachments array clears them.",
      outputSchema: calendarUpdateEventOutputSchema,
      inputSchema: {
        eventId: z.string().describe('The ID of the event to update.'),
        calendarId: z
          .string()
          .optional()
          .describe('The ID of the calendar to update the event in.'),
        summary: z
          .string()
          .optional()
          .describe('The new summary or title of the event.'),
        description: z
          .string()
          .optional()
          .describe('The new description of the event.'),
        start: eventDateInputSchema('start').optional(),
        end: eventDateInputSchema('end').optional(),
        attendees: z
          .array(z.string())
          .optional()
          .describe('The new list of attendees for the event.'),
        ...eventMeetAndAttachmentsSchema,
      },
    },
    calendarService.updateEvent,
  );

  registerTool(
    'calendar.respondToEvent',
    {
      description:
        'Responds to a meeting invitation (accept, decline, or tentative).',
      outputSchema: calendarRespondOutputSchema,
      inputSchema: {
        eventId: z.string().describe('The ID of the event to respond to.'),
        calendarId: z
          .string()
          .optional()
          .describe('The ID of the calendar containing the event.'),
        responseStatus: z
          .enum(['accepted', 'declined', 'tentative'])
          .describe('Your response to the invitation.'),
        sendNotification: z
          .boolean()
          .optional()
          .describe(
            'Whether to send a notification to the organizer (default: true).',
          ),
        responseMessage: z
          .string()
          .optional()
          .describe('Optional message to include with your response.'),
      },
    },
    calendarService.respondToEvent,
  );

  registerTool(
    'calendar.deleteEvent',
    {
      description: 'Deletes an event from a calendar.',
      outputSchema: calendarDeleteEventOutputSchema,
      inputSchema: {
        eventId: z.string().describe('The ID of the event to delete.'),
        calendarId: z
          .string()
          .optional()
          .describe(
            'The ID of the calendar to delete the event from. Defaults to the primary calendar.',
          ),
      },
    },
    calendarService.deleteEvent,
  );

  registerTool(
    'chat.listSpaces',
    {
      description: 'Lists the spaces the user is a member of.',
      inputSchema: {},
      ...readOnlyToolProps,
    },
    chatService.listSpaces,
  );

  registerTool(
    'chat.findSpaceByName',
    {
      description: 'Finds a Google Chat space by its display name.',
      inputSchema: {
        displayName: z
          .string()
          .describe('The display name of the space to find.'),
      },
      ...readOnlyToolProps,
    },
    chatService.findSpaceByName,
  );

  registerTool(
    'chat.sendMessage',
    {
      description: 'Sends a message to a Google Chat space.',
      inputSchema: {
        spaceName: z
          .string()
          .describe(
            'The name of the space to send the message to (e.g., spaces/AAAAN2J52O8).',
          ),
        message: z.string().describe('The message to send.'),
        threadName: z
          .string()
          .optional()
          .describe(
            'The resource name of the thread to reply to. Example: "spaces/AAAAVJcnwPE/threads/IAf4cnLqYfg"',
          ),
      },
    },
    chatService.sendMessage,
  );

  registerTool(
    'chat.getMessages',
    {
      description: 'Gets messages from a Google Chat space.',
      inputSchema: {
        spaceName: z
          .string()
          .describe(
            'The name of the space to get messages from (e.g., spaces/AAAAN2J52O8).',
          ),
        threadName: z
          .string()
          .optional()
          .describe(
            'The resource name of the thread to filter messages by. Example: "spaces/AAAAVJcnwPE/threads/IAf4cnLqYfg"',
          ),
        unreadOnly: z
          .boolean()
          .optional()
          .describe('Whether to return only unread messages.'),
        pageSize: z
          .number()
          .optional()
          .describe('The maximum number of messages to return.'),
        pageToken: z
          .string()
          .optional()
          .describe('The token for the next page of results.'),
        orderBy: z
          .string()
          .optional()
          .describe('The order to list messages in (e.g., "createTime desc").'),
      },
      ...readOnlyToolProps,
    },
    chatService.getMessages,
  );

  registerTool(
    'chat.sendDm',
    {
      description: 'Sends a direct message to a user.',
      inputSchema: {
        email: z
          .string()
          .email()
          .describe('The email address of the user to send the message to.'),
        message: z.string().describe('The message to send.'),
        threadName: z
          .string()
          .optional()
          .describe(
            'The resource name of the thread to reply to. Example: "spaces/AAAAVJcnwPE/threads/IAf4cnLqYfg"',
          ),
      },
    },
    chatService.sendDm,
  );

  registerTool(
    'chat.findDmByEmail',
    {
      description: "Finds a Google Chat DM space by a user's email address.",
      inputSchema: {
        email: z
          .string()
          .email()
          .describe('The email address of the user to find the DM space with.'),
      },
      ...readOnlyToolProps,
    },
    chatService.findDmByEmail,
  );

  registerTool(
    'chat.listThreads',
    {
      description:
        'Lists threads from a Google Chat space in reverse chronological order.',
      inputSchema: {
        spaceName: z
          .string()
          .describe(
            'The name of the space to get threads from (e.g., spaces/AAAAN2J52O8).',
          ),
        pageSize: z
          .number()
          .optional()
          .describe('The maximum number of threads to return.'),
        pageToken: z
          .string()
          .optional()
          .describe('The token for the next page of results.'),
      },
      ...readOnlyToolProps,
    },
    chatService.listThreads,
  );

  registerTool(
    'chat.setUpSpace',
    {
      description:
        'Sets up a new Google Chat space with a display name and a list of members.',
      inputSchema: {
        displayName: z.string().describe('The display name of the space.'),
        userNames: z
          .array(z.string())
          .describe(
            'The user names of the members to add to the space (e.g. users/12345678)',
          ),
      },
    },
    chatService.setUpSpace,
  );

  // Gmail tools
  registerTool(
    'gmail.search',
    {
      description:
        'Search for emails in Gmail. Returns message IDs only — use gmail.get to retrieve full message content (subject, body, from, etc.).',
      outputSchema: gmailSearchOutputSchema,
      inputSchema: {
        query: z
          .string()
          .optional()
          .describe(
            'Gmail search query. Date operators: after:YYYY/MM/DD, before:YYYY/MM/DD, older_than:Nd/Nm/Ny, newer_than:Nd/Nm/Ny (d=day, m=month, y=year). Other operators: from:, to:, subject:, is:unread, has:attachment, label:. Example: "after:2026/02/01 before:2026/02/28 from:alice@example.com".',
          ),
        maxResults: z
          .number()
          .optional()
          .describe(
            `Maximum number of results to return (default: ${GMAIL_SEARCH_MAX_RESULTS}).`,
          ),
        pageToken: z
          .string()
          .optional()
          .describe('Token for the next page of results.'),
        labelIds: z
          .array(z.string())
          .optional()
          .describe('Filter by label IDs (e.g., ["INBOX", "UNREAD"]).'),
        includeSpamTrash: z
          .boolean()
          .optional()
          .describe('Include messages from SPAM and TRASH (default: false).'),
      },
      ...readOnlyToolProps,
    },
    gmailService.search,
  );

  registerTool(
    'gmail.get',
    {
      description: 'Get the full content of a specific email message.',
      outputSchema: gmailGetOutputSchema,
      inputSchema: {
        messageId: z.string().describe('The ID of the message to retrieve.'),
        format: z
          .enum(['minimal', 'full', 'raw', 'metadata'])
          .optional()
          .describe('Format of the message (default: full).'),
        bodyFormat: z
          .enum(['text', 'html', 'markdown'])
          .describe(
            'How to return the email body (only applies when format is "full"). "text": strips HTML to plain text. "html": returns raw HTML. "markdown": converts HTML to markdown.',
          ),
      },
      ...readOnlyToolProps,
    },
    gmailService.get,
  );

  registerTool(
    'gmail.downloadAttachment',
    {
      description:
        'Downloads an attachment from a Gmail message to a local file.',
      outputSchema: gmailDownloadAttachmentOutputSchema,
      inputSchema: {
        messageId: z
          .string()
          .describe('The ID of the message containing the attachment.'),
        attachmentId: z
          .string()
          .describe('The ID of the attachment to download.'),
        localPath: z
          .string()
          .describe(
            'The absolute local path where the attachment should be saved (e.g., "/Users/name/downloads/report.pdf").',
          ),
      },
    },
    gmailService.downloadAttachment,
  );

  registerTool(
    'gmail.modify',
    {
      description: `Modify a Gmail message. Supported modifications include:
    - Add labels to a message.
    - Remove labels from a message.
There are a list of system labels that can be modified on a message:
    - INBOX: removing INBOX label removes the message from inbox and archives the message.
    - SPAM: adding SPAM label marks a message as spam.
    - TRASH: adding TRASH label moves a message to trash.
    - UNREAD: removing UNREAD label marks a message as read.
    - STARRED: adding STARRED label marks a message as starred.
    - IMPORTANT: adding IMPORTANT label marks a message as important.`,
      outputSchema: gmailModifyOutputSchema,
      inputSchema: {
        messageId: z
          .string()
          .describe(
            'The ID of the message to add labels to and/or remove labels from.',
          ),
        addLabelIds: z
          .array(z.string())
          .max(100)
          .optional()
          .describe(
            'A list of label IDs to add to the message. Limit to 100 labels.',
          ),
        removeLabelIds: z
          .array(z.string())
          .max(100)
          .optional()
          .describe(
            'A list of label IDs to remove from the message. Limit to 100 labels.',
          ),
      },
    },
    gmailService.modify,
  );

  registerTool(
    'gmail.batchModify',
    {
      description: `Bulk modify up to 1,000 Gmail messages at once. Applies the same label changes to all specified messages in a single API call. This is much more efficient than modifying messages individually.
    - Add labels to messages.
    - Remove labels from messages.
System labels that can be modified:
    - INBOX: removing INBOX label archives messages.
    - SPAM: adding SPAM label marks messages as spam.
    - TRASH: adding TRASH label moves messages to trash.
    - UNREAD: removing UNREAD label marks messages as read.
    - STARRED: adding STARRED label marks messages as starred.
    - IMPORTANT: adding IMPORTANT label marks messages as important.`,
      inputSchema: {
        messageIds: z
          .array(z.string())
          .min(1, { message: 'At least one message ID must be provided.' })
          .max(1000)
          .describe(
            'The IDs of the messages to modify. Maximum 1,000 per call.',
          ),
        addLabelIds: z
          .array(z.string())
          .max(100)
          .optional()
          .describe(
            'A list of label IDs to add to the messages. Limit to 100 labels.',
          ),
        removeLabelIds: z
          .array(z.string())
          .max(100)
          .optional()
          .describe(
            'A list of label IDs to remove from the messages. Limit to 100 labels.',
          ),
      },
    },
    gmailService.batchModify,
  );

  registerTool(
    'gmail.modifyThread',
    {
      description: `Modify labels on all messages in a Gmail thread. This applies label changes to every message in the thread at once, which is useful for operations like marking an entire conversation as read.
System labels that can be modified:
    - INBOX: removing INBOX label archives the thread.
    - SPAM: adding SPAM label marks the thread as spam.
    - TRASH: adding TRASH label moves the thread to trash.
    - UNREAD: removing UNREAD label marks all messages in the thread as read.
    - STARRED: adding STARRED label marks the thread as starred.
    - IMPORTANT: adding IMPORTANT label marks the thread as important.`,
      inputSchema: {
        threadId: z.string().describe('The ID of the thread to modify.'),
        addLabelIds: z
          .array(z.string())
          .max(100)
          .optional()
          .describe(
            'A list of label IDs to add to the thread. Limit to 100 labels.',
          ),
        removeLabelIds: z
          .array(z.string())
          .max(100)
          .optional()
          .describe(
            'A list of label IDs to remove from the thread. Limit to 100 labels.',
          ),
      },
    },
    gmailService.modifyThread,
  );

  registerTool(
    'gmail.send',
    {
      description: 'Send an email message.',
      outputSchema: gmailSendOutputSchema,
      inputSchema: {
        ...emailComposeSchema,
        attachments: z
          .array(gmailAttachmentSchema)
          .optional()
          .describe(
            'Files to attach to the email. Each entry must reference an absolute local path. Set inline to embed an image in an HTML body.',
          ),
        threadId: z
          .string()
          .optional()
          .describe(
            'The thread ID to send the message as a reply to. When provided, the message will be linked to the existing thread with appropriate reply headers.',
          ),
      },
    },
    gmailService.send,
  );

  registerTool(
    'gmail.createDraft',
    {
      description: 'Create a draft email message.',
      outputSchema: gmailCreateDraftOutputSchema,
      inputSchema: {
        ...emailComposeSchema,
        threadId: z
          .string()
          .optional()
          .describe(
            'The thread ID to create the draft as a reply to. When provided, the draft will be linked to the existing thread with appropriate reply headers.',
          ),
        attachments: z
          .array(gmailAttachmentSchema)
          .optional()
          .describe(
            'Files to attach to the draft. Each entry must reference an absolute local path. Download attachments first with gmail.downloadAttachment if needed. Set inline to embed an image in an HTML body.',
          ),
      },
    },
    gmailService.createDraft,
  );

  registerTool(
    'gmail.sendDraft',
    {
      description: 'Send a previously created draft email.',
      outputSchema: gmailSendDraftOutputSchema,
      inputSchema: {
        draftId: z.string().describe('The ID of the draft to send.'),
      },
    },
    gmailService.sendDraft,
  );

  registerTool(
    'gmail.listLabels',
    {
      description: "List all Gmail labels in the user's mailbox.",
      outputSchema: gmailListLabelsOutputSchema,
      inputSchema: {},
      ...readOnlyToolProps,
    },
    gmailService.listLabels,
  );

  registerTool(
    'gmail.createLabel',
    {
      description:
        'Create a new Gmail label. Labels help organize emails into categories.',
      outputSchema: gmailCreateLabelOutputSchema,
      inputSchema: {
        name: z.string().min(1).describe('The display name of the label.'),
        labelListVisibility: z
          .enum(['labelShow', 'labelHide', 'labelShowIfUnread'])
          .optional()
          .describe(
            'Visibility of the label in the label list. Defaults to "labelShow".',
          ),
        messageListVisibility: z
          .enum(['show', 'hide'])
          .optional()
          .describe(
            'Visibility of messages with this label in the message list. Defaults to "show".',
          ),
      },
    },
    gmailService.createLabel,
  );

  // Time tools
  registerTool(
    'time.getCurrentDate',
    {
      description:
        'Gets the current date. Returns both UTC (for calendar/API use) and local time (for display to the user), along with the timezone.',
      inputSchema: {},
      ...readOnlyToolProps,
    },
    timeService.getCurrentDate,
  );

  registerTool(
    'time.getCurrentTime',
    {
      description:
        'Gets the current time. Returns both UTC (for calendar/API use) and local time (for display to the user), along with the timezone.',
      inputSchema: {},
      ...readOnlyToolProps,
    },
    timeService.getCurrentTime,
  );

  registerTool(
    'time.getTimeZone',
    {
      description:
        'Gets the local timezone. Note: timezone is also included in getCurrentDate and getCurrentTime responses.',
      inputSchema: {},
      ...readOnlyToolProps,
    },
    timeService.getTimeZone,
  );

  // People tools
  registerTool(
    'people.getUserProfile',
    {
      description: "Gets a user's profile information.",
      inputSchema: {
        userId: z
          .string()
          .optional()
          .describe('The ID of the user to get profile information for.'),
        email: z
          .string()
          .optional()
          .describe(
            'The email address of the user to get profile information for.',
          ),
        name: z
          .string()
          .optional()
          .describe('The name of the user to get profile information for.'),
      },
      ...readOnlyToolProps,
    },
    peopleService.getUserProfile,
  );

  registerTool(
    'people.getMe',
    {
      description: 'Gets the profile information of the authenticated user.',
      inputSchema: {},
      ...readOnlyToolProps,
    },
    peopleService.getMe,
  );

  registerTool(
    'people.getUserRelations',
    {
      description:
        "Gets a user's relations (e.g., manager, spouse, assistant, etc.). Common relation types include: manager, assistant, spouse, partner, relative, mother, father, parent, sibling, child, friend, domesticPartner, referredBy. Defaults to the authenticated user if no userId is provided.",
      inputSchema: {
        userId: z
          .string()
          .optional()
          .describe(
            'The ID of the user to get relations for (e.g., "110001608645105799644" or "people/110001608645105799644"). Defaults to the authenticated user if not provided.',
          ),
        relationType: z
          .string()
          .optional()
          .describe(
            'The type of relation to filter by (e.g., "manager", "spouse", "assistant"). If not provided, returns all relations.',
          ),
      },
      ...readOnlyToolProps,
    },
    peopleService.getUserRelations,
  );

  // Tasks tools (gated behind the tasks feature groups; default-OFF)
  registerTool(
    'tasks.listLists',
    {
      description: "Lists the authenticated user's task lists.",
      inputSchema: {
        maxResults: z
          .number()
          .optional()
          .describe('Maximum number of task lists to return.'),
        pageToken: z
          .string()
          .optional()
          .describe('Token for the next page of results.'),
      },
      ...readOnlyToolProps,
    },
    tasksService.listTaskLists,
  );

  registerTool(
    'tasks.list',
    {
      description: 'Lists tasks in a specific task list.',
      inputSchema: {
        taskListId: z.string().describe('The ID of the task list.'),
        showCompleted: z
          .boolean()
          .optional()
          .describe('Whether to show completed tasks.'),
        showDeleted: z
          .boolean()
          .optional()
          .describe('Whether to show deleted tasks.'),
        showHidden: z
          .boolean()
          .optional()
          .describe('Whether to show hidden tasks.'),
        showAssigned: z
          .boolean()
          .optional()
          .describe('Whether to show tasks assigned from Docs or Chat.'),
        maxResults: z
          .number()
          .optional()
          .describe('Maximum number of tasks to return.'),
        pageToken: z
          .string()
          .optional()
          .describe('Token for the next page of results.'),
        dueMin: z
          .string()
          .optional()
          .describe(
            'Lower bound for a task\'s due date (as a RFC 3339 timestamp, e.g., "2024-01-15T12:00:00Z").',
          ),
        dueMax: z
          .string()
          .optional()
          .describe(
            'Upper bound for a task\'s due date (as a RFC 3339 timestamp, e.g., "2024-01-15T12:00:00Z").',
          ),
      },
      ...readOnlyToolProps,
    },
    tasksService.listTasks,
  );

  registerTool(
    'tasks.create',
    {
      description: 'Creates a new task in the specified task list.',
      inputSchema: {
        taskListId: z.string().describe('The ID of the task list.'),
        title: z.string().describe('The title of the task.'),
        notes: z.string().optional().describe('Notes for the task.'),
        due: z
          .string()
          .optional()
          .describe(
            'The due date for the task (as a RFC 3339 timestamp, e.g., "2024-01-15T12:00:00Z").',
          ),
      },
    },
    tasksService.createTask,
  );

  registerTool(
    'tasks.update',
    {
      description: 'Updates an existing task.',
      inputSchema: {
        taskListId: z.string().describe('The ID of the task list.'),
        taskId: z.string().describe('The ID of the task to update.'),
        title: z.string().optional().describe('The new title of the task.'),
        notes: z.string().optional().describe('The new notes for the task.'),
        status: z
          .enum(['needsAction', 'completed'])
          .optional()
          .describe('The new status of the task.'),
        due: z
          .string()
          .optional()
          .describe(
            'The new due date for the task (as a RFC 3339 timestamp, e.g., "2024-01-15T12:00:00Z").',
          ),
      },
    },
    tasksService.updateTask,
  );

  registerTool(
    'tasks.complete',
    {
      description: 'Completes a task (convenience wrapper around update).',
      inputSchema: {
        taskListId: z.string().describe('The ID of the task list.'),
        taskId: z.string().describe('The ID of the task to complete.'),
      },
    },
    tasksService.completeTask,
  );

  registerTool(
    'tasks.delete',
    {
      description: 'Deletes a task.',
      inputSchema: {
        taskListId: z.string().describe('The ID of the task list.'),
        taskId: z.string().describe('The ID of the task to delete.'),
      },
    },
    tasksService.deleteTask,
  );

  // 4. Connect the transport layer and start listening
  const transport = new StdioServerTransport();
  await server.connect(transport);

  console.error(
    `Google Workspace MCP Server is running (using ${separator} for tool names). Listening for requests...`,
  );
}

main().catch((error) => {
  console.error('A critical error occurred:', error);
  process.exit(1);
});
