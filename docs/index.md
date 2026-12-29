# Google Workspace Extension Documentation

This document provides an overview of the Google Workspace extension for Gemini
CLI.

## Available Tools

The extension provides the following tools:

### Authentication

- `auth.clear`: Clears the authentication credentials, forcing a re-login on the
  next request.
- `auth.refreshToken`: Manually triggers the token refresh process.

### Google Docs

- `docs.create`: Creates a new Google Doc.
- `docs.getSuggestions`: Retrieves suggested edits from a Google Doc.
- `docs.getComments`: Retrieves comments from a Google Doc.
- `docs.writeText`: Writes text to a Google Doc at a specified position.
- `docs.getText`: Retrieves the text content of a Google Doc.
- `docs.getStructure`: Retrieves each paragraph's indices, named style, bullet
  and nesting level, and bold, italic, underline, strikethrough and link runs.
- `docs.replaceText`: Replaces all occurrences of a given text with new text in
  a Google Doc.
- `docs.deleteText`: Deletes a range or all occurrences of matched text from a
  Google Doc.
- `docs.formatText`: Applies formatting (bold, italic, headings, bullets, etc.)
  to text ranges in a Google Doc.
- `docs.addComment`: Adds a comment to a Google Doc, anchored to a quoted
  passage or an index range.
- `docs.acceptSuggestion`: Accepts a suggested edit by suggestion ID.
- `docs.rejectSuggestion`: Rejects a suggested edit by suggestion ID.

`docs.writeText`, `docs.replaceText`, `docs.deleteText` and `docs.formatText`
take `suggest: true` to write the edit as a suggestion instead of editing
directly.

### Google Slides

- `slides.getText`: Retrieves the text content of a Google Slides presentation.
- `slides.getMetadata`: Gets metadata about a Google Slides presentation.
- `slides.getImages`: Downloads all images embedded in a Google Slides
  presentation to a local directory.
- `slides.getSlideThumbnail`: Downloads a thumbnail image for a specific slide
  in a Google Slides presentation to a local path.
- `slides.getSlideImage`: Renders one slide as a PNG and returns the image
  itself, writing no file.
- `slides.listElements`: Lists each slide's page elements with their object IDs,
  type, position, size, and text paragraphs with their start indexes.

### Google Sheets

- `sheets.getText`: Retrieves the content of a Google Sheets spreadsheet.
- `sheets.getRange`: Gets values from a specific range in a Google Sheets
  spreadsheet.
- `sheets.getMetadata`: Gets metadata about a Google Sheets spreadsheet.
- `sheets.updateRange`: Writes values to a range in a Google Sheets spreadsheet.
  `valueInputOption` is `USER_ENTERED` (default: formulas are evaluated, dates
  and numbers parsed) or `RAW` (strings stored as literal text). The server
  applies no formula policy; that lives in the gateway.
- `sheets.appendRows`: Appends rows after the last row of a table in a Google
  Sheets spreadsheet. Takes `valueInputOption` like `sheets.updateRange`.
- `sheets.insertRows`: Inserts rows at a position in a named tab and optionally
  writes values into them. Takes `valueInputOption` like `sheets.updateRange`.
- `sheets.addSheet`: Adds a tab to a Google Sheets spreadsheet and returns its
  sheetId.
- `sheets.deleteSheet`: Deletes a tab from a Google Sheets spreadsheet.
- `sheets.renameSheet`: Renames a tab in a Google Sheets spreadsheet.
- `sheets.updateSheetProperties`: Changes a tab's position, frozen rows and
  columns, hidden state or color.
- `sheets.createSpreadsheet`: Creates a new Google Sheets spreadsheet.
- `sheets.duplicateSheet`: Duplicates a tab within a spreadsheet.
- `sheets.clearRange`: Clears the values in a range, keeping formatting.
- `sheets.formatRange`: Applies bold and/or a number format to a range.
- `sheets.setColumnWidth`: Sets the pixel width of columns.
- `sheets.insertDimension`: Inserts blank rows or columns.
- `sheets.deleteDimension`: Deletes rows or columns.
- `sheets.sortRange`: Sorts a range by one column.

### Google Drive

- `drive.search`: Searches for files and folders in Google Drive.
- `drive.findFolder`: Finds a folder by name in Google Drive.
- `drive.createFolder`: Creates a new folder in Google Drive.
- `drive.downloadFile`: Downloads a file from Google Drive to a local path.
- `drive.uploadFile`: Uploads a file from the mcp-gateway's upload store to
  Google Drive, named by the `uploadId` that `POST /uploads` answered with. It
  takes no file path. An upload is used once. The server reads the upload from
  the directory in `WORKSPACE_UPLOADS_DIR`, and the tool returns an error when
  that is unset. It needs `name`, which the gateway fills in with the filename
  given at upload.
- `drive.updateFile`: Replaces an existing Drive file's content in place from
  the mcp-gateway upload store, preserving its ID and metadata. Google Docs,
  Sheets, Slides, and folders require their specialized tools.
- `drive.trashFile`: Moves a file or folder to the trash in Google Drive.
- `drive.renameFile`: Renames a file or folder in Google Drive.
- `drive.getComments`: Retrieves every comment on a file, with the quoted text
  each is anchored to and its replies.
- `drive.replyToComment`: Replies to an existing comment thread.
- `drive.resolveComment`: Resolves a comment thread, with an optional reply.

### Google Calendar

- `calendar.list`: Lists all of the user's calendars.
- `calendar.createEvent`: Creates a new event in a calendar.
- `calendar.listEvents`: Lists events from a calendar.
- `calendar.getEvent`: Gets the details of a specific calendar event.
- `calendar.findFreeTime`: Finds a free time slot for multiple people to meet.
- `calendar.updateEvent`: Updates an existing event in a calendar.
- `calendar.respondToEvent`: Responds to a meeting invitation (accept, decline,
  or tentative).
- `calendar.deleteEvent`: Deletes an event from a calendar.

### Google Chat

- `chat.listSpaces`: Lists the spaces the user is a member of.
- `chat.findSpaceByName`: Finds a Google Chat space by its display name.
- `chat.sendMessage`: Sends a message to a Google Chat space.
- `chat.getMessages`: Gets messages from a Google Chat space.
- `chat.sendDm`: Sends a direct message to a user.
- `chat.findDmByEmail`: Finds a Google Chat DM space by a user's email address.
- `chat.listThreads`: Lists threads from a Google Chat space in reverse
  chronological order.
- `chat.setUpSpace`: Sets up a new Google Chat space with a display name and a
  list of members.

### Gmail

- `gmail.search`: Search for emails in Gmail using query parameters.
- `gmail.get`: Get the full content of a specific email message.
- `gmail.downloadAttachment`: Downloads an attachment from a Gmail message to a
  local file.
- `gmail.modify`: Modify a Gmail message.
- `gmail.batchModify`: Bulk modify up to 1,000 Gmail messages at once.
- `gmail.modifyThread`: Modify labels on all messages in a Gmail thread.
- `gmail.send`: Send an email message.
- `gmail.createDraft`: Create a draft email message.
- `gmail.sendDraft`: Send a previously created draft email.
- `gmail.listLabels`: List all Gmail labels in the user's mailbox.
- `gmail.createLabel`: Create a new Gmail label.
- `WORKSPACE_GMAIL_API_URL`: Replaces the Gmail API root URL. The server sends
  the OAuth bearer token to the host it names, so use it for the benchmark only.

### Time

- `time.getCurrentDate`: Gets the current date. Returns both UTC (for API use)
  and local time (for user display), along with the timezone.
- `time.getCurrentTime`: Gets the current time. Returns both UTC (for API use)
  and local time (for user display), along with the timezone.
- `time.getTimeZone`: Gets the local timezone.

### People

- `people.getUserProfile`: Gets a user's profile information.
- `people.getMe`: Gets the profile information of the authenticated user.
- `people.getUserRelations`: Gets a user's relations (e.g., manager, spouse,
  assistant). Defaults to the authenticated user and supports filtering by
  relation type.

## Custom Commands

The extension includes several pre-configured commands for common tasks:

- `/calendar/get-schedule`: Show your schedule for today, or a specified date.
- `/calendar/clear-schedule`: Clear all events for a specific date or range by
  deleting or declining them.
- `/drive/search`: Searches Google Drive for files matching a query and displays
  their name and ID.
- `/gmail/search`: Searches for emails in Gmail matching a query and displays
  the sender, subject, and snippet.

## Release Notes

See the [Release Notes](release_notes.md) for details on new features and
changes.
