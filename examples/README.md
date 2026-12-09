# Utility workflow examples

Each `.bas` file is a complete workflow with its own public, parameterless
`Run...Example` macro. Import examples into the configured template workbook
as standard modules, then run them from Excel's macro dialog or the VBA editor.
No example depends on another example module.

Examples call the existing utilities instead of declaring Windows APIs or
loading libraries themselves. Use Windows desktop Excel with VBA enabled and
the template's existing references, including Microsoft Scripting Runtime.
The utility/class dependencies below must be imported too, including their
own dependencies.

## Catalogue

| File | Macro | Workflow and expected result |
| --- | --- | --- |
| [AppSnappingExample.bas](./AppSnappingExample.bas) | `RunAppSnappingExample` | Opens Notepad and Paint, waits for their windows, and requests native left/right Snap. |
| [OrderFollowUpExample.bas](./OrderFollowUpExample.bas) | `RunOrderFollowUpExample` | Creates sample orders, selects Open/Pending orders worth at least 1,000, and builds a formatted follow-up report with counts, total value, timestamp, and elapsed time. |
| [LatestWorkbookImportExample.bas](./LatestWorkbookImportExample.bas) | `RunLatestWorkbookImportExample` | Lets you choose a folder, imports its most recently modified `.xlsx` report, and adds source/modified/imported metadata. |
| [TableRefreshExample.bas](./TableRefreshExample.bas) | `RunTableRefreshExample` | Shows incoming stock and a before/after comparison while resizing and refreshing a table, including clearing stale rows. |
| [SettingsJsonExportExample.bas](./SettingsJsonExportExample.bas) | `RunSettingsJsonExportExample` | Builds a settings table, converts it to a dictionary, and produces a nested JSON payload with an optional clipboard copy. |
| [OverdueTaskReviewExample.bas](./OverdueTaskReviewExample.bas) | `RunOverdueTaskReviewExample` | Builds a task list, highlights overdue unfinished tasks, and attaches formatted review notes to their due dates. |
| [ContactListCleanupExample.bas](./ContactListCleanupExample.bas) | `RunContactListCleanupExample` | Trims a semicolon-separated recipient list, normalizes case, removes blanks/duplicates, and prepares an optional clipboard copy. |

Except for app snapping, each workflow creates a **new, unsaved workbook**.
The sample workflows generate their own data; only the import workflow needs
an input file. Nothing is automatically saved or overwritten. Errors surface
normally and may leave an output workbook or launched app open for inspection.
Close those outputs manually when finished.

Only the JSON and contact examples offer clipboard changes. Both default to
**No** and explicitly ask before replacing the clipboard contents. No example
sends messages, emails contacts, closes running apps, or clicks other windows.

## Dependencies and details

### App snapping

- Uses `U_App`, `U_Window`, `U_Keyboard`, and `U_Time`.
- Notepad and Paint must be installed, with Windows Snap enabled.
- The default exact window titles are English. For other captions, use the
  configurable entry point in the same module:

  ```vb
  OpenAndSnapApps NotepadTitle:="Untitled - Notepad", PaintTitle:="Untitled - Paint"
  ```

- Close existing windows with those titles first to avoid selecting an
  existing window instead of a newly opened one.
- Title waits time out after ten seconds. Short settling waits use `DoEvents`
  and `U_Time`, with no native declarations in the example. These loops can
  consume CPU while waiting; do not start a second run during an active run.
- Successful key submission does not prove that Windows applied the layout.
  Visually check the final arrangement.

### Order follow-up

- Uses `U_Array`, `U_Data`, `U_Range`, `U_Style`, `U_Time`, `U_Filter`,
  `CriteriaObj`, and `FiltersObj`.
- Expected report: **SO-1001** and **SO-1005**, with **2 orders** and a total
  value of **3,000**. The original six orders remain on the `Orders` sheet.
- Status alternatives are ORed; the status and amount columns must both
  match. The source header is retained with `SkipRowsCount:=1`.
- If you change the sample so nothing matches, the example displays a
  no-results message rather than trying to write an empty array.

### Latest workbook import

- Uses `U_File`, `U_Data`, `U_Range`, `U_Style`, and `U_Time`, plus Excel's
  Office `FileDialog`.
- Prepare a folder containing a trusted, closed `.xlsx` workbook. Put a
  header row at `A1` on its active worksheet, followed by contiguous data.
  Blank separator rows/columns end the imported region. Avoid protected
  source sheets and chart sheets as the active sheet.
- Picks the newest file by modification time, not by filename. The source is
  opened read-only and closed by the existing reader. That reader disables
  VBA macros during opening; workbook links, prompts, and other opening
  behavior follow the existing utility.
- Cancelling the folder picker makes no changes. Missing reports, a newest
  match that is an Excel lock file, and a source already open in this Excel
  instance produce explicit errors.
- Imported values start at `A5`; source formatting is not copied. The first
  imported row is styled as a header. Verify the displayed data-row count
  equals the source region's row count minus one.

### Table refresh

- Uses `U_Table`, `U_Dict`, `U_Data`, `U_Range`, and `U_Style`.
- Compare the `Before`, `Incoming`, and `Refreshed` sheets.
- Expected table size: **5 rows before**, **3 rows after**, with Keyboard,
  Monitor, and Headset matching the incoming values.
- Former table cells `A5:C6` on `Refreshed` must be empty. This demonstrates
  `ResizeTableRows` with its default `DeleteOutside:=True`; formatting outside
  the resized table may remain.
- The example expects a nonempty incoming body with the same column layout.
  To intentionally remove every row, use `ClearTable` instead of resizing
  to zero.

### Settings JSON export

- Uses `U_Table`, `U_Dict`, `U_Array`, `U_Range`, `U_Style`, and `U_Clipboard`.
- The `JSON` sheet contains an `exportedAt` timestamp, a nested `settings`
  object with four settings, and a `features` array containing only
  `reports` and `notes`.
- Verify that `MaxRetries` is numeric and `EnableNotifications` is a JSON
  boolean, not quoted text.
- Settings keys in the sample are unique. The table-to-dictionary utility
  keeps the first value when duplicate keys occur.

### Overdue task review

- Uses `U_Range`, `U_Style`, `U_Time`, and `NoteObj`.
- Dates are relative to today, so the example does not become stale.
- Expected result: **2 highlighted tasks** with legacy notes on their due
  dates, describing overdue periods of **3** and **5 days**.
- Completed overdue work and work due today are not flagged. Hover over the
  highlighted due dates to inspect the note text and formatting.

### Contact list cleanup

- Uses `U_Array`, `U_Filter`, `CriteriaObj`, `U_Range`, `U_Style`, and
  `U_Clipboard`.
- Expected result: **3 contacts**, in first-seen order:
  `alex@example.test`, `sam@example.test`, and `lee@example.test`.
- The source and a semicolon-separated paste-ready result remain visible.
  These are fictional `.test` addresses; nothing is sent.
- This is simple list normalization, not email-address validation. It
  deliberately lowercases the entire address before deduplication.

## Validation in Excel

Run **Debug > Compile VBAProject**, then execute each example separately and
compare its output with the expectations above. Check both choices on the
clipboard prompts, cancel the import picker, and try an import folder with
no `.xlsx` files. For Snap, inspect the layout instead of treating accepted
keyboard input as proof of placement.

Text/static checks do not establish Excel compilation or runtime behavior.
