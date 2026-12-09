# Utility workflow examples

Each linked `.bas` file contains detailed, complete example code with its own public, parameterless `Run...Example` macro. Import examples into the configured template workbook as standard modules, then run them from Excel's macro dialog or the VBA editor. No example depends on another example module.

Examples call the existing utilities instead of declaring Windows APIs or loading libraries themselves. Use Windows desktop Excel with VBA enabled and the template's existing references, including Microsoft Scripting Runtime. Before importing an example, use XVBA to synchronize the entire configured source directory into the workbook; this includes the listed utility/class dependencies and their dependencies. Then import the chosen `.bas` example as a standard module in the VBA editor. Examples live outside the configured source directory and are not included in that synchronization.

## Catalogue

| File | Macro | Workflow and expected result |
| --- | --- | --- |
| [AppSnappingExample.bas](./AppSnappingExample.bas) | `RunAppSnappingExample` | Opens Notepad and Paint, waits for their windows, and requests native left/right Snap. |
| [OrderFollowUpExample.bas](./OrderFollowUpExample.bas) | `RunOrderFollowUpExample` | Creates sample orders, selects Open/Pending orders worth at least 1,000, and builds a formatted follow-up report with counts, total value, timestamp, and elapsed time. |
| [LatestWorkbookImportExample.bas](./LatestWorkbookImportExample.bas) | `RunLatestWorkbookImportExample` | Lets you choose a folder, imports its most recently modified `.xlsx` report, and adds source/modified/imported metadata. |
| [TableRefreshExample.bas](./TableRefreshExample.bas) | `RunTableRefreshExample` | Shows incoming stock and a before/after comparison while resizing and refreshing a table, including clearing stale rows. |
| [SettingsJsonExportExample.bas](./SettingsJsonExportExample.bas) | `RunSettingsJsonExportExample` | Builds a settings table, converts it to a dictionary, and produces a nested JSON payload with an optional clipboard copy. |
| [OverdueTaskReviewExample.bas](./OverdueTaskReviewExample.bas) | `RunOverdueTaskReviewExample` | Builds a task list, highlights overdue unfinished tasks, and attaches formatted legacy cell notes (not threaded comments) to their due dates. |
| [ContactListCleanupExample.bas](./ContactListCleanupExample.bas) | `RunContactListCleanupExample` | Trims a semicolon-separated recipient list, normalizes case, removes blanks/duplicates, and prepares an optional clipboard copy. |

Except for app snapping, each workflow creates a **new, unsaved workbook**. The sample workflows generate their own data; only the import workflow needs an input file. Nothing is automatically saved or overwritten. Errors surface normally and may leave an output workbook or launched app open for inspection. Close those outputs manually when finished.

Only the JSON and contact examples offer clipboard changes. Both default to **No** and explicitly ask before replacing the clipboard contents. No example sends messages, emails contacts, closes running apps, or clicks other windows.

## Dependencies and details

Jump to a workflow:

- [App snapping](#app-snapping)
- [Order follow-up](#order-follow-up)
- [Latest workbook import](#latest-workbook-import)
- [Table refresh](#table-refresh)
- [Settings JSON export](#settings-json-export)
- [Overdue task review](#overdue-task-review)
- [Contact list cleanup](#contact-list-cleanup)

### App snapping

- Complete code: [AppSnappingExample.bas](./AppSnappingExample.bas).
- Uses `U_App`, `U_Window`, `U_Keyboard`, and `U_Time`.
- Notepad and Paint must be installed, with Windows Snap enabled.
- The default exact window titles are English. For other captions, use the configurable entry point in the same module:

  ```vb title="examples/AppSnappingExample.bas"
  OpenAndSnapApps NotepadTitle:="Untitled - Notepad", PaintTitle:="Untitled - Paint"
  ```

- Close existing windows with those titles first to avoid selecting an existing window instead of a newly opened one.
- Title waits time out after ten seconds. Short settling waits use `DoEvents` and `U_Time`, with no native declarations in the example. These loops can consume CPU while waiting; do not start a second run during an active run.
- Successful key submission does not prove that Windows applied the layout. Visually check the final arrangement.

### Order follow-up

- Complete code: [OrderFollowUpExample.bas](./OrderFollowUpExample.bas).
- Uses `U_Array`, `U_Data`, `U_Range`, `U_Style`, `U_Time`, `U_Filter`, `CriteriaObj`, and `FiltersObj`.
- Expected report: **SO-1001** and **SO-1005**, with **2 orders** and a total value of **3,000**. The original six orders remain on the `Orders` sheet.
- Status alternatives are ORed; the status and amount columns must both match. The source header is retained with `SkipRowsCount:=1`.
- If you change the sample so nothing matches, the example displays a no-results message rather than trying to write an empty array.

The filtering portion combines alternatives within the status criterion and requires both columns to match:

```vb title="examples/OrderFollowUpExample.bas"
Dim statuses As New CriteriaObj
statuses.Add "=", Array("Open", "Pending")
Dim amounts As New CriteriaObj
amounts.Add ">=", 1000
Dim filters As New FiltersObj
filters.MatchMode = MatchAll
filters.FilterColumn 3, statuses
filters.FilterColumn 4, amounts
Dim matches As Variant
matches = U_Array.FilterRows(sourceRange.Value, filters, SkipRowsCount:=1)
```

`sourceRange` is created earlier in the complete example. A filter with no matching data rows returns `Empty`, even when a header was skipped. Values added under one operator are alternatives, while different operators are combined; using several `<>` alternatives can therefore match unexpectedly.

### Latest workbook import

- Complete code: [LatestWorkbookImportExample.bas](./LatestWorkbookImportExample.bas).
- Uses `U_File`, `U_Data`, `U_Range`, `U_Style`, and `U_Time`, plus Excel's Office `FileDialog`.
- Prepare a folder containing a trusted, closed `.xlsx` workbook. Put a header row at `A1` on its active worksheet, followed by contiguous data. Completely blank separator rows or columns end the imported region. Avoid protected source sheets and chart sheets as the active sheet.
- Picks the newest file by modification time, not by filename. The source is opened read-only and closed by the existing reader. That reader disables VBA macros during opening, but this setting does not disable Excel 4.0 macros; workbook links, prompts, and other opening behavior follow the existing utility. Use trusted files.
- Cancelling the folder picker makes no changes. Missing reports, a newest match that is an Excel lock file, and a source already open in this Excel instance produce explicit errors.
- Imported values start at `A5`; source formatting is not copied. The first imported row is styled as a header. Verify the displayed data-row count equals the source region's row count minus one.

### Table refresh

- Complete code: [TableRefreshExample.bas](./TableRefreshExample.bas).
- Uses `U_Table`, `U_Dict`, `U_Data`, `U_Range`, and `U_Style`.
- Compare the `Before`, `Incoming`, and `Refreshed` sheets.
- Expected table size: **5 rows before**, **3 rows after**, with Keyboard, Monitor, and Headset matching the incoming values.
- Former table cells `A5:C6` on `Refreshed` must be empty. This demonstrates `ResizeTableRows` with its default `DeleteOutside:=True`; formatting outside the resized table may remain.
- The example expects a nonempty incoming body with the same column layout. To intentionally remove every row, use `ClearTable` instead of resizing to zero.

After creating `stock` and `incomingBody`, the example resizes the table and writes the new values:

```vb title="examples/TableRefreshExample.bas"
U_Table.ResizeTableRows stock, incomingBody.Rows.Count
Dim written As Range
Set written = U_Data.InsertDataRange(incomingBody.Value, stock.DataBodyRange.Cells(1, 1))
```

Shrinking clears the former data cells by default without shifting cells. Pass `DeleteOutside:=False` to preserve those cells.

### Settings JSON export

- Complete code: [SettingsJsonExportExample.bas](./SettingsJsonExportExample.bas).
- Uses `U_Table`, `U_Dict`, `U_Array`, `U_Range`, `U_Style`, and `U_Clipboard`.
- The `JSON` sheet contains an `exportedAt` timestamp, a nested `settings` object with four settings, and a `features` array containing only `reports` and `notes`.
- Verify that `MaxRetries` is numeric and `EnableNotifications` is a JSON boolean, not quoted text.
- Settings keys in the sample are unique. The table-to-dictionary utility keeps the first value when duplicate keys occur.

### Overdue task review

- Complete code: [OverdueTaskReviewExample.bas](./OverdueTaskReviewExample.bas).
- Uses `U_Range`, `U_Style`, `U_Time`, and `NoteObj`.
- Dates are relative to today, so the example does not become stale.
- Expected result: **2 highlighted tasks** with legacy cell notes (not threaded comments) on their due dates, describing overdue periods of **3** and **5 days**.
- Completed overdue work and work due today are not flagged. Hover over the highlighted due dates to inspect the note text and formatting.
- `NoteObj.Add` replaces an existing legacy note on the target cell and uses a temporary worksheet shape to measure text; the sheet must allow shapes.

The example configures reusable formatting and applies it to each overdue due-date cell in the task list. `data` is created earlier in the complete example:

```vb title="examples/OverdueTaskReviewExample.bas"
Dim reviewNote As New NoteObj
reviewNote.Width = 280
reviewNote.Padding = 10
reviewNote.BackgroundColor = RGB(255, 248, 220)
reviewNote.BorderColor = RGB(160, 100, 0)
Dim body As Range: Set body = U_Range.GetBodyRange(data)
Dim task As Range
Dim overdueCount As Long
For Each task In body.Rows
    If CDate(task.Cells(1, 3).Value) < Date And CStr(task.Cells(1, 4).Value) <> "Complete" Then
        task.Interior.Color = RGB(255, 235, 190)
        reviewNote.Add task.Cells(1, 3), _
            "Overdue by " & CStr(DateDiff("d", CDate(task.Cells(1, 3).Value), Date)) & " day(s)." & vbCrLf & _
            "Owner: " & CStr(task.Cells(1, 2).Value) & vbCrLf & _
            "Next step: confirm a revised due date And update the status."
        overdueCount = overdueCount + 1
    End If
Next task
```

### Contact list cleanup

- Complete code: [ContactListCleanupExample.bas](./ContactListCleanupExample.bas).
- Uses `U_Array`, `U_Filter`, `CriteriaObj`, `U_Range`, `U_Style`, and `U_Clipboard`.
- Expected result: **3 contacts**, in first-seen order: `alex@example.test`, `sam@example.test`, and `lee@example.test`.
- The source and a semicolon-separated paste-ready result remain visible. These are fictional `.test` addresses; nothing is sent.
- This is simple list normalization, not email-address validation. It deliberately lowercases the entire address before deduplication.

### Keyboard and clipboard effects

The JSON and contact examples ask before calling `U_Clipboard.SetText`. Separately, `U_Keyboard.Send` pastes ordinary text by default, replacing the clipboard and sending input to the active window. Use `CharacterByCharacter:=True` to type text without replacing the clipboard; submitting input does not confirm that the target accepted it. `U_Keyboard.GetText` also replaces the clipboard when copying succeeds.

## Validation in Excel

Run **Debug > Compile VBAProject**, then execute each example separately and compare its output with the expectations above. Check both choices on the clipboard prompts, cancel the import picker, and try an import folder with no `.xlsx` files. For Snap, inspect the layout instead of treating accepted keyboard input as proof of placement.

Text/static checks do not establish Excel compilation or runtime behavior.
