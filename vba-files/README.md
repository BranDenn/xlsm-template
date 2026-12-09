# VBA source

This directory contains the plain-text VBA source exported from
`MyWorkbook.xlsm`. Use the repository root `README.md` for workbook setup and
the repository `AGENTS.md` for contributor and agent instructions.

## Folders

- `Module/Utilities/` contains shared helper code. Files are grouped by purpose:
  arrays, data, dictionaries, errors, files, filters, mouse input, notes,
  ranges, sheets, styles, tables, and time.
- `Module/Worksheets/` contains sheet-specific accessors and code, such as
  `Main` and `Settings`.
- `Class/` contains class modules that encapsulate state and behavior, including
  `ErrorObj`, `MetricObj`, `CriteriaObj`, `FiltersObj`, and `NoteObj`.
- `Form/` is the location for UserForms (`.frm`) and their companion `.frx`
  files. Keep the `.gitkeep` placeholder until the folder has tracked content.
- `Document/` is the location for workbook and worksheet code-behind. Keep the
  `.gitkeep` placeholder until the folder has tracked content.

Keep reusable procedures in `Module/Utilities/`, and keep workbook-object or
sheet-specific procedures in their corresponding class, document, form, or
worksheet module. Preserve exported VBA names when changing code because the
workbook may refer to them.

## VBA file and procedure documentation

Each `.bas` and `.cls` source file should identify its author and purpose at the
top. Put a blank line after a `.bas` namespace line, when present, then the
equals-sign banner, followed by a blank line before `Option Explicit`. Class
modules without a namespace start with the banner. Use the repository owner's
GitHub profile:

```vb
'namespace=Modules\Utilities

' ==============================================================================
' AUTHOR: BranDenn (https://github.com/BranDenn)
' DESCRIPTION: Briefly describe the module or class responsibility.
' ==============================================================================

Option Explicit
```

Add a documentation block immediately before every `Sub`, `Function`, and
property procedure. Describe the behavior, each input, and the return value;
write `None.` when a field does not apply.

```vb
' ==============================================================================
' DESCRIPTION: What the procedure does.
' INPUTS:      Name (Type) - Purpose of the input.
' RETURNS:     Type and meaning of the returned value, or None for a Sub.
'==============================================================================
```

Keep comments current and focused on behavior rather than repeating
implementation details. Use `Option Explicit` in code modules and follow
existing formatting and naming conventions.

## Utility behavior

`U_Data.GetWorksheetDataFromFile` reads from the supplied first cell through
the bottom-right of its `CurrentRegion`. Completely blank separator rows or
columns end the region; protected sheets cannot use `CurrentRegion`. VBA
macros are disabled while the external workbook is opened, and the previous
automation security setting is restored afterward. Excel 4.0 macros are not
disabled by that setting.

`U_Table.ResizeTableRows` accepts an optional `DeleteOutside` argument,
defaulting to `True`. When shrinking a table, it clears former data cells
outside the resized table without shifting worksheet cells. Pass `False` to
leave those cells intact. This default changes the previous resize behavior.
The requested data-row count must be greater than zero.

`U_Array.Every` rejects non-arrays and unallocated arrays. `Flatten2D`
requires an allocated two-dimensional array and rejects Null, error, object,
and nested-array elements. `FindIndex` and `Includes` require one-dimensional
arrays with nonnegative lower bounds; `FindIndex` returns -1 when no value is
found or the array is unallocated, and rejects non-arrays. `U_Range.SameRange`
compares worksheet identity and exact addresses, not overlapping cells.
`GetDataRange` and `GetLastCell` raise an error for a `Nothing` input.

`U_Keyboard.GetText` replaces the clipboard when copying succeeds and raises an
error if no text arrives before its timeout. `U_Clipboard.SetText ""` publishes
an empty Unicode text value rather than removing all clipboard formats.
`U_Style.CreateHeader` preserves header formulas and leaves existing filters
alone when called with `Filter:=False`.

## Notes

Use `NoteObj` to reuse formatting for legacy Excel notes:

```vb
Dim note As New NoteObj
note.Padding = 10
note.Width = 250
note.Add Range("A1"), "First note"
note.Add Range("A2"), "Another note"
```

Defaults are a width of 232 points, padding of 8 points on each side, a white
background, a black 1-point border, and black 11-point Calibri text. Set
`BackgroundColor`, `BorderColor`, `BorderWeight`, `FontName`, `FontSize`,
`FontBold`, and `FontColor` to customize these values. Colors are RGB values;
width, padding, font size, and border weight are in points.

`Add` replaces an existing legacy note on the single target cell. Height is
measured for wrapped text at the configured width, including padding. Excel
uses a temporary textbox on the target worksheet for measurement; failures
are raised to the caller. A worksheet that disallows adding shapes cannot be
used. Invalid dimensions, font settings, colors, or target ranges raise an
error. This replaces the former `U_Note.AddNote` procedure; migrate callers
to `NoteObj.Add`, whose padding defaults to 8 points and height is automatic.

Import `tests/NoteTests.bas` alongside `NoteObj` and run
`RunNoteTests` in Excel. Inspect notes visually as well, especially for long
words and unusual fonts, because textbox and legacy note rendering can differ.

## Filtering arrays

`U_Array.FilterValues` filters an allocated one-dimensional array, and
`U_Array.FilterRows` filters rows in an allocated two-dimensional array. Both
use `CriteriaObj` to describe comparisons:

```vb
Dim criteria As New CriteriaObj
criteria.Add ">=", 10
criteria.Add "<=", 20

Dim result As Variant
result = U_Array.FilterValues(Array(5, 10, 15, 20, 25), criteria)
' Result: 10, 15, 20
```

For rows, use `FiltersObj.FilterColumn` with the actual array column index:

```vb
Const StatusColumn As Long = 2
Const PriorityColumn As Long = 3

Dim statuses As New CriteriaObj
statuses.Add "=", "Open"
statuses.Add "=", "Pending"

Dim priority As New CriteriaObj
priority.Add ">=", 5

Dim filters As New FiltersObj
filters.MatchMode = MatchAll
filters.FilterColumn StatusColumn, statuses
filters.FilterColumn PriorityColumn, priority

Dim result As Variant
result = U_Array.FilterRows(rows, filters, SkipRowsCount:=1)
```

The row example keeps rows whose status is Open or Pending **and** whose
priority is at least 5. Set `MatchMode` to `MatchAny` to keep rows matching
either column. `MatchAll` is the default.

Supported operators are `=`, `<>` (or `!=`), `<`, `<=`, `>`, and `>=`.
`Add` accepts a scalar or a nonempty one-dimensional array. Values added under
the same operator are ORed, even across multiple calls; distinct operators are
ANDed. For example, `<> "A"` OR `<> "B"` matches both A and B. Use only one
value with `<>` if that behavior is not intended. `FiltersObj` retains each
criteria object by reference, and accepts a column only once.

Comparison uses the existing `U_Filter.EvaluateCriteria` behavior: text is
trimmed and case-insensitive, values may be coerced to dates or numbers, and
date comparisons discard time-of-day. Criteria are converted to strings when
added; Null, Empty, error, object, nested-array, and empty-array criteria are
not supported. Null and error source values do not match.

Results retain input lower bounds and order. Both functions return `Empty`
when no values or data rows match; `FilterRows` does not return header rows
alone. Invalid dimensions, empty criteria or filters, invalid column indexes,
and invalid skip counts raise errors.

The former `Filtered` and `Filter2D` functions have been removed. Migrate
workbook callers to `FilterValues` (using `<>` to exclude a value) or
`FilterRows` with `FiltersObj`. These are not drop-in replacements: comparison,
empty-result, and validation behavior follow the rules above.

The focused checks in `tests/ArrayFilterTests.bas` can be imported into a
Windows Excel workbook with the source modules and run using
`RunArrayFilterTests`.

## Keyboard input

`U_Keyboard.Send` pastes unmodified text in one operation by default instead
of injecting each character separately:

```vb
U_Keyboard.Send "test message"
U_Keyboard.Send "Type this character by character", CharacterByCharacter:=True
U_Keyboard.Send "Type with a 25 ms delay per character", SleepDelay:=25
U_Keyboard.Send "^{HOME}"
```

Default text input uses `U_Clipboard.SetText` followed by Ctrl+V. It replaces
the clipboard contents, clears Excel's copy mode, and requires a target that
supports pasting. It does not restore the clipboard because the target may
read it asynchronously. There is no automatic typing fallback if pasting is
unavailable; use `CharacterByCharacter:=True` for those applications or to
leave the clipboard untouched. A positive `SleepDelay` also selects typing,
preserving existing delayed calls. Empty text is a no-op.

Existing special-key tokens and leading modifiers (`+`, `^`, `%`) retain
their keyboard behavior; they are not pasted as literal text. Unicode
character-by-character input remains available. Input goes to the active
window; sending the paste shortcut does not confirm that the target accepted
the text. Clipboard and input-injection failures raise errors.

## Mouse automation

Use `U_Window.GetWindowByTitle` to get a window handle and
`U_Window.FocusWindow` to focus it, then move the cursor relative to its outer
rectangle and click:

```vb
Dim targetWindow As LongPtr
targetWindow = U_Window.GetWindowByTitle("Exact window title")
U_Window.FocusWindow targetWindow

U_Mouse.MoveToWindow targetWindow, 100, 150
U_Mouse.LeftClick
```

`GetWindowByTitle` looks up an exact window title without changing focus. It
raises an error for an empty title or when no matching window is found.
`FocusWindow` now accepts a `LongPtr` handle instead of a title and raises an
error if Windows denies foreground activation. Migrate title-based calls to
`U_Window.FocusWindow U_Window.GetWindowByTitle("Exact window title")`.
`GetFocusedWindow` still returns the current foreground window's handle.

`MoveToWindow` uses zero-based offsets from the rectangle returned by
`GetWindowRect`, including the title bar, borders, and potentially invisible
resize borders. It rejects coordinates outside that rectangle and minimized
or invisible windows. `RightClick` and `DoubleClick` also act at the current
cursor position. Mouse input is sent to whatever is actually under the cursor;
these procedures do not activate the window or check for overlapping windows.
Make sure the target is unobscured and test coordinates carefully. Display
scaling, window size, and Windows DPI virtualization can affect coordinates.
Windows may block injected input to an application running at a higher
integrity level; failures raise errors.

To move without a window, use `U_Mouse.Move 100, 150` for a position relative
to the full bounds of the monitor containing the cursor. Pass an optional
zero-based monitor index as the third argument to select another monitor:
`U_Mouse.Move 100, 150, 0`. The default index is `-1`, meaning the cursor's
current (or nearest) monitor. Offsets start at its top-left corner, include
the taskbar area, and must be within the monitor's bounds. Monitor indexes use
the same Windows enumeration as `MoveWindowPreset`.

Import `tests/MousePositionTests.bas` alongside `U_Mouse` and `U_Window` and
run `RunMousePositionTests` in Windows Excel to check monitor-relative
movement and invalid inputs. The test moves the cursor and then restores it.

## Window positioning

Use `U_Window.MoveWindow` to move a window to absolute screen coordinates, or
`U_Window.MoveWindowPreset` to align it within a monitor's work area before
using mouse coordinates:

```vb
Dim targetWindow As LongPtr
targetWindow = U_Window.GetWindowByTitle("Exact window title")
U_Window.FocusWindow targetWindow

U_Window.MoveWindowPreset targetWindow, WindowTopLeft
U_Mouse.MoveToWindow targetWindow, 100, 150
U_Mouse.LeftClick
```

The nine presets are `WindowTopLeft`, `WindowTopCenter`, `WindowTopRight`,
`WindowMiddleLeft`, `WindowCenter`, `WindowMiddleRight`, `WindowBottomLeft`,
`WindowBottomCenter`, and `WindowBottomRight`. The optional third argument
selects a monitor by its zero-based Windows enumeration index; `-1` (the
default) uses the monitor containing most of the window, or the nearest
monitor if it is off-screen. Enumeration order can change when displays are
reconfigured and may include mirroring drivers.

Both operations require a restored top-level window and preserve its size,
activation, and stacking order. Presets exclude the taskbar and reject windows
larger than the selected work area. Positioning uses Windows' outer window
rectangle, which may include invisible borders. Coordinates can be negative
on monitors left of or above the primary display. Display scaling or an
application overriding its position or size can affect the result; failures
raise an error and may leave the window moved.

Import `tests/WindowPositionTests.bas` alongside `U_Window` and run
`RunWindowPositionTests` in Windows Excel to check positioning and invalid
inputs. The test creates and removes a temporary window.

## Elapsed-time measurement

Use `U_Time.StartTimer` to capture a start value and pass it to
`U_Time.GetTimeTaken` to obtain elapsed seconds. `MetricObj` uses the same
helpers.

The timer uses the Windows `QueryPerformanceCounter` API, providing a
high-resolution monotonic clock that supports midnight crossings and is
unaffected by system clock changes. The API is declared for both 32-bit and
64-bit VBA.

## Platform requirement

This project requires Windows with Excel. The timer uses a Windows API, and
`MetricObj` database logging uses ADODB with the Microsoft ACE provider.

## Importing and validation

Use XVBA with the root `config.json` to link the workbook to this directory.
Import source into the workbook and export workbook edits back to these files
before committing. Excel and a VBA-enabled environment are required for
compilation and runtime validation; a text-only review does not establish that
the VBA compiles or behaves correctly.

The `Settings` properties table must contain `MetricsDB` and
`MetricsDBPassword` entries when metric logging is used. Keep credentials out
of exported VBA source.
