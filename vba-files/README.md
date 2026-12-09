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
' ==============================================================================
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

Use `U_Window.GetWindow` to get a window handle and
`U_Window.FocusWindow` to focus it, then move the cursor relative to its outer
rectangle and click:

```vb
Dim targetWindow As LongPtr
targetWindow = U_Window.GetWindow("Exact window title")
U_Window.FocusWindow targetWindow

U_Mouse.MoveToWindow targetWindow, 100, 150
U_Mouse.LeftClick
```

`GetWindow` looks up an exact window title without changing focus. It
raises an error for an empty title or when no matching window is found.
This replaces the former title-lookup name; update workbook callers too.
`WindowExists(WindowTitle)` uses the same lookup but returns `False` when
no window matches; an empty title still raises an error. When multiple
windows have the same title, lookup does not distinguish between them.
`FocusWindow` now accepts a `LongPtr` handle instead of a title and raises an
error if Windows denies foreground activation. Migrate title-based calls to
`U_Window.FocusWindow U_Window.GetWindow("Exact window title")`.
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
targetWindow = U_Window.GetWindow("Exact window title")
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

## Native Windows Snap

`SnapWindow` is separate from movement: it activates the target and invokes
Windows Snap to resize and arrange it, rather than only changing coordinates:

```vb
Dim targetWindow As LongPtr
targetWindow = U_Window.GetWindow("Exact window title")
U_Window.SnapWindow targetWindow, SnapLeft
```

Presets are `SnapLeft`, `SnapRight`, `SnapTopLeft`, `SnapTopRight`,
`SnapBottomLeft`, and `SnapBottomRight`. The function restores the target
before sending Windows+Left/Right, followed by Up/Down for corners. Both
arrows are sent while holding the Windows key in one input batch, using
`U_Keyboard.SendWindowsArrow` and its checked input serialization and
partial-input cleanup. No clipboard changes are needed.

The target must be a visible top-level window. Minimized and maximized
windows are restored automatically. Release modifier keys before calling,
including any keys held to invoke the macro. Windows must permit foreground
activation, Windows 10/11 Snap must be enabled, and the application must support the
requested arrangement and minimum size. Native keyboard behavior applies,
including monitor selection, Snap Assist, and any layout differences between
Windows versions. There is no monitor-index argument or coordinate-sizing
fallback, and the function does not choose arbitrary Windows 11 Win+Z zones.

Invalid inputs, failed restoration/activation, and rejected input raise
errors. Input is asynchronous: returning means the keys were submitted,
**not** that Windows applied the requested layout or finished animating it.
Focus can also change after validation. Allow the shell to process input
between successive calls, and visually verify the resulting arrangement.
The call may leave the target restored or focused even if it later fails.

## Opening applications and files

`U_App.OpenApp` delegates to the Windows Shell:

```vb
U_App.OpenApp "notepad.exe"
U_App.OpenApp "C:\Windows\System32\notepad.exe"
U_App.OpenApp "C:\Windows\System32\notepad.exe", Arguments:="""C:\Notes\My Notes.txt"""
U_App.OpenApp "C:\Reports\Report.pdf"
U_App.OpenApp "myapp.exe", WorkingDirectory:="C:\Tools"
```

Pass the executable/file separately from its arguments. Do not surround
`AppPath` with quotes, even when it contains spaces; quote individual
arguments as required by the target application. Supply `Arguments` only
for an executable, not an associated document. A simple executable name
uses Windows Shell resolution, including App Paths; use a full path when
the executable location matters. A document uses its registered application.
Shell launch failures raise errors.

`OpenApp` does not wait for a window or return a window handle/process ID.
The shell can reuse an existing application, and launcher executables can
start an application with a different process image.

## Graceful closing

Close one window by handle, or all windows belonging to matching processes:

```vb
U_Window.CloseWindow U_Window.GetWindow("Exact window title")
U_App.CloseApp "notepad.exe"
U_App.CloseApp "C:\Windows\System32\notepad.exe"
```

`CloseWindow` posts `WM_CLOSE` to a valid top-level window. `CloseApp`
accepts either an executable name ending in `.exe` or an absolute executable
path. It matches running process images case-insensitively: a name matches
all locations; a path matches only that location. Relative directory paths,
wildcards, and quoted identifiers are rejected. Path comparison normalizes
relative components but does not resolve environment variables, short-name
aliases, or symbolic links. Use the actual running image path, not a launcher
path; for example, a packaged Notepad may run from a different location.

`CloseApp` snapshots matching processes and their top-level desktop windows,
including hidden windows, then posts close requests. It does not recursively
match child processes with different executable names. No matching process
or no matching windows is a no-op. Already-disappeared windows are skipped;
inspection, enumeration, and posting failures raise errors, and a failure can
occur after some requests have been posted. Full-path matching requires
permission to inspect matching-name processes; an exited or inaccessible
process can make that inspection fail.

Neither operation waits for exit, dismisses save prompts, bypasses Windows
integrity restrictions, or force-terminates anything. Apps may decline the
request, and windowless/background processes remain running. Windows owned
by a separate host process (for example console hosts) are not treated as
windows of the launched executable.

## App opening and snapping example

Import [`examples/AppSnappingExample.bas`](../examples/AppSnappingExample.bas)
into the template workbook with its utility dependencies. In Windows Excel:

```vb
RunAppSnappingExample
```

This opens Notepad and Paint, waits up to ten seconds for each title, then
snaps Notepad left and Paint right with a brief settling interval between
input batches. Both apps must be installed. Defaults use English untitled
window captions; pass your exact titles if they differ:

```vb
OpenAndSnapApps NotepadTitle:="Untitled - Notepad", PaintTitle:="Untitled - Paint"
```

Close existing windows with those titles first if you want to demonstrate
new windows: exact-title lookup can otherwise select an existing window.
The example leaves apps open, including when a later step fails.
Waits use `U_Time` and `DoEvents`; the example has no native API declarations.

Import [`tests/AppWindowTests.bas`](../tests/AppWindowTests.bas) and run
`RunAppWindowTests` to check lookup, missing/empty titles, invalid Snap
requests, invalid app identifiers, no-match closing, and graceful closure
of an owned temporary window. These tests do not send Snap keys or close
unrelated applications. The utilities use the project's existing Microsoft
Scripting Runtime reference (`Dictionary` and `FileSystemObject`).

Additional manual checks in both 32- and 64-bit Windows Excel:

- Run the example with Snap enabled; visually check left/right placement.
  Try all four corner presets, minimized/maximized targets, and another
  monitor. Repeated calls and display scaling should be checked as well.
- Launch a known installed app by name and full path, pass a document
  argument containing spaces, and open an associated file. Confirm an invalid
  executable raises an error.
- Using only disposable GUI app instances, run copies with the same executable
  name from two locations. Confirm full-path closing targets only that
  location, while name-based closing targets both.
- Leave an unsaved document in a disposable app. Confirm closing preserves its
  save prompt and cancelling keeps it open. Confirm background processes are
  not force-terminated.

## Complete utility examples

The [example catalogue](../examples/README.md) includes independently runnable
workflows for order follow-up reports, importing the latest workbook, table
refreshes, settings-to-JSON export, overdue-task review, and contact cleanup,
as well as app snapping. Each example has its own file and a parameterless
`Run...Example` macro, with dependencies, side effects, and expected results
listed in the catalogue. Examples keep native API declarations in the
utilities rather than repeating them.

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
