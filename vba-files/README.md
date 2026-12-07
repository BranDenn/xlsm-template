# VBA source

This directory contains the plain-text VBA source exported from
`MyWorkbook.xlsm`. Use the repository root `README.md` for workbook setup and
the repository `AGENTS.md` for contributor and agent instructions.

## Folders

- `Module/Utilities/` contains shared helper code. Files are grouped by purpose:
  arrays, data, dictionaries, errors, files, filters, notes, ranges, sheets,
  styles, tables, and time.
- `Module/Worksheets/` contains sheet-specific accessors and code, such as
  `Main` and `Settings`.
- `Class/` contains class modules that encapsulate state and behavior, including
  `ErrorObj`, `MetricObj`, `CriteriaObj`, and `FiltersObj`.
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
