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
  `ErrorObj` and `MetricObj`.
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

## Elapsed-time measurement

Use `U_Time.StartTimer` to capture a start value and pass it to
`U_Time.GetTimeTaken` to obtain elapsed seconds. Do not pass a raw VBA `Timer`
value. `MetricObj` uses the same helpers.

The clock combines VBA `Date` and `Timer`, retrying if the date changes while
sampling. This supports midnight crossings and durations longer than a day on
Windows and Mac Excel without native API declarations. It is a wall clock:
system clock changes can affect results, including producing negative durations.
Mac's `Timer` resolution is approximately one second; this is not intended for
high-resolution benchmarking.

Portable timing does not make `MetricObj` database logging cross-platform:
its ADODB connection and Microsoft ACE provider still require a compatible
Windows environment.

## Importing and validation

Use XVBA with the root `config.json` to link the workbook to this directory.
Import source into the workbook and export workbook edits back to these files
before committing. Excel and a VBA-enabled environment are required for
compilation and runtime validation; a text-only review does not establish that
the VBA compiles or behaves correctly.

The `Settings` properties table must contain `MetricsDB` and
`MetricsDBPassword` entries when metric logging is used. Keep credentials out
of exported VBA source.
