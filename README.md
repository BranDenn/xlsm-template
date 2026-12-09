# Excel VBA Template

This repository is a starter layout for an Excel macro-enabled workbook. VBA
source is kept as plain-text files in `vba-files/` so it can be reviewed and
versioned independently of the workbook.

## Setup

1. Create or copy the macro-enabled workbook as `MyWorkbook.xlsm` in the
   repository root. The workbook is not included in this template.
2. Open the project with XVBA and use `config.json` to link the workbook to
   `vba-files/`.
3. Import the source files into the workbook. Export changes from the workbook
   back to the source files before committing.

A Windows environment with Excel and VBA enabled is required to import, run,
and test macros. The project uses Windows APIs for high-resolution timing and
ADODB with the Microsoft ACE provider for metric logging.

## VBA source

- `Module/Utilities/` contains shared array, data, dictionary, error, file,
  filter, range, sheet, style, table, and time helpers.
- `Module/Worksheets/` contains worksheet-specific modules such as `Main` and
  `Settings`.
- `Class/` contains the `ErrorObj` and `MetricObj` class modules.
- `Form/` is reserved for UserForms (`.frm` and associated `.frx` files).
- `Document/` is reserved for workbook and worksheet code-behind.

The VBA source includes implemented utility and worksheet procedures. Folder
details, author headers, and procedure-comment conventions are documented in
[`vba-files/README.md`](./vba-files/README.md). Contributor guidance is in
[`AGENTS.md`](./AGENTS.md).

## Workbook usage

`MyWorkbook.xlsm` is the host for worksheets, tables, named ranges, and the VBA
project. Add or update those workbook objects in Excel, then keep the exported
VBA files in sync with the workbook. Excel's temporary lock files are ignored
by Git.

## Examples

See the [utility workflow examples](./examples/README.md) for complete,
independently runnable macros covering app snapping, reports, imports, table
refreshes, JSON export, review notes, and contact cleanup. Each example has
its own source file, setup details, and expected results.
