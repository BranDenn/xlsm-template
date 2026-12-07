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

Excel and a VBA-enabled environment are required to import, run, and test
macros.

## VBA source

- `Module/` contains the standard module placeholders: `Main`, `Error`, `Note`,
  `Sheet`, `Style`, `Settings`, and `Utils`.
- `Class/` contains the class module placeholders `ErrorObj` and `MetricObj`.
- `Form/` is reserved for UserForms (`.frm` and associated `.frx` files).
- `Document/` is reserved for workbook and worksheet code-behind.

The module and class files are intentionally empty. No macros are implemented
yet; add procedures to the relevant modules as the project develops.

## Workbook usage

`MyWorkbook.xlsm` is the host for worksheets, tables, named ranges, and the VBA
project. Add or update those workbook objects in Excel, then keep the exported
VBA files in sync with the workbook. Excel's temporary lock files are ignored
by Git.