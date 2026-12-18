# Document

This folder contains exported code from Excel's built-in object modules. These modules are attached to the workbook or a worksheet and handle events such as `Workbook_Open` and `Worksheet_Change`.

- `ThisWorkbook.cls` contains workbook-level event procedures.
- `Sheet1.cls` and `Sheet2.cls` contain worksheet-specific code-behind.

Use XVBA to synchronize these modules with their corresponding workbook objects. The [worksheet workflow modules](../Module/README.md#worksheets) are standard modules that work with sheets, not the sheets' own object modules.
