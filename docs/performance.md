# VBA performance

These practices help keep Excel VBA code efficient, especially when working with large amounts of data.

## Reduce Excel interaction

- Read a block of cells once, transform the values in memory, and write the result back in one operation. Use `Range.Value2` for bulk data when VBA date/currency conversion is not needed.
- Avoid reading or writing cells one at a time in loops. Each worksheet object-model call adds overhead.
- Cache worksheet, range, and other object references in local variables when they are used repeatedly. Use `With` for repeated operations on one object.
- Avoid `Select` and `Activate`; work with explicit workbook, worksheet, and range references.
- Prefer array transforms for bulk data reshaping and filtering. Use a native Excel range operation when it can perform the whole task directly or when formulas, formatting, or worksheet behavior must be preserved.

## Control application work

- For long macros, temporarily turn off `Application.ScreenUpdating` when screen refresh is not needed.
- Turn off `Application.EnableEvents` only when the macro should not trigger event procedures.
- Consider setting `Application.Calculation` to manual during bulk changes to avoid repeated recalculation. Calculate required formulas before reading their results.
- Save the previous application settings and restore those exact values on both success and error paths. Do not assume the previous state was enabled or automatic.

## Keep VBA work efficient

- Avoid repeated work inside loops: calculate invariant values once, reuse objects, and avoid unnecessary conversions or formatting writes.
- Allocate result arrays once when the result size is known. Repeated `ReDim Preserve` can make growing arrays expensive.
- Use a `Scripting.Dictionary` or another suitable lookup structure when many repeated searches would otherwise scan the same data.
- Prefer specific variable types and simple control flow; clear code is easier to maintain.
