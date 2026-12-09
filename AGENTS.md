# Agent instructions

## Project layout

- `vba-files/Module/Utilities/` contains reusable procedures grouped by
  responsibility (arrays, data, dictionaries, errors, files, ranges, sheets,
  styling, tables, and time).
- `vba-files/Module/Worksheets/` contains worksheet-specific accessors and
  workflows.
- `vba-files/Class/` contains VBA class modules.
- `vba-files/Form/` is reserved for UserForms and their `.frx` resources.
- `vba-files/Document/` is reserved for workbook and worksheet code-behind.
- `config.json` connects the exported source directory to `MyWorkbook.xlsm`.

## Change practices

- Keep changes focused. Do not silently fix unrelated or pre-existing VBA
  behavior; report suspected errors separately unless asked to fix them.
- Treat the exported files in `vba-files/` as source. Preserve existing
  workbook-facing names and synchronize workbook changes with these files.
- Every VBA source file under `vba-files/` should put its author and brief
  description in an equals-sign comment banner at the top. Put a blank line after any namespace
  line, then the banner, then a blank line before `Option Explicit`. Class
  modules without a namespace start with the banner.

    ```vb
    'namespace=Modules\Utilities

    ' ==============================================================================
    ' AUTHOR: BranDenn (https://github.com/BranDenn)
    ' DESCRIPTION: Briefly describe the module or class responsibility.
    ' ==============================================================================

    Option Explicit
    ```

- Example modules under `examples/` omit namespace and author lines. Keep their
  description banners and procedure documentation.
- Document every `Sub`, `Function`, and property procedure with this comment
  block, completing each field with useful information:

    ```vb
    ' ==============================================================================
    ' DESCRIPTION:
    ' INPUTS:
    ' RETURNS:
    ' ==============================================================================
    ```

- Keep comments accurate and concise. For `Sub` procedures, use `RETURNS: None.`
  For procedures without inputs, use `INPUTS: None.`
- Use `Option Explicit` in code modules and follow the existing naming,
  indentation, and VBA conventions in nearby files.
- Prefer early-bound, specific VBA types over `Object` and avoid
  `CreateObject` when a direct reference is available (for example,
  `Dim dict As New Dictionary`). If late binding or `Object` is necessary,
  add a concise comment explaining why a specific reference cannot be used.
- Do not add credentials or workbook secrets to source control.

## Validation

Excel and a VBA-enabled environment are required to import, compile, and run the
macros. For comment-only or documentation changes, review the diff and check
that every VBA procedure still has its documentation block. Do not claim a VBA
compile or runtime test unless it was run in Excel.
