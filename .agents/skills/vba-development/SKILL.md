---
name: vba-development
description: Use when creating, modifying, reviewing, or validating this repository's VBA source, including its type-safety and performance conventions.
---

# VBA development

Follow these conventions when working with the workbook's VBA source.

## Project structure

- The directory configured by `vba_folder` in `config.json` is the exported VBA source root. Use that setting rather than assuming a fixed source path.
- `Module/Utilities/` under the source root contains reusable procedures grouped by responsibility, including arrays, data, dictionaries, errors, files, ranges, sheets, styling, tables, and time.
- `Module/Worksheets/` under the source root contains worksheet-specific accessors and workflows.
- `Class/` under the source root contains VBA class modules.
- `Form/` under the source root contains UserForms and their `.frx` resources.
- `Document/` under the source root contains workbook and worksheet code-behind.
- `config.json` uses XVBA's `excel_file` and `vba_folder` fields for the workbook and source paths. The optional `author` value is repository-specific and is used in the author comment at the top of new VBA source files; changing it does not automatically update existing files.
- `examples/` contains standalone workflow modules; these omit namespace and author lines but keep their description banners and procedure documentation.

## Change practices

- Keep changes focused. Do not silently fix unrelated or pre-existing behavior; report suspected issues separately unless asked to fix them.
- Treat the exported files in the directory configured by `vba_folder` as the canonical text source. Preserve workbook-facing names and do not assume fixed workbook or source-directory names.
- The user performs synchronization through XVBA: **Export VBA** sends source to the workbook, and **Import VBA** brings workbook changes back to source. Link to the [XVBA guide](https://marketplace.visualstudio.com/items?itemName=local-smart.excel-live-server#overview) when explaining the workflow. Do not claim the agent synchronized the workbook.
- State any synchronization or Excel validation left for the user; do not claim compilation or runtime checks passed unless actually performed.
- Keep comments accurate and concise.
- Do not add credentials or workbook secrets to source control.

## Type safety

Type safety is a priority. Use `Option Explicit` in every code module so undeclared variables and misspelled names are caught at compile time. Declare values with the most specific types available so the compiler can check their use.

- Prefer early-bound, specific VBA types over `Object`.
- Avoid `CreateObject` when a direct reference is available; for example, use `Dim dict As New Dictionary`.
- Use `Object` or late binding only when a specific type or reference is unavailable, and add a concise comment explaining why.

## Headers and procedure documentation

Every VBA source file under the directory configured by `vba_folder` should have a brief description in an equals-sign comment banner. If `author` in `config.json` is set, use it in the author comment at the top of new VBA source files. If it is empty or absent, omit the author line rather than guessing. Leave existing source attribution unchanged. Preserve VBA export metadata before the namespace and banner: standard modules need an `Attribute VB_Name` matching the filename, and class modules need their exported class header and attributes. Put a blank line after any namespace line, then the banner, then a blank line before `Option Explicit`.

```vb
Attribute VB_Name = "ModuleName"
'namespace=Modules\Utilities

' ==============================================================================
' AUTHOR: <author from config.json>
' DESCRIPTION: Briefly describe the module or class responsibility.
' ==============================================================================

Option Explicit
```

Class modules start with the exported `VERSION 1.0 CLASS` header and `VB_Name` and class attributes, followed by any namespace line and the banner.

Document every `Sub`, `Function`, and property procedure with this block, filling each field with useful information:

```vb
' ==============================================================================
' DESCRIPTION:
' INPUTS:
' RETURNS:
' ==============================================================================
```

For procedures without inputs, write `INPUTS: None.` For `Sub` procedures, write `RETURNS: None.`

## Formatting

Use tabs for indentation, as specified by `.editorconfig`. Indent the contents of each procedure and nested block one level; nest `With` blocks and their contents accordingly. Indent continuation lines one level beyond the continued statement, and align procedure-level labels at column 1.

Use `Option Explicit` and follow the existing naming and VBA conventions in nearby files.

## Performance

Read and apply the relevant practices in the [VBA performance guide](../../../docs/performance.md) when writing or changing VBA, while preserving required behavior.

## Error handling and cleanup

- Use `On Error GoTo Cleanup` for main workflow procedures. Route normal completion through the same cleanup path. Capture any original error before cleanup can overwrite it; perform necessary cleanup, including cleanup procedures, resource teardown, and restoration of application state. Check for errors in the cleanup path and report or re-raise the original error as appropriate.
- Utility procedures need not have their own cleanup handler when they can propagate errors to the caller. Add one when a utility owns resources or changes state that it must restore.
- Keep `On Error Resume Next` narrowly scoped to teardown operations that must continue after a cleanup failure, and inspect or report those failures rather than silently ignoring them.

## Validation

For VBA changes:

1. Review the diff, affected call sites, workbook-facing names, and relevant procedure documentation.
2. Check the source statically for the changed behavior and any affected cleanup or application state.
3. Identify the source files the user must synchronize through XVBA, then ask the user to compile the VBA project in Excel after synchronization.
4. Describe any relevant runtime checks for the user when requested. Do not add tests or run test suites or macros unless the user requests them.
5. Report which checks were performed and which still require the user. Do not claim synchronization, compilation, or runtime checks passed unless they actually occurred.

For documentation-only changes, review the diff. For comment-only VBA changes, also check that procedure documentation blocks remain intact.
