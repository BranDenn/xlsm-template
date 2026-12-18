# VBA source

Plain-text VBA source exported from the workbook configured by `excel_file` in `config.json`. Keep these files in sync with that workbook.

Preserve the VBA export headers and `Attribute VB_Name` lines: XVBA uses them to import class modules and retain component names in Excel.

## Folders

- [Class/](./Class/README.md) — reusable class modules.
- [Document/](./Document/README.md) — code attached to workbook and worksheet objects, including event handlers.
- [Form/](./Form/README.md) — UserForms and their `.frx` resources.
- [Module/](./Module/README.md) — standard modules for shared utilities and worksheet workflows.

See the repository [README](../README.md) for workbook setup and [AGENTS.md](../AGENTS.md) for contributor conventions.
