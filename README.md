# Excel VBA Template

This repository is a starter layout for developers building or extending an Excel macro-enabled workbook. VBA source is kept as plain-text files in the directory configured by `src` in `config.json`, so it can be reviewed and versioned independently of the workbook.

## Prerequisites and setup

- Use Windows with desktop Excel and VBA enabled, and install the [XVBA extension for VS Code](https://marketplace.visualstudio.com/items?itemName=local-smart.excel-live-server).
- The configured template workbook has the required VBA references enabled. If you use your own workbook, open the VBA editor, choose **Tools > References**, and enable **Microsoft Scripting Runtime** for the project's `Dictionary` types and **Microsoft ActiveX Data Objects Library (ADODB)** to compile `MetricObj`.
- Running `MetricObj`'s metric logger also requires the Microsoft ACE OLEDB provider and a configured metrics database.

The `workbook` and `src` entries in `config.json` identify this repository's workbook and source directory. Change either value only if you rename or move the workbook or source directory. XVBA's guide uses `excel_file` and `vba_folder` in its configuration example, rather than these names; ensure the extension targets the same paths.

Treat the directory configured by `src` as the canonical text source for VBA changes. Use XVBA's **Export VBA** or Live Server to send source changes into the workbook. If you edit VBA in Excel, use **Import VBA** to bring those changes back to the source directory before committing. Review changes before synchronization to avoid overwriting work, and save the workbook after updating it. See the [XVBA setup and command guide](https://marketplace.visualstudio.com/items?itemName=local-smart.excel-live-server#overview).

Optionally set `author` in `config.json` to your name. AI assistants use it in the author comment at the top of new VBA source files; changing this value does not automatically update existing files.

## VBA source

The [source overview](./vba-files/README.md) and folder indexes list each source file and its purpose. The configured source directory contains:

- [Class/](./vba-files/Class/README.md) — reusable class modules.
- [Document/](./vba-files/Document/README.md) — code attached to workbook and worksheet objects, including event handlers.
- [Form/](./vba-files/Form/README.md) — UserForms and their resources.
- [Module/](./vba-files/Module/README.md) — standard modules for shared utilities and worksheet workflows.

Contributor workflow and AI-agent instructions are in [`AGENTS.md`](./AGENTS.md).

## Documentation

- [VBA performance](./docs/performance.md) — practical guidance for efficient Excel VBA.

## Workbook

The workbook configured by `workbook` in `config.json` is the host for worksheets, tables, named ranges, and the VBA project. Add or update those workbook objects in Excel. Excel's temporary lock files are ignored by Git.

The included worksheet modules use a `Main` worksheet and a `Settings` worksheet. `Settings` contains `DevTable`, whose first column lists development users, and `PropsTable`, whose first column contains property keys and second column contains values. `MetricObj` reads the `MetricsDB` and `MetricsDBPassword` properties and writes to a `Metrics` table in the configured database. Keep credentials and workbook secrets out of source control.

## Examples

See the [utility workflow examples](./examples/README.md) for complete, independently runnable macros covering app snapping, reports, imports, table refreshes, JSON export, review notes, and contact cleanup. Each example has its own source file, setup details, and expected results.
