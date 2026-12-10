# Agent instructions

## Project model

The `excel_file` and `vba_folder` entries in `config.json` identify the workbook and its exported VBA source. Treat the configured source directory as the canonical text source; the workbook and exported files are two representations of the same VBA project that must be kept synchronized. Use these configuration values rather than assuming fixed names or locations.

## Workflow

- For VBA work, follow the [VBA development skill](./.agents/skills/vba-development/SKILL.md) for source structure, coding practices, synchronization, and validation.
- For Markdown work, follow the [Markdown formatting skill](./.agents/skills/markdown-formatting/SKILL.md).
- Make VBA changes in the directory configured by `vba_folder`. The user synchronizes them with the workbook configured by `excel_file` through XVBA; do not claim that synchronization was performed by the agent.
- Follow the skill's validation checklist. Do not add or run tests unless the user requests them. State any synchronization or Excel validation that remains for the user.
- Keep changes focused. Do not silently fix unrelated or pre-existing behavior; report suspected issues separately unless asked to fix them.
- Do not add credentials or workbook secrets to source control.
