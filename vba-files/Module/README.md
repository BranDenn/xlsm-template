# Module

Standard modules contain shared helpers and worksheet-specific workflows.

## Utilities

`U_File` uses Windows APIs to resolve paths for folder creation and file searches.

| File | Purpose |
| --- | --- |
| [U_App.bas](./Utilities/U_App.bas) | Opens applications and files; closes matching applications. |
| [U_Array.bas](./Utilities/U_Array.bas) | Validates, searches, transforms, and filters arrays. |
| [U_Clipboard.bas](./Utilities/U_Clipboard.bas) | Reads and writes plain text on the Windows clipboard. |
| [U_Data.bas](./Utilities/U_Data.bas) | Reads workbook data and writes arrays to worksheet ranges. |
| [U_Dict.bas](./Utilities/U_Dict.bas) | Converts dictionaries and table data to dictionaries or JSON. |
| [U_Error.bas](./Utilities/U_Error.bas) | Displays and raises standardized VBA errors. |
| [U_File.bas](./Utilities/U_File.bas) | Manipulates paths, creates folders, and finds files. |
| [U_Filter.bas](./Utilities/U_Filter.bas) | Evaluates text, number, and date criteria. |
| [U_Keyboard.bas](./Utilities/U_Keyboard.bas) | Sends keyboard input and pastes text through Windows APIs. |
| [U_Mouse.bas](./Utilities/U_Mouse.bas) | Moves the cursor and clicks through Windows APIs. |
| [U_Range.bas](./Utilities/U_Range.bas) | Compares, validates, and extracts worksheet ranges. |
| [U_Sheet.bas](./Utilities/U_Sheet.bas) | Accesses workbooks, worksheets, and workbook objects. |
| [U_Style.bas](./Utilities/U_Style.bas) | Applies borders and header formatting to worksheet ranges. |
| [U_Table.bas](./Utilities/U_Table.bas) | Resizes, clears, looks up columns in, and converts Excel tables. |
| [U_Time.bas](./Utilities/U_Time.bas) | Measures elapsed time, waits in milliseconds, and formats durations and timestamps. |
| [U_Window.bas](./Utilities/U_Window.bas) | Finds, waits for, activates, minimizes, maximizes, restores, resizes, moves, snaps, and closes application windows. |

## Worksheets

These are standard modules for sheet-specific accessors and workflows. They are separate from the [document modules](../Document/README.md) attached to workbook and worksheet objects.

| File | Purpose |
| --- | --- |
| [S_Main.bas](./Worksheets/S_Main.bas) | Accesses the Main worksheet and runs the primary workflow. |
| [S_Settings.bas](./Worksheets/S_Settings.bas) | Accesses Settings tables and configuration values. |
