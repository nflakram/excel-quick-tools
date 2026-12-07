# Excel Quick Tools

A tiny VBA module with handy macros for cleaning up data in Microsoft Excel.

## Macros

| Macro | What it does |
|---|---|
| `TrimSpaces` | Removes extra spaces from text |
| `ToUpperCase` | Converts text to UPPER CASE |
| `ToLowerCase` | Converts text to lower case |
| `ToProperCase` | Converts text to Proper Case |
| `FormulasToValues` | Replaces formulas with their results |
| `UnhideAllSheets` | Unhides every sheet in the workbook |
| `HighlightDuplicates` | Highlights duplicate values in yellow |

## How to use

1. Download `QuickTools.bas`.
2. In Excel press **Alt + F11** to open the VBA editor.
3. Go to **File → Import File…** and pick `QuickTools.bas`.
4. Back in Excel, select some cells, press **Alt + F8**, choose a macro and click **Run**.

> Tip: macros can't be undone with Ctrl+Z, so save first.
> To keep the macros, save your workbook as `.xlsm`.

## License

MIT
