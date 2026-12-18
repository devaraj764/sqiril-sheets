# Sheets for Sqiril Copilot

A spreadsheet editor app for [Sqiril Copilot](https://github.com/devaraj764/SqirilCopilot): open an Excel file in Sqiril, edit it yourself, and watch the Copilot change cells, formulas and sheets live.

## What it will do

**Files:** `.xlsx` and `.xlsm`. `.xls`, `.ods`, `.numbers` and `.csv` open as an editable `.xlsx` copy; the original is never changed.

**Tools for the Copilot** (planned, names may change):

- `sheet_read`: the cells, values and formulas of a range, with stable cell addresses
- `sheet_apply`: a list of operations (set values or formulas, insert or delete rows and columns, format, add or rename sheets) applied as one undoable change
- `sheet_check`: formulas that fail, and cells the change touched

**Your control:**

- Cells the Copilot changed are highlighted, with the old and new value
- **Keep** or **Undo** for each Copilot turn, or for single cells
- Protected ranges and sheets the Copilot may not change, and ranges hidden from the AI

**Built on:** [Univer Sheets](https://github.com/dream-num/univer) (Apache-2.0) for the editor; Sqiril's own patch-saving `.xlsx` code so untouched parts of the file stay byte for byte. Charts and pivot tables are in Univer's paid edition and are not planned at first.

## Who does what

| | This app | [File tools](https://github.com/devaraj764/sqiril-file-tools) |
|---|---|---|
| Job | Editing inside one document, by you and by the Copilot, with a screen | Work on files and folders in the background, no screen |
| Examples | Change cells, add a formula column, sort, filter, format, add a sheet | Find, copy, move, rename, delete; make a new file from a request; convert between formats; PDF pages; pictures; zip |
| Your control | You see each Copilot change, keep it or undo it, and edit by hand | Changes are saved as a copy unless you say otherwise; anything that changes a file asks first |

Editing tools that File tools has today for these files (`xlsx_set_cells`) move here when this app ships.

## Status

Planned. Nothing here is installable yet, and the app is not on Sqiril's apps list.

It needs two things first:

1. **App screens in Sqiril Copilot**, so an app can show its editor in Sqiril's window (in a sandboxed frame) and its tools can act on the open document.
2. **[sqiril-app-sdk](https://github.com/devaraj764/sqiril-app-sdk)**, the shared code every Sqiril app uses: the folder rules, safe saving, a snapshot and undo for every Copilot turn, and the link between the editor screen and the Copilot.

## Licence

MIT, unless a part it is built on needs otherwise; that will be decided before the first release.
