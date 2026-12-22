# Sheets for Sqiril Copilot

A spreadsheet editor app for [Sqiril Copilot](https://github.com/devaraj764/SqirilCopilot): open an Excel file in Sqiril, edit it yourself, and watch the Copilot change cells, formulas and sheets live.

## What it does

**Files:** `.xlsx` and `.xlsm`. (`.xls`, `.ods`, `.numbers` and `.csv` are not opened here yet: File tools reads them.)

**Tools for the Copilot** (10; the first five are the ones it uses):

- `sheet_read`: the cells, values and formulas of a sheet or a range (`Sheet!A1: shown value   = formula`)
- `sheet_analyze`: analyse a sheet without changing it: a profile of each column, a total by group, the biggest rows, or how two columns move together
- `sheet_clean`: find stray spaces, numbers stored as text and inconsistent spellings, and propose the fixes (nothing is changed until `sheet_apply` writes them)
- `sheet_sheets`: add, rename, move or delete a sheet; formulas that name it follow
- `sheet_structure`: insert or delete rows and columns; every formula, merge, width, chart and name that pointed at the moved cells follows
- `sheet_sort`: sort a range by one or more columns
- `sheet_copy`: copy or move a block of cells; copied formulas keep their relative references right
- `sheet_find`, `sheet_replace`: find text, and replace it
- `sheet_format`: bold, colours, fills, number formats, borders, alignment and merged cells
- `sheet_freeze`: freeze the top rows and left columns
- `sheet_chart`: add a real Excel chart (column, bar, line, pie or scatter) from a range; it opens in Excel too, and the change can be undone
- `sheet_apply`: set cells (numbers, text, formulas, or clear); the file is changed in place, patched so everything else in it stays byte for byte, and cells keep their look
- `sheet_changes`: the Copilot's changes you have not kept or undone, with each cell's value before and after
- `sheet_undo`, `sheet_keep`: undo or accept one change
- For the screen: `sheets_list`, `sheet_load`, `sheet_version`, `sheet_save_edits`, `sheet_save_layout`

**Your control:**

- The file list is a small explorer: search by name or folder, a chip for each folder, sort by recent, name or size, and Enter opens the first match. Files in Sqiril's own folders show without the id Sqiril puts in front of their names.
- Open a file from Sqiril's Apps page (Open) and edit it by hand: typing, formulas, formatting and the rest of Univer's editor. Your cell edits are saved a second after you stop, and so are column widths and row heights you set by dragging a header border.
- When the Copilot changes the file, the screen notices within a couple of seconds, reloads, **highlights the cells it changed** and lists them with the old and new value; **Keep** or **Undo** each change. Undo refuses (and offers "Undo anyway") if you edited the file after that change.
- The old versions live in a "Sqiril undo" folder at the top of the folder you allowed: the last 20 changes, at most 500 MB.

**Not yet:** inserting or deleting rows and columns, new sheets, and formatting changes by the Copilot (it sets cell values and formulas); only values, formulas, column widths and row heights are written back (formatting you apply in the editor, such as bold or colours, is not saved to the file yet); protected ranges and ranges hidden from the AI; pivot tables and pictures are kept in the file but not shown (simple charts are drawn under the grid). Sheets larger than about 25,000 filled cells show only part, and files whose data is over 1.9 MB cannot be opened in the editor.

**Built on:** [Univer Sheets](https://github.com/dream-num/univer) (Apache-2.0) for the editor; the shared code in `src/sdk/` (the folder rules, saving with undo, the tool server and the link to Sqiril's window), copied in from [sqiril-app-template](https://github.com/devaraj764/sqiril-app-template).

## Who does what

| | This app | [File tools](https://github.com/devaraj764/sqiril-file-tools) |
|---|---|---|
| Job | Editing inside one document, by you and by the Copilot, with a screen | Work on files and folders in the background, no screen |
| Examples | Change cells, add a formula column, sort, filter, format, add a sheet | Find, copy, move, rename, delete; make a new file from a request; convert between formats; PDF pages; pictures; zip |
| Your control | You see each Copilot change, keep it or undo it, and edit by hand | Changes are saved as a copy unless you say otherwise; anything that changes a file asks first |

Editing tools that File tools has today for these files (`xlsx_set_cells`) move here when this app ships.

## Status

Built and tested locally; **not published**, and not on Sqiril's apps list.

- `npm run build` makes `dist/` and `release/sheets-0.1.0.zip` (about 2.7 MB zipped, 11 MB unpacked, 7 files).
- The screen is React built from shadcn/ui components (preset nova, the same as Sqiril's panel: `components.json`, `ui-src/components/ui`), styled by Tailwind (`ui-src/styles.css`) and drawing charts with shadcn's chart component (Recharts). Each chart in the file is a tab beside the grid. The Copilot's changes panel opens only when you press its button. `npm run build` bundles it all into the one script the sandboxed frame allows.
- `npm test`: the tools and the converter. `npm run e2e`: the real Sqiril core and panel with this app in headless Chrome (needs a Sqiril checkout and Chrome).
- It needs a Sqiril that has app screens (after v0.1.0-beta.3). Sqiril's `minSqirilVersion` check ignores pre-release tags, so `app.json` says `0.1.0-beta.4` for the record.
- The shared code is copied into `src/sdk/`, so this repo builds on its own (CI and the release workflow are in `.github/workflows/`; a version tag builds, tests and publishes it).
- Before publishing: registering the app on the Sqiril site (a maker's repos are allowed to publish there) and a tag `v0.1.0`.
