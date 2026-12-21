# simpleSheet

A fast spreadsheet for CSV and XLSX files.

## Open and save

| | Formats |
|---|---|
| **Open** | `.csv`, `.tsv`, `.txt`, `.xlsx` |
| **Save** | `.csv`, `.xlsx` |

Open a file with **Open** (`Ctrl+O`), by dragging it onto the window, or with **Open with**.

### CSV

simpleSheet detects these automatically:

- **Delimiter**: comma, semicolon, tab or `|`.
- **Encoding**: UTF-8, UTF-8 with BOM, UTF-16 or Windows-1252.
- **Decimal separator**: files delimited by `;` use a decimal comma (like Excel in many locales).

Saving as CSV writes **only the active sheet** (you are warned first).

### XLSX

- Reads all sheets, formulas, number/date/percent formats and column widths.
- On save, only the cells you changed are rewritten, so styles, charts and other content are kept.
- Very large files (hundreds of thousands of rows) open in seconds; only visible cells are drawn.

## Editing cells

- Type to replace a cell, or press `F2` / double-click to edit its content.
- You can also edit in the **formula bar** (starts with `=` for formulas).
- The **name box** (left of the formula bar) shows the active cell. Type an address such as `B12` and press `Enter` to jump there.
- Click **Sheet** (+) in the toolbar to add a sheet; switch sheets with the tabs.
- Double-click a column border to fit the column to its content.

## Formulas

Operators: `+ - * / ^ & %` and comparisons (`= <> < > <= >=`).

References: `A1`, `$A$1`, `A1:B5`, `A:A`, `Sheet2!A1`, `'My sheet'!A1`.
Arguments can be separated with `,` or `;`.

| Category | Functions |
|---|---|
| Math | `SUM` `PRODUCT` `ROUND` `ROUNDUP` `ROUNDDOWN` `INT` `ABS` `SQRT` `POWER` `MOD` `PI` |
| Statistics | `AVERAGE` `MIN` `MAX` `COUNT` `COUNTA` `COUNTBLANK` |
| Logic | `IF` `IFERROR` `IFNA` `AND` `OR` `NOT` |
| Text | `CONCAT` `CONCATENATE` `LEN` `UPPER` `LOWER` `TRIM` `LEFT` `RIGHT` `MID` `VALUE` |
| Conditional | `SUMIF` `COUNTIF` `AVERAGEIF` |
| Lookup | `VLOOKUP` `MATCH` `INDEX` |

If an XLSX uses an unsupported function, the value stored in the file is shown instead.

## Sort

Click **Sort** and choose **Ascending** or **Descending**. Rows are sorted by the column of the active cell.
Keep **The first row is a header** checked to leave the header row in place.

## Find

Use the search box or `Ctrl+F`.

## Copy and paste

Works with Excel and other apps (tab-separated text).

## Status bar

Select cells to see their **sum**, **average** and **count**.

## Keyboard shortcuts

| Shortcut | Action |
|---|---|
| `Ctrl+N` / `Ctrl+O` / `Ctrl+S` / `Ctrl+Shift+S` | New / Open / Save / Save as |
| `Ctrl+Z` / `Ctrl+Y` | Undo / Redo |
| `Ctrl+C` / `Ctrl+X` / `Ctrl+V` | Copy / Cut / Paste |
| `Ctrl+F` | Find |
| `F2` or double-click | Edit cell |
| `Enter` / `Tab` (`Shift` = reverse) | Confirm and move |
| `Alt+Enter` | New line inside a cell |
| `Esc` | Cancel editing |
| `Delete` | Clear selection |
| `Ctrl+Arrows` | Jump to the edge of the data |
| `Shift+Arrows` / `Shift+Click` | Extend selection |
| `Ctrl+Home` / `Ctrl+End` | Go to A1 / last cell with data |
| `Ctrl+A` | Select all |

## Known limitations

- Saving as CSV only saves the active sheet.
- Sorting does not adjust formula references.
- No filters, cell formatting (colors, bold) or formula autocomplete yet.
