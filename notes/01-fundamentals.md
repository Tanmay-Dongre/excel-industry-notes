# 1. Excel Fundamentals

## Workbook structure

- **Workbook:** an Excel file, commonly `.xlsx` (no macros) or `.xlsm` (macros).
- **Worksheet:** a tab in a workbook.
- **Cell:** one value, formula, or reference, identified by a column letter and row number such as `B4`.
- **Range:** one or more cells such as `A1:D20`.
- **Excel Table:** a named, expanding data range with headers, filters, and structured references.

For analysis, keep one record per row and one field per column. Put a single header row at the top; avoid merged cells, blank separator rows, and subtotals inside a source-data table.

## Useful Windows shortcuts

These are common Windows desktop shortcuts; Mac and web shortcuts can differ.

| Task | Shortcut |
|---|---|
| Copy / paste | `Ctrl+C` / `Ctrl+V` |
| Undo / redo | `Ctrl+Z` / `Ctrl+Y` |
| Fill down | `Ctrl+D` |
| Select to edge of data region | `Ctrl+Shift+Arrow` |
| Go To | `Ctrl+G` or `F5` |
| Create a Table | `Ctrl+T` |
| AutoSum | `Alt+=` |
| Find | `Ctrl+F` |
| Toggle filters | `Ctrl+Shift+L` |
| Format Cells | `Ctrl+1` |
| Flash Fill | `Ctrl+E` |

Use the Name Box to the left of the formula bar to jump to a cell or named range. There is no need to memorize a shortcut for it.

## Cell references

When copied, a **relative** reference changes position (`A2` can become `A3`). An **absolute** reference stays fixed (`$A$2`). A **mixed** reference fixes only the row (`A$2`) or column (`$A2`). Press `F4` while editing a reference on Windows to cycle through these forms.

Example: in `=B2*$F$1`, copying down changes `B2` to `B3`, while `$F$1` remains the fixed tax rate.

In a Table, a structured reference such as `=[@Units]*[@UnitPrice]` refers to fields in the current row. A column reference such as `Sales[Amount]` refers to the full table column and expands as rows are added.

## Build a reliable workbook

1. Keep an untouched copy of the source file and record its source and received date.
2. Convert a consistent rectangular source range to a Table (`Ctrl+T`) and confirm **My table has headers**.
3. Use clear field names, consistent types, and one unit/currency per column.
4. Separate source data, transformations/calculations, summaries, and presentation.
5. Put assumptions (such as a target or threshold) in labeled cells rather than hiding them inside formulas.
6. Save a working copy before structural edits; use `.xlsx` unless macros are required.
7. Reconcile important totals before sharing and document refresh date and known limitations.

## First-pass data checks

- Required IDs are not blank; IDs that should be unique are actually unique.
- Dates are real dates, not mixed text and date serials.
- Numeric fields are numeric; zeros, blanks, and missing values have distinct meanings.
- Categories use a controlled spelling and casing.
- Duplicate rows are investigated using the business key, not deleted by guesswork.
- Outliers and invalid values are reviewed with the data owner before exclusion.

## Suggested worksheet layout

```text
01_Raw_Data       Original imported data; do not overwrite
02_Clean_Data     Reproducible, documented cleaning steps
03_Calculations   Business rules and derived measures
04_Summary        PivotTables or formula-based outputs
05_Dashboard      Decision-focused presentation
06_Control_Checks Reconciliation and exception counts
```

This is a naming convention, not a requirement to create six sheets in every file.

## Common formula errors

| Error | Typical cause | First check |
|---|---|---|
| `#DIV/0!` | Dividing by zero or a blank denominator | Define the correct zero-denominator result |
| `#N/A` | Lookup value has no match | Check key values, spaces, types, and reference range |
| `#VALUE!` | Incompatible value type or invalid argument | Check text-versus-number and date inputs |
| `#REF!` | Formula points to a deleted or invalid reference | Repair the source reference; do not hide the error blindly |
| `#NAME?` | Misspelled function/name or unsupported function | Check spelling, defined names, and Excel version |
| `#SPILL!` | Cells block a dynamic-array result | Clear the spill range or move the formula |
| `#NUM!` | Invalid numeric operation or out-of-range value | Check inputs and function limits |
| `#CALC!` | Dynamic-array calculation has no valid result | Check array dimensions and empty-result handling |

An error is a diagnostic signal. Use `IFERROR` or `IFNA` only when the fallback has a deliberate business meaning and does not conceal data-quality problems.
