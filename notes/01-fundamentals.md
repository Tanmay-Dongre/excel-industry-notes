# 1. Excel Fundamentals

## Workbook structure

- **Workbook:** the `.xlsx` file
- **Worksheet:** a tab inside the workbook
- **Table:** a structured range with headers and filtering
- **Cell:** a single value, formula, or reference
- **Range:** one or more cells

## Important shortcuts

| Task | Windows |
|---|---|
| Fill down | Ctrl+D |
| Copy | Ctrl+C |
| Paste | Ctrl+V |
| Select data region | Ctrl+Shift+Arrow |
| Go to | Ctrl+G / F5 |
| New table | Ctrl+T |
| Name box | Ctrl+L? |
| Autosum | Alt+= |
| Remove border? | No |
| Find | Ctrl+F |
| Filter | Ctrl+Shift+L |
| Format cells | Ctrl+1 |
| Flash fill | Ctrl+E |

## Best practices

1. Convert raw ranges to Excel tables.
2. Keep one value per column and one record per row.
3. Do not merge cells in data tables.
4. Use consistent date, number, and text formats.
5. Separate raw data, calculations, and presentation sheets.
6. Avoid hard-coding values inside formulas.
7. Use named ranges or table references for important constants.
8. Save a backup before major structural changes.

## Data cleaning checks

- Blank or duplicate records
- Extra spaces
- Inconsistent capitalization
- Wrong data types
- Mixed date formats
- Invalid values
- Outliers
- Inconsistent categories

## Recommended workbook layout

```text
01_Raw_Data
02_Clean_Data
03_Calculations
04_Pivot_Summary
05_Dashboard
06_Control_Checks
```

## Error types

| Error | Meaning |
|---|---|
| `#DIV/0!` | Division by zero |
| `#N/A` | Value not found |
| `#VALUE!` | Wrong value type |
| `#REF!` | Invalid reference |
| `#NAME?` | Unknown name or formula |
| `#SPILL!` | Dynamic array cannot spill |
| `#NUM!` | Invalid numeric operation |
