# 7. Automation

## Low-risk automation options

1. Excel Tables
2. Power Query
3. PivotTables
4. Dynamic arrays
5. Macros
6. VBA
7. Office Scripts in supported Microsoft 365 environments

## When to use VBA

Use VBA when an organization needs a reusable macro for tasks such as:

- Formatting a report
- Saving/exporting PDFs
- Refreshing data
- Moving files
- Generating departmental reports

## Macro safety

- Save macro workbooks as `.xlsm`.
- Only enable macros from trusted sources.
- Add control checks and clear status messages.
- Keep a copy of input files.
- Do not delete source files automatically.
- Test macros against a copy of real data.

## Simple VBA refresh pattern

```vba
Sub RefreshAllData()
    ThisWorkbook.RefreshAll
    MsgBox "Workbook data refreshed.", vbInformation
End Sub
```

## Automation testing checklist

- Run on the correct machine and account.
- Check file locations and permissions.
- Test with empty data.
- Test with duplicate keys.
- Test with changed column order.
- Validate totals after automation.
- Verify the output file name and location.
- Add logs or status messages for failures.
