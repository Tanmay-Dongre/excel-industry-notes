# 7. Automation

## Choose the simplest reliable tool

| Need | Starting point |
|---|---|
| Formulas should expand with new rows | Excel Table |
| Repeatable import/clean/reshape | Power Query |
| Interactive grouped summary | PivotTable |
| Derived list or report that recalculates | Dynamic-array formulas (compatible Excel required) |
| Repetitive task in desktop Excel with local workbook interaction | VBA, if approved |
| Cloud workflow in a supported Microsoft 365 environment | Office Scripts / Power Automate, if approved |

Prefer built-in features over code when they meet the requirement. Confirm the audience's Excel platform, permissions, and refresh environment before choosing an automation.

## Design a safe process

1. Define the input, expected schema, output, owner, and what counts as success.
2. Preserve original inputs and write outputs to a controlled location.
3. Validate required columns, types, row counts, and key uniqueness before processing.
4. Make the process repeatable and safe to rerun; avoid duplicate exports or accidental overwrites.
5. Report failures clearly and retain enough information to diagnose them.
6. Reconcile output counts/totals and record the completion time.

## VBA and macros

Use VBA only when the workbook needs an approved desktop-specific action, such as formatting a report or exporting a PDF. Save macro workbooks as `.xlsm`; only enable code from trusted sources. Keep a backup, test on copies, avoid deleting source files, and request only the access the macro needs.

`RefreshAll` can start asynchronous connections. Showing “refreshed” immediately afterward can falsely report success. This example waits for pending asynchronous queries before displaying a completion message; behavior still depends on the connection type, so test it with the actual workbook:

```vba
Sub RefreshAllData()
    On Error GoTo RefreshFailed

    ThisWorkbook.RefreshAll
    Application.CalculateUntilAsyncQueriesDone
    MsgBox "Refresh requests completed. Validate the output before sharing.", vbInformation
    Exit Sub

RefreshFailed:
    MsgBox "Refresh did not complete: " & Err.Description, vbExclamation
End Sub
```

For data connections that do not honor this wait method, use the connector's documented completion mechanism rather than treating the message as proof of a successful refresh.

## Test checklist

- Correct user, machine, workbook version, source paths, and permissions
- Empty input, malformed input, missing columns, duplicates, and changed column order
- Repeated runs and interrupted runs
- Refresh errors and output-file naming/location
- Totals, record counts, and exception handling
- A user can understand the status and recover without losing source data
