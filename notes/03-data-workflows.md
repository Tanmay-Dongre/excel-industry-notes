# 3. Data Workflows

## Start with a Table

Select a rectangular range and use `Ctrl+T` (Windows), then confirm that the first row contains headers. Give the Table a meaningful name in **Table Design > Table Name**, such as `Orders`.

Tables expand as records are added, copy calculated-column formulas, and provide structured references such as `=SUM(Orders[Amount])`. Keep one record per row, one field per column, unique headers, and no merged cells or subtotal rows inside the Table.

## A repeatable cleaning workflow

1. **Preserve the source.** Keep the delivered file or raw worksheet unchanged; record its owner, date, and expected grain (for example, one row per order line).
2. **Profile the fields.** Check row count, blank required fields, duplicates in the business key, distinct categories, date range, and numeric min/max.
3. **Normalize carefully.** Standardize whitespace, data types, dates, and category spelling. Confirm assumptions with the business owner.
4. **Handle exceptions visibly.** Keep an exceptions list or flag; do not quietly convert invalid values to blanks.
5. **Validate the output.** Compare row counts, totals, unique keys, and date ranges with the source or a trusted control total.
6. **Document the steps.** Note changes, excluded records, assumptions, and refresh date.

## Sorting and filtering

Sorting changes the displayed row order; filtering hides rows but does not delete them. Use the Table header controls so the entire record stays together. Before sorting, confirm the full Table is selected and that each row is a complete record. To clear a filter, use **Data > Clear** or the filter menu.

To see only open East-region orders, filter `Status` to `Open` and `Region` to `East`. A visible-row total can use `SUBTOTAL`, for example `=SUBTOTAL(109,Orders[Amount])`; function number `109` sums while ignoring manually hidden rows as well as filtered rows.

## Data validation

Use **Data > Data Validation** to guide data entry, not as a substitute for checking imported data. Useful rules include:

- List of approved statuses, ideally sourced from a small lookup list.
- Whole number or decimal limits with an explicit inclusive/exclusive rule.
- Date ranges for the reporting period.
- Input prompts and clear error messages.

Validation rules can be bypassed by paste/import operations. Recheck the data after importing. To flag a nonblank duplicate ID in `A2`, a helper formula can use `=AND(A2<>"",COUNTIF($A:$A,A2)>1)`; confirm the correct key and adjust the range to match the data.

## Conditional formatting

Use it to direct attention to overdue dates, duplicate keys, exceptions, or threshold breaches. State the rule in words first (for example, “due date is before today and status is not Closed”), apply it to the correct rows, and test both a matching and non-matching example. Do not rely on color alone; include text or an icon/label for accessibility.

## Removing duplicates

`Data > Remove Duplicates` permanently removes rows from the selected range. Before using it:

1. Define the business key (one column may not uniquely identify a record).
2. Keep an unchanged source copy.
3. Select the key columns deliberately and note how many rows Excel removes.
4. Compare the resulting keys and totals with the expected result.

If repeated rows may represent legitimate repeated transactions, investigate them rather than deleting them.

## Formula-based cleaning: use with care

```excel
=TRIM(SUBSTITUTE(A2,CHAR(160)," "))
```

Replaces common nonbreaking spaces and trims ordinary spaces. It does not normalize every Unicode whitespace character.

```excel
=VALUE(A2)
```

Converts numeric text when it follows the current locale's number format. If the source is inconsistent, flag conversion errors for review rather than replacing every error with an empty string.

`=TEXT(A2,"yyyy-mm-dd")` creates formatted **text**, not a date value. Keep the underlying date value and apply a cell number format when you only need a display format. For recurring imports and transformations, prefer Power Query so steps can be refreshed and audited.

## Practice workbooks

Try the [text-cleaning exercise](../assets/external-practice/Exercise_05_Text_Cleaning.xlsx) and [duplicate-audit exercise](../assets/external-practice/Exercise_09_Deduplication.xlsx). Both are third-party MIT-licensed workbooks; see the [source and license notices](../assets/external-practice/README.md). The exercises use fictional practice data.
