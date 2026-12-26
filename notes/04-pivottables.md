# 4. PivotTables

## When to use one

PivotTables are useful for quickly grouping and summarizing a clean, tabular source: sales by region/month, order counts by status, or average handling time by team. They are exploratory summaries; they do not repair bad source data or define an ambiguous business metric for you.

## Prepare the source

- Use one header row with unique, nonblank field names.
- Keep each row at a consistent grain (for example, one row per order line).
- Ensure dates and numbers are real date/number values.
- Remove blank rows and investigate duplicate business keys.
- Convert the range to an Excel Table so newly appended rows are included in the source.

## Build a first summary

1. Select a cell in the Table and choose **Insert > PivotTable**.
2. Place the PivotTable on a new worksheet or a clearly separated report area.
3. Drag `Region` to **Rows**, `OrderDate` to **Columns** (then group by month if appropriate), and `Amount` to **Values**.
4. Open **Value Field Settings** and verify the calculation is **Sum of Amount**, not Count. A numeric field can default to Count when its source contains non-numeric entries; inspect the field and confirm the intended aggregation.
5. Format the values (currency, whole number, or percentage) and label units.
6. Add a filter or slicer only when the audience needs it; test that selections update all intended PivotTables.

Typical field layout:

```text
Rows:     Region or another category
Columns:  Month or status
Values:   Sum of Amount, Count of OrderID, or Average of duration
Filters:  Optional report-level filter
```

## Useful summaries

- Sum of sales or costs
- Count of records or distinct IDs (distinct count requires adding the source to the Data Model)
- Average duration or value
- Percent of grand total
- Running total or difference from a prior period

Choose the aggregation that matches the question. “Average of order amount” is not the same as “total sales divided by number of unique orders” if the source has multiple lines per order.

## Refresh and troubleshoot

Use **PivotTable Analyze > Refresh** after source changes, or **Refresh All** for a workbook with multiple connections. If a new record is missing, verify that the source is the expanding Table and that the row was added inside it. Refreshing does not fix a bad source range, invalid types, or duplicate rows.

Common checks:

- **Count instead of Sum:** inspect the source column for text-formatted numbers or errors.
- **Dates grouped incorrectly:** convert text dates to real dates and refresh.
- **Old labels remain:** inspect source values; PivotTables may retain deleted items in their cache.
- **Totals seem wrong:** check filters, hidden rows (the source may still include them), duplicate records, and the source range.

## Validate before sharing

Compare grand totals with an independent `SUMIFS`/`COUNTIFS` calculation, a source-system control total, or a separately prepared summary. Check the same filter/date scope and confirm that the row count and key uniqueness match expectations. Document the source and last refresh time.

For a guided QA example with a PivotTable exercise and weekly trend, use the [MIT-licensed QA practice workbook](../assets/external-practice/qa-excel-practice.xlsx). Its call-center data is invented; see its [citation and license details](../assets/external-practice/README.md).
