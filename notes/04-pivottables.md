# 4. PivotTables

## When to use a PivotTable

- Summarize large data quickly
- Compare categories
- Calculate totals and percentages
- Explore dimensions interactively
- Create reusable management reports

## Standard layout

```text
Rows:     Category or dimension
Columns:  Time period or status
Values:   Sum/Count/Average of measure
Filters:  Region or department
```

## PivotTable workflow

1. Convert source data to an Excel table.
2. Create the PivotTable from the table.
3. Add fields to Rows, Columns, Values, and Filters.
4. Change Value Field Settings for the correct calculation.
5. Format numbers consistently.
6. Add a refresh command or VBA/Power Query refresh step.

## Useful calculations

- Sum of sales
- Count of orders
- Average handling time
- `% of Grand Total`
- `% of Column Total`
- Running total
- Year-over-year difference

## Recommended practices

- Use descriptive field names.
- Remove subtotals when a flat summary is easier to read.
- Use a pivot cache for the source and refresh after source changes.
- Keep source data in a separate worksheet.
- Avoid manually typing totals that the PivotTable creates.

## Pivot validation

Compare the PivotTable total with:

- A direct `SUMIFS` formula
- A table total
- A database or source-system report
- A check for duplicated source records
