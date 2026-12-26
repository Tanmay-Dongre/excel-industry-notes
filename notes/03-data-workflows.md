# 3. Data Workflows

## Excel Tables

Create a table with `Ctrl+T`, then use:

- Unique, descriptive headers
- Consistent data types
- Filters
- Structured formulas
- Table styles for presentation
- One table per worksheet for clean analysis

## Sorting and filtering

Sorting changes row order. Filtering hides rows but does not remove records.

Before filtering:

- Remove completely blank rows.
- Check for leading/trailing spaces.
- Freeze the header row.
- Apply filters to the full table.

## Data validation

Use **Data > Data Validation** to:

- Restrict entries to lists
- Limit numeric ranges
- Require dates
- Prevent duplicates
- Provide input prompts
- Define clear invalid-entry messages

## Conditional formatting

Use conditional formatting for:

- Overdue items
- Duplicate values
- Above/below-threshold values
- Color scales
- Status categories
- Formula-based highlight rules

## Remove duplicates

Use `Data > Remove Duplicates` only after:

1. Defining what makes a record duplicate
2. Selecting all relevant key columns
3. Keeping a copy of the raw source

## Data cleaning with formulas

```excel
=TRIM(CLEAN(SUBSTITUTE(A2,CHAR(160)," ")))
=IFERROR(VALUE(A2),"")
=TEXT(A2,"yyyy-mm-dd")
```

Prefer Power Query for repeatable cleaning and recurring source files.
