# 5. Power Query

## Purpose

Power Query automates repeatable data import and cleaning. A query should transform raw data once and refresh it later without repeating manual steps.

## Typical workflow

```text
Source → Filter → Clean → Merge/Append → Load
```

## Common tasks

- Import CSV, Excel, and database data
- Append monthly files
- Remove blank rows
- Change data types
- Split or merge columns
- Replace values
- Fill down
- Remove duplicates
- Merge lookup tables
- Create calendar tables
- Load only the final result

## Open Power Query

Use **Data > Get Data** for external sources or **Data > Get & Transform > From Table/Range** for an existing table.

## Query design rules

1. Keep a separate step for each transformation.
2. Give queries and steps descriptive names.
3. Filter early to reduce processing.
4. Set data types immediately after cleaning.
5. Disable load for intermediate helper queries.
6. Do not rely on sorting unless the business process requires it.
7. Refresh queries before sending reports.

## Merge vs append

- **Append:** stack rows with compatible columns.
- **Merge:** add columns using a matching key.

## Refresh controls

For recurring reports:

- Refresh on file open
- Refresh on a defined schedule when using a supported environment
- Check source paths and permissions
- Add a refresh check for record counts
