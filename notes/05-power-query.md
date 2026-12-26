# 5. Power Query

## What it is for

Power Query (Get & Transform) records import and transformation steps so recurring data can be cleaned and reshaped with **Refresh**, instead of repeating manual edits. It is not a replacement for defining business rules or checking the output.

## A reliable query workflow

```text
Connect → Inspect → Transform → Validate → Load → Refresh and reconcile
```

1. Choose **Data > Get Data** for an external source or **From Table/Range** for an Excel Table.
2. Inspect sample rows, headers, nulls, and inferred data types before transforming.
3. Give the query and important steps descriptive names; keep the original source query unchanged when practical.
4. Remove irrelevant columns/rows, standardize text, split/merge fields, and set explicit data types. For ambiguous dates/numbers, use the correct locale.
5. Merge or append only after validating keys and schemas.
6. Load the final result to a worksheet or Data Model. Disable load for helper/staging queries when appropriate.
7. Refresh from the original source and compare row counts, key counts, totals, and exceptions with a control.

## Append vs. merge

- **Append** stacks rows from tables with compatible columns, such as monthly files. Confirm that column names and types align; appended sources with different schemas can create unexpected null columns.
- **Merge** joins columns from two tables on one or more keys. Confirm the key's uniqueness and expected match rate first. A one-to-many or many-to-many match can multiply rows and inflate totals.

After a merge, inspect unmatched keys and compare row counts before and after the join.

## Combining monthly files

Use **Get Data > From File > From Folder** when files share a stable schema. Keep only the intended files in the folder, exclude temporary/backup files, and verify that each file has the same header row and meaning for each field. Test with a newly added month and with an empty/malformed file before relying on refresh.

## Query design and operations

- Prefer explicit, reviewable steps over one opaque transformation.
- Filter early when it is safe to do so; do not filter away records needed for reconciliation.
- Avoid relying on row order unless you explicitly sort for a business requirement.
- Keep credentials and sensitive data in approved sources; do not embed passwords in query text.
- Record the source path, refresh owner, and expected refresh frequency.
- Source paths, gateway availability, credentials, connector support, and refresh scheduling vary by Excel version and Microsoft 365 environment. “Refresh on open” is not a universal scheduled-refresh service.

## Troubleshooting and checks

If refresh fails, inspect the first failing step, source path/permissions, changed column names, data-type conversion errors, and credentials. Do not replace every error with null just to make the query load. Keep an exceptions query or error count where invalid records need follow-up.

Before sharing: refresh from the intended source, check output row count and key uniqueness, reconcile important totals, and state the refresh date/time and any excluded records.
