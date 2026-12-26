# Excel Interview Preparation

Use these as answer frameworks, not scripts to memorize. Strong answers state assumptions, explain tradeoffs, and describe how the result would be checked.

## Core questions and answer points

1. **How do `VLOOKUP`, `INDEX/MATCH`, and `XLOOKUP` differ?**
   `VLOOKUP` searches the first column of a range and returns a column to its right; its column number can break when the layout changes. `INDEX/MATCH` separates lookup and return ranges and can look left, but takes more setup. `XLOOKUP` separates those ranges, defaults to exact matching, supports a not-found result, and can search in either direction. Check version compatibility and duplicate-key behavior.

2. **When do you use `COUNT`, `COUNTA`, `COUNTIF`, and `COUNTIFS`?**
   `COUNT` counts numeric cells; `COUNTA` counts nonempty cells; `COUNTIF` counts matches to one criterion; `COUNTIFS` applies multiple criteria (AND). Choose a required field to count records and check whether blanks or text-formatted numbers affect the result.

3. **What are relative, absolute, and mixed references?**
   Relative references adjust when copied (`A2`); absolute references remain fixed (`$A$2`); mixed references fix only a row or column (`A$2`, `$A2`). Use them based on what should move when copying the formula.

4. **How do you remove duplicates safely?**
   First define the business key and expected grain. Preserve the source, count duplicates by that key, inspect examples, then deduplicate only if repeats are invalid. Reconcile row counts and totals afterward.

5. **When is a PivotTable a good choice?**
   For quick interactive grouping and aggregation of clean tabular data. Check the Values aggregation (Sum vs Count), source range, filters, and refresh. Use formulas/Power Query/Data Model when the requirement needs reproducible transformation, complex logic, or distinct counts.

6. **How are sorting and filtering different?**
   Sorting changes row order; filtering hides records without deleting them. Select the full Table so fields stay with each record, and clear filters before drawing conclusions about the full dataset.

7. **How do you protect formulas?**
   Decide which cells users may edit, unlock those cells, leave formula cells locked, then protect the sheet with only necessary permissions. Test normal entry, filtering, refresh, and copy/paste as the intended user. Sheet protection is not encryption or a security boundary for sensitive data.

8. **How would you build an executive dashboard?**
   Start with decisions and defined KPIs, select a date scope and target, build a validated summary layer, and choose charts that answer likely questions. Label units, filters, source, and refresh time; test metric reconciliation and usability.

9. **How do you investigate `#N/A`, `#REF!`, or `#VALUE!`?**
   Trace the inputs and key types first. For `#N/A`, inspect lookup keys, spaces, and match mode; for `#REF!`, inspect deleted/moved references; for `#VALUE!`, inspect types and function arguments. Fix the cause before deciding whether a meaningful fallback is appropriate.

10. **How does Power Query differ from manual cleaning?**
    Manual edits are quick but hard to repeat and audit. Power Query records transformation steps and can refresh them, but the query still needs validation for changed schemas, errors, join cardinality, and source access.

## Scenario practice with answer frameworks

### Inconsistent state names and missing sales codes

Profile the raw values and preserve the original. Confirm the canonical state list and code mapping with the data owner, normalize text, join to a lookup table, and keep unmatched values in an exception list. Reconcile record counts and sales totals before producing the report.

### PivotTable misses new rows

Check whether the source is a fixed range or an expanding Excel Table and confirm the new rows are inside the source. Update the source if needed and refresh. Prevent recurrence by basing the PivotTable on a Table and setting an explicit refresh process; verify the total after refresh.

### Formula fails after a new month is added

Check whether the formula references a fixed range, whether formulas filled down, and whether the new month uses consistent headers/types. Prefer Table structured references or a refreshable query/source range. Test the next month and compare row counts and totals.

### Report is due every Monday before 9 AM

Confirm source arrival time, owner, access, timezone, and the actual refresh environment before promising a schedule. Automate import/transform where appropriate, define failure alerts and a backup/manual route, and validate row counts/totals before distribution. Excel desktop “refresh on open” alone does not guarantee a scheduled cloud refresh.

### Dashboard sales total is wrong

Trace from the displayed KPI back through filters, date boundaries, PivotTable/query source, and the row-level amount. Check duplicate/missing records, refunds/voids, text numbers, and whether order lines were confused with unique orders. Recalculate independently on the same scope and document the cause and correction.

## Answer structure and self-check

1. Restate the business question and expected output.
2. State source grain, key fields, date scope, and data-quality risks.
3. Explain the workflow and why the chosen Excel feature fits.
4. Describe assumptions, exclusions, and failure handling.
5. Explain a reconciliation or test that would catch a wrong result.
6. Summarize the handoff, refresh process, and limitations.

An interviewer should be able to follow the answer, identify the metric definition, and understand how you know the output is correct.
