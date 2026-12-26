# Excel Interview Preparation

Use these answers as a structure, not a script. Strong answers identify the grain, define the metric, explain the Excel choice, show a reconciliation, and mention failure handling.

## Canonical practice prompt

When an interviewer gives you the Sales and Products tables, use these checks:

| Question | Formula | Result |
|---|---|---:|
| Total revenue | `=SUM(Sales[Amount])` | $2,185 |
| East revenue | `=SUMIF(Sales[Region],"East",Sales[Amount])` | $940 |
| East + Paid | `=SUMIFS(Sales[Amount],Sales[Region],"East",Sales[Status],"Paid")` | $720 |
| Open orders | `=COUNTIF(Sales[Status],"Open")` | 3 |
| P-101 category | `=XLOOKUP(E2,Products[ProductID],Products[Category],"Unmapped")` | Lighting |

---

## 1. Excel fundamentals

### 1. What is the difference between a workbook and a worksheet?

Answer: A workbook is the `.xlsx` or `.xlsm` file. A worksheet is a tab inside it. For an analyst report, separate source, calculations, summaries, presentation, and checks rather than mixing everything onto one sheet.

### 2. What is the difference between a formula and a value?

Answer: A value is stored directly. A formula begins with `=` and recalculates from referenced cells. In a handoff, lock formula cells and leave input assumptions editable.

### 3. What are relative, absolute, and mixed references?

Answer: `A2` moves when copied. `$A$2` stays fixed. `A$2` fixes the row and `$A2` fixes the column. `=[@Units]*[@UnitPrice]` is preferable inside a Table because it follows the Table row and explains the calculation.

### 4. When should you use a named range or a Table name?

Answer: Use named ranges for assumptions, such as a tax rate or reporting period, and Table names for expandable rectangular datasets. Tables reduce broken ranges and make formulas easier to understand.

### 5. What does Excel store for dates and percentages?

Answer: Dates are serial numbers and percentages are decimal values. `45672` may only need date formatting. `0.15` with Percent format becomes `15%`.

### 6. How do you prevent a formula range from excluding newly added rows?

Answer: Convert the source to a Table and use structured references, such as `=SUM(Sales[Amount])`, or use a refreshable Power Query output.

### 7. How should you handle blanks, zeroes, text, and errors?

Answer: Define what each means. A blank may mean missing; zero may mean an actual zero. Text-formatted numbers are not numeric until converted. An error should be traced, not silently replaced.

---

## 2. Core formulas

### 8. What is the difference between `SUM`, `SUMIF`, and `SUMIFS`?

Answer: `SUM` has no condition. `SUMIF` has one condition. `SUMIFS` pairs each criteria range with a condition and requires all conditions to match.

```excel
=SUM(Sales[Amount])
=SUMIF(Sales[Region],"East",Sales[Amount])
=SUMIFS(Sales[Amount],Sales[Region],"East",Sales[Status],"Paid")
```

### 9. What is the difference between `COUNT`, `COUNTA`, `COUNTIF`, and `COUNTIFS`?

Answer: `COUNT` counts numbers. `COUNTA` counts nonblank values. `COUNTIF` evaluates one condition. `COUNTIFS` evaluates multiple conditions. Count records with an required ID field, not a field that can be blank.

### 10. Explain `AVERAGE`, `AVERAGEIF`, and `AVERAGEIFS`.

Answer: `AVERAGE` ignores blank cells but includes zero. `AVERAGEIF` adds one condition. `AVERAGEIFS` adds multiple conditions. Check outliers and missing records before describing the result as typical.

### 11. How do `IF`, `IFS`, and `SWITCH` differ?

Answer: `IF` handles one condition. `IFS` is ordered one-condition-per-result logic. `SWITCH` maps exact input values to exact outputs.

```excel
=IFS([@Amount]>=300,"High",[@Amount]>=150,"Medium",TRUE,"Low")
=SWITCH([@Region],"East","Zone 1","West","Zone 2","North","Zone 3","Other")
```

### 12. How do you avoid division by zero?

Answer: Define the zero-denominator rule first.

```excel
=IF(D2=0,"No Target",(C2-D2)/D2)
=IF([@Amount]=0,"No Sales",[@GrossProfit]/[@Amount])
```

### 13. When would you use `IFERROR` versus `IFNA`?

Answer: `IFNA` handles only lookup-not-found errors. `IFERROR` handles more error types but can hide serious data problems. Use a named fallback only after tracing the formula.

### 14. What does `SUMPRODUCT` do?

Answer: It multiplies arrays and totals the result. Comma syntax is safer for text- or mixed-cell arrays:

```excel
=SUMPRODUCT(--(Sales[Region]="East"),Sales[Units],Sales[UnitPrice])
```

Do not use `*` across a text-formatted numeric column.

### 15. Explain `LET`.

Answer: `LET` gives intermediate calculations names, improving readability and avoiding repeated work.

```excel
=LET(margin,[@Amount]-[@UnitCost]*[@Units],
      IF(margin<0,"Loss",margin))
```

### 16. What is the difference between `SUBTOTAL` and `SUM`?

Answer: `SUM` ignores no visible rows by itself. `SUBTOTAL(109,Sales[Amount])` sums filtered/hidden Table results depending on the function code and hidden-row mode.

### 17. How do `MAXIFS` and `MINIFS` work?

Answer: They apply one or more criteria and return the maximum or minimum result.

```excel
=MAXIFS(Sales[OrderDate],Sales[Rep],"Asha")
```

---

## 3. Lookups and modern formulas

### 18. Compare `VLOOKUP`, `INDEX/MATCH`, and `XLOOKUP`.

Answer: `VLOOKUP` is rightward-only and depends on a fixed column number. `INDEX/MATCH` separates lookup and return arrays and works left or right. `XLOOKUP` supports both directions, exact match by default, and a not-found result.

```excel
=INDEX(Products[Category],MATCH([@ProductID],Products[ProductID],0))
=XLOOKUP([@ProductID],Products[ProductID],Products[Category],"Unmapped")
```

### 19. What does an exact match formula require?

Answer: Matching key types, consistent spacing/casing, and a unique lookup key. P-101 must match P-101 in every table. Duplicate keys should be reconciled before lookup.

### 20. How do you handle an unmatched lookup?

Answer: Return `Unmapped` and retain an exception list. Do not silently substitute a category or zero.

### 21. Explain `FILTER`.

Answer: `FILTER` returns matching rows dynamically.

```excel
=FILTER(A2:J11,(C2:C11="East")*(J2:J11="Paid"),"None")
```

The formula spills across available cells and requires the spill range to remain empty.

### 22. Explain `UNIQUE` and `SORT`.

Answer: `UNIQUE` removes duplicates from an array. `SORT` reorders it. Together, `=SORT(UNIQUE(C2:C11))` creates the sorted region list East, North, West.

### 23. How would you sort a PivotTable or dynamic report?

Answer: Sort by the actual measure, not an ID or display label, and verify that totals reconcile after sorting.

### 24. Which formulas require Microsoft 365 or newer Excel?

Answer: `XLOOKUP`, `FILTER`, `UNIQUE`, `SORT`, `LET`, `TEXTSPLIT`, and spill behavior are modern-feature examples. In older workbooks use `INDEX/MATCH`, `AGGREGATE`/helper formulas, `TEXT` functions, or `IFERROR` as appropriate.

---

## 4. Text and dates

### 25. How do you remove extra spaces?

Answer:

```excel
=TRIM(SUBSTITUTE(A2,CHAR(160)," "))
```

TRIM removes leading, trailing, and repeated ordinary spaces. Clean nonbreaking spaces separately.

### 26. How do you extract text segments?

Answer: For `PROD-2025-001`, use `LEFT`, `MID`, `RIGHT`, and `FIND`. Modern Excel can use `TEXTSPLIT("PROD-2025-001","-")`.

### 27. How do you convert text `1,250.50` to a number?

Answer: `=NUMBERVALUE("1,250.50")`. Confirm decimal and thousands separator rules for the user's locale.

### 28. What is the difference between `EDATE`, `EOMONTH`, `WORKDAY`, and `NETWORKDAYS`?

Answer: `EDATE` shifts months. `EOMONTH` finds month end. `WORKDAY` adds workdays. `NETWORKDAYS` counts workdays. Use the `Holidays` range for holiday exclusions.

### 29. How should date boundaries be built?

Answer: Use a half-open period: first day inclusive and next first day exclusive.

```excel
=SUMIFS(Sales[Amount],Sales[OrderDate],">="&DATE(2025,1,1),
        Sales[OrderDate],"<"&DATE(2025,2,1))
```

### 30. When should you use Flash Fill or Text to Columns?

Answer: Flash Fill is fast for one-off visual patterns. Text to Columns is appropriate for splitting delimited text or converting `YYYYMMDD` text with Date YMD. For repeatable imports, use Power Query.

---

## 5. Data quality and data workflows

### 31. How do you profile an unfamiliar dataset?

Answer: Verify source, as-of date, grain, row count, required fields, key uniqueness, category values, date range, and numeric min/max. Sample both matching and nonmatching records.

### 32. How do you remove duplicates safely?

Answer: Define the business key and grain, preserve the source, count duplicates, inspect examples, document exceptions, and reconcile row count and totals afterward.

### 33. How do you normalize category names?

Answer: Confirm an approved category list, normalize casing/whitespace, join to a lookup table, and keep unmatched values visible.

### 34. What is data validation?

Answer: It controls expected manual entry, but it is not a security boundary and can be bypassed by paste/import. Revalidate imported records.

### 35. How do you handle an imported text date?

Answer: Identify source format and locale, convert to a real date with Text to Columns or Power Query, and test sorting, month grouping, and end boundaries.

### 36. How do you investigate `#NAME?`, `#VALUE!`, `#N/A`, or `#REF!`?

Answer:

- `#NAME?`: function spelling, unsupported function, or missing name
- `#VALUE!`: incompatible types or array arithmetic
- `#N/A`: lookup key, range, match mode, or not-found result
- `#REF!`: deleted, moved, or invalid reference

Fix the cause before deciding whether to use a fallback.

### 37. What is a reconciliation?

Answer: An independent comparison of row counts, key counts, dates, and important totals against a trusted control. It catches formulas, filters, duplicate rows, and source errors.

---

## 6. PivotTables

### 38. When would you use a PivotTable?

Answer: To quickly group and aggregate clean tabular data. It is appropriate for region/month summaries, status counts, and interactive filtering.

### 39. How do you build the canonical Sales report?

Answer: Use `Region` in Rows, grouped `OrderDate` in Columns, `Amount` in Values as Sum, and `Status` as a Filter. The no-filter grand total should be `$2,185`.

### 40. Why might a numeric field show as Count instead of Sum?

Answer: Text, blanks, errors, or mixed types can cause incorrect inference. Fix source types and refresh the PivotTable.

### 41. How do you include new rows?

Answer: Base the PivotTable on an expanding Excel Table or refreshable source and refresh after the new row arrives.

### 42. How do slicers differ from filters?

Answer: Slicers are visible, clickable controls. PivotTable filters can be less discoverable. Report Connections can apply one slicer to multiple PivotTables.

### 43. What is a Timeline?

Answer: A date-control for dragging or selecting periods. It works only if the source date is a real date field.

### 44. How do you show percent of grand total?

Answer: Use **Value Field Settings > Show Values As > % of Grand Total**. Keep this separate from the raw currency measure and verify that percentages sum appropriately.

### 45. How do you reconcile a PivotTable?

Answer: Compare its grand total and key dimensions against independent `SUM`, `SUMIFS`, or source controls using the same scope and filters.

---

## 7. Power Query and automation

### 46. What does Power Query do?

Answer: It records source connection and transformation steps for repeatable refresh. It can trim, type, split, merge, append, and unpivot data.

### 47. What is the difference between append and merge?

Answer: Append stacks compatible rows. Merge joins columns on keys. Validate one-to-many cardinality before a merge because many-to-many matches can inflate totals.

### 48. How do you clean Sales in Power Query?

Answer: From Table/Range, trim text, set types, validate ProductID, merge Products for category/cost, add Gross Profit, and reconcile 10 rows and `$2,185`.

### 49. How do you handle a changed source schema?

Answer: Preserve the source and refresh. Inspect missing/renamed columns and first failing step. Do not convert every error to null merely to make the query load.

### 50. What is Refresh All?

Answer: It starts a refresh of connections and queries. It does not prove success; validate row counts, key uniqueness, and totals afterward.

### 51. How do Office Scripts and VBA differ?

Answer: Office Scripts run supported M365 web or cloud workflows using TypeScript. VBA runs desktop Excel legacy `.xlsm` automation and should be used only with approval and trusted code.

### 52. When should you use a macro?

Answer: When the task is a repetitive local desktop action and built-in Tables, Power Query, or Office Scripts cannot meet the need. Record a macro for an example, then document inputs and test reruns.

### 53. How would you automate a weekly report safely?

Answer: Define source arrival, destination, refresh owner, success criteria, and failure route. Preserve source data, refresh, validate schema, reconcile controls, and notify the owner if a check fails.

---

## 8. Dashboards and business judgment

### 54. How do you define a KPI?

Answer: Define audience, numerator, denominator, exclusions, date scope, units, target, and refresh cadence. Example: open orders means `COUNTIF(Status,"Open")`, but outstanding revenue should use an explicit status and amount rule.

### 55. How do you choose a chart?

Answer: Use a line for trend, horizontal bar for category ranking, column for few category comparisons, and a KPI card for a current headline. Avoid pie charts for many categories.

### 56. How do you handle a target of zero?

Answer:

```excel
=IF(D2=0,"No Target",(C2-D2)/D2)
```

Do not divide by zero or report an undefined percent.

### 57. How do you validate an executive dashboard?

Answer: Reconcile each card to the source, compare filter scope and date boundaries, test zero/empty cases, verify each slicer connection, and include source and refresh time.

### 58. Which is better: one dashboard or many tables?

Answer: One dashboard should answer likely decisions. Support it with a validated summary layer and accessible detail. Do not overload it with every available measure.

---

## 9. Scenario questions

### 59. A lookup returns `#N/A`.

Framework:

1. Confirm lookup and source key types.
2. Check extra spaces and duplicate keys.
3. Confirm exact-match mode and range direction.
4. Add an explicit unmatched exception.
5. Reconcile the lookup count against source rows.

### 60. A formula works on 10 rows but fails after new records arrive.

Framework:

1. Check whether the formula uses a fixed range.
2. Convert the source to an Excel Table.
3. Verify new rows are inside the Table.
4. Refresh dependent PivotTables and queries.
5. Reconcile all totals.

### 61. A PivotTable misses new rows.

Framework:

1. Check whether the source is a Table or fixed range.
2. Add the new row inside the Table.
3. Refresh the PivotTable.
4. Confirm the field is in the Values area and is summed.
5. Compare grand total to independent `SUM`.

### 62. A dashboard total is wrong.

Framework:

1. Trace card → PivotTable/query → source.
2. Check filters, date boundaries, source duplicates, statuses, and text numbers.
3. Recalculate one row and one aggregate independently.
4. Identify the root cause and correct it.
5. Document the result and rerun all checks.

### 63. An external file has missing or renamed columns.

Framework:

1. Preserve source evidence.
2. Profile the new schema.
3. Compare required names and types.
4. Update only approved transformation steps.
5. Add a clear exceptions query or refresh failure.

### 64. A report is due Monday before 9 AM.

Framework:

1. Confirm source owner and arrival time.
2. Confirm user, timezone, permissions, and refresh method.
3. Build an automated refresh if allowed.
4. Add schema and reconciliation checks.
5. Define the failure alert and manual backup process.

### 65. The region total is disputed.

Framework:

1. Restate the reporting period and region.
2. Reconcile source row count and amount sum.
3. Inspect excluded statuses or hidden filters.
4. Recalculate `SUMIFS` independently.
5. Explain the discrepancy and correction.

### 66. A chart is declining, but revenue is growing.

Framework:

1. Check whether the chart shows percent, average, count, or sum.
2. Confirm denominator and category mix.
3. Rebuild with a matching metric or add context.
4. Reconcile the values to the source.

### 67. Duplicates may be legitimate.

Framework:

1. Ask whether `OrderID` or a composite key defines the grain.
2. Preserve source rows.
3. Inspect repeated examples.
4. Count duplicates, do not immediately delete.
5. Obtain owner approval and document retained/removal rules.

### 68. A user enters invalid status values.

Framework:

1. Create an approved Status list.
2. Apply data validation.
3. Create an exception formula for values outside the list.
4. Explain that pasted/imported values may bypass validation.
5. Revalidate after every refresh.

---

## 10. Career and advanced Excel

### 69. What is Power Pivot?

Answer: Power Pivot uses the Excel Data Model to relate tables and calculate measures. It is useful when relationships and reusable DAX measures replace many separate formulas.

### 70. What is DAX?

Answer: DAX is a formula language for Data Model calculations. `CALCULATE` changes filter context. Measures evaluate in the active PivotTable context.

### 71. What is a star schema?

Answer: A fact table contains transactions or events. Dimension tables describe region, product, date, or customer. Each relationship is built on consistent keys.

### 72. Why use a calendar table?

Answer: To provide continuous dates and reusable year, quarter, month, and fiscal-period attributes.

### 73. How do SQL and Excel fit together?

Answer: SQL extracts and joins governed source data. Excel cleans, analyzes, presents, and explains the report. SQL should not be expected to define ambiguous business metrics for an organization.

### 74. How does Power BI differ from Excel?

Answer: Power BI is designed for governed semantic models, sharing, workspace permissions, publishing, and scheduled refresh at scale. Excel remains useful for ad hoc analysis and individual modeling.

### 75. How do you keep a workbook secure?

Answer: Use approved sharing and source permissions. Protect formula cells only after testing intended user behavior. Sheet protection is not encryption and is not a replacement for access control.

---

## Answer structure

Use this pattern in every interview answer:

1. Restate the business question.
2. State source grain and key fields.
3. Define date scope and metric exclusions.
4. Explain the formula, Table, PivotTable, or Query choice.
5. Show the formula or one sample calculation.
6. Reconcile a row count or control total.
7. Explain refresh, failure, and handoff behavior.

## Practice order

1. Explain relative/absolute references.
2. Build all canonical totals.
3. Build the P-101 lookup in XLOOKUP and INDEX/MATCH.
4. Explain `FILTER`, `SORT`, and `UNIQUE`.
5. Build the region/month PivotTable.
6. Explain Power Query merge and refresh.
7. Answer a dashboard discrepancy scenario.
8. Describe the next step in SQL, DAX, or Power BI.
