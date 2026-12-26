# 2. Formulas and Functions

A practical reference for formulas used in reporting, operations, finance, sales, and analysis. Learn the function groups, then practice them against a small Excel Table.

## Formula foundations

- A formula starts with `=`. Function arguments are usually separated by commas. Some regional settings use semicolons instead.
- Use `:` for a range (`A2:A20`), `$` to lock references (`$A$1`), and parentheses to control calculation order.
- Relative reference `A1` changes when copied; absolute `$A$1` stays fixed; mixed `A$1` locks the row and `$A1` locks the column. Press `F4` while editing a reference to cycle through them.
- Use Excel Tables (`Ctrl+T`) for expanding data and readable structured references. Example: `Sales[Amount]` refers to the Amount column in the `Sales` table.
- Text values in criteria need quotes (`"Paid"`); numbers do not (`100`). Text comparison is generally case-insensitive.
- Avoid hard-coding assumptions in formulas. Store targets, rates, or mappings in cells/tables and reference those cells.

## Example data used in these notes

Assume an Excel Table named `Sales` has columns `OrderID`, `Date`, `Region`, `Rep`, `Product`, `Units`, `Amount`, and `Status`. A second table named `Products` has `ProductID`, `Product`, and `Category` columns. Replace these names with your own table/column names.

## 1. Everyday totals and statistics

| Function | What it does | Example |
|---|---|---|
| `SUM` | Adds numbers | `=SUM(Sales[Amount])` |
| `AVERAGE` | Arithmetic mean | `=AVERAGE(Sales[Amount])` |
| `MEDIAN` | Middle value, less affected by extremes | `=MEDIAN(Sales[Amount])` |
| `MIN` / `MAX` | Smallest / largest value | `=MAX(Sales[Amount])` |
| `COUNT` | Counts numeric cells | `=COUNT(Sales[Amount])` |
| `COUNTA` | Counts non-empty cells | `=COUNTA(Sales[OrderID])` |
| `COUNTBLANK` | Counts blank cells | `=COUNTBLANK(Sales[Rep])` |
| `SUBTOTAL` | Calculates visible/filtered rows depending on function number | `=SUBTOTAL(109,Sales[Amount])` |

`SUBTOTAL(109, ...)` is a filtered-row sum that excludes manually hidden rows. Use `SUBTOTAL(9, ...)` if manually hidden rows should still count.

## 2. Conditional calculations

Use these when a report needs totals or counts for a category, status, or date range.

```excel
=SUMIF(Sales[Region],"East",Sales[Amount])
=SUMIFS(Sales[Amount],Sales[Region],"East",Sales[Status],"Paid")
=COUNTIF(Sales[Status],"Open")
=COUNTIFS(Sales[Region],"East",Sales[Status],"Open")
=AVERAGEIF(Sales[Region],"West",Sales[Amount])
=AVERAGEIFS(Sales[Amount],Sales[Region],"West",Sales[Status],"Paid")
```

- `SUMIF(criteria_range, criteria, [sum_range])` has one condition.
- `SUMIFS(sum_range, criteria_range1, criteria1, ...)` accepts multiple conditions. The sum range comes first.
- `COUNTIF(Sales[Status],"<>Paid")` counts non-Paid values, but may include blanks; add a not-blank condition if needed.
- Criteria operators are written as text, e.g. `">=100"`, `"<>"`, `"*east*"`. Join an operator to a cell with `">="&A1`.

Example: sum orders in the selected region in a date interval, where `H2` is the region and `H3:H4` are start/end dates:

```excel
=SUMIFS(Sales[Amount],Sales[Region],H2,Sales[Date],">="&H3,Sales[Date],"<="&H4)
```

## 3. Logic and business rules

```excel
=IF([@Amount]>=50000,"Large","Standard")
=IFS([@Amount]>=80000,"A",[@Amount]>=60000,"B",TRUE,"C")
=AND([@Units]>0,[@Status]="Paid")
=OR([@Status]="Pending",[@Status]="On hold")
=NOT([@Status]="Closed")
=IFERROR(A2/B2,0)
=IFNA(XLOOKUP(A2,Products[ProductID],Products[Category]),"Unmapped")
```

- `IF(test, value_if_true, value_if_false)` handles two outcomes.
- `IFS(test1, result1, ...)` checks conditions in order; put the broadest/default case last. It is available in current Excel versions.
- `AND` requires every condition to be true; `OR` requires at least one.
- `IFERROR` catches all formula errors. Prefer `IFNA` when only a missing lookup result should be handled, so unrelated errors remain visible.
- Use explicit labels like `"Unmapped"` rather than hiding data issues as zero or blank.

## 4. XLOOKUP - primary lookup tool

`XLOOKUP` is the recommended lookup for modern Excel. It can look left or right, returns exact matches by default, and does not need a hard-coded column number.

**Syntax:**

```excel
=XLOOKUP(lookup_value, lookup_array, return_array, [if_not_found], [match_mode], [search_mode])
```

**Find a product category by product ID:**

```excel
=XLOOKUP(A2,Products[ProductID],Products[Category],"Unmapped")
```

**Return a sales rep for an order ID:**

```excel
=XLOOKUP(H2,Sales[OrderID],Sales[Rep],"Order not found")
```

**Return a value from a column to the left:**

```excel
=XLOOKUP(H2,Sales[Product],Sales[OrderID],"Not found")
```

**Match approximate commission tiers** (lookup breakpoints in ascending order; use match mode `-1` for exact or next smaller):

```excel
=XLOOKUP(H2,Commission[Tier],Commission[Rate],"Below minimum",-1)
```

**Search from the last matching record** (useful when the last row is the latest record, provided data is sorted as expected):

```excel
=XLOOKUP(H2,Sales[OrderID],Sales[Status],"Not found",0,-1)
```

**Match using two conditions** (concatenate corresponding key columns and lookup values):

```excel
=XLOOKUP(H2&I2,Sales[Region]&Sales[Product],Sales[Amount],"Not found")
```

The multi-condition example requires a modern dynamic-array-capable Excel version. For large datasets, consider a helper key column or Power Query merge.

**Match a text pattern with wildcards** (`2` is wildcard match mode):

```excel
=XLOOKUP("*widget*",Products[Product],Products[Category],"No match",2)
```

### XLOOKUP match and search modes

- `match_mode` omitted or `0`: exact match (recommended default)
- `-1`: exact match or next smaller item
- `1`: exact match or next larger item
- `2`: wildcard match (`*`, `?`, and `~` escape)
- `search_mode` omitted or `1`: first to last
- `-1`: last to first
- `2` / `-2`: binary search on data sorted ascending / descending; only use with correctly sorted data

If a key occurs multiple times, XLOOKUP returns the first match by default. Use reverse search if you specifically need the last one. To return all matching rows, use `FILTER`.

### Legacy lookup alternatives

```excel
=VLOOKUP(A2,$A$2:$D$100,4,FALSE)
=INDEX($C$2:$C$100,MATCH(A2,$A$2:$A$100,0))
```

- `VLOOKUP` requires the lookup key in the first column of the table range and a numeric return-column index. Use `FALSE` for exact match.
- `INDEX` + `MATCH` supports lookups in either direction and works in older Excel versions.
- For new workbooks, prefer XLOOKUP when available. XLOOKUP is not supported in Excel 2016/2019 perpetual releases.

## 5. FILTER and dynamic arrays

`FILTER` returns every row that meets a condition and spills the result into neighboring cells. Keep the spill area empty; do not put the formula inside an Excel Table.

**Syntax:**

```excel
=FILTER(array, include, [if_empty])
```

**Show all open orders:**

```excel
=FILTER(Sales,Sales[Status]="Open","No open orders")
```

**Show paid East-region orders:** multiply conditions for AND:

```excel
=FILTER(Sales,(Sales[Status]="Paid")*(Sales[Region]="East"),"No matching orders")
```

**Show East OR West:** add conditions for OR:

```excel
=FILTER(Sales,(Sales[Region]="East")+(Sales[Region]="West"),"No matching orders")
```

**Filter by date window:**

```excel
=FILTER(Sales,(Sales[Date]>=H2)*(Sales[Date]<=H3),"No orders in period")
```

**Return selected columns from matching records:**

```excel
=FILTER(Sales[[OrderID]:[Amount]],Sales[Status]="Open","No open orders")
```

`FILTER` is available in Microsoft 365 and Excel 2021 or later. Older Excel versions need filters, PivotTables, or another method. If your data has errors in the include array, FILTER can return an error; clean/check source values first.

### Related dynamic-array functions

```excel
=SORT(FILTER(Sales,Sales[Status]="Open"),2,1)
=SORTBY(Sales,Sales[Amount],-1)
=UNIQUE(Sales[Region])
=UNIQUE(Sales[[Region]:[Product]])
=TAKE(SORTBY(Sales,Sales[Amount],-1),10)
=CHOOSECOLS(Sales,1,3,7)
```

- `SORT(array,[sort_index],[sort_order])` sorts by a column position; `1` ascending, `-1` descending.
- `SORTBY(array, by_array, [sort_order])` sorts by another range/column.
- `UNIQUE(array)` returns distinct entries/rows.
- `TAKE(array, rows, [columns])` returns the first or last number of rows/columns; negative counts take from the end.
- `CHOOSECOLS(array, ...)` returns selected columns.

These newer functions generally require Microsoft 365 or a recent Excel release. Dynamic arrays spill; a blocked destination results in `#SPILL!`.

## 6. Text cleanup and extraction

```excel
=TRIM(A2)
=CLEAN(A2)
=SUBSTITUTE(A2,CHAR(160)," ")
=UPPER(A2)
=LOWER(A2)
=PROPER(A2)
=LEFT(A2,3)
=RIGHT(A2,4)
=MID(A2,5,6)
=LEN(A2)
=FIND("-",A2)
=SEARCH("east",A2)
=TEXTBEFORE(A2,"-")
=TEXTAFTER(A2,"-")
=TEXTSPLIT(A2,"-")
=TEXTJOIN(" ",TRUE,A2:C2)
```

- `TRIM` removes ordinary leading/trailing spaces and repeated interior spaces. It does not remove nonbreaking spaces sometimes copied from websites.
- `CLEAN` removes many nonprinting characters. For nonbreaking spaces, use `=TRIM(SUBSTITUTE(A2,CHAR(160)," "))`.
- `SUBSTITUTE` replaces matching text; `REPLACE` replaces text by position.
- `FIND` is case-sensitive; `SEARCH` is not and supports wildcards.
- `TEXTBEFORE`, `TEXTAFTER`, and `TEXTSPLIT` are available in modern Excel. Older versions can use `LEFT`/`MID`/`RIGHT` with `FIND`.
- `TEXT(value, format_text)` formats a value as text, e.g. `=TEXT(A2,"yyyy-mm")`. Do not convert numeric values to text if they need to remain numeric for calculations.

## 7. Dates and times

Excel stores dates as serial numbers. Format the cell to display a date; do not treat a date-looking text string as a reliable date value.

```excel
=TODAY()
=NOW()
=DATE(2026,12,31)
=YEAR([@Date])
=MONTH([@Date])
=DAY([@Date])
=EOMONTH([@Date],0)
=EDATE([@Date],3)
=NETWORKDAYS(H2,H3,Holidays[Date])
=WORKDAY(H2,5,Holidays[Date])
=DATEDIF(H2,H3,"m")
```

- `TODAY` returns the current date; `NOW` returns current date and time and updates when recalculated.
- `EOMONTH` finds month end; `EDATE` moves by months.
- `NETWORKDAYS` counts workdays excluding weekends and optional holidays; `WORKDAY` returns a date after a number of workdays.
- `DATEDIF` calculates elapsed years/months/days; it is a legacy-compatible function not shown in some formula menus.
- For month reporting, use actual date boundaries with `SUMIFS` rather than comparing month names stored as text.

## 8. Rounding and numeric functions

```excel
=ROUND(A2,2)
=ROUNDUP(A2,0)
=ROUNDDOWN(A2,0)
=INT(A2)
=ABS(A2)
=MOD(A2,7)
=CEILING.MATH(A2,5)
=FLOOR.MATH(A2,5)
```

Use `ROUND` for display/calculation rules that require a fixed number of decimals. Cell formatting only changes how a number appears; it does not change the stored value.

## 9. Ranking and analysis helpers

```excel
=RANK.EQ(A2,$A$2:$A$100,0)
=LARGE(Sales[Amount],3)
=SMALL(Sales[Amount],3)
=SUMPRODUCT((Sales[Region]=H2)*Sales[Amount])
```

- `RANK.EQ` ranks a value; `0` means largest value ranks first.
- `LARGE` and `SMALL` return the Nth largest/smallest value.
- `SUMPRODUCT` multiplies arrays and sums the results; it can implement multi-condition calculations but `SUMIFS` is usually clearer for simple conditional totals.

## 10. Error handling and checking

```excel
=IFNA(XLOOKUP(A2,Products[ProductID],Products[Category]),"Unmapped")
=ISBLANK(A2)
=ISNUMBER(A2)
=ISTEXT(A2)
=ISERROR(A2)
=FORMULATEXT(B2)
```

Common errors:

| Error | Typical cause | First check |
|---|---|---|
| `#N/A` | Lookup key not found | Check spelling, spaces, data types, and key existence |
| `#VALUE!` | Incompatible value type | Check text/numeric values and function arguments |
| `#REF!` | Deleted or invalid reference | Repair the source range/reference |
| `#DIV/0!` | Dividing by zero or blank | Check denominator and business rule |
| `#NAME?` | Misspelled function/name or unsupported function | Check spelling, named ranges, and Excel version |
| `#SPILL!` | Dynamic-array output is blocked | Clear cells in the spill range or move the formula |
| `#NUM!` | Invalid numeric input/result | Check bounds and numeric arguments |

Do not wrap every formula in `IFERROR(...,0)`: it can hide broken references and turn missing data into plausible-looking totals. Use an explicit message or `IFNA` where appropriate.

## 11. Finance and business calculations

```excel
=Amount*(1+TaxRate)
=Revenue-Cost
=IFERROR((Actual-Budget)/Budget,0)
=PMT(AnnualRate/12,Years*12,-LoanAmount)
=NPV(DiscountRate,FutureCashFlows)+InitialCashFlow
=IRR(CashFlows)
```

- Gross profit = revenue minus cost. Gross margin = gross profit divided by revenue.
- Variance = actual minus budget. Variance % = `(actual-budget)/budget`; define behavior when budget is zero.
- `PMT` estimates a periodic loan payment; the rate and number of periods must use the same period (e.g. monthly rate and months).
- `NPV` discounts future periodic cash flows; initial cash flow at time zero is typically added separately as shown.
- `IRR` estimates a periodic internal rate of return and requires cash flows with at least one positive and one negative value.

## 12. Choose the right tool

| Need | Good starting point |
|---|---|
| Bring one matching attribute onto each row | `XLOOKUP` |
| Return all rows matching conditions | `FILTER` |
| Calculate total/count for criteria | `SUMIFS` / `COUNTIFS` |
| Summarize and explore categories | PivotTable |
| Clean/merge recurring imports | Power Query |
| Return a distinct list | `UNIQUE` or PivotTable |
| Calculate with multiple financial periods | Financial functions or a validated model |

## Formula audit checklist

- Test a normal case, a missing key, a duplicate key, a blank, and a zero.
- Confirm lookup keys have the same data type (text IDs and numeric IDs do not match reliably).
- Confirm dates are real Excel dates, not text.
- Check references and criteria after copying formulas or extending data.
- Compare key totals against the source and an independent method.
- Decide explicitly how blanks, errors, duplicates, and zero denominators should behave.
- Document Excel version requirements for XLOOKUP, FILTER, and other newer functions.

## Practice tasks

1. Use XLOOKUP to return each product's category; show `"Unmapped"` for missing products.
2. Use FILTER to list open orders, then filter paid orders in a selected region.
3. Calculate monthly paid sales for a selected region using SUMIFS and date boundaries.
4. Return a unique list of regions, then sort it alphabetically.
5. Clean product names containing extra spaces and nonbreaking spaces.
6. Calculate workdays between order date and delivery date, excluding a holiday list.
7. Rank sales reps by total sales and reconcile the grand total with the source.
