# Formula Notes: Learn One Business Example at a Time

Each lesson follows the same sequence: **business need -> when to use it -> formula -> how it works -> worksheet picture -> practice**. Every pictured example is an original illustration of the formula applied to sample spreadsheet data. The practice workbook contains a realistic synthetic dataset so you can try the lessons in Excel.

> **Excel version:** XLOOKUP and dynamic-array functions such as FILTER, UNIQUE, SORT, and SORTBY need a recent Excel version (Microsoft 365 or Excel 2021+ for the core functions). Formula separators may be commas or semicolons depending on regional settings.

## Before you start

The workbook's main Excel Table is named `Sales`, with columns `OrderID`, `OrderDate`, `Region`, `Rep`, `ProductID`, `Product`, `Category`, `Units`, `UnitPrice`, `Amount`, `Status`, `Customer`, `DeliveryDate`, `UnitCost`, and `GrossProfit`. Reference tables are named `Products`, `Team`, `Targets`, `Commission`, `Holidays`, and `History`.

When a formula uses `[@Amount]`, it means the Amount in the current row of an Excel Table. `H2` and `H3` mean ordinary worksheet cells holding a user selection or date.

## Lesson map
- [Totals](#totals)
- [Conditional totals](#conditional-totals)
- [Logic](#logic)
- [Lookups](#lookups)
- [Dynamic arrays](#dynamic-arrays)
- [Text](#text)
- [Dates](#dates)
- [Finance](#finance)
- [Numbers](#numbers)
- [Analysis](#analysis)
- [Error checks](#error-checks)

---

## Totals

### Add a whole amount column

**Use it when:** Calculate total sales for a report or reconciliation.

**Formula**

```excel
=SUM(Sales[Amount])
```

**How it works:** SUM adds numeric values in the Amount column. The table reference expands when new sales rows are added.

![Add a whole amount column - formula applied to sample spreadsheet data](../assets/formula-examples/sum-total.png)

**What to notice:** Total = $495

**Workplace tip:** Use SUM for a column total; use SUMIFS when the total needs conditions.

**Try it:** Open the `Formula_Practice` sheet in the workbook and complete the task for **Add a whole amount column**. Compare with `Answer_Key` only after attempting it.

### Sum values for one category

**Use it when:** Total sales for one selected region without adding every row manually.

**Formula**

```excel
=SUMIF(Sales[Region],"East",Sales[Amount])
```

**How it works:** SUMIF checks the Region column and adds Amount only for rows that match East.

![Sum values for one category - formula applied to sample spreadsheet data](../assets/formula-examples/sumif-region.png)

**What to notice:** East total = $420

**Workplace tip:** SUMIF has one condition. For multiple conditions, use SUMIFS.

**Try it:** Open the `Formula_Practice` sheet in the workbook and complete the task for **Sum values for one category**. Compare with `Answer_Key` only after attempting it.

### Find the average order value

**Use it when:** Compare the typical transaction size across a period or team.

**Formula**

```excel
=AVERAGE(Sales[Amount])
```

**How it works:** AVERAGE ignores blank cells but includes zero values. Check whether zero-value transactions belong in the business measure.

![Find the average order value - formula applied to sample spreadsheet data](../assets/formula-examples/average-order.png)

**What to notice:** Average = $165

**Workplace tip:** The average can be distorted by unusually large orders; compare it with MEDIAN.

**Try it:** Open the `Formula_Practice` sheet in the workbook and complete the task for **Find the average order value**. Compare with `Answer_Key` only after attempting it.

### Count numeric values and records

**Use it when:** Count records or identify missing IDs in an imported report.

**Formula**

```excel
=COUNTA(Sales[OrderID])
```

**How it works:** COUNTA counts non-empty cells, including text. COUNT counts numeric cells only: =COUNT(Sales[Units]).

![Count numeric values and records - formula applied to sample spreadsheet data](../assets/formula-examples/count-records.png)

**What to notice:** COUNTA = 3; COUNT(Units) = 3

**Workplace tip:** Use a required key column to count records; do not count a field that may be blank.

**Try it:** Open the `Formula_Practice` sheet in the workbook and complete the task for **Count numeric values and records**. Compare with `Answer_Key` only after attempting it.


## Conditional totals

### Sum sales by region and status

**Use it when:** Report only paid sales for a selected region.

**Formula**

```excel
=SUMIFS(Sales[Amount],Sales[Region],"East",Sales[Status],"Paid")
```

**How it works:** SUMIFS starts with the sum range, then pairs each criteria range with a condition. All conditions must match.

![Sum sales by region and status - formula applied to sample spreadsheet data](../assets/formula-examples/sumifs-region-status.png)

**What to notice:** Result = $240

**Workplace tip:** Use cell references instead of typing East directly when a user needs to change the region.

**Try it:** Open the `Formula_Practice` sheet in the workbook and complete the task for **Sum sales by region and status**. Compare with `Answer_Key` only after attempting it.

### Sum sales between two dates

**Use it when:** Prepare a monthly or custom-period sales report.

**Formula**

```excel
=SUMIFS(Sales[Amount],Sales[OrderDate],">="&H2,Sales[OrderDate],"<"&H3)
```

**How it works:** H2 is the first date in the period; H3 is the first date after it. A less-than next-period boundary also works with date/time values.

![Sum sales between two dates - formula applied to sample spreadsheet data](../assets/formula-examples/sumifs-date-window.png)

**What to notice:** January total = $495

**Workplace tip:** Keep dates as real Excel dates. For a month, use EOMONTH(start_date,0)+1 as the end-exclusive date.

**Try it:** Open the `Formula_Practice` sheet in the workbook and complete the task for **Sum sales between two dates**. Compare with `Answer_Key` only after attempting it.

### Count rows meeting two conditions

**Use it when:** Count open East-region orders for an operations queue.

**Formula**

```excel
=COUNTIFS(Sales[Region],"East",Sales[Status],"Open")
```

**How it works:** COUNTIFS counts rows only when every paired condition is true. Every criteria range must have the same shape.

![Count rows meeting two conditions - formula applied to sample spreadsheet data](../assets/formula-examples/countifs-open-east.png)

**What to notice:** Matching orders = 1

**Workplace tip:** Use COUNTIF for one condition and COUNTIFS for two or more.

**Try it:** Open the `Formula_Practice` sheet in the workbook and complete the task for **Count rows meeting two conditions**. Compare with `Answer_Key` only after attempting it.

### Average paid sales in one region

**Use it when:** Compare average transaction value for a department, region, or status.

**Formula**

```excel
=AVERAGEIFS(Sales[Amount],Sales[Region],"West",Sales[Status],"Paid")
```

**How it works:** AVERAGEIFS averages the Amount values for rows matching both Region and Status.

![Average paid sales in one region - formula applied to sample spreadsheet data](../assets/formula-examples/averageifs-region.png)

**What to notice:** Average = $75

**Workplace tip:** If there are no matching rows, Excel returns #DIV/0!; decide how a no-data result should display.

**Try it:** Open the `Formula_Practice` sheet in the workbook and complete the task for **Average paid sales in one region**. Compare with `Answer_Key` only after attempting it.


## Logic

### Classify an order with IF

**Use it when:** Label each transaction based on a threshold or rule.

**Formula**

```excel
=IF([@Amount]>=200,"Large","Standard")
```

**How it works:** IF checks one condition and returns the second argument when true or the third when false. In a table, [@Amount] means this row's Amount.

![Classify an order with IF - formula applied to sample spreadsheet data](../assets/formula-examples/if-status.png)

**What to notice:** For $240: Large

**Workplace tip:** Put the boundary in a cell if users may change the threshold.

**Try it:** Open the `Formula_Practice` sheet in the workbook and complete the task for **Classify an order with IF**. Compare with `Answer_Key` only after attempting it.

### Assign ordered service tiers

**Use it when:** Turn a numeric score into a readable grade or priority band.

**Formula**

```excel
=IFS([@Amount]>=500,"High",[@Amount]>=200,"Medium",TRUE,"Low")
```

**How it works:** IFS checks tests in order and returns the first matching result. TRUE at the end provides a default.

![Assign ordered service tiers - formula applied to sample spreadsheet data](../assets/formula-examples/ifs-bands.png)

**What to notice:** $620 = High; $240 = Medium; $75 = Low

**Workplace tip:** Order rules from highest threshold to lowest to prevent an earlier rule catching too much.

**Try it:** Open the `Formula_Practice` sheet in the workbook and complete the task for **Assign ordered service tiers**. Compare with `Answer_Key` only after attempting it.

### Check several conditions

**Use it when:** Flag a record only when multiple business requirements are satisfied.

**Formula**

```excel
=IF(AND([@Units]>0,[@Status]="Paid"),"Ready","Review")
```

**How it works:** AND requires every test to be TRUE. OR can be used when any one of the conditions should qualify.

![Check several conditions - formula applied to sample spreadsheet data](../assets/formula-examples/and-or-check.png)

**What to notice:** 2 units and Paid = Ready

**Workplace tip:** OR example: =OR([@Status]="Open",[@Status]="On hold")

**Try it:** Open the `Formula_Practice` sheet in the workbook and complete the task for **Check several conditions**. Compare with `Answer_Key` only after attempting it.

### Display a useful message for calculation errors

**Use it when:** Keep a report readable when a formula can legitimately fail for some records.

**Formula**

```excel
=IFERROR(A2/B2,"Check denominator")
```

**How it works:** IFERROR returns the calculation when it succeeds and the fallback message for any Excel error.

![Display a useful message for calculation errors - formula applied to sample spreadsheet data](../assets/formula-examples/iferror.png)

**What to notice:** Division by zero shows Check denominator

**Workplace tip:** Use targeted IFNA for missing lookup results so other error types remain visible.

**Try it:** Open the `Formula_Practice` sheet in the workbook and complete the task for **Display a useful message for calculation errors**. Compare with `Answer_Key` only after attempting it.


## Lookups

### Look up a category and label missing IDs

**Use it when:** Bring product details from a reference list into a transaction report.

**Formula**

```excel
=XLOOKUP([@ProductID],Products[ProductID],Products[Category],"Unmapped")
```

**How it works:** XLOOKUP finds this row's ProductID in the Products table and returns the matching Category. Exact match is the default.

![Look up a category and label missing IDs - formula applied to sample spreadsheet data](../assets/formula-examples/ifna-xlookup.png)

**What to notice:** P-101 = Accessories

**Workplace tip:** Use a meaningful missing label like Unmapped so data-quality gaps remain visible.

**Try it:** Open the `Formula_Practice` sheet in the workbook and complete the task for **Look up a category and label missing IDs**. Compare with `Answer_Key` only after attempting it.

### Return a value from a column on the left

**Use it when:** Look up a value without rearranging the source columns.

**Formula**

```excel
=XLOOKUP(H2,Products[Product],Products[ProductID],"Not found")
```

**How it works:** The lookup column and return column are independent ranges. XLOOKUP can return from either side of the lookup column.

![Return a value from a column on the left - formula applied to sample spreadsheet data](../assets/formula-examples/xlookup-left.png)

**What to notice:** Office Chair = P-102

**Workplace tip:** Unlike VLOOKUP, XLOOKUP does not require the lookup column to be first.

**Try it:** Open the `Formula_Practice` sheet in the workbook and complete the task for **Return a value from a column on the left**. Compare with `Answer_Key` only after attempting it.

### Find a rate from a tier table

**Use it when:** Assign a commission or discount rate using ordered breakpoints.

**Formula**

```excel
=XLOOKUP(H2,Commission[MinSales],Commission[Rate],"Below minimum",-1)
```

**How it works:** Match mode -1 returns an exact match or the next smaller breakpoint. The MinSales column must be sorted ascending for this tier logic.

![Find a rate from a tier table - formula applied to sample spreadsheet data](../assets/formula-examples/xlookup-approximate.png)

**What to notice:** $750 sales -> 4%

**Workplace tip:** Check the table order and the below-minimum case before using approximate matches.

**Try it:** Open the `Formula_Practice` sheet in the workbook and complete the task for **Find a rate from a tier table**. Compare with `Answer_Key` only after attempting it.

### Return the last matching record

**Use it when:** Retrieve the most recently appended status when data is ordered oldest to newest.

**Formula**

```excel
=XLOOKUP(H2,History[OrderID],History[Status],"Not found",0,-1)
```

**How it works:** The final -1 search mode searches from bottom to top. It returns the last matching row, not automatically the latest date unless rows are ordered by date.

![Return the last matching record - formula applied to sample spreadsheet data](../assets/formula-examples/xlookup-last.png)

**What to notice:** SO-101 = Shipped

**Workplace tip:** Sort or validate source chronology; last row means last row in the current range.

**Try it:** Open the `Formula_Practice` sheet in the workbook and complete the task for **Return the last matching record**. Compare with `Answer_Key` only after attempting it.

### Look up using two conditions

**Use it when:** Return a value when a single key is not unique, such as region plus product.

**Formula**

```excel
=XLOOKUP(H2&I2,Sales[Region]&Sales[Product],Sales[Amount],"Not found")
```

**How it works:** The lookup value concatenates the selected region and product; the lookup array combines the corresponding fields row by row.

![Look up using two conditions - formula applied to sample spreadsheet data](../assets/formula-examples/xlookup-two-criteria.png)

**What to notice:** East + Desk Lamp = $240

**Workplace tip:** If the pair occurs more than once, XLOOKUP returns the first match. Use SUMIFS for a total or FILTER for all matches.

**Try it:** Open the `Formula_Practice` sheet in the workbook and complete the task for **Look up using two conditions**. Compare with `Answer_Key` only after attempting it.

### Find a text match with wildcards

**Use it when:** Find a category when the searched product name is only partially known.

**Formula**

```excel
=XLOOKUP("*lamp*",Products[Product],Products[Category],"No match",2)
```

**How it works:** Match mode 2 enables wildcard matching. * matches any number of characters; ? matches one character.

![Find a text match with wildcards - formula applied to sample spreadsheet data](../assets/formula-examples/xlookup-wildcard.png)

**What to notice:** *lamp* = Lighting

**Workplace tip:** Use exact-match XLOOKUP for IDs; wildcard matching is more useful for searching descriptive text.

**Try it:** Open the `Formula_Practice` sheet in the workbook and complete the task for **Find a text match with wildcards**. Compare with `Answer_Key` only after attempting it.


## Dynamic arrays

### Return every open order

**Use it when:** Create a live exception list without copying or manually filtering rows.

**Formula**

```excel
=FILTER(Sales,Sales[Status]="Open","No open orders")
```

**How it works:** FILTER returns every row whose Status is Open and spills the result into neighboring cells.

![Return every open order - formula applied to sample spreadsheet data](../assets/formula-examples/filter-open.png)

**What to notice:** SO-102 and SO-103 spill into the output

**Workplace tip:** Leave the spill area clear. FILTER is available in Microsoft 365 and Excel 2021 or later.

**Try it:** Open the `Formula_Practice` sheet in the workbook and complete the task for **Return every open order**. Compare with `Answer_Key` only after attempting it.

### Filter with two AND conditions

**Use it when:** Show only records that meet every selected condition.

**Formula**

```excel
=FILTER(Sales,(Sales[Region]=H2)*(Sales[Status]="Paid"),"No matches")
```

**How it works:** Multiplication combines TRUE/FALSE arrays as AND: both region and status must match.

![Filter with two AND conditions - formula applied to sample spreadsheet data](../assets/formula-examples/filter-and.png)

**What to notice:** Only East + Paid is returned

**Workplace tip:** Use parentheses around each condition before multiplying.

**Try it:** Open the `Formula_Practice` sheet in the workbook and complete the task for **Filter with two AND conditions**. Compare with `Answer_Key` only after attempting it.

### Filter with an OR condition

**Use it when:** Build a queue containing records from either of two selected groups.

**Formula**

```excel
=FILTER(Sales,(Sales[Region]="East")+(Sales[Region]="West"),"No matches")
```

**How it works:** Addition combines TRUE/FALSE arrays as OR: a row is included when at least one condition is true.

![Filter with an OR condition - formula applied to sample spreadsheet data](../assets/formula-examples/filter-or.png)

**What to notice:** East and West rows are returned

**Workplace tip:** Use * for AND and + for OR; use distinct, clearly parenthesized tests.

**Try it:** Open the `Formula_Practice` sheet in the workbook and complete the task for **Filter with an OR condition**. Compare with `Answer_Key` only after attempting it.

### Filter orders inside a date range

**Use it when:** Show transactions within user-selected start and end dates.

**Formula**

```excel
=FILTER(Sales,(Sales[OrderDate]>=H2)*(Sales[OrderDate]<H3),"No orders in period")
```

**How it works:** The lower bound is inclusive and the next-period boundary H3 is exclusive, which works reliably if dates include times.

![Filter orders inside a date range - formula applied to sample spreadsheet data](../assets/formula-examples/filter-date-range.png)

**What to notice:** January 31 is included; February 1 is not

**Workplace tip:** Set H2 and H3 to real Excel dates, not text.

**Try it:** Open the `Formula_Practice` sheet in the workbook and complete the task for **Filter orders inside a date range**. Compare with `Answer_Key` only after attempting it.

### Create a distinct list of regions

**Use it when:** Produce a live list for filters, validation, or a report.

**Formula**

```excel
=SORT(UNIQUE(Sales[Region]))
```

**How it works:** UNIQUE removes repeated region names; SORT orders the returned list ascending.

![Create a distinct list of regions - formula applied to sample spreadsheet data](../assets/formula-examples/unique-regions.png)

**What to notice:** East, North, West

**Workplace tip:** The result spills. This is a dynamic list and updates when the source table changes.

**Try it:** Open the `Formula_Practice` sheet in the workbook and complete the task for **Create a distinct list of regions**. Compare with `Answer_Key` only after attempting it.

### Sort records by sales amount

**Use it when:** Show the largest transactions or rank records for review.

**Formula**

```excel
=SORTBY(Sales,Sales[Amount],-1)
```

**How it works:** SORTBY sorts the rows in Sales using the Amount column. -1 means descending.

![Sort records by sales amount - formula applied to sample spreadsheet data](../assets/formula-examples/sortby-top.png)

**What to notice:** Largest amount appears first

**Workplace tip:** For just the top 10, use TAKE(SORTBY(...),10) in supported Excel versions.

**Try it:** Open the `Formula_Practice` sheet in the workbook and complete the task for **Sort records by sales amount**. Compare with `Answer_Key` only after attempting it.


## Text

### Clean extra spaces in imported text

**Use it when:** Normalize names or categories copied from email, web pages, or CSV exports.

**Formula**

```excel
=TRIM(SUBSTITUTE(A2,CHAR(160)," "))
```

**How it works:** SUBSTITUTE converts nonbreaking spaces to ordinary spaces; TRIM removes leading, trailing, and repeated ordinary spaces.

![Clean extra spaces in imported text - formula applied to sample spreadsheet data](../assets/formula-examples/trim-clean.png)

**What to notice:** East Team

**Workplace tip:** CLEAN removes many nonprinting characters, but does not remove every Unicode whitespace character.

**Try it:** Open the `Formula_Practice` sheet in the workbook and complete the task for **Clean extra spaces in imported text**. Compare with `Answer_Key` only after attempting it.

### Extract an ID prefix

**Use it when:** Split a combined code into the part before a delimiter.

**Formula**

```excel
=TEXTBEFORE(A2,"-")
```

**How it works:** TEXTBEFORE returns the text before the first hyphen; TEXTAFTER returns the part after it.

![Extract an ID prefix - formula applied to sample spreadsheet data](../assets/formula-examples/textbefore.png)

**What to notice:** INV-2048 -> INV

**Workplace tip:** TEXTBEFORE and TEXTAFTER are available in modern Excel; older releases may need LEFT/FIND.

**Try it:** Open the `Formula_Practice` sheet in the workbook and complete the task for **Extract an ID prefix**. Compare with `Answer_Key` only after attempting it.

### Split one field into multiple columns

**Use it when:** Separate a combined name, code, or delimited import field.

**Formula**

```excel
=TEXTSPLIT(A2,"-")
```

**How it works:** TEXTSPLIT uses the hyphen as a column delimiter and spills pieces across adjacent cells.

![Split one field into multiple columns - formula applied to sample spreadsheet data](../assets/formula-examples/textsplit.png)

**What to notice:** East | Office

**Workplace tip:** Use TEXTJOIN to combine values later; dynamic-array output needs empty cells to spill into.

**Try it:** Open the `Formula_Practice` sheet in the workbook and complete the task for **Split one field into multiple columns**. Compare with `Answer_Key` only after attempting it.

### Combine fields while skipping blanks

**Use it when:** Build a full name or readable label from separate columns.

**Formula**

```excel
=TEXTJOIN(" ",TRUE,A2:C2)
```

**How it works:** TEXTJOIN inserts a space between values and TRUE tells Excel to ignore empty cells.

![Combine fields while skipping blanks - formula applied to sample spreadsheet data](../assets/formula-examples/textjoin.png)

**What to notice:** Asha + blank + Patel = Asha Patel

**Workplace tip:** Use a delimiter that fits the output; use CONCAT when no delimiter is needed.

**Try it:** Open the `Formula_Practice` sheet in the workbook and complete the task for **Combine fields while skipping blanks**. Compare with `Answer_Key` only after attempting it.


## Dates

### Calculate month-end dates

**Use it when:** Build month boundaries for financial and operational reports.

**Formula**

```excel
=EOMONTH(A2,0)
```

**How it works:** EOMONTH returns the final calendar day of the month containing A2. Use 1 for next month's end and -1 for last month's end.

![Calculate month-end dates - formula applied to sample spreadsheet data](../assets/formula-examples/eomonth.png)

**What to notice:** Feb 12, 2025 -> Feb 28, 2025

**Workplace tip:** Excel stores dates as numbers. Apply a date format to display the result as a date.

**Try it:** Open the `Formula_Practice` sheet in the workbook and complete the task for **Calculate month-end dates**. Compare with `Answer_Key` only after attempting it.

### Count working days and holidays

**Use it when:** Measure business turnaround time excluding weekends and listed holidays.

**Formula**

```excel
=NETWORKDAYS(A2,B2,Holidays[Date])
```

**How it works:** NETWORKDAYS counts weekdays between the start and end dates, inclusive, excluding dates in the Holidays table.

![Count working days and holidays - formula applied to sample spreadsheet data](../assets/formula-examples/networkdays.png)

**What to notice:** 5 weekdays - 1 holiday = 4

**Workplace tip:** Use NETWORKDAYS.INTL when the weekend pattern differs from Saturday and Sunday.

**Try it:** Open the `Formula_Practice` sheet in the workbook and complete the task for **Count working days and holidays**. Compare with `Answer_Key` only after attempting it.


## Finance

### Calculate gross profit and margin

**Use it when:** Measure profit contribution before operating expenses.

**Formula**

```excel
=(Revenue-Cost)/Revenue
```

**How it works:** Gross profit is revenue minus cost. Margin divides gross profit by revenue; format the result as a percentage.

![Calculate gross profit and margin - formula applied to sample spreadsheet data](../assets/formula-examples/gross-margin.png)

**What to notice:** ($240 - $150) / $240 = 37.5%

**Workplace tip:** Margin uses revenue as the denominator. Markup instead divides profit by cost.

**Try it:** Open the `Formula_Practice` sheet in the workbook and complete the task for **Calculate gross profit and margin**. Compare with `Answer_Key` only after attempting it.

### Calculate actual versus budget variance

**Use it when:** Report performance against plan in currency and percentage terms.

**Formula**

```excel
=Actual-Budget
```

**How it works:** Variance is actual minus budget. Variance percentage is (Actual-Budget)/Budget and needs an explicit zero-budget rule.

![Calculate actual versus budget variance - formula applied to sample spreadsheet data](../assets/formula-examples/variance.png)

**What to notice:** $12,000 - $10,000 = $2,000 favorable

**Workplace tip:** Favorable/unfavorable depends on whether the metric is revenue, cost, or another KPI.

**Try it:** Open the `Formula_Practice` sheet in the workbook and complete the task for **Calculate actual versus budget variance**. Compare with `Answer_Key` only after attempting it.


## Numbers

### Round a calculated currency value

**Use it when:** Apply a required precision rule to a calculation.

**Formula**

```excel
=ROUND(A2,2)
```

**How it works:** ROUND rounds to two decimal places. ROUNDUP and ROUNDDOWN always move away from or toward zero respectively.

![Round a calculated currency value - formula applied to sample spreadsheet data](../assets/formula-examples/round-currency.png)

**What to notice:** $18.376 -> $18.38

**Workplace tip:** Number formatting only changes appearance; ROUND changes the calculated value.

**Try it:** Open the `Formula_Practice` sheet in the workbook and complete the task for **Round a calculated currency value**. Compare with `Answer_Key` only after attempting it.


## Analysis

### Rank employees by sales

**Use it when:** Identify top performers or prioritize accounts for review.

**Formula**

```excel
=RANK.EQ(B2,$B$2:$B$5,0)
```

**How it works:** RANK.EQ returns the rank of B2 within the fixed range. Zero means the largest value receives rank 1.

![Rank employees by sales - formula applied to sample spreadsheet data](../assets/formula-examples/rank-sales.png)

**What to notice:** $500 -> rank 1

**Workplace tip:** The dollar signs keep the comparison range fixed when you copy the formula down.

**Try it:** Open the `Formula_Practice` sheet in the workbook and complete the task for **Rank employees by sales**. Compare with `Answer_Key` only after attempting it.

### Total only visible filtered rows

**Use it when:** Show a total that changes with a worksheet filter.

**Formula**

```excel
=SUBTOTAL(109,Sales[Amount])
```

**How it works:** Function number 109 means SUM while excluding filtered-out and manually hidden rows.

![Total only visible filtered rows - formula applied to sample spreadsheet data](../assets/formula-examples/subtotal-filtered.png)

**What to notice:** Visible subtotal = $315

**Workplace tip:** Use 9 instead of 109 if manually hidden rows should still be included.

**Try it:** Open the `Formula_Practice` sheet in the workbook and complete the task for **Total only visible filtered rows**. Compare with `Answer_Key` only after attempting it.

### Calculate a conditional weighted total

**Use it when:** Multiply values row by row and total only records matching a condition.

**Formula**

```excel
=SUMPRODUCT((Sales[Region]="East")*Sales[Units]*Sales[UnitPrice])
```

**How it works:** The region test creates 1s and 0s; SUMPRODUCT multiplies each row's units and price, then sums East-region rows.

![Calculate a conditional weighted total - formula applied to sample spreadsheet data](../assets/formula-examples/sumproduct.png)

**What to notice:** East weighted total = $240

**Workplace tip:** For a simple conditional sum, SUMIFS is clearer. Use SUMPRODUCT when row-wise multiplication is required.

**Try it:** Open the `Formula_Practice` sheet in the workbook and complete the task for **Calculate a conditional weighted total**. Compare with `Answer_Key` only after attempting it.


## Error checks

### Handle a zero denominator safely

**Use it when:** Prevent a percentage calculation from showing #DIV/0! when there is no budget.

**Formula**

```excel
=IF(B2=0,"No budget",(A2-B2)/B2)
```

**How it works:** The IF checks for zero before dividing. This is more informative than replacing every error with zero.

![Handle a zero denominator safely - formula applied to sample spreadsheet data](../assets/formula-examples/iferror-divide.png)

**What to notice:** A zero budget returns No budget

**Workplace tip:** Use IFNA for missing lookup results; reserve IFERROR for cases where any error has the same intended handling.

**Try it:** Open the `Formula_Practice` sheet in the workbook and complete the task for **Handle a zero denominator safely**. Compare with `Answer_Key` only after attempting it.


## Choosing the right tool

| Need | Start with |
|---|---|
| Return one matching attribute for each row | XLOOKUP |
| Return all rows that match conditions | FILTER |
| Sum or count rows that meet conditions | SUMIFS / COUNTIFS |
| Summarize and explore categories interactively | PivotTable |
| Clean and combine recurring source files | Power Query |
| Produce a sorted list of distinct values | SORT(UNIQUE(...)) |

## Formula safety checklist

- Test a normal value, a missing key, a duplicate key, a blank, and zero.
- Confirm IDs use the same data type on both sides of a lookup.
- Decide whether duplicate keys should return one result, all results, or a sum.
- Use real Excel dates and explicit inclusive/exclusive date boundaries.
- Avoid hiding every error with `IFERROR(...,0)`; use a message or targeted `IFNA` when appropriate.
- Reconcile important totals to a second method or source report.

## Learning references

These lessons and the sample workbook are original, but their topic coverage was cross-checked against the following learning references. No workbook content or datasets are copied from these repositories.

- [Alex The Analyst - Excel-Tutorial](https://github.com/AlexTheAnalyst/Excel-Tutorial) - its repository includes practice workbooks for common/popular functions, XLOOKUP, and an Excel project dataset.
- [shadsluiter - ExcelExamples](https://github.com/shadsluiter/ExcelExamples) - example workbook files paired with Excel tutorial material.
- [Microsoft Support: XLOOKUP function](https://support.microsoft.com/en-us/office/xlookup-function-b7fd680e-6d10-43e6-84f9-88eae8bf5929)
- [Microsoft Support: FILTER function](https://support.microsoft.com/en-us/office/filter-function-f4f7cb66-82eb-4767-8f7c-4877ad80c759)
- [Microsoft Support: Dynamic array formulas and spilled array behavior](https://support.microsoft.com/en-us/office/dynamic-array-formulas-and-spilled-array-behavior-205c6b06-03ba-4151-89a1-87a7eb36e531)

The GitHub repositories above have no license file detected, so they are credited as references only; their files/content are not redistributed here.
