# Progressive Excel Projects

These projects form a guided learning path from beginner to advanced. Complete them in order. Each project reuses the same 10-row [`Sales` and `Products` workbook](../assets/excel-practice/industry-excel-practice.xlsx), so answers stay comparable and every workbook should reconcile to:

| Control | Expected result |
|---|---:|
| Total Sales | $2,185 |
| East Sales | $940 |
| East + Paid | $720 |
| January Sales | $1,170 |
| February Sales | $1,015 |
| Open Orders | 3 |

## How to finish every project

1. Make a copy of the practice workbook. Never edit the original source table.
2. Put untouched source data in `Sales`, `Products`, `Targets`, or `Holidays`.
3. Create new worksheets for calculations and presentation.
4. Use Tables, formulas, or PivotTables instead of typing answers by hand.
5. Add an `00_Checks` sheet with row count, key count, totals, date range, and refresh date.
6. Compare outputs with the control table above.
7. Add a short README section containing: business question, source, definitions, assumptions, and refresh process.

When a formula is not available in your Excel version, use the version-free alternative described in the procedure.

---

## Project 1: Format a professional sales table

**Level:** Beginner
**Estimated time:** 20–30 minutes
**Skills:** navigation, data types, Table formatting, Freeze Panes

**Business question:** How should a source table be prepared so it is easy to read and safe to analyze?

### Step-by-step procedure

1. Open `Sales`, select `A1:K11`, and press `Ctrl+T`.
2. Confirm **My table has headers** and name the Table `Sales`.
3. Format the `OrderDate` column as `yyyy-mm-dd`.
4. Format `UnitPrice`, `Amount`, and `UnitCost` with `$#,##0`.
5. Rename the worksheet tab to `01_Source_Sales`.
6. Select `A2` and use **View > Freeze Panes > Freeze Top Row**.
7. Turn filters on and filter `Region` to `East`.
8. Clear the filter and filter `Status` to `Open`.
9. Add a visible note on a separate `01_Source_Sales_Notes` sheet: table name, source grain, row count, and update owner.

### Your deliverable

- A formatted and named Sales Table
- Freeze Panes and filters working
- `Source grain: one row per order`
- A control note showing 10 source rows and `$2,185` total

### Check

Clear every filter. `=COUNTA(Sales[OrderID])` should return `10`.

---

## Project 2: Sort, filter, and flag exceptions

**Level:** Beginner
**Estimated time:** 30–45 minutes
**Skills:** filters, sorting, conditional formatting, data validation

**Business question:** Which orders are open, and which rows need an operations review?

### Step-by-step procedure

1. Copy `Sales` to `02_Order_Review`.
2. Sort `Amount` from largest to smallest.
3. Filter `Status = Open`; there should be three rows.
4. Add `Data Validation > List` to the Status column using `Paid,Open,On Hold`.
5. Apply **Conditional Formatting > Highlight Cell Rules**:
   - Open: orange fill
   - On Hold: red fill
   - Paid: green fill
   - Duplicate key: select `A2:K11`, choose **New Rule > Use a formula**, enter `=AND($A2<>"",COUNTIF(Sales[OrderID],$A2)>1)`, and use a red border/fill.
6. In `L1`, enter `Duplicate Check`.
7. In `L2`, enter:

```excel
=COUNTIF(Sales[OrderID],[@OrderID])>1
```

Double-click the Fill Handle to copy the formula.

8. Filter `Duplicate Check = TRUE` and expect no records.
9. Confirm the open sales total by writing:

```excel
=SUMIFS(Sales[Amount],Sales[Status],"Open")
```

Expected result: `$310`.

### Deliverable

- Filtered view of open orders
- Status validation and conditional formatting
- Duplicate helper column
- Exception summary

---

## Project 3: Build an order-calculation sheet

**Level:** Beginner / intermediate
**Estimated time:** 45–60 minutes
**Skills:** relative and absolute references, `SUM`, `SUMIF`, `SUMIFS`, `COUNTIF`

**Business question:** What is the sales and gross profit by status and region?

### Step-by-step procedure

1. Copy `Sales` to `03_Calculations`.
2. Add `GrossProfit` as column L:

```excel
=[@Amount]-([@Units]*[@UnitCost])
```

3. Add `GrossMarginPct` as column M:

```excel
=IF([@Amount]=0,0,[@GrossProfit]/[@Amount])
```

4. Format Gross Margin as `0.0%`.
5. Create `03_Summary` with these measures:

```text
Total Revenue:       =SUM(Sales[Amount])
East Revenue:        =SUMIF(Sales[Region],"East",Sales[Amount])
East + Paid Revenue: =SUMIFS(Sales[Amount],Sales[Region],"East",Sales[Status],"Paid")
January Revenue:     =SUMIFS(Sales[Amount],Sales[OrderDate],">="&DATE(2025,1,1),Sales[OrderDate],"<"&DATE(2025,2,1))
February Revenue:    =SUMIFS(Sales[Amount],Sales[OrderDate],">="&DATE(2025,2,1),Sales[OrderDate],"<"&DATE(2025,3,1))
Open Orders:         =COUNTIF(Sales[Status],"Open")
Total Gross Profit:  =SUM(Sales[GrossProfit])
```

6. Use named label cells for East and Paid, then replace literal `"East"` and `"Paid"` with those cells.
7. Create a second summary for Region / Paid / Open / On Hold using `SUMIFS`.

### Deliverable

- Calculated line profit and margin
- Formula-based KPI summary
- A control-check table

### Check

Gross profit must equal `$855`. Recalculate `2185 - (3*50 + 1*190 + ... )` independently before publishing.

---

## Project 4: Use Excel lookups and exact mappings

**Level:** Intermediate
**Estimated time:** 45–60 minutes
**Skills:** `XLOOKUP`, `INDEX/MATCH`, `SWITCH`, exact matches

**Business question:** What category and standard cost belong to each product?

### Step-by-step procedure

1. Copy `Sales` to `04_Lookups`.
2. Add `Category` as column N.
3. Use modern lookup syntax:

```excel
=XLOOKUP([@ProductID],Products[ProductID],Products[Category],"Unmapped")
```

4. Add `StandardCostLookup` as column O:

```excel
=XLOOKUP([@ProductID],Products[ProductID],Products[StandardCost],"Unmapped")
```

5. Recreate one lookup with the backward-compatible formula:

```excel
=INDEX(Products[Category],MATCH([@ProductID],Products[ProductID],0))
```

6. Add `Zone` as column P:

```excel
=SWITCH([@Region],"East","Zone 1","West","Zone 2","North","Zone 3","Other")
```

7. Create an exceptions check that counts blank or `Unmapped` results.

### Deliverable

- Category and standard cost for all 10 rows
- One working INDEX/MATCH comparison
- Zone mapping
- No unmapped products

### Check

P-101 must return `Lighting`; P-102 must return `Furniture`; P-103 must return `Accessories`; P-104 must return `Ergonomics`.

---

## Project 5: Clean text and calculate dates

**Level:** Intermediate
**Estimated time:** 45–60 minutes
**Skills:** `TRIM`, `LEFT`, `MID`, `RIGHT`, `FIND`, `TEXTSPLIT`, Flash Fill, Text to Columns, `EDATE`, `WORKDAY`

**Business question:** How can mixed text and date formats be converted into reliable fields?

### Step-by-step procedure

1. In `05_Text_Dates`, create a copy of `Sales`.
2. Practice Flash Fill in a separate helper block:
   - Enter `Asha Patel`, `Rohan Shah`, and `Meera Rao` in source rows.
   - Enter `Asha` beside the first example and `Rohan` beside the second.
   - Select the helper result range and press `Ctrl+E`.
3. Practice Text to Columns with text `20250105`:
   - Select the text-date column.
   - Choose **Data > Text to Columns**.
   - Choose `Fixed width` or `Delimited`.
   - Select **Date: YMD**.
4. Add `ContractRenewal`:

```excel
=EDATE([@OrderDate],3)
```

5. Add `SLADate`:

```excel
=WORKDAY([@OrderDate],5,Holidays[Date])
```

6. Split `SO-101` from the first helper row using:

```excel
=TEXTSPLIT([@OrderID],"-")
```

On older Excel, use `LEFT`, `MID`, and `RIGHT` instead.

7. Flag any deadline that is a Saturday or Sunday in a helper column.

### Deliverable

- Real date values
- Flash Fill and Text-to-Columns examples
- Renewal and SLA date columns
- Backward-compatible text formulas

---

## Project 6: Build a PivotTable report

**Level:** Intermediate / advanced
**Estimated time:** 60–75 minutes
**Skills:** PivotTables, grouping, slicers, timelines, reconciliation

**Business question:** What are January and February sales by region and status?

### Step-by-step procedure

1. Select a cell in `Sales`.
2. Choose **Insert > PivotTable > New Worksheet**.
3. Place `Region` in Rows.
4. Place `OrderDate` in Columns.
5. Right-click a date and choose **Group > Months**.
6. Place `Amount` in Values and set **Sum**.
7. Place `Status` in Filters.
8. Insert a Status Slicer.
9. Insert an OrderDate Timeline.
10. Add a second PivotTable for Status and Sum of Amount.
11. Reconcile the no-filter grand total to `$2,185`.

Expected region totals:

| Region | January | February | Total |
|---|---:|---:|---:|
| East | $760 | $180 | $940 |
| North | $320 | $375 | $695 |
| West | $90 | $460 | $550 |

### Deliverable

- Region/month PivotTable
- Status PivotTable
- Slicer and Timeline
- Grand-total reconciliation sheet

---

## Project 7: Create a Power Query and dashboard workflow

**Level:** Advanced
**Estimated time:** 2–3 hours
**Skills:** Power Query, merge, unpivot, charting, KPI cards, slicers

**Business question:** Can the Sales workbook refresh, reconcile, and present an executive dashboard without manual retyping?

### Step-by-step procedure

1. Create a query from `Sales` using **Data > From Table/Range**.
2. Trim and clean text, set `OrderDate` to Date, and set Units/Amount/Cost to numeric types.
3. Merge the query with `Products` on `ProductID`, using **Left Outer**.
4. Expand `Category` and `StandardCost`.
5. Add Gross Profit:

```text
[Amount] - ([Units] * [UnitCost])
```

6. Close and Load as a connection or output table.
7. Create a `Targets` query from the long/wide regional table.
8. Unpivot Jan–Mar and load the normalized table.
9. Create summary PivotTables for month, region, category, and status.
10. Create a dashboard with:
    - Total Revenue KPI
    - Gross Profit KPI
    - Gross Margin KPI
    - Open Orders KPI
    - Monthly line chart
    - Region horizontal bar chart
    - Category column chart
11. Connect Region and Status slicers to every PivotChart.
12. Add source, refresh date, and filter scope to the dashboard.

### Deliverable

- Repeatable Sales cleaning query
- Products merge query
- Unpivoted Targets query
- One-page dashboard
- Refresh and reconcile instructions

### Dashboard check

The dashboard must show `$2,185` Revenue and `3` Open Orders with no filters.

---

## Project 8: Add safe automation

**Level:** Advanced
**Estimated time:** 2–3 hours
**Skills:** Macro Recorder, Office Scripts, VBA, Refresh All, validation

**Business question:** How can routine formatting and refresh be repeated safely?

### Step-by-step procedure

1. First complete the refresh manually using **Data > Refresh All**.
2. Record a five-minute macro:
   - Filter open orders
   - Apply a bold title format
   - Set currency formats
   - Export or save a copy
   - Stop recording
3. Test the macro twice with the original data.
4. In Office Scripts, format the Dashboard sheet title and used range.
5. Keep VBA as a desktop-only last step:

```vba
Sub RefreshAllData()
    On Error GoTo RefreshFailed
    ThisWorkbook.RefreshAll
    Application.CalculateUntilAsyncQueriesDone
    MsgBox "Refresh requests completed. Reconcile outputs.", vbInformation
    Exit Sub
RefreshFailed:
    MsgBox "Refresh failed: " & Err.Description, vbExclamation
End Sub
```

6. Reconcile row count and total after every refresh.

### Deliverable

- Recorded macro or Office Script
- Reusable refresh process
- Failure message or recovery instructions
- Reconciliation evidence

---

## Final unsolved challenges

Do not open the Answer_Key while attempting these. State all assumptions before calculating.

1. **Sales by representative:** Build Rep-level revenue and gross profit. Which rep contributes the most revenue?
2. **Zero-target variance:** Calculate actual minus target for each region. Define the result when target is zero.
3. **Late-status exception:** Create a list of Open or On Hold orders sorted by date.
4. **Product concentration:** Calculate each product's percentage of total sales.
5. **Dynamic region selection:** Use data validation to choose a region and return its revenue with `SUMIFS`.
6. **Dynamic array report:** Filter paid orders and spill the OrderID and Amount only.
7. **Most recent order:** Use `MAXIFS` to return the latest order date for a selected rep.
8. **Month trend:** Build a month/region matrix that totals `$2,185`.
9. **Refresh test:** Insert a new Sales row, refresh, and verify that the Table and PivotTable include it.
10. **Executive review:** Identify one misleading chart and rebuild it with better units, scope, or labels.

For each challenge, submit the formula, result, control check, and one sentence explaining why the result is valid.
