# The Complete Excel Industry Handbook

This is a hands-on, single-file course for building reliable Excel reports. Every lesson uses the same canonical 10-row Sales dataset and reconciles to the same control totals.

## Table of Contents

- [Lesson 1: Get comfortable in Excel](#lesson-1-get-comfortable-in-excel)
- [Lesson 2: Excel Tables and references](#lesson-2-excel-tables-and-references)
- [Lesson 3: Totals and conditional totals](#lesson-3-totals-and-conditional-totals)
- [Lesson 4: Logic and error-safe formulas](#lesson-4-logic-and-error-safe-formulas)
- [Lesson 5: Lookups and mappings](#lesson-5-lookups-and-mappings)
- [Lesson 6: Text and date functions](#lesson-6-text-and-date-functions)
- [Lesson 7: Dynamic arrays and modern formulas](#lesson-7-dynamic-arrays-and-modern-formulas)
- [Lesson 8: Data workflows](#lesson-8-data-workflows)
- [Lesson 9: PivotTables](#lesson-9-pivottables)
- [Lesson 10: Power Query, dashboards, and automation](#lesson-10-power-query-dashboards-and-automation)
- [Career roadmap](#career-roadmap)

## Lesson 0: Set up your workbook

1. Download [industry-excel-practice.xlsx](../assets/excel-practice/industry-excel-practice.xlsx).
2. Open the `Sales` sheet and confirm that `A1:K11` contains the 10 source rows.
3. Confirm `M1:P5` contains the Products lookup table.
4. Use `Targets` for regional targets and `Holidays` for deadline calculations.
5. Use `Formula_Practice` for exercises, `Answer_Key` for completed formulas, and `Summary` for KPIs.
6. Leave the source table unchanged until a step explicitly asks you to add calculated columns.

**Mac, Windows, or Web?** Excel menu names vary slightly, but the steps are:

- Create a Table: **Insert > Table** or `Ctrl+T`
- Format Cells: `Ctrl+1`
- Filter: **Data > Filter** or `Ctrl+Shift+L`
- Flash Fill: `Data > Flash Fill` or `Ctrl+E`
- PivotTable: **Insert > PivotTable**
- Power Query: **Data > Get & Transform > From Table/Range**

When a formula is available only in a recent Excel release, the lesson will say so. Modern formulas never require a return to a second dataset.

## Canonical practice dataset

Open the [practice workbook](../assets/excel-practice/industry-excel-practice.xlsx). Convert `A1:K11` to an Excel Table named `Sales`. `Products` is `M1:P5`.

| OrderID | OrderDate | Region | Rep | ProductID | Product | Units | UnitPrice | Amount | Status | UnitCost |
|---|---:|---|---|---|---|---:|---:|---:|---|---:|
| SO-101 | 2025-01-05 | East | Asha | P-101 | Desk Lamp | 3 | $80 | $240 | Paid | $50 |
| SO-102 | 2025-01-08 | East | Asha | P-102 | Office Chair | 1 | $300 | $300 | Paid | $190 |
| SO-103 | 2025-01-12 | West | Rohan | P-103 | USB-C Hub | 2 | $45 | $90 | Open | $25 |
| SO-104 | 2025-01-19 | North | Meera | P-101 | Desk Lamp | 4 | $80 | $320 | Paid | $50 |
| SO-105 | 2025-01-25 | East | Vikram | P-104 | Monitor Stand | 2 | $110 | $220 | Open | $65 |
| SO-106 | 2025-02-02 | West | Rohan | P-102 | Office Chair | 1 | $300 | $300 | Paid | $190 |
| SO-107 | 2025-02-10 | North | Meera | P-104 | Monitor Stand | 3 | $110 | $330 | Paid | $65 |
| SO-108 | 2025-02-14 | East | Asha | P-103 | USB-C Hub | 4 | $45 | $180 | Paid | $25 |
| SO-109 | 2025-02-20 | West | Kabir | P-101 | Desk Lamp | 2 | $80 | $160 | On Hold | $50 |
| SO-110 | 2025-02-27 | North | Meera | P-103 | USB-C Hub | 1 | $45 | $45 | Open | $25 |

| ProductID | Product | Category | StandardCost |
|---|---|---|---:|
| P-101 | Desk Lamp | Lighting | $50 |
| P-102 | Office Chair | Furniture | $190 |
| P-103 | USB-C Hub | Accessories | $25 |
| P-104 | Monitor Stand | Ergonomics | $65 |

**Canonical control totals**

| Check | Exact result |
|---|---:|
| Total Sales | $2,185 |
| East | $940 |
| East + Paid | $720 |
| January 2025 | $1,170 |
| February 2025 | $1,015 |
| Open orders | 3 |

Use these totals after every major workflow. If a result differs, check the source range, filters, date boundaries, table name, or formula types before assuming the calculation is wrong.

> **Practice convention:** Put criteria in blue cells, source ranges in yellow, and the output in a green cell. In the workbook, use `Formula_Practice` for prompts and `Answer_Key` for solutions after attempting each task.

## Lesson 1: Get comfortable in Excel

### 1.1 Anatomy of the Excel grid

An Excel file is a **workbook** containing one or more **worksheets** (the tabs at the bottom).

- **Cell address:** The column letter and row number where a cell is located. For example, `I2` is column I, row 2; in this workbook it contains `$240`.
- **Range:** A rectangular block of cells written with a colon, such as `A1:K11`.
- **Name Box:** At the top-left, it shows the active cell address or Table name. Type an address such as `I2` and press `Enter` to jump there.
- **Formula Bar (`fx`):** Shows the selected cell's underlying value or formula, even when the grid displays a formatted result.

### 1.2 Essential keyboard navigation

These shortcuts help you move around large sheets without scrolling:

| Shortcut (Windows / Mac) | What it does |
|---|---|
| `Ctrl + Arrow` / `Cmd + Arrow` | Jumps to the edge of the current data region in that direction |
| `Ctrl + Shift + Arrow` / `Cmd + Shift + Arrow` | Extends the selection to the edge of the data region |
| `F2` (or `Control + U` on Mac) | Edits the active cell |
| `Ctrl + Z` / `Cmd + Z` | Undoes the last action |

### 1.3 Formulas and data types

1. **Every formula starts with `=`.** `=3*80` calculates to `240`; `3*80` without the equals sign is text.
2. **Excel follows order of operations:** Parentheses, exponents, multiplication/division, then addition/subtraction. Use parentheses to make the intended calculation clear, for example `=(240-150)/240`.
3. **Dates are serial numbers.** Excel stores dates as sequential numbers; `45672` represents January 15, 2025. If a date displays as `45672`, select it, press `Ctrl+1`, and choose **Date** with a format such as `yyyy-mm-dd`. Formatting changes its display, not its stored value.
4. **Percentages are decimals.** A stored value of `0.15` displays as `15%` when formatted as a percentage.
5. **`###` is usually a display issue, not an error.** Widen the column, or double-click the right border of its column header to AutoFit.

### 1.4 Fill handle and Paste Special

The **Fill Handle** is the small square at the bottom-right corner of a selected cell. Hover over it until the pointer becomes a thin black `+`, then double-click to copy a formula down alongside adjacent data.

After copying with `Ctrl+C`, open **Paste Special** with `Ctrl+Alt+V`:

| Paste choice | Key | Use |
|---|---|---|
| Values | `V` | Pastes calculated numbers or text without formulas |
| Formulas | `F` | Pastes formula logic |
| Formats | `T` | Pastes number formats, fonts, and borders |

### 1.5 Relative and absolute cell references

Suppose `B2` contains Units (`3`) and `F1` contains a fixed commission rate (`10%`). If you copy `=B2*F1` down one row, Excel adjusts both references to `=B3*F2`. Lock the rate with `=B2*$F$1`; while editing a reference, press `F4` to cycle through its lock modes:

- `$F$1` locks both column and row.
- `F$1` locks row 1 but allows the column to move.
- `$F1` locks column F but allows the row to move.

### 1.6 Workbook sheet architecture

Use this architecture when the report grows beyond a single sheet:

```text
01_Raw_Data       Untouched source
02_Clean_Data     Reproducible cleaning
03_Calculations   Business rules
04_Summary        PivotTables or formula summaries
05_Dashboard      Executive presentation
06_Control_Checks Totals and exception counts
```

## Lesson 2: Excel Tables and structured references

Before writing business formulas, convert the raw range into an **Excel Table**. Tables expand when records are appended, fill calculated-column formulas down automatically, and replace cryptic cell coordinates with readable field names.

### 2.1 Create and name the Table

1. Click any cell in `A1:K11`.
2. Press `Ctrl+T` (or choose **Insert > Table**), confirm **My table has headers**, and select **OK**.
3. On **Table Design**, change the Table Name from `Table1` to `Sales`.
4. Keep one record per row and one field per column.

You do not have to memorize the bracket syntax. Start a formula with `=`, then click a Table cell or column as you build it; Excel inserts the structured reference.

### 2.2 Structured reference syntax

The basic pattern is `TableName[ColumnName]`. Inside a calculated column, `@` means “this row.”

| Syntax | What it selects | Example |
|---|---|---|
| `[@Column]` | This row's value in a column (inside the Table) | `=[@Units]*[@UnitPrice]` |
| `Sales[Amount]` | All data rows in one column, excluding headers and totals | `=SUM(Sales[Amount])` |
| `Sales[[Units]:[Amount]]` | Data rows across adjacent columns, Units through Amount | `=SUM(Sales[[Units]:[Amount]])` |
| `Sales[#Headers]` | The header row | `=COUNTA(Sales[#Headers])` |
| `Sales[#Data]` | Data rows across the Table, excluding headers and totals | `=ROWS(Sales[#Data])` |
| `Sales[#All]` | The full Table, including headers and any Total Row | Useful when a formula needs the entire Table |
| `Sales[[#Totals],[Amount]]` | The Amount cell in the Total Row | Available when the Total Row is on |

### 2.3 Lock a structured column when filling sideways

A structured reference such as `Sales[Region]` can adjust to a neighboring Table column when a formula is filled horizontally. To keep the same column, use the explicit start-to-end form:

```excel
=SUMIFS(Sales[[Amount]:[Amount]],Sales[[Region]:[Region]],"East")
```

The repeated column names keep `Amount` and `Region` from shifting when the formula is copied sideways.

### 2.4 Use built-in Table features

- **Total Row:** On **Table Design**, check **Total Row** (in supported Excel versions, `Ctrl+Shift+T` toggles it). Click a Total Row cell to choose Sum, Average, Count, Max, or Min. For Amount, Excel uses a `SUBTOTAL` calculation such as `=SUBTOTAL(109,Sales[Amount])`; it ignores rows hidden by a filter.
- **Slicers:** Select a cell in `Sales`, then choose **Table Design > Insert Slicer** and select fields such as `Region` or `Status` to add clickable filters.

**Why this matters at work:** A fixed range such as `I2:I11` misses appended rows; `Sales[Amount]` expands with the Table.

## Lesson 3: Totals and conditional totals

### Totals

```excel
=SUM(Sales[Amount])
=SUMIF(Sales[Region],"East",Sales[Amount])
=COUNTA(Sales[OrderID])
=COUNTIF(Sales[Status],"Open")
```

These formulas return `$2,185`, `$940`, `10`, and `3` respectively.

Use `COUNT` for real numeric values and `COUNTA` for populated records. In this dataset, `COUNT(Sales[Units])` is `10`.

### SUMIFS and exact criteria

```excel
=SUMIFS(Sales[Amount],Sales[Region],"East",Sales[Status],"Paid")
```

It returns **$720**. Put `East` in `C14` and `Paid` in `D14`, then make the formula dynamic:

```excel
=SUMIFS(Sales[Amount],Sales[Region],C14,Sales[Status],D14)
```

See [SUMIFS multi-criteria](../assets/formula-examples/02-sumifs-multi-criteria.png).

### Date-window totals

```excel
=SUMIFS(Sales[Amount],Sales[OrderDate],">="&DATE(2025,1,1),
        Sales[OrderDate],"<"&DATE(2025,2,1))
```

The less-than boundary prevents February 1 from entering January. January is `$1,170`; February is `$1,015`.

### SUMPRODUCT with safe commas

Use comma-separated arrays:

```excel
=SUMPRODUCT(--(Sales[Region]="East"),Sales[Units],Sales[UnitPrice])
```

The double unary (`--`) converts `TRUE/FALSE` to `1/0`. Commas let Excel process arrays independently; `*` syntax can attempt numeric multiplication on text and return `#VALUE!`.

## Lesson 4: Logic and error-safe formulas

### IFS

```excel
=IFS([@Amount]>=300,"High",[@Amount]>=150,"Medium",TRUE,"Low")
```

In row 2, Amount `$240` returns **Medium**. IFS is clearer than several nested IF statements when rules are ordered. See [IFS service tiers](../assets/formula-examples/03-ifs-service-tiers.png).

### Gross margin

```excel
=([@Amount]-([@Units]*[@UnitCost]))/[@Amount]
```

On a copied `03_Calculations` sheet, add `GrossProfit` as column L with this formula:

```excel
=[@Amount]-([@Units]*[@UnitCost])
```

Then calculate Gross Margin from the new column:

```excel
=IF([@Amount]=0,"No Sales",[@GrossProfit]/[@Amount])
```

### Budget variance

In `Summary`, if actual sales is `C2` and target sales is `D2`:

```excel
=C2-D2
=IF(D2=0,"No Target",(C2-D2)/D2)
```

See [safe divide](../assets/formula-examples/04-iferror-safe-divide.png).

### MAXIFS and recent order

```excel
=MAXIFS(Sales[OrderDate],Sales[Rep],H2)
```

If `H2` is `Asha`, this returns `2025-02-14`, the latest order date for Asha.

### LET

```excel
=LET(margin,[@Amount]-[@UnitCost]*[@Units],
      IF(margin<0,"Loss",margin))
```

`LET` names intermediate values for readability and avoids repeating a calculation.

### Error handling

Use `IFERROR` only for a deliberately defined fallback:

```excel
=IFERROR([@GrossProfit]/[@Amount],"No Sales")
```

It does not fix source errors. Investigate `#REF!`, `#VALUE!`, `#N/A`, and wrong types before masking them.

## Lesson 5: Lookups and mappings

### XLOOKUP

```excel
=XLOOKUP([@ProductID],Products[ProductID],Products[Category],"Unmapped")
```

In the Sales row for SO-101, this returns **Lighting**. It requires a compatible Excel version and exact matching. See [XLOOKUP](../assets/formula-examples/05-xlookup-exact-and-left.png).

### INDEX + MATCH for older Excel

```excel
=INDEX(Products[Category],MATCH([@ProductID],Products[ProductID],0))
```

`MATCH` searches the four data values in `Products[ProductID]` and returns position `1` for P-101. `INDEX` returns the first Category value, **Lighting**. The header is not part of `Products[ProductID]`. See [INDEX/MATCH](../assets/formula-examples/06-index-match-legacy.png).

### SWITCH exact mapping

```excel
=SWITCH([@Region],"East","Zone 1","West","Zone 2","North","Zone 3","Other")
```

Use SWITCH for exact text matches. `IFS` is useful for ordered numeric rules.

## Lesson 6: Text and date functions

### LEFT, MID, RIGHT, and FIND

Use the OrderID in the current Sales row, `SO-101`, to build each function separately:

```excel
=LEFT([@OrderID],2)
```

LEFT returns `SO`.

```excel
=FIND("-",[@OrderID])
```

FIND returns `3`, the position of the hyphen. FIND is case-sensitive; use SEARCH for a case-insensitive search.

```excel
=MID([@OrderID],FIND("-",[@OrderID])+1,3)
```

MID returns `101`. RIGHT can also extract the final three characters:

```excel
=RIGHT([@OrderID],3)
```

RIGHT returns `101`. No value in this guide relies on TEXTSPLIT in older Excel.

### TRIM and NUMBERVALUE

```excel
=TRIM("  Asha   Patel  ")
```

TRIM returns `Asha Patel`.

```excel
=NUMBERVALUE("1,250.50")
```

NUMBERVALUE returns `1250.5`.

Use Flash Fill (`Ctrl+E`) to split example values visually:

1. In `FirstName`, type `Asha` beside `Asha Patel`.
2. Continue typing a few recognizable results.
3. Select the target range and press `Ctrl+E`.

For text dates such as `20250105`, use **Data > Text to Columns**:

1. Select the text-date column.
2. Choose `Fixed width` or `Delimited` as appropriate.
3. In **Column data format**, choose **Date: YMD**.
4. Finish and verify that sorting and date formulas work.

### Date deadlines

```excel
=EDATE([@OrderDate],3)
=WORKDAY([@OrderDate],5,Holidays[Date])
=EOMONTH([@OrderDate],0)
=NETWORKDAYS([@OrderDate],EDATE([@OrderDate],1),Holidays[Date])
```

These examples are calculated columns in `Sales`: `EDATE` shifts the order date by three months, `WORKDAY` adds five working days, `EOMONTH` returns that month's end, and `NETWORKDAYS` counts working days from the order date through the same date one month later. `Holidays[Date]` excludes listed holidays. See [dates](../assets/formula-examples/10-dates-eomonth-networkdays.png).

## Lesson 7: Dynamic arrays and modern formulas

These functions require Microsoft 365 or a compatible Excel release.

### FILTER

```excel
=FILTER(Sales[#Data],(Sales[Region]="East")*(Sales[Status]="Paid"),"None")
```

It spills the three matching rows: SO-101, SO-102, and SO-108. The blue spill border should contain the result. See [FILTER spill](../assets/formula-examples/07-filter-dynamic-spill.png).

### SORT and UNIQUE

```excel
=SORT(UNIQUE(Sales[Region]))
```

The result is East, North, West.

```excel
=SORTBY(Sales[#Data],Sales[Amount],-1)
```

This sorts the rows by `Amount` descending without relying on a column number. To remove a dynamic result, delete only the formula in the top-left spill cell.

See [SORT/UNIQUE](../assets/formula-examples/08-sort-unique-dropdown.png) and [TEXT/TRIM](../assets/formula-examples/09-textsplit-and-trim.png).

## Lesson 8: Data workflows

### Clean and standardize

1. Preserve the delivered file.
2. Convert `A1:K11` to a Table named `Sales`.
3. Check required IDs, date types, numeric types, and unique `OrderID`.
4. Use consistent casing and no invisible leading/trailing spaces.
5. Reconcile to `$2,185` and 10 rows.

### Duplicate check

The safe structured formula is:

```excel
=COUNTIF(Sales[OrderID],[@OrderID])>1
```

To apply it with Conditional Formatting:

1. Select `=$A$2:$K$11`.
2. Choose **Home > Conditional Formatting > New Rule > Use a formula**.
3. Enter `=AND($A2<>"",COUNTIF(Sales[OrderID],$A2)>1)`.
4. Use a red fill and test by temporarily changing a copied row's OrderID to an existing key.
5. Remove the test copy afterward and reconcile the source again.

### Flash Fill and Text to Columns

For names, enter the intended split, then press `Ctrl+E`. For `YYYYMMDD` text dates, use **Data > Text to Columns** and choose **Date: YMD**.

### Remove duplicates

Define the business key first. On `Sales`, `OrderID` is the key. Keep a source copy, use **Data > Remove Duplicates**, and verify row count and sales total afterward.

## Lesson 9: PivotTables

### Build it

1. Select a cell in `Sales`.
2. Choose **Insert > PivotTable > New Worksheet**.
3. Drag `Region` to **Rows**.
4. Drag `OrderDate` to **Columns**, right-click a date, and choose **Group > Months**.
5. Drag `Amount` to **Values** and set **Sum**.
6. Drag `Status` to **Filters**.
7. Add `Status` as a slicer and `OrderDate` as a timeline.

The canonical result is:

| Region | Jan | Feb | Grand Total |
|---|---:|---:|---:|
| East | $760 | $180 | $940 |
| North | $320 | $375 | $695 |
| West | $90 | $460 | $550 |
| **Grand Total** | **$1,170** | **$1,015** | **$2,185** |

Verify the PivotTable result row by row:

- East: 240+300+220+180 = $940
- North: 320+330+45 = $695
- West: 90+300+160 = $550
- Monthly totals = $1,170 and $1,015

See [PivotTable region/month](../assets/formula-examples/11-pivottable-region-quarter.png).

### Slicer and report connections

Choose **PivotTable Analyze > Insert Slicer > Status** and **Insert Timeline > OrderDate**. If the slicer controls several PivotTables, use **Slicer Tools > Report Connections** and select every PivotTable that should respond.

Use **Show Values As > % of Grand Total** only when the audience needs proportion, not for a second currency total.

**Why this matters at work:** A PivotTable is only trustworthy when Sum/Count, source Table, status filter, and date boundaries match the KPI definition.

## Lesson 10: Power Query, dashboards, and automation

### Power Query recipe 1: clean Sales

1. Select `Sales` and choose **Data > From Table/Range**.
2. Trim whitespace from `Rep` with **Transform > Format > Trim**.
3. Use **Format > Capitalize Each Word** for `Rep`.
4. Set `OrderDate` to **Date**, `Units` and `Amount` to **Whole Number** or **Decimal Number**, and `ProductID` to **Text**.
5. Choose **Close & Load** to a new worksheet or connection-only staging query.
6. Refresh and reconcile the loaded result to 10 rows and `$2,185`.

### Power Query recipe 2: merge Products

1. Create queries for `Sales` and `Products`.
2. In `Sales`, choose **Home > Merge Queries**.
3. Select `ProductID` in both tables.
4. Choose `Left Outer` join and expand `Category` and `StandardCost` from Products.
5. Add a custom column:

   ```text
   [Amount] - ([Units] * [StandardCost])
   ```

6. Keep unmatched rows visible and investigate them; do not silently load only matched results.

### Power Query recipe 3: unpivot Targets

For a wide table `Region | Jan | Feb | Mar`:

1. Select `Jan`, `Feb`, and `Mar`.
2. Choose **Transform > Unpivot Columns**.
3. Rename the output columns `Month` and `Target`.
4. Convert `Month` to a date or keep a controlled month table; load the result to a worksheet or Data Model.

The long shape is easier for PivotTables and charts.

### Executive dashboard

Create one 1-page dashboard using the PivotTables and controlled cells:

**Top: 4 KPI cards**

| KPI | Formula | Format |
|---|---|---|
| Total Revenue | `=Summary!C4` | `$#,##0` |
| Gross Profit | `=Summary!C10` | `$#,##0` |
| Gross Margin % | `=Summary!C11` | `0.0%` |
| Open Orders | `=Summary!C9` | `0` |

**Middle: 3 visuals**

- Monthly Revenue Trend: line chart
- Revenue by Region: sorted horizontal bar
- Revenue by Category: column chart

**Side/top: interactive filters**

Add Region and Status slicers and connect all PivotCharts through **Report Connections**. Test each filter and compare the cards with the source.

See [executive dashboard](../assets/formula-examples/12-executive-dashboard.png).

### Automation

Start with no-code automation:

1. Keep the source in an Excel Table.
2. Use Power Query for imports and cleaning.
3. Choose **Data > Refresh All** after source updates.

For a repetitive desktop formatting or PDF-export task, record a macro with **View > Macros > Record Macro**. Name it descriptively, choose a shortcut, perform the task once, and stop recording.

Office Scripts is for supported M365 web workflows. A basic TypeScript example:

```typescript
function main(workbook: ExcelScript.Workbook) {
  const sheet = workbook.getWorksheet("Dashboard");
  const range = sheet.getUsedRange();
  range.getFormat().setHorizontalAlignment(ExcelScript.HorizontalAlignment.left);
}
```

VBA remains an advanced desktop option:

```vba
Sub RefreshAllData()
    On Error GoTo RefreshFailed
    ThisWorkbook.RefreshAll
    Application.CalculateUntilAsyncQueriesDone
    MsgBox "Refresh requests completed. Validate the output.", vbInformation
    Exit Sub
RefreshFailed:
    MsgBox "Refresh did not complete: " & Err.Description, vbExclamation
End Sub
```

Test async refreshes against the real workbook. A completed VBA call is not proof that every connector loaded successfully.

## Career roadmap

**Stage 1: Core Excel (this guide)** — Tables, formulas, PivotTables, Power Query, dashboards, and controls.

**Stage 2: Power Pivot and DAX** — CALCULATE, filter context, star schemas, calendar tables, relationships, and measures.

**Stage 3: SQL** — SELECT, JOIN, WHERE, GROUP BY, window functions, and controlled extraction of governed source data.

**Stage 4: Power BI** — semantic models, reusable measures, interactive reports, publishing, workspace permissions, and scheduled refresh.

The progression is cumulative: strong Excel fundamentals make the later BI concepts easier to understand and verify.
