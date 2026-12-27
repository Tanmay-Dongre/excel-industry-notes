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

## Your Learning Tracker

- [ ] 🧭 Lesson 1: Get comfortable in Excel
- [ ] 📋 Lesson 2: Excel Tables and structured references
- [ ] 🧮 Lesson 3: Totals and conditional totals
- [ ] 🧠 Lesson 4: Logic and error-safe formulas
- [ ] 🔍 Lesson 5: Lookups and mappings
- [ ] 📅 Lesson 6: Text and date functions
- [ ] ⚡ Lesson 7: Dynamic arrays and modern formulas
- [ ] 🧹 Lesson 8: Data workflows
- [ ] 📊 Lesson 9: PivotTables
- [ ] 🚀 Lesson 10: Power Query, dashboards, and automation

---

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

---

## 🧭 Lesson 1: Get comfortable in Excel

### 1.1 Read the workbook before touching it

> [!NOTE]
> **When you need this:** A manager sends you a workbook and asks you to verify one number. Before changing any formula, identify the right sheet, row, column, and displayed value.

A workbook is the entire file. A worksheet is one tab in that file. Use this visual map:

| Excel part | What it shows | Sales example |
|---|---|---|
| Name Box | Active address or selected Table name | `I2` or `Sales` |
| Formula Bar | The real formula or raw value | `240`, or `=[@Units]*[@UnitPrice]` |
| Cell | Intersection of a column and row | `I2` holds `$240` |
| Range | Rectangular block | `A1:K11` contains the source data |
| Worksheet tab | One section of the workbook | `Sales`, `Products`, `Summary` |

**Try it visually**

1. On `Sales`, click the Amount in the first row. The Name Box should show `I2`.
2. Look at the Formula Bar. If the Amount column contains a formula, the Formula Bar shows the formula; otherwise it shows `240`.
3. Select `A1:K11`. The selection is a range, not a single cell.
4. Use the Name Box to type `I2` and press `Enter`; Excel jumps directly to that cell.

### 1.2 Formula anatomy and data types

> [!NOTE]
> **When you need this:** You receive a sales requirement such as “calculate 3 units at $80 each.”

Plain-English syntax:

```text
= Units  ×  Unit price
  |       |
  3       80
```

Examples:

```excel
=3*80
=B2*H2
=(240-150)/240
```

`=3*80` returns `240`. Excel follows **PEMDAS**: parentheses, exponents, multiplication/division, then addition/subtraction. `=(240-150)/240` makes the margin calculation explicit and returns `37.5%` when the result is percentage-formatted.

Excel stores different values as:

- **Text:** `"SO-101"` or `"East"`
- **Numbers:** `240`
- **Dates:** serial values such as `45672`, displayed as January 15, 2025
- **Percentages:** `0.15`, displayed as `15%`

If a date shows as `45672`, press `Ctrl+1`, choose **Date**, and select `yyyy-mm-dd`. This changes display, not the underlying date.

> [!WARNING]
> **Common beginner mistake & fix:** Typing `3*80` without `=` makes Excel store text. Add `=` first. If a number fills with `###`, the column is too narrow; double-click the column-header border to AutoFit.

### 1.3 Navigation shortcuts

| Shortcut (Windows / Mac) | Workplace use |
|---|---|
| `Ctrl + Arrow` / `Cmd + Arrow` | Jump to the last populated edge of a data region |
| `Ctrl + Shift + Arrow` / `Cmd + Shift + Arrow` | Select the populated block to the edge |
| `F2` / `Control + U` | Edit the active cell and highlight references |
| `Ctrl + Z` / `Cmd + Z` | Undo the last change |

### 1.4 Relative, absolute, and structured references

> [!NOTE]
> **When you need this:** You need to calculate each row's revenue but keep a fixed tax or commission rate.

Assume `B2` contains Units (`3`) and `F1` contains a fixed 10% commission (`10%`).

| Reference style | Formula | When copied down | Use |
|---|---|---|---|
| Relative | `=B2*F1` | Becomes `=B3*F2` | Values that move with the row |
| Absolute | `=B2*$F$1` | Becomes `=B3*$F$1` | Fixed rate or target |
| Row-mixed | `=B2*F$1` | Locks only row 1 | A row-based fixed value |
| Column-mixed | `=B2*$F1` | Locks only column F | A column-based fixed value |
| Structured | `=[@Units]*[@UnitPrice]` | Remains this row's fields | A formula inside a Table |

Press `F4` while a cell reference is selected to cycle `$F$1`, `F$1`, `$F1`, and `F1`.

> [!WARNING]
> **Common beginner mistake & fix:** Using `=B2*F1` for a fixed rate makes the rate move to `F2`, `F3`, and so on. Add `$` around both the column and row: `=B2*$F$1`.

### 1.5 Fill handle and Paste Special

> [!NOTE]
> **When you need this:** You need to copy a formula or pattern through 10 rows without rebuilding it.

- Hover over the green square at the bottom-right of a selected cell until the pointer becomes a thin black `+`.
- Double-click to fill down alongside adjacent populated data.

After `Ctrl+C`, use `Ctrl+Alt+V`:

| Paste choice | Key | Use |
|---|---|---|
| Values | `V` | Number/text result only |
| Formulas | `F` | Formula logic only |
| Formats | `T` | Font, border, and number formatting |

### 1.6 Workbook sheet architecture

For larger reports, use:

```text
01_Raw_Data       Untouched source
02_Clean_Data     Reproducible cleaning
03_Calculations   Business rules
04_Summary        PivotTables or formula summaries
05_Dashboard      Executive presentation
06_Control_Checks Totals and exception counts
```

### Try It Yourself — Lesson 1

1. **Grid reading:** Which address holds the SO-101 OrderDate, and what is the raw Sales range?
2. **Formula math:** Calculate a `$300` chair sale with 1 unit and a 15% commission in one formula.
3. **Relative vs absolute:** B2 is `Units=3`, C2 is `CommissionRate=10%`. How should the formula prevent the commission cell from moving when copied down?

<details>
<summary>Click to see answer &amp; explanation</summary>

1. `B2` holds `2025-01-05`; the canonical range is `A1:K11`. Both are on the `Sales` worksheet.
2. `=300*1*15%` returns `45`. For a row-based example, `=[@Units]*[@UnitPrice]*15%` calculates the same commission inside `Sales`.
3. Use `=B2*$C$2` only if `C2` is the fixed commission rate. In a row, a better Table formula is `=[@Units]*[@UnitPrice]*[@CommissionRate]` if CommissionRate is a Table column.

</details>

---

## 📋 Lesson 2: Excel Tables and structured references

### 2.1 Create and name the Sales Table

> [!NOTE]
> **When you need this:** You maintain a monthly sales workbook and need totals to update automatically when next month's rows are added.

**What happens visually**

1. Click one cell inside `A1:K11`.
2. Press `Ctrl+T` or choose **Insert > Table**.
3. Excel draws filter arrows in row 1, alternating row shading, and a visible border around `A1:K11`.
4. Confirm **My table has headers** and choose **OK**.
5. Open **Table Design** and replace `Table1` in the Table Name box with `Sales`.

Plain-English setup:

```text
One record per row + one field per column + one Table name
```

**The append-row behavior:** Put `SO-111` in row 12 and enter the new Amount. Excel expands `Sales[Amount]`. A formula already written as `=SUM(Sales[Amount])` changes from `$2,185` to include the new amount without editing the formula or range. A fixed range formula would remain at `$2,185` until manually extended.

> For the hands-on base dataset, row 12 is intentionally left blank. Do not add SO-111 until the total-expansion exercise asks you to.

### 2.2 Complete structured reference anatomy

```text
TableName [ ColumnName ]  = a readable column reference
[@Column]                 = this row's value
Table[#Data]              = all data cells in the Table
Table[#Headers]           = only headers
Table[#Totals]            = only the Total Row
Table[#All]               = headers, data, and totals
```

| Syntax | What it selects | Example |
|---|---|---|
| `[@Units]` | Units in the current row | `=[@Units]*[@UnitPrice]` |
| `Sales[Amount]` | All Amount data rows | `=SUM(Sales[Amount])` |
| `Sales[[Units]:[Amount]]` | Adjacent Units through Amount | `=SUM(Sales[[Units]:[Amount]])` |
| `Sales[#Headers]` | Header cells | `=COUNTA(Sales[#Headers])` |
| `Sales[#Data]` | All data rows across the Table | `=ROWS(Sales[#Data])` |
| `Sales[#All]` | Entire Table including header/total | Used to inspect/export the complete Table |
| `Sales[[#Totals],[Amount]]` | Amount in the Total Row | `=Sales[[#Totals],[Amount]]` |

**How Excel builds it:** Start `=` and click a Table column or cell. Excel often inserts `[@Amount]` or `Sales[Amount]` automatically. You may edit the generated text, but the readable Table name and brackets describe the exact field.

> [!WARNING]
> **Common beginner mistake & fix:** Typing `=[@Units]*[@UnitPrice]` after clicking outside the Table may produce invalid names. Place or generate the formula inside `Sales` so `[@...]` has a Table context.

### 2.3 Relative vs absolute vs structured

| Scenario | Formula | Behavior |
|---|---|---|
| Relative | `=I2*0.10` | Both cells shift when copied |
| Absolute | `=I2*$F$1` | I2 moves; fixed tax in F1 stays fixed |
| Structured | `=[@Amount]*0.10` | Always refers to Amount in the current row |
| Whole Table | `=SUM(Sales[Amount])` | Always uses the expanding Amount column |

**Structured-reference trap:** A normal `Sales[Region]` can shift sideways if the formula is dragged across columns. To lock the Region column, use:

```excel
=SUMIFS(Sales[[Amount]:[Amount]],Sales[[Region]:[Region]],"East")
```

### 2.4 Built-in Table superpowers

> [!NOTE]
> **Workplace scenario:** Leaders filter to East and expect all visible totals to update. Add a **Total Row** through **Table Design > Total Row** (`Ctrl+Shift+T` in supported Excel versions). In the Amount Total Row:

```excel
=SUBTOTAL(109,Sales[Amount])
```

`109` uses `SUM` while ignoring filtered-out rows. Slicers can provide visual buttons for `Region` and `Status`:

1. Select a Sales cell.
2. Choose **Table Design > Insert Slicer**.
3. Select `Region` and `Status`.

### Try It Yourself — Lesson 2

1. Name the Table and return its row count.
2. Add `$100` of a temporary SO-111 row. What happens to `=SUM(Sales[Amount])`?
3. Which reference stays on Region if copied sideways: `Sales[Region]` or `Sales[[Region]:[Region]]`?

<details>
<summary>Click to see answer &amp; explanation</summary>

1. Name it `Sales`; `=ROWS(Sales[#Data])` returns `10`.
2. It expands and returns `$2,285`. Remove the temporary row afterward to restore `$2,185`.
3. `Sales[[Region]:[Region]]` is the locked, explicit column form. `Sales[Region]` may shift horizontally.

</details>

---

## 🧮 Lesson 3: Totals and conditional totals

### 3.1 SUM: the whole-book total

> [!NOTE]
> **When you need this:** Finance asks for total sales across every order.

Plain-English syntax:

```text
=SUM( column_to_add )
        └─ Sales[Amount]
```

```excel
=SUM(Sales[Amount])
```

This returns **$2,185**. It excludes the header and uses all 10 data rows.

> [!WARNING]
> **Common beginner mistake & fix:** Do not add a fixed range if rows will be appended. Use `Sales[Amount]`; the formula grows with the Table.

### 3.2 SUMIF and SUMIFS: revenue by conditions

> [!NOTE]
> **When you need this:** “How much revenue came from East?”, “Which paid orders belong to East?”, or “What did Asha sell in January?”

Plain-English syntax:

```text
=SUMIF( column_to_test , condition , column_to_add )
=SUMIFS( column_to_add , test_column_1 , condition_1 , test_column_2 , condition_2 )
```

**Example 1 — Revenue by region**

```excel
=SUMIF(Sales[Region],"East",Sales[Amount])
```

East totals **$940**. Replicate it for North or West by changing `"East"` to `"North"` or `"West"`.

**Example 2 — East + Paid**

```excel
=SUMIFS(Sales[Amount],Sales[Region],"East",Sales[Status],"Paid")
```

This returns **$720**. For a reusable report, place `East` in `C14` and `Paid` in `D14`, then use:

```excel
=SUMIFS(Sales[Amount],Sales[Region],C14,Sales[Status],D14)
```

**Example 3 — Revenue from an individual rep in January**

```excel
=SUMIFS(Sales[Amount],
        Sales[Rep],"Asha",
        Sales[OrderDate],">="&DATE(2025,1,1),
        Sales[OrderDate],"<"&DATE(2025,2,1))
```

Remove the accidental leading space in `"<"` when typing: `"<"&DATE(...)`. Asha's January rows are SO-101 `$240` and SO-102 `$300`, plus SO-108 is February, so Asha's January total is **$540**.

> [!WARNING]
> **Common beginner mistake & fix:** Text conditions must be quoted: `"East"` and `"Paid"`. A formula that uses `East` without quotes treats it as an undefined name. Date criteria use `">="&DATE(2025,1,1)` and `"<"&DATE(2025,2,1)` so the boundaries remain numeric dates.

### 3.3 COUNTIF and COUNTIFS

> [!NOTE]
> **When you need this:** Operations asks how many rows are Open or how many East/Paid orders exist.

```excel
=COUNTIF(Sales[Status],"Open")
=COUNTIFS(Sales[Region],"East",Sales[Status],"Paid")
=COUNTA(Sales[OrderID])
```

Plain-English:

```text
=COUNTIF( column_to_test , condition )
=COUNTIFS( test_column_1 , condition_1 , test_column_2 , condition_2 )
```

These return **3 Open orders**, **3 East/Paid orders** (SO-101, SO-102, SO-108), and **10 OrderIDs**. Use `COUNT` only for numeric values; use `COUNTA` for populated text or mixed fields.

> [!WARNING]
> **Common beginner mistake & fix:** `COUNT(Sales[OrderID])` returns `0` because OrderIDs are text. Use `COUNTA(Sales[OrderID])` to count records.

### 3.4 AVERAGEIFS

> [!NOTE]
> **When you need this:** Leadership asks for the average paid order by region or average order in a month.

```excel
=AVERAGEIFS(Sales[Amount],Sales[Region],"West",Sales[Status],"Paid")
=AVERAGEIF(Sales[Region],"East",Sales[Amount])
=AVERAGEIFS(Sales[Amount],Sales[OrderDate],">="&DATE(2025,2,1),Sales[OrderDate],"<"&DATE(2025,3,1))
```

Again, remove the leading space before `<` in real formulas. West orders are $90 (SO-103, Open), $300 (SO-106, Paid), and $160 (SO-109, On Hold). Since only SO-106 is Paid, the result is **$300**. East's average is **$235**: East revenue `$940` / 4 orders. February average is `$253.75`: `$1,015` / 4 orders.

> [!WARNING]
> **Common beginner mistake & fix:** `AVERAGEIFS` has no matches if a status or region is misspelled. Confirm the exact text in `Sales` and use a filter or `UNIQUE` to list valid values.

### 3.5 Jan vs Feb and exact date windows

```excel
=SUMIFS(Sales[Amount],Sales[OrderDate],">="&DATE(2025,1,1),
        Sales[OrderDate],"<"&DATE(2025,2,1))

=SUMIFS(Sales[Amount],Sales[OrderDate],">="&DATE(2025,2,1),
        Sales[OrderDate],"<"&DATE(2025,3,1))
```

The less-than boundary keeps February 1 out of January and March 1 out of February. Remove the leading space before `<` in the first draft. January is **$1,170** and February is **$1,015**.

### 3.6 SUMPRODUCT: calculate even with no Amount column

> [!NOTE]
> **When you need this:** A raw export contains only `Units` and `UnitPrice`. It has no pre-calculated `Amount` column, but the report must calculate East revenue.

Plain-English syntax:

```text
=SUMPRODUCT( include_this_row? , Units , UnitPrice )
```

```excel
=SUMPRODUCT(--(Sales[Region]="East"),Sales[Units],Sales[UnitPrice])
```

`--(Sales[Region]="East")` converts matching rows to `1` and all other rows to `0`. The result is **$940**.

> [!WARNING]
> **Common beginner mistake & fix:** Use commas to keep arrays independent. Do not write `SUMPRODUCT((Sales[Region]="East")*Sales[Units]*Sales[UnitPrice])` when the export has text in a numeric array. The double unary first makes the condition numeric and avoids many text/array errors.

### Try It Yourself — Lesson 3

1. Use `SUMIF` to calculate North revenue.
2. Use `COUNTIFS` to count West orders that are `Open`.
3. Use `SUMIFS` to calculate February revenue for Paid orders.

<details>
<summary>Click to see answer &amp; explanation</summary>

1. `=SUMIF(Sales[Region],"North",Sales[Amount])` returns `$695`.
2. `=COUNTIFS(Sales[Region],"West",Sales[Status],"Open")` returns `1` (SO-103).
3. `=SUMIFS(Sales[Amount],Sales[Status],"Paid",Sales[OrderDate],">="&DATE(2025,2,1),Sales[OrderDate],"<"&DATE(2025,3,1))` returns `$810`; February Paid rows are SO-106 `$300`, SO-107 `$330`, and SO-108 `$180`, totaling `$810`.

</details>

---

## 🧠 Lesson 4: Logic and error-safe formulas

### 4.1 Basic IF: status into a follow-up label

> [!NOTE]
> **When you need this:** A sales manager wants every row marked `Paid` or `Follow Up Needed`.

Plain-English syntax:

```text
=IF( test , result_if_true , result_if_false )
```

```excel
=IF([@Status]="Paid","Paid","Follow Up Needed")
```

It reads, “If this row's Status is Paid, display Paid; otherwise display Follow Up Needed.” SO-101 is **Paid**; SO-103 is **Follow Up Needed**.

> [!WARNING]
> **Common beginner mistake & fix:** Forgetting quotes around text conditions. Use `[@Status]="Paid"`, not `[@Status]=Paid`.

### 4.2 IF with AND/OR

> [!NOTE]
> **When you need this:** Only East and Open orders need immediate action. Other regions or paid orders do not.

```excel
=IF(AND([@Region]="East",[@Status]="Open"),
    "Priority Follow-Up","Standard")

=IF(OR([@Region]="East",[@Status]="Open"),
    "Review","No Action")
```

The AND formula returns **Priority Follow-Up** only for East + Open. The OR formula returns Review if either condition is true.

> [!WARNING]
> **Common beginner mistake & fix:** `AND` and `OR` evaluate arguments; they do not contain separate comma-free blocks. Keep each test in the function and use separate quoted output labels.

### 4.3 IFS: three order-size tiers

> [!NOTE]
> **When you need this:** Sales operations wants High, Medium, or Low order labels in one readable rule.

```excel
=IFS([@Amount]>=300,"High",
     [@Amount]>=150,"Medium",
     TRUE,"Low")
```

IFS checks rules in order. SO-101 `$240` is **Medium**; SO-102 `$300` is **High**; SO-110 `$45` is **Low**.

> [!WARNING]
> **Common beginner mistake & fix:** IFS requires a default rule at the end. `TRUE,"Low"` catches every row that failed earlier conditions.

### 4.4 Gross profit and gross margin

```excel
=[@Amount]-([@Units]*[@UnitCost])
=[@GrossProfit]/[@Amount]
```

For SO-101, Gross Profit is `$240-(3*$50)=*$90*`. Gross Margin is `$90/$240=37.5%`.

```excel
=IF([@Amount]=0,"No Sales",[@GrossProfit]/[@Amount])
=LET(grossProfit,[@Amount]-[@Units]*[@UnitCost],
      IF(grossProfit<0,"Loss",grossProfit))
```

The LET formula names Gross Profit once and then evaluates whether it is negative.

### 4.5 Before/after: divide-by-zero

> [!NOTE]
> **When you need this:** Summary has an actual value and a target. A missing target should produce a readable label instead of `#DIV/0!`.

| Actual | Target | Unsafe formula | Unsafe result | Safe formula | Safe result |
|---:|---:|---|---|---|---|
| $100 | $200 | `=(100-200)/200` | `-50%` | `=IF(D2=0,"No Target",(C2-D2)/D2)` | `-50%` |
| $100 | $0 | `=(100-0)/0` | `#DIV/0!` | `=IF(D2=0,"No Target",(C2-D2)/D2)` | `No Target` |

Use `IF` to test an expected zero before division:

```excel
=IF(D2=0,"No Target",(C2-D2)/D2)
```

Use `IFERROR` for a final fallback:

```excel
=IFERROR([@GrossProfit]/[@Amount],"No Sales")
```

> [!WARNING]
> **Common beginner mistake & fix:** `IFERROR` hides the wrong underlying issue. In a missing Target case, use `IF(D2=0,...)`. Use `IFERROR` only when the fallback is deliberately allowed.

### 4.6 MAXIFS and recent order

```excel
=MAXIFS(Sales[OrderDate],Sales[Rep],"Asha")
```

This returns `2025-02-14`, SO-108, the latest Asha order.

> [!WARNING]
> **Common beginner mistake & fix:** MAXIFS without a valid criterion column returns `0` or a wrong date type. Confirm `Sales[OrderDate]` contains real Excel dates, not text.

### Try It Yourself — Lesson 4

1. Use basic IF to label SO-101 as `Paid` or `Follow Up Needed`.
2. Add AND logic for East + Open.
3. Replace a target of zero with `No Target`.

<details>
<summary>Click to see answer &amp; explanation</summary>

1. `=IF([@Status]="Paid","Paid","Follow Up Needed")` returns `Paid`.
2. `=IF(AND([@Region]="East",[@Status]="Open"),"Priority Follow-Up","Standard")` returns `Priority Follow-Up` for SO-105 and `Standard` for the other East rows.
3. `=IF(D2=0,"No Target",(C2-D2)/D2)` prevents `#DIV/0!` when D2 is zero.

</details>

---

## 🔍 Lesson 5: Lookups and mappings

### 5.1 XLOOKUP: connect every Sales product to Products

> [!NOTE]
> **When you need this:** A Sales row contains P-101 but Finance needs the Category and StandardCost. Instead of copying those values into every row, XLOOKUP reads the `Products` lookup table.

Plain-English syntax:

```text
=XLOOKUP( value_from_this_row,
          lookup_column_in_Products,
          result_column_to_return,
          fallback_if_not_found )
```

```text
Sales[ProductID]       Products[ProductID]       Products[Category]
P-101 ───────────────> P-101 ──────────────────> Lighting
P-102 ───────────────> P-102 ──────────────────> Furniture
P-103 ───────────────> P-103 ──────────────────> Accessories
P-104 ───────────────> P-104 ──────────────────> Ergonomics
```

**Step-by-step for P-101**

1. Use `[@ProductID]` to read P-101 from the current Sales row.
2. Search `Products[ProductID]` for an exact P-101 match.
3. Return the Category from the matching row.
4. Use `"Unmapped"` if no match exists.

```excel
=XLOOKUP([@ProductID],Products[ProductID],Products[Category],"Unmapped")
=XLOOKUP([@ProductID],Products[ProductID],Products[StandardCost],0)
```

The first formula returns **Lighting** for P-101. The second returns **$50**. P-102 returns Furniture and $190; P-103 returns Accessories and $25.

**Multi-column return (two spill cells):**

```excel
=XLOOKUP([@ProductID],
         Products[ProductID],
         Products[[Category]:[StandardCost]],
         "Unmapped")
```

This returns both `Lighting` and `$50` beside each other for P-101. One formula can spill across the Category and StandardCost columns.

**Leftward lookup — return a value to the left**

```excel
=XLOOKUP("Desk Lamp",Products[Product],Products[ProductID],"Unmapped")
```

This looks up `"Desk Lamp"` in `Products[Product]` and returns `P-101`, which is physically to the left. `XLOOKUP` does not require rearranging columns, unlike `VLOOKUP`.

**Invalid ID example**

Enter P-999 in a test Sales row:

```excel
=XLOOKUP("P-999",Products[ProductID],Products[Category],"Unmapped")
```

The fourth argument prevents `#N/A` and returns `Unmapped`.

> [!WARNING]
> **Common beginner mistake & fix:** P-999 is a mismatched or missing key, not a formula problem. First check data types and trim invisible spaces. If text values do not match, use `TRIM` or standardize the key; then verify that XLOOKUP's lookup and return columns use the same Table row boundaries.

### 5.2 INDEX + MATCH for older Excel

> [!NOTE]
> **When you need this:** A company workbook does not support XLOOKUP.

```excel
=INDEX(Products[Category],
       MATCH([@ProductID],Products[ProductID],0))
```

Plain-English:

```text
MATCH = “which position in Products[ProductID] is P-101?”
INDEX = “return the Category from that position”
```

```text
MATCH([@ProductID], Products[ProductID], 0)
                    |
                    v
        Row Position 1
                    |
                    v
INDEX(Products[Category], 1) -> "Lighting"
```

For P-101, MATCH returns position `1` because `Products[ProductID]` contains four data rows and excludes the M1:P1 header. INDEX returns **Lighting**.

> [!WARNING]
> **Common beginner mistake & fix:** Do not use `1` in `MATCH` unless you want an approximate match. Use `0` for exact text matches.

### 5.3 VLOOKUP: practical legacy note

> [!NOTE]
> **When you need this:** You inspect an older workbook and see `VLOOKUP`.

The exact lookup from P-101 Category would be:

```excel
=VLOOKUP([@ProductID],Products[#All],3,FALSE)
```

Here `3` means the third column of `Products[#All]`: ProductID is 1, Product is 2, Category is 3, and StandardCost is 4. `FALSE` requests exact matching.

VLOOKUP is less flexible than XLOOKUP:

- It returns only to the right.
- It can break if lookup-table columns move.
- The column number must be updated manually.

Prefer XLOOKUP for new formulas. Use INDEX + MATCH or VLOOKUP only when the existing workbook requires legacy compatibility.

### 5.4 SWITCH exact mappings

```excel
=SWITCH([@Region],"East","Zone 1","West","Zone 2","North","Zone 3","Other")
```

Use SWITCH for exact text matches. P-101's Category is better looked up with XLOOKUP because the source is a Table.

> [!WARNING]
> **Common beginner mistake & fix:** SWITCH is exact and case-insensitive for text in the common Excel implementation. Add `"Other"` as the final fallback.

### Try It Yourself — Lesson 5

1. Map P-104 to its Category.
2. Find P-999 with an XLOOKUP fallback.
3. Explain in one sentence the XLOOKUP, MATCH/INDEX, and VLOOKUP connection.

<details>
<summary>Click to see answer &amp; explanation</summary>

1. `=XLOOKUP([@ProductID],Products[ProductID],Products[Category],"Unmapped")` returns `Ergonomics` for P-104.
2. `=XLOOKUP("P-999",Products[ProductID],Products[Category],"Unmapped")` returns `Unmapped`, not `#N/A`.
3. All three find P-101 in `Products[ProductID]`; XLOOKUP returns the Category directly, INDEX + MATCH finds the position and then reads the Category, and legacy VLOOKUP uses the fourth column position and exact-match `FALSE`.

</details>

---

## 📅 Lesson 6: Text and date functions

### 6.1 Clean names with TRIM and PROPER

> [!NOTE]
> **When you need this:** A CSV export contains `"  asha  "` but Finance needs a clean name for a report.

```excel
=TRIM("  asha  ")
=PROPER(TRIM("  asha  "))
=TRIM(PROPER("  asha  "))
```

Plain-English:

```text
TRIM = remove extra leading, trailing, and repeated spaces
PROPER = capitalize the first letter of each word
```

`TRIM("  asha  ")` returns `asha`; `PROPER(TRIM("  asha  "))` returns `Asha`.

> [!WARNING]
> **Common beginner mistake & fix:** Cleaning only once does not fix source names in place. Add helper columns or Power Query steps so the clean result is reproducible. For existing text, Flash Fill (`Ctrl+E`) can preview the pattern, but formula/Power Query logic is easier to refresh.

### 6.2 LEFT, MID, RIGHT, and FIND

> [!NOTE]
> **When you need this:** A CSV combines fields as `SO-101-EAST`, but you need the OrderID and region separately.

First isolate the separator:

```excel
=FIND("-", "SO-101-EAST")
=FIND("-",[@OrderID])
```

The first test string returns `3`. FIND is case-sensitive. SEARCH is case-insensitive:

| Function | Input | Result |
|---|---|---|
| `=LEFT("SO-101-EAST",2)` | First 2 chars | `SO` |
| `=MID("SO-101-EAST",4,3)` | Start char 4 for 3 chars | `101` |
| `=RIGHT("SO-101-EAST",4)` | Last 4 chars | `EAST` |
| `=MID("SO-101-EAST",FIND("-", "SO-101-EAST")+1,3)` | Find `-`, then start after it | `101` |

Use the current Sales row:

```excel
=LEFT([@OrderID],2)
=MID([@OrderID],FIND("-",[@OrderID])+1,3)
=RIGHT([@OrderID],3)
```

For SO-101, these return `SO`, `101`, and `101`.

> [!WARNING]
> **Common beginner mistake & fix:** Counting the position from 0 instead of 1. Excel positions start at 1, so the hyphen in `SO-101` is character 3. Add `FIND(...)+1` when MID should begin after the delimiter.

### 6.3 NUMBERVALUE: remove currency and text noise

> [!NOTE]
> **When you need this:** A CSV imports `$240.00` as text, but the report must sum it.

```excel
=NUMBERVALUE(SUBSTITUTE("$240.00","$",""),".",",")
=NUMBERVALUE("1,250.50",".",",")
```

With decimal separator `.` and thousands separator `,`, the formulas return `240` and `1250.5`. Use `NUMBERVALUE("€240,00",",",".")` for a different locale pattern.

> [!WARNING]
> **Common beginner mistake & fix:** Do not use `VALUE("$240.00")` with the currency symbol; it returns `#VALUE!`. Use `NUMBERVALUE` to specify separators, or remove the symbol first with `SUBSTITUTE`.

### 6.4 Text dates and Flash Fill

For text `20250105`, use **Data > Text to Columns**, choose **Date: YMD**, and verify sorting. Flash Fill can split names visually:

1. Type `Asha` beside `Asha Patel`.
2. Enter the first few expected results.
3. Select the target range and press `Ctrl+E`.

### 6.5 Calendar math on Sales dates

> [!NOTE]
> **When you need this:** Accounts Receivable needs a 30-day invoice due date, Operations needs a 5-business-day SLA, and Reporting needs the month-end cutoff.

```excel
=[@OrderDate]+30
=WORKDAY([@OrderDate],5,Holidays[Date])
=EOMONTH([@OrderDate],0)
=NETWORKDAYS([@OrderDate],EOMONTH([@OrderDate],0),Holidays[Date])
```

Plain-English:

```text
[@OrderDate]+30  = same time, +30 calendar days
WORKDAY          = skip weekends and listed holidays
EOMONTH          = month-end date
NETWORKDAYS      = count working days in the reporting window
```

For SO-101 dated January 5, 2025:

| Calculation | Result |
|---|---|
| `=[@OrderDate]+30` | February 4, 2025 |
| `=WORKDAY([@OrderDate],5,Holidays[Date])` | 5 working days later, excluding the holiday list |
| `=EOMONTH([@OrderDate],0)` | January 31, 2025 |

> [!WARNING]
> **Common beginner mistake & fix:** `WORKDAY` returns a serial date if the column is not formatted. Press `Ctrl+1` and apply a Date format.

### Try It Yourself — Lesson 6

1. Clean `"  asha  "` into `Asha`.
2. Extract `101` from `SO-101-EAST` using MID.
3. Convert text `"$240.00"` into a number and format it as currency.

<details>
<summary>Click to see answer &amp; explanation</summary>

1. `=PROPER(TRIM("  asha  "))` returns `Asha`.
2. `=MID("SO-101-EAST",4,3)` or `=MID("SO-101-EAST",FIND("-", "SO-101-EAST")+1,3)` returns `101`.
3. `=NUMBERVALUE(SUBSTITUTE("$240.00","$",""),".",",")` returns `240`; apply the Currency number format for display.

</details>

---

## ⚡ Lesson 7: Dynamic arrays and modern formulas

These functions require Microsoft 365 or a compatible Excel release.

### 7.1 FILTER: build an East/Paid view

> [!NOTE]
> **When you need this:** Finance asks for every East/Paid row without creating a separate worksheet or copying cells.

Plain-English syntax:

```text
=FILTER( rows_to_return ,
         every_row_test ,
         fallback_when_none_match )
```

```excel
=FILTER(Sales[#Data],(Sales[Region]="East")*(Sales[Status]="Paid"),"None")
```

The formula returns SO-101, SO-102, and SO-108. The multiplication is the same logic as an AND condition. The blue spill border shows how many cells the result occupies.

> [!WARNING]
> **Common beginner mistake & fix:** If the result is `#SPILL!`, clear every blocked cell in the spill area and confirm a table/chart does not occupy it. Keep the top-left formula cell unchanged.

### 7.2 UNIQUE and SORT

> [!NOTE]
> **When you need this:** An executive wants the distinct regions or products in a dropdown, dashboard, or report.

```excel
=SORT(UNIQUE(Sales[Region]))
=UNIQUE(Sales[ProductID])
=SORT(UNIQUE(Sales[Product]))
```

Plain-English:

```text
UNIQUE = remove repeated values
SORT   = order the remaining values
```

Unique regions are East, North, West. The sorted result is East, North, West. Unique products are Desk Lamp, Office Chair, USB-C Hub, Monitor Stand.

> [!WARNING]
> **Common beginner mistake & fix:** A list shows as `East|North|West` in another app if a formula spilled horizontally. Use a single spill column and keep it empty below.

### 7.3 Live Open Orders Action List

> [!NOTE]
> **When you need this:** Operations needs an instant view of open orders, highest Amount first, that updates when Status changes.

```excel
=SORT(FILTER(Sales[#Data],
             Sales[Status]="Open",
             "None"),
      9,-1)
```

This nested formula first filters Open rows, then sorts by column 9 (Amount) in descending order. The current open rows are:

| OrderID | Amount |
|---|---:|
| SO-105 | $220 |
| SO-103 | $90 |
| SO-110 | $45 |

To avoid fragile column numbers, use SORTBY:

```excel
=SORTBY(FILTER(Sales[#Data],Sales[Status]="Open","None"),
        FILTER(Sales[Amount],Sales[Status]="Open"),
        -1)
```

> [!WARNING]
> **Common beginner mistake & fix:** `#SPILL!` means the formula is valid but its output is blocked. Clear an existing value below or to the right, or move the formula to a blank area. Also remove merged cells near the spill border.

### 7.4 SORTBY: sort Table data without positions

```excel
=SORTBY(Sales[#Data],Sales[Amount],-1)
```

This sorts full Sales rows by Amount descending without relying on a column position. Its first row is SO-107 `$330` if the full Table is sorted by Amount; the three highest are `$330`, `$320`, and `$300` (two `$300` orders).

> [!WARNING]
> **Common beginner mistake & fix:** The sort key and result array must have the same number of rows. `SORTBY(Sales[#Data],Products[Category],-1)` is invalid because Products has four rows and Sales has ten.

### Try It Yourself — Lesson 7

1. Filter Paid Sales and sort by Amount descending.
2. Show unique regions.
3. Build the open-order action list and explain how `#SPILL!` is fixed.

<details>
<summary>Click to see answer &amp; explanation</summary>

1. `=SORT(FILTER(Sales[#Data],Sales[Status]="Paid","None"),9,-1)` returns the Paid rows highest first. Highest is SO-107 `$330`, then SO-104 `$320`.
2. `=SORT(UNIQUE(Sales[Region]))` returns East, North, West.
3. `=SORT(FILTER(Sales[#Data],Sales[Status]="Open","None"),9,-1)` returns SO-105 `$220`, SO-103 `$90`, and SO-110 `$45`. Clear any cells in the spill area to fix `#SPILL!`.

</details>

---

## 🧹 Lesson 8: Data workflows

### 8.1 Clean and standardize a delivered export

> [!NOTE]
> **When you need this:** A regional file arrives, but fields may contain spaces, text dates, text numbers, or duplicate OrderIDs.

Use a repeatable sequence:

1. Preserve the delivered file.
2. Add or convert the data to an Excel Table.
3. Check required IDs, date types, numeric types, and uniqueness.
4. Trim text and standardize casing.
5. Reconcile to **10 rows** and **$2,185**.

### 8.2 Duplicate check

```excel
=COUNTIF(Sales[OrderID],[@OrderID])>1
```

This formula checks whether the current OrderID appears more than once in `Sales[OrderID]`. Apply it as a Conditional Formatting formula:

1. Click inside `Sales` and select the row range.
2. Choose **Home > Conditional Formatting > New Rule > Use a formula**.
3. Enter `=AND($A2<>"",COUNTIF(Sales[OrderID],$A2)>1)`.
4. Apply a red fill.
5. Test with a copied temporary row, then remove it and reconcile.

> [!WARNING]
> **Common beginner mistake & fix:** Formatting the wrong range only highlights headers or blanks. Keep the key column on `A` and use the formula relative to the top-left selected cell.

### 8.3 Flash Fill and Text to Columns

> [!NOTE]
> **When you need this:** A CSV includes names or dates that need quick visual cleanup.

For names, enter the intended split and press `Ctrl+E`. For `YYYYMMDD`, use **Data > Text to Columns** and choose **Date: YMD**.

For numeric text, use the structured text-column helper:

```excel
=NUMBERVALUE(SUBSTITUTE([@AmountText],"$",""),".",",")
```

If `[@AmountText]` is `"$240.00"`, the result is `240`.

### 8.4 Remove duplicates safely

> [!NOTE]
> **When you need this:** An integration retry adds duplicate orders.

1. Define the business key. In the canonical dataset, `OrderID` is the key.
2. Keep a source copy.
3. Use **Data > Remove Duplicates** and select `OrderID`.
4. Verify 10 rows and `$2,185`.

> [!WARNING]
> **Common beginner mistake & fix:** Removing duplicates before defining the key can delete legitimate different records that happen to share a Product or Region. Remove only exact duplicate OrderIDs.

### Try It Yourself — Lesson 8

1. Check whether SO-101 appears more than once.
2. Clean a text value `"$240.00"` into a number.
3. Describe the reconciliation after an accidental duplicate row.

<details>
<summary>Click to see answer &amp; explanation</summary>

1. `=COUNTIF(Sales[OrderID],"SO-101")>1` returns `FALSE` in the canonical dataset.
2. `=NUMBERVALUE(SUBSTITUTE("$240.00","$",""),".",",")` returns `240`.
3. An accidental duplicate changes row count to 11 and often Amount total to `$2,425` if the duplicate SO-101 row is `$240`. Remove the duplicate and verify 10 rows and `$2,185`.

</details>

---

## 📊 Lesson 9: PivotTables

### 9.1 Build a base PivotTable

> [!NOTE]
> **When you need this:** A meeting requires a trusted summary that can be re-sliced without rewriting formulas.

1. Select a cell in `Sales`.
2. Choose **Insert > PivotTable > New Worksheet**.
3. Confirm the source is `Sales`.
4. Build a view by dragging fields into Rows, Columns, Values, and Filters.
5. Set Value Fields to `Sum of Amount` unless you explicitly need Count or Average.
6. Add a slicer for `Status` and a timeline for `OrderDate`.

> [!WARNING]
> **Common beginner mistake & fix:** Count appears instead of Sum. Click the Amount Values field and choose **Value Field Settings > Sum**.

### 9.2 View 1: Revenue by Region and Month

> [!NOTE]
> **Workplace scenario:** Finance asks for monthly revenue by region.

1. Place `Region` in Rows.
2. Place `OrderDate` in Columns.
3. Right-click a date and choose **Group > Months**.
4. Place `Amount` in Values and set `Sum`.

| Region | Jan | Feb | Grand Total |
|---|---:|---:|---:|
| East | $760 | $180 | $940 |
| North | $320 | $375 | $695 |
| West | $90 | $460 | $550 |
| **Grand Total** | **$1,170** | **$1,015** | **$2,185** |

Verify:

- East: 240+300+220+180 = $940
- North: 320+330+45 = $695
- West: 90+300+160 = $550

### 9.3 View 2: Rep leaderboard with percent of grand total

> [!NOTE]
> **Workplace scenario:** Sales leadership wants a ranked rep view and each rep's share.

1. Place `Rep` in Rows.
2. Place `Amount` twice in Values.
3. Set the first Amount field to `Sum`.
4. Set the second Amount field to `Sum`, then use **Show Values As > % of Grand Total**.
5. Sort the first Amount field from largest to smallest.

| Rep | Revenue | % of Grand Total |
|---|---:|---:|
| Asha | $720 | 32.95% |
| Meera | $695 | 31.81% |
| Rohan | $390 | 17.85% |
| Vikram | $220 | 10.07% |
| Kabir | $160 | 7.32% |

Check Asha: SO-101 $240 + SO-102 $300 + SO-108 $180 = **$720**.

> [!WARNING]
> **Common beginner mistake & fix:** `% of Grand Total` is a display mode, not a second currency result. Keep a separate revenue total and a percentage column.

### 9.4 View 3: Product Mix

> [!NOTE]
> **Workplace scenario:** Category and Product leaders want to see which products contribute the most revenue.

1. Place `Product` in Rows.
2. Place `Amount` in Values and set `Sum`.
3. Place `Category` in Columns or as a helper field.
4. Sort descending.

| Product | Category | Revenue |
|---|---|---:|
| Desk Lamp | Lighting | $720 |
| Office Chair | Furniture | $600 |
| Monitor Stand | Ergonomics | $550 |
| USB-C Hub | Accessories | $315 |

The category mapping comes from the `Products` lookup table, but the PivotTable directly uses the Sales Product column in the canonical workbook.

### 9.5 Slicers and report connections

Choose **PivotTable Analyze > Insert Slicer > Status** and **Insert Timeline > OrderDate**. Use **Slicer Tools > Report Connections** and select every PivotTable that should respond.

> [!WARNING]
> **Common beginner mistake & fix:** A slicer appears to change only one PivotTable. Open Report Connections and select each related PivotTable.

### Try It Yourself — Lesson 9

1. What is the East total in the Region/Month PivotTable?
2. Rank the reps and identify Asha's revenue share.
3. Which product has the highest revenue?

<details>
<summary>Click to see answer &amp; explanation</summary>

1. East totals **$940**: $760 in January + $180 in February.
2. Asha is first with `$720`, which is `720/2185 = 32.95%`.
3. Desk Lamp has **$720**: SO-101 `$240`, SO-104 `$320`, and SO-109 `$160`.

</details>

---

## 🚀 Lesson 10: Power Query, dashboards, and automation

### 10.1 Why Power Query beats copy-pasting

> [!NOTE]
> **When you need this:** Next month, a new file named `March_Sales.csv` arrives with the same or additional rows.

```text
Raw CSV -> Trim & Type -> Merge Products -> 1-Click Refresh
   |             |              |                 |
 March file   clean text     add Category      repeat all steps
              & dates        & StandardCost    without copy/paste
```

Manual copy-pasting is risky because it does not repeat trimming, type changes, joins, and total checks consistently. Power Query records those transformations as steps. The next month, the workflow is:

1. Save `March_Sales.csv` in the same folder.
2. Open the existing workbook.
3. Choose **Data > Refresh All**.
4. Power Query repeats every cleaning and merge step.
5. Reconcile 10 original rows plus March rows and the new sales total.

This is the **1-click Refresh** model. It is also safer because one refresh can preserve logic, but the source must still match the expected headers.

> [!WARNING]
> **Common beginner mistake & fix:** Pointing the query to the wrong folder or a renamed file. Use a stable folder and file name pattern, and confirm headers before refresh.

### 10.2 Power Query recipe 1: clean Sales

1. Select `Sales` and choose **Data > Get & Transform > From Table/Range**.
2. In **Transform**, trim whitespace from `Rep`.
3. Use **Format > Capitalize Each Word** for `Rep`.
4. Set `OrderDate` to Date, `Units` and `Amount` to number, and `ProductID` to Text.
5. Choose **Close & Load** to a new worksheet or connection-only staging query.
6. Refresh and reconcile the loaded result to 10 rows and `$2,185`.

> [!WARNING]
> **Common beginner mistake & fix:** A text date or a text number remains a text field after load. Set the type in Power Query before Close & Load and preview unexpected `Error` cells.

### 10.3 Power Query recipe 2: merge Products

> [!NOTE]
> **When you need this:** Sales needs Category and StandardCost without a manual VLOOKUP copy.

1. Create queries for `Sales` and `Products`.
2. In `Sales`, choose **Home > Merge Queries**.
3. Select `ProductID` in both tables.
4. Choose `Left Outer` join.
5. Expand `Category` and `StandardCost` from Products.
6. Add a custom column:

```text
[Amount] - ([Units] * [StandardCost])
```

7. Keep unmatched rows visible and investigate `P-999` rather than silently loading only matched rows.

> [!WARNING]
> **Common beginner mistake & fix:** A P-999 unmatched key appears `null` after the join. Preserve and investigate unmatched rows before loading.

### 10.4 Power Query recipe 3: unpivot Targets

For a wide table `Region | Jan | Feb | Mar`:

1. Select `Jan`, `Feb`, and `Mar`.
2. Choose **Transform > Unpivot Columns**.
3. Rename the result columns `Month` and `Target`.
4. Convert `Month` to Date or keep it as a controlled month table.
5. Load it to a worksheet or Data Model.

The long shape works more reliably with PivotTables and charts.

### 10.5 Executive dashboard design

> [!NOTE]
> **When you need this:** Executives need a one-page summary with current KPIs and filters.

Create one 1-page dashboard using PivotTables and controlled cells:

**Top-left KPI cards**

| KPI | Formula/source | Format |
|---|---|---|
| Total Revenue | `=SUM(Sales[Amount])` | `$#,##0` |
| Open Orders | `=COUNTIF(Sales[Status],"Open")` | `0` |
| East Revenue | `=SUMIF(Sales[Region],"East",Sales[Amount])` | `$#,##0` |
| East + Paid | `=SUMIFS(Sales[Amount],Sales[Region],"East",Sales[Status],"Paid")` | `$#,##0` |

The canonical cards are `$2,185`, `3`, `$940`, and `$720`.

**Visual design rules**

- Put executive KPIs in the top-left: that is where readers look first.
- Use horizontal bars for region names; labels remain readable and are easier to compare than radial pie slices.
- Use a line chart for monthly revenue trend.
- Use a column chart for product/category mix only when category labels remain concise.
- Use one legend and consistent colors.
- Place Region and Status slicers above or beside the visuals and connect all PivotCharts through **Report Connections**.
- Test a filter and compare cards with the source after every change.

### 10.6 Automation

Start with no-code automation:

1. Keep the source in an Excel Table.
2. Use Power Query for imports and cleaning.
3. Choose **Data > Refresh All** after source updates.

For repetitive desktop formatting or PDF export, record a macro with **View > Macros > Record Macro**. Name it descriptively, choose a shortcut, perform the task once, and stop recording.

Office Scripts is for supported M365 web workflows:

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

> [!WARNING]
> **Common beginner mistake & fix:** A VBA call finishing does not prove every connector loaded successfully. Check refresh status, row counts, and totals.

### Try It Yourself — Lesson 10

1. Name the 1-click refresh action used after a March CSV arrives.
2. Which merge key connects Sales to Products?
3. Which dashboard chart is better for East, North, and West, and where should KPI cards go?

<details>
<summary>Click to see answer &amp; explanation</summary>

1. **Data > Refresh All** reruns the Power Query steps; reconcile the March data afterward.
2. `ProductID` is the merge key between `Sales` and `Products`.
3. Use a horizontal bar chart for region names; place KPI cards at the top-left.

</details>

---

## 🗺️ Career Roadmap

**Stage 1: Core Excel (this guide)** — Tables, formulas, PivotTables, Power Query, dashboards, and controls.

**Stage 2: Power Pivot and DAX** — CALCULATE, filter context, star schemas, calendar tables, relationships, and measures.

**Stage 3: SQL** — SELECT, JOIN, WHERE, GROUP BY, window functions, and controlled extraction of governed source data.

**Stage 4: Power BI** — semantic models, reusable measures, interactive reports, publishing, workspace permissions, and scheduled refresh.

The progression is cumulative: strong Excel fundamentals make the later BI concepts easier to understand and verify.
