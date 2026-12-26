# Industry Projects

These are project briefs, not prebuilt datasets. Create small fictional data or use an approved practice source; never put confidential employer/customer data in a public workbook. For each project, submit the workbook plus a short README/report describing the data, decisions, assumptions, and checks.

## A repeatable project method

1. **Frame the question:** audience, decision, reporting period, grain, and metric definitions.
2. **Inventory the source:** source/owner, received date, expected fields, row count, and key.
3. **Preserve and clean:** keep raw data unchanged; document transformations and exceptions.
4. **Calculate and summarize:** use Tables, formulas, PivotTables, or Power Query as appropriate.
5. **Validate:** reconcile totals, row counts, keys, and edge cases to an independent control.
6. **Present:** label units, period, filters, refresh timestamp, and assumptions.
7. **Hand off:** explain how to refresh and what to do when inputs change.

## Project 1: Monthly Sales Report

**Business question:** Which regions, products, and representatives drove sales and margin this month, and how did they compare with the prior period/target?

Suggested fields: `OrderID`, `OrderDate`, `Region`, `RepID`, `ProductID`, `Units`, `UnitPrice`, `UnitCost`, `Status`. Use one row per order line and separate product/rep lookup tables if you want to practice joins.

**Tasks and deliverables**

- Validate IDs, dates, quantities, and statuses; flag missing lookup keys.
- Calculate line revenue (`Units * UnitPrice`), gross profit (`Revenue - Units * UnitCost`), and gross margin (`Gross Profit / Revenue`). Define the zero-revenue rule.
- Summarize actual revenue by month/region and product/rep; compare with targets if supplied.
- Show top contributors and a monthly trend without double-counting orders with multiple lines.
- Include a control total and a list of unmapped/invalid records.

Skills: Tables, `SUMIFS`, `XLOOKUP`, PivotTables, charting, reconciliation.

## Project 2: Inventory Control

**Business question:** What needs replenishment, and which stock is at risk of overstock or aging?

Suggested fields: SKU, product, location, on-hand quantity, reserved quantity, reorder point, target/max stock, supplier, lead time, receipt date, and dated issue/sale transactions.

**Tasks and deliverables**

- Define available stock (for example, on hand less reserved) with the business owner.
- Flag below-reorder-point SKUs and calculate suggested replenishment; document pack-size/minimum-order rules if used.
- Identify slow-moving items using a stated lookback window and a clear movement definition.
- Show stock by location, supplier lead time, and aging buckets.
- Reconcile opening stock + receipts - issues to closing stock; investigate negative inventory and missing SKUs.

Skills: `SUMIFS`, `COUNTIFS`, dates, validation, conditional formatting, exception lists.

## Project 3: Accounts Receivable Dashboard

**Business question:** How much is outstanding, overdue, and due soon, and where should collections focus?

Suggested fields: InvoiceID, CustomerID, invoice date, due date, invoice amount, credit note/paid amount, payment date, status, and as-of date.

**Tasks and deliverables**

- Calculate open balance using a documented treatment of credits, partial payments, and disputed invoices.
- Create aging buckets from the **as-of date** (current, 1–30, 31–60, 61–90, 90+ days past due); define boundary inclusivity.
- Summarize open and overdue balances by customer and bucket.
- Show due-soon items and collection status; avoid counting paid/void invoices as open.
- Reconcile invoice balances to the source system and identify missing due dates or duplicate invoice keys.

Skills: Date logic, `SUMIFS`, `IFS`, PivotTables, KPI definitions, dashboard design.

## Project 4: HR Attrition Analysis

**Business question:** How is workforce movement changing over time and across departments?

Use synthetic or de-identified data. Suggested fields: EmployeeID, department, location, hire date, exit date, employment status, and reporting period. Do not include names or sensitive personal attributes unless there is a legitimate, approved purpose.

**Tasks and deliverables**

- Define the population and period for headcount and attrition; document whether rate uses average headcount or another denominator.
- Summarize hires, exits, and headcount by month/department.
- Analyze tenure bands using explicit date boundaries.
- Reconcile opening headcount + hires - exits to closing headcount.
- Suppress or aggregate small groups where disclosure could identify individuals.

Skills: data cleaning, date calculations, PivotTables, charts; use DAX only if building a Data Model measure.

## Project 5: Operations KPI Report

**Business question:** Are service levels meeting target, and which cases need action?

Suggested fields: CaseID, opened date/time, closed date/time, team, priority, status, target duration, and optional reason code. Define business hours, time zone, holidays, reopened cases, and exclusions before calculating duration.

**Tasks and deliverables**

- Import monthly files with Power Query and verify schema consistency.
- Calculate eligible volume, completed volume, average/median duration, and on-time rate with explicit denominators.
- Compare daily/monthly actuals to targets and produce an exceptions list.
- Show trend and team/priority breakdowns; avoid comparing groups with different case mix without context.
- Test refresh with a new month, missing column, and empty file; reconcile loaded row counts and totals.

Skills: Power Query, Tables, PivotTables, slicers, refresh checks, metric definitions.

## Acceptance checklist

- Raw inputs are preserved; source, grain, and as-of/refresh time are documented.
- KPI formulas, units, date boundaries, exclusions, and assumptions are explicit.
- Outputs reconcile to source totals and a reviewer can reproduce one sample calculation.
- Exceptions are visible; errors are not silently converted to blanks or zero.
- The workbook is tested with filters, empty results, missing values, and new rows/files.
- Protection is applied only after testing and does not block the intended workflow.
