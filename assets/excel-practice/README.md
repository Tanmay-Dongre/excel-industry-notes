# Industry Excel Practice Workbook

Download [`industry-excel-practice.xlsx`](industry-excel-practice.xlsx) and open it in Excel.

The workbook uses one canonical dataset throughout:

- `Sales`: 10 fictional orders in `A1:K11`
- `Products`: 4 lookup rows in `M1:P5`
- `Targets`: Jan–Mar regional target values
- `Holidays`: working-calendar dates
- `Formula_Practice`: prompts for guided formula work
- `Answer_Key`: completed formula examples
- `Summary`: dashboard KPI support

The canonical control totals are `$2,185` total, `$940` East, `$720` East + Paid, `$1,170` January, `$1,015` February, and 3 open orders. All data is synthetic. Modern formulas such as XLOOKUP and FILTER require a compatible Excel version and an empty spill area.

## Guided workbook use

1. Start with `Sales`: confirm that `A1:K11` has 10 records.
2. Use `Products` for XLOOKUP and INDEX/MATCH practice.
3. Use `Targets` and `Holidays` for variance and date-deadline projects.
4. Attempt each task on `Formula_Practice` before opening `Answer_Key`.
5. Use `Summary` for KPI formulas and dashboard cell links.
6. Follow the [Progressive Excel Projects](../../projects/README.md) in order from table formatting through automation.
7. Open `Pivot_Summary` for a reconcilable region/month and status summary. It is a static, formula-free learning proxy; build the native PivotTable in Project 6.
8. Open `Dashboard` for a styled KPI and chart layout. The Region and Status selectors use data validation and the KPI cards use filter-aware formulas.
