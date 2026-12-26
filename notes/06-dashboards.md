# 6. Dashboards and Charts

## Define the decision first

Before adding charts, write down the audience, decision, reporting grain, time period, target, refresh cadence, and required filters. Define every KPI (numerator, denominator, exclusions, unit, and period). For example, “on-time rate” could mean on-time deliveries divided by all deliveries due in the period; decide how cancellations and missing delivery dates are treated.

## Choose useful measures

Common measures include total revenue/cost, actual-versus-target variance, period-over-period change, completion/on-time rate, average processing time, and customer/employee counts. Specify whether a metric is additive, averaged, or a rate. Do not average precomputed percentages when the correct result is total numerator divided by total denominator.

Example definitions:

```text
Variance amount = Actual - Target
Variance %      = (Actual - Target) / Target, with an explicit zero-target rule
On-time rate    = On-time deliveries / Eligible deliveries
```

For costs, a negative variance may be favorable; for revenue, it may be unfavorable. Label the business interpretation rather than assuming sign alone communicates it.

## Select a chart

| Question | Good starting point | Watch for |
|---|---|---|
| How has a measure changed over time? | Line chart | Use a consistent time interval and chronological axis |
| Which categories are largest? | Sorted horizontal bar | Too many categories; group or filter the long tail |
| How does actual compare with target? | Bar/column with target reference | Keep units and baseline clear |
| What is the distribution? | Histogram or box plot (if available) | Show bin/measurement definitions |
| Do two measures move together? | Scatter plot | Correlation does not prove causation |
| What is the current headline value? | KPI card with context | Include period, unit, and comparison |

Use pie/doughnut charts only for a few parts of one whole. Avoid 3D effects and truncated axes that exaggerate differences.

## Build and lay out

1. Prepare a clean, refreshable source and a clearly defined summary layer.
2. Put the most decision-relevant KPI cards and main trend first.
3. Add only breakdowns that answer a likely follow-up question.
4. Group slicers/filters and make the selected scope visible.
5. Include metric definitions or a link to them, source, last refresh, and period covered.
6. Test with different filter selections and screen sizes; check readable labels, color contrast, keyboard access, and a non-color cue for status.

Keep chart colors consistent across pages. Use descriptive titles (“Orders by month, Jan–Jun”) instead of generic labels (“Chart 1”).

## Validate before publishing

- Reconcile each KPI with source records and an independent formula or trusted report.
- Check the same date range, filters, exclusions, and units on both sides.
- Test boundary periods, zero denominators, missing categories, and empty filter results.
- Verify that refresh updates every visual and that no stale PivotTable/connection remains.
- Ask a reviewer to reproduce one key metric from the source.

For a larger dashboarding example, explore the [EV charging network workbook](https://github.com/tanushka-kakkar/ev-charging-financial-review-excel/blob/4f0c5553bf131a757b7714ffbff16ddab6ded921/excel/EV_Charging_Network_Dashboard.xlsx). It is MIT-licensed and contains synthetic, deliberately uniform data and planning assumptions—not observed industry results. The [resource page](08-industry-skill-map.md) records the citation and caveats.
