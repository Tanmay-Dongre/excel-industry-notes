# Industry Skill Map and External Practice

## Is the current topic set enough?

The current notes cover a useful foundation for recurring reporting and junior operations, sales, or general analyst work: clean tabular data, formulas, PivotTables, Power Query, dashboards, and basic automation. They are **not a complete industrial Excel curriculum**. Real roles also expect sound metric definitions, reliable controls, knowledge of the surrounding data systems, and practice with the employer's actual processes.

Prioritize these additions according to the role:

1. **Data Model / Power Pivot / DAX:** table relationships, keys and grain, star schemas, calendar tables, measures vs. calculated columns, filter context, distinct counts, and reconciliation. This is the largest technical gap for larger multi-table reporting.
2. **Spreadsheet controls and auditability:** input/processing/output separation, formula tracing, control totals, exception logs, change history, review/approval, safe protection, and documenting assumptions. Sheet protection is not a security boundary.
3. **What-if and decision analysis:** Scenario Manager, Goal Seek, data tables, Solver (where installed), sensitivity analysis, and clear assumptions. Finance roles additionally need accounting-aware models, cash flow, working capital, and model integrity checks.
4. **Forecasting and statistics:** seasonality, baseline selection, forecast error, confidence/limitations, sampling, and avoiding causal claims from descriptive summaries. Apply only where the role needs it.
5. **Scale and performance:** Excel's row limits, workbook size, calculation mode, volatile formulas, efficient ranges, query folding where supported, and when data belongs in a database or Data Model instead.
6. **Production refresh and collaboration:** credentials, gateways, desktop vs. cloud refresh behavior, ownership, failure alerts, handoff/runbooks, coauthoring conflicts, and approved Office Scripts/Power Automate or VBA patterns.
7. **Privacy, security, and accessibility:** least-privilege sharing, handling personal/confidential data, retention, accessible labels/contrast/keyboard use, and not relying on color alone.
8. **Adjacent tools:** SQL for extracting and joining governed data, and Power BI or another BI tool for shared semantic models and distribution. Excel is often one part of the workflow, not the whole analytics stack.

The existing five project briefs are good starting prompts, but they still need role-specific datasets, complete worked solutions, and stronger acceptance tests. Build those in small increments; do not imply that synthetic practice results are real business findings.

## Licensed workbook examples

The repository includes four unmodified Excel workbooks from two repositories that publish an MIT license. Their full license texts are preserved under [`assets/external-practice/licenses/`](../assets/external-practice/licenses/). Source revisions below make the copies traceable. The files are separate practice materials, not examples authored for this guide.

### Text cleaning, duplicates, and lookups

**Muhammad Auwal Abdulaziz, _Excel Beginners Practice Lab_** (MIT License, source revision [`f78d55f`](https://github.com/Ghostiemoh/excel-beginners-practice-lab/commit/f78d55f1472802c364adfdbe67dbdeb07f8d644e); retrieved 2026-12-26).

- [Text cleaning exercise](../assets/external-practice/Exercise_05_Text_Cleaning.xlsx) ([upstream file](https://github.com/Ghostiemoh/excel-beginners-practice-lab/blob/f78d55f1472802c364adfdbe67dbdeb07f8d644e/Exercise_05_Text_Cleaning.xlsx))
- [Duplicate audit exercise](../assets/external-practice/Exercise_09_Deduplication.xlsx) ([upstream file](https://github.com/Ghostiemoh/excel-beginners-practice-lab/blob/f78d55f1472802c364adfdbe67dbdeb07f8d644e/Exercise_09_Deduplication.xlsx))
- [Upstream project](https://github.com/Ghostiemoh/excel-beginners-practice-lab/tree/f78d55f1472802c364adfdbe67dbdeb07f8d644e) · [MIT license](https://github.com/Ghostiemoh/excel-beginners-practice-lab/blob/f78d55f1472802c364adfdbe67dbdeb07f8d644e/LICENSE)

The author describes these as beginner exercises with 80 practice records and hidden reference answers. The two copied files have instruction and reference-answer sheets. They are fictional training data, not real employee/customer records. The full upstream README describes all 12 exercises; only the two named files are copied here.

### QA reporting and PivotTable practice

**Sasha Gunn, _QA Excel Practice_** (MIT License, source revision [`40093a1`](https://github.com/MizSashaGunn/qa-excel-practice/commit/40093a16adf0b38ac96cc164ccbaa8a6534a699b); retrieved 2026-12-26).

- [QA practice workbook](../assets/external-practice/qa-excel-practice.xlsx) ([upstream workbook](https://github.com/MizSashaGunn/qa-excel-practice/blob/40093a16adf0b38ac96cc164ccbaa8a6534a699b/qa-excel-practice.xlsx))
- [Upstream project](https://github.com/MizSashaGunn/qa-excel-practice/tree/40093a16adf0b38ac96cc164ccbaa8a6534a699b) · [MIT license](https://github.com/MizSashaGunn/qa-excel-practice/blob/40093a16adf0b38ac96cc164ccbaa8a6534a699b/LICENSE)

The workbook contains invented call-center records for 720 calls and 30 agents, formula exercises, a PivotTable task, a weekly trend, and an answer key. Its author reports checking the answer formulas; this repository has only checked that the copied `.xlsx` packages are structurally readable, not independently recalculated every formula in Excel.

### Larger dashboard example (link only)

**Tanushka Kakkar, _EV Charging Network — Excel Dashboard & Financial Review_** (MIT License, source revision [`4f0c555`](https://github.com/tanushka-kakkar/ev-charging-financial-review-excel/commit/4f0c5553bf131a757b7714ffbff16ddab6ded921); retrieved 2026-12-26).

- [EV charging dashboard workbook](https://github.com/tanushka-kakkar/ev-charging-financial-review-excel/blob/4f0c5553bf131a757b7714ffbff16ddab6ded921/excel/EV_Charging_Network_Dashboard.xlsx)
- [Upstream project and data notes](https://github.com/tanushka-kakkar/ev-charging-financial-review-excel/tree/4f0c5553bf131a757b7714ffbff16ddab6ded921) · [MIT license](https://github.com/tanushka-kakkar/ev-charging-financial-review-excel/blob/4f0c5553bf131a757b7714ffbff16ddab6ded921/LICENSE)

The author documents 34,999 synthetic charging sessions, deliberately uniform station/district patterns, and planning assumptions. This is useful for studying workbook layout and dashboard design, but it is **not real operating data** and its ROI/payback values are not real-world evidence. The 3.2 MB workbook is linked rather than duplicated.

## Reuse and attribution

The copied files are unchanged. Keep their upstream copyright/license notices with the copies, do not imply endorsement by the authors, and check the upstream license before replacing a file with a newer version. See the [third-party asset register](../assets/external-practice/README.md) for what was copied and where its notices are stored.
