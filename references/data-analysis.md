# Data analysis / تحلیل داده

Use this route when a user supplies records and needs findings, reconciliation, a comparison or a reproducible analysis. For teaching or building an editable workflow, also see [consulting workflow](consulting-workflow.md). Use [raw data engine](raw-data-engine.md) for explicit field mapping and read-only CSV/XLSX preflight, and [formula engineering](formula-engineering.md) to choose a compatible workbook calculation method.

1. Restate the analytical question, scope, period, calendar and units. Inventory the supplied sheets/files, filters and coverage. Identify what one row represents, the primary key and how rows relate between tables. Resolve business definitions from the supplied records or approved settings.
2. Preserve original data. Profile types, blanks, zeros, identifiers, duplicates, date gaps and inconsistent units before aggregating. Keep leading zeros and exact identifier matching where that is the declared key. List unmatched rows and conversions separately. For mixed periods, currencies or units, reconcile within scope before making comparisons.
3. Compute the answer from the appropriate grain. For a one-to-many join, roll detail up to the parent key before combining parent totals. Use sums of eligible numerators and denominators for weighted rates. Keep zero denominators and incomplete coverage visible. Document every exclusion, grouping and unit conversion. Check totals independently against the underlying components and test a missing value, explicit zero and duplicate or unmatched key.
4. Deliver the requested findings with scope, units, record counts and exceptions. Explain the calculation briefly and show enough components for reconciliation. Quantify uncertainty or data gaps and distinguish observed associations from established causes. Use a small table or relevant chart where it helps answer the question. For repeatable Excel analysis, provide editable calculation logic and exact refresh steps.

## Shipment inspection and sorting / بازرسی محموله و سورت

Use one inspection row per shipment. Record each sorting run under its own identifier and link it to the inspection by shipment ID. Count received weight at inspection grain. Sum only freshly removed waste from each sorting run and divide the total waste by the original weight of the shipments represented in the sorting calculation. Keep total received weight visible separately. A shipment with no runs has no sorting observation. Missing measurements within logged runs block the corresponding total. Confirm that the logged runs cover the intended work before interpreting rates.

For a run with constant headcount, net minutes are elapsed minutes minus stop minutes and labor hours are net minutes multiplied by headcount and divided by 60. When headcount changes, record separate runs for the intervals. Reconcile repeated passes and overlapping people or work separately using the actual time records if available. Summed run durations represent run activity, which can include simultaneous activity. Reject orphan and duplicate identifiers, keep zero distinct from missing and leave the waste rate blank on zero weight.

The Persian native workbook includes a reference table for material criteria, usual impurities, sorting method and notes. Enter only an approved catalogue. Treat the reference as guidance for manual inspection and record the observed results separately. Generate blank and marked synthetic versions with:

    python scripts/build_sorting_inspection.py sorting-inspection-fa-blank.xlsx
    python scripts/build_sorting_inspection.py sorting-inspection-fa-synthetic.xlsx --demo

فارسی: وزن دریافتی را یک‌بار از جدول بازرسی بخوان. ضایعات تازه جداشده، زمان خالص و نفرساعت را از ردیف‌های سورت جمع کن. پوشش، شناسه بی‌مرجع، وزن صفر و مقدار ثبت‌نشده را آشکار کن. ثبت بازرسی و تصمیم محموله بر عهده مسئول مربوط است.
