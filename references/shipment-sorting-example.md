# Shipment inspection and sorting / بازرسی محموله و سورت

Worked example of the [industrial workflows](industrial-workflows.md) and [data analysis](data-analysis.md) routes.

Use one inspection row per shipment. Record each sorting run under its own identifier and link it to the inspection by shipment ID. Count received weight at inspection grain. Sum only freshly removed waste from each sorting run and divide the total waste by the original weight of the shipments represented in the sorting calculation. Keep total received weight visible separately. A shipment with no runs has no sorting observation. Missing measurements within logged runs block the corresponding total. Confirm that the logged runs cover the intended work before interpreting rates.

For a run with constant headcount, net minutes are elapsed minutes minus stop minutes and labor hours are net minutes multiplied by headcount and divided by 60. When headcount changes, record separate runs for the intervals. Reconcile repeated passes and overlapping people or work separately using the actual time records if available. Summed run durations represent run activity, which can include simultaneous activity. Reject orphan and duplicate identifiers, keep zero distinct from missing and leave the waste rate blank on zero weight.

The Persian native workbook includes a reference table for material criteria, usual impurities, sorting method and notes. Enter only an approved catalogue. Treat the reference as guidance for manual inspection and record the observed results separately. Generate blank and marked synthetic versions with:

    python scripts/build_sorting_inspection.py sorting-inspection-fa-blank.xlsx
    python scripts/build_sorting_inspection.py sorting-inspection-fa-synthetic.xlsx --demo

فارسی: وزن دریافتی را یک‌بار از جدول بازرسی بخوان. ضایعات تازه جداشده، زمان خالص و نفرساعت را از ردیف‌های سورت جمع کن. پوشش، شناسه بی‌مرجع، وزن صفر و مقدار ثبت‌نشده را آشکار کن. ثبت بازرسی و تصمیم محموله بر عهده مسئول مربوط است.
