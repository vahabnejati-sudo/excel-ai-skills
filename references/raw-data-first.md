# Raw-data-first workbook acceptance contract / قرارداد اکسل داده‌محور

Status: reconstruction work in progress. This contract is an acceptance requirement, not a claim that every existing template already satisfies it.

## Required behavior

1. An end user pastes or enters source records into the input table(s). Only independent business parameters (report period, scope, measurement unit, approved targets and limits, currency) are entered separately when required. Never ask the user to calculate intermediate totals, ratios, person-hours, monthly summaries or other derivable fields. Where a required source field is not available, report the missing field; do not invent it.
2. Use native Excel Tables and structured references for variable-length data. Calculated columns must have native calculated-column formula definitions or a tested equivalent. In supported Excel clients, adding table rows must include those rows in totals, KPI, trends and error checks without changing formulas or running Python. Test actual row insertion, deletion, editing, sorting and pasting. Excel auto-expansion/autofill settings and platform compatibility must be documented. A fixed reserve with a mandatory rebuild is not dynamic.
3. Preserve raw values. Map source columns and types, keep unique keys, normalize dates and units without losing original values. Separate data, configuration, calculations, dashboard and exceptions logically; combine views when useful. Do not create unnecessary sheets.
4. Calculate at the correct grain, aggregate ratios from components, reconcile inputs and outputs, distinguish missing data from zero, preserve signed values where allowed, report duplicates, incomplete dates, bad types, contradictory inputs and out-of-scope records. No false favorable status when required data are invalid.
5. Dashboard, filtered report, totals, charts and status indicators reference live formulas. No hard-coded report results, manual copied totals, fake controls or screenshots substituted for native charts. Separate approved target, acceptance limit and statistical control limits. Never infer thresholds.
6. Month, quarter and annual reporting must share the same source data and use valid period controls. Use cross-year support when the approved data model requires it; document any calendar boundary. Support Persian-only, English-only and bilingual displays as distinct choices; preserve machine identifiers and calculation syntax behind the presentation layer.
7. No Python, Node, VBA, add-ins or network connection is required for ordinary recalculation after delivery. If an optional query-based import is explicitly chosen, distinguish its Refresh action from formula recalculation and validate the import.
8. Blank deliverables remain empty where observations are missing. Provide a separate synthetic filled example for testing; never pass simulated figures as business data. Use editable charts, consistent units, readable dense tables, independent comparison lines, print layout and actual Excel visual review.
9. Match the user's Excel version. Prefer broadly compatible functions where practical; declare minimum version for modern functions. Do not promise unlimited rows beyond Excel's physical row limit or performance-tested operating scale.
10. Release acceptance requires independent expected values, actual Microsoft Excel open/recalculate/append tests, no unexpected formula errors, locale checks and visual approval. Structural tests alone are not sufficient.

## فارسی

- فقط داده‌های خام در جدول ورودی و پارامترهای مستقل و مصوب وارد شوند. کاربر نباید جمع، درصد، نفرساعت قابل استخراج، شاخص یا گزارش ماهانه را دستی حساب کند.
- افزودن، حذف و اصلاح ردیف‌ها باید به گزارش، محاسبات، کنترل خطا و نمودار منتقل شود. فرمول‌های ستون محاسباتی و ارجاعات ساختاریافته جدول اکسل استفاده شوند؛ ظرفیت رزروشده ثابت راهکار پویا نیست.
- داده خام حفظ شود. محاسبه صحیح با تعریف شاخص، مخرج معتبر، تراز، کنترل تکرار و داده ناقص انجام شود. داده مفقود صفر نیست.
- هدف و حد مصوب جدا؛ نمودار و جدول قابل ویرایش؛ دوره ماه، فصل و سال از همان منبع. زبان فارسی کاملاً فارسی و انگلیسی کاملاً انگلیسی در ظاهر فایل.
- تعداد شیت‌ها متناسب با نیاز باشد. گزارش حرفه‌ای باید بدون نیاز به اجرای ابزار بیرونی پس از ورود داده در اکسل به‌روز شود.
- پذیرش نهایی تنها پس از آزمون عددی مستقل، افزودن و حذف ردیف در اکسل واقعی، بازبینی ظاهر و آزمون فایل پرشده.

## Reconstruction acceptance matrix

| Gate | Required evidence |
|---|---|
| Dynamic source | Append beyond initial table size; edit/delete rows and confirm formulas and charts |
| Raw-only input | Filled fixture contains source records and independent approved settings only |
| Calculation | Compare hand-verified totals and weighted rates to recalculated workbook |
| Invalid data | Duplicate keys, text in numeric inputs, invalid dates, missing and zero denominators |
| Language | Visible cells, charts, menus and sheet names in selected language |
| UX | Actual Excel visual screenshots, common zoom levels and print layout |
| Compatibility | Open, recalculate, save and reopen in the supported target Excel |
| Release | All gates passed, or explicitly mark not accepted; do not publish as final |

Current pilot: production table calculated-column refactor with two initial blank rows (not a capacity limit). It retains the existing single-year reporting model and its definition of a unique completed system boundary. The other generators are legacy until individually rebuilt and accepted. No existing release is modified by this branch.
