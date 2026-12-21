# P05 — Live scoped reporting / گزارش‌گیری تعاملی

Use the [raw data contract](raw-data-first.md), [formula engineering](formula-engineering.md) and [native layout](native-layout.md). Do not force a dashboard onto a simple register. Native table filters are useful for inspecting raw records, but do not pretend SUMIFS automatically follows the hidden rows of an AutoFilter. Define explicitly whether a report uses selected dimensions or visible rows.

The development module `scripts/report_engine.py` provides:
- Explicit labeled date windows, start inclusive and end exclusive. A period selector can use a calendar-derived range of approved months, quarters and years, rather than parsing a visual month label.
- A native table calculated-column scope formula: 1 included, 0 outside selection, -1 invalid, blank unused. Exact case-sensitive dimension comparisons, with a reserved all-values option. Caller certifies row status and control validity. Invalid source rows anywhere block published totals by default; selected valid count and global exception count remain visible.
- Shared formulas for selected record count, eligible numerator, denominator and weighted rate. No-data and invalid-selection totals remain blank; real zero stays numeric. A zero denominator never produces an invented rate.
- An independent Python reference calculation for tests, not a runtime dependency.

Use actual data validation or supported native controls. A typed or pasted invalid selector must not cause a false result. Separate editable raw data and approved configuration from calculated values. Source table calculated columns must expand in the target Excel. All summary tables and charts must use the same scope and validated data; charts may use NA() as intentional missing-data markers. If a chart shows an annual context instead, label that exception explicitly. Do not use a static filtered screenshot.

Example generator:

    python scripts/build_interactive_examples.py interactive-examples

The synthetic two-sheet Persian/English examples use a declared Gregorian 2026 reporting domain, 17 period choices, two products and two machines plus an all option. Both KPI summaries and the monthly trend read the same scope column. Approved dimensions are fixed in this fixture; arbitrary new product/device choices and cross-year/Jalali report selection require supplying appropriate domain configuration or later general integration. The reusable period primitive accepts explicit date boundaries including boundaries derived from the verified Jalali calendar; this example does not claim a Jalali-native UI or automatically discovered category lists. Technical period definitions are accessible beside the source table. The source rows are a native table and are not limited to the five sample records. The general drill-down/spill view and large-data performance are open. No VBA, external query or Python required for ordinary Excel recalculation.

Tests:

    python -m unittest discover -s tests -p test_report_engine.py -v

Review all selectors, empty selections, invalid pasted controls, date boundary, append/edit/delete, missing dates, invalid records, and chart changes in actual Excel. Unit tests and formula/cache inspection do not demonstrate that Excel has executed those interactions.

فارسی: دوره، محصول و دستگاه یا هر بعد تحلیلی باید به محاسبات واقعی وصل باشند. وضعیت ردیف و دامنه انتخابی جدا؛ داده نامعتبر حذف نشود، شمارش خطا مشخص باشد. نمودار و مجموع‌ها از دامنه یکسان استفاده کنند. انتخاب «همه» یک گزینه مستقل است؛ کد اصلی محصول دستکاری نشود. نمونه فعلی فارسی/انگلیسی با تقویم میلادی و دامنه مشخص است، نه فهرست خودکار همه محصولات جدید. آزمون تعاملی در اکسل واقعی هنوز لازم است. شماره نسخه ثابت.
