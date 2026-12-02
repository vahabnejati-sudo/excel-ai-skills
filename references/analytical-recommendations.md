# Proactive analytical recommendations / پیشنهادهای هوشمند تحلیلی

The skill serves any legitimate spreadsheet purpose: personal, educational, scientific, operational, administrative, commercial, financial or other. It is not restricted to the enterprise catalogue, the existing generators, or KPI dashboards. An attendance list, calculator, reconciliation, research log, inventory, schedule or simple register may need no KPI at all.

## Required recommendation behavior
1. Inspect the user's purpose, actual data, existing report and audience before recommending enhancements. Separate the requested deliverable from optional improvements.
2. When useful, recommend a small prioritized set (normally 3–6, fewer if appropriate) of relevant measures, calculations, breakdowns, comparisons, alerts, filters or charts that improve a real decision. Do not suggest metrics merely because they exist in the catalogue. For non-analytical spreadsheets suggest relevant usability, validation or workflow improvements instead.
3. For each material recommendation state the benefit, exact definition and calculation method, required source fields, unit and period, aggregation where applicable, direction if meaningful, and suitable display. Distinguish measures possible from existing data, measures needing additional raw fields, and measures requiring approved standards or assumptions. Use the actual field names when available. Offer the smallest set of new fields needed; never ask users to manually compute a derivable measure.
4. Classify as essential to correctness, recommended for decision-making, or optional. A missing prerequisite must be flagged, not replaced with fabricated data. Explain trade-offs, especially maintenance effort, speed, privacy, and possible misinterpretation. Verify authoritative current sources for externally defined or regulated measures; never invent a universal goal or threshold.
5. Keep recommendations concise and understandable. Do not delay a clear requested build with unnecessary questions. Implement essential correctness controls and improvements already authorized by the task; separate discretionary additions for user approval when they materially alter scope, source data requirements, layout or business definitions. Do not add extra sheets, duplicate measures or charts without purpose. A direct request for a minimal report overrides optional recommendations.
6. For accepted measures, implement compatible, live formulas or explicitly approved native refresh-dependent mechanisms. Test missing/zero, invalid records, aggregation, period changes, and actual Excel recalculation/row growth. Report what was implemented, what was suggested but not included, and why.

## Example routing (illustrative, not mandatory)
| User goal | Recommended measure or enhancement | Required raw fields / method |
|---|---|---|
| Production waste | Waste rate and material balance | Input and waste mass; opening/closing and other output for balance. Weighted rate = total eligible waste / total eligible input; define boundary and units. |
| Labor productivity | Person-minutes per kg and kg per person-hour | Quantity, per-person eligible times, relevant stops and approved factors. Use identical quantity basis and aggregate time; no averaging of row rates. |
| Sales report | Net sales trend and return rate | Invoice/return amounts and dates; reconcile attribution; choose amount-based or quantity-based denominator explicitly. |
| Inventory register | Stock balance and approaching expiry | Opening quantity, movements and lot expiry; reconcile by item/lot/location. Expiry warning interval requires an approved setting. |
| Expense tracker | Actual vs budget, spending by category | Transaction dates, amounts, category and independent budget; signed variance and consistent currency. |
| Project schedule | Overdue open tasks and completion by milestone | Task ID, due date, status and an as-of date; progress denominator and status definitions must be agreed. |
| Research measurements | Missing measurements, distribution and repeatability | Observations, sample IDs, units, replicate design; choose valid statistical method for the study. |
| Simple contact list | Duplicate detection and input validation | Stable identity key and allowed formats; no dashboard needed. |

The catalogue is a starting point. Define original task-specific metrics when useful, with clear methodology and current source verification where relevant. Do not claim catalogue inclusion or standard endorsement for an original measure.

## فارسی
اسکیل باید هر نوع مسئله اکسل را پوشش دهد، نه فقط گزارش‌های سازمانی. پس از بررسی نیاز و داده، در صورت مفید بودن چند پیشنهاد اولویت‌بندی‌شده برای شاخص، فرمول، تحلیل، مقایسه، فیلتر یا کنترل ارائه کند. برای هر پیشنهاد روشن کند: چرا مفید است، چگونه محاسبه می‌شود، چه داده خامی نیاز دارد، واحد و دوره چیست، با اطلاعات فعلی قابل اجراست یا نیاز به ستون تکمیلی و حد مصوب دارد. شاخص غیرضروری یا تکراری اضافه نکند؛ داده و حد فرضی نسازد. پیشنهادهای ضروری برای صحت را اجرا کند و توسعه اختیاریِ تغییر‌دهنده دامنه یا تعریف کسب‌وکار را بدون تأیید تحمیل نکند. اگر کاربر فقط راهنمایی می‌خواهد، روش و فرمول دقیق را آموزش دهد؛ اگر فایل می‌خواهد، گزارش قابل استفاده بسازد. تعداد شاخص و شیت به هدف بستگی دارد؛ حتی یک فهرست ساده ممکن است فقط کنترل ورود و تکرار لازم داشته باشد.
