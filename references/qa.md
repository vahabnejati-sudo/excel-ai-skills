# Acceptance gates / کنترل کیفیت و پذیرش

All applicable gates must pass or be explicitly reported as unresolved. For regulated uses, unresolved safety criteria block compliance claims. Report test method and actual result.
همه کنترل‌های مرتبط باید موفق باشند یا به‌وضوح حل‌نشده گزارش شوند؛ معیار ایمنی حل‌نشده مانع ادعای انطباق است.

| Gate / کنترل | Acceptance / پذیرش |
|---|---|
| Source integrity / صحت منبع | Raw record counts, ID checks, totals and changed cells reconciled / تعداد، شناسه، جمع و تغییرات تطبیق |
| Calculation / محاسبه | Independent sample + totals, target engine recalc, no unintended errors; missing != zero / نمونه مستقل و محاسبه مجدد، نبود خطای ناخواسته |
| Ratios / نرخ‌ها | Weighted ratio-of-sums, zero/negative denominators flagged / نسبت مجموع‌ها، مخرج نامعتبر مشخص |
| Refresh / به‌روزرسانی | Append record, change period/filter, confirm chart/summary updates; test no-data state / ردیف جدید، دوره و فیلتر، نمودار و حالت بی‌داده |
| Calendar / تقویم | Round-trip dates, Nowruz, leap Esfand, invalid input, quarter and midnight / نوروز، کبیسه، تاریخ نامعتبر، فصل و نیمه‌شب |
| Localization / زبان | Both language modes; RTL/LTR, mixed codes, numerals, labels, Excel compatibility / دو زبان، جهت، ارقام و برچسب |
| Visualization / دیداری | At 80/100/125% zoom, no clipping, legible fonts, contrast, status text, honest axes, visible target/limit / خوانایی، کنتراست و خطوط حد |
| Workbook integrity / ساختار | Open/reopen without repair, table names, ranges, formulas, charts, links, print area, existing features / بازشدن بدون تعمیر و حفظ ویژگی‌ها |
| Compliance / انطباق | Scope/edition/approved limits, missing data and deviations exposed, no automated release / دامنه و حد مصوب، انحراف آشکار |
| Privacy / محرمانگی | No credentials, hidden personal records, confidential names or unapproved external links in public outputs / عدم انتشار اطلاعات محرمانه |

Mandatory edge fixtures (synthetic): zero input, missing limit, duplicate lot, overlapping approved specs, unit mismatch, one failed critical check among many passing checks, date 1403/12/30 (valid), 1404/12/30 (invalid), cross-midnight shift, rework transfer, unmatched join, negative correction, append row. In reports check manually against a small independent example: 100 kg external input, 80 kg good, 10 kg waste, 10 kg rework inventory = 0 variance; 4 person-hours ⇒ 25 kg external input/person-hour, 3 kg waste on a separate batch never mixed into this denominator. These are examples, not legal limits.

نمونه آزمون ساختگی: ورودی صفر، حد خالی، بچ تکراری، حدود هم‌پوشان، اختلاف واحد، یک انحراف بحرانی در میان موارد قبول، اسفند کبیسه و غیرکبیسه، شیفت شب، بازکاری، ارتباط بی‌مرجع، اصلاح منفی و افزودن ردیف. مثال تراز ۱۰۰ ورودی، ۸۰ سالم، ۱۰ ضایعات و ۱۰ موجودی بازکاری = صفر؛ ۴ نفرساعت یعنی ۲۵ کیلو ورودی بر نفرساعت. اعداد مثال حد قانونی نیستند.

Use `audit_xlsx.py` as supplementary read-only check. It scans package XML, cached error values, explicit reference errors, duplicates and external-link/macros warnings; cached results can be stale or absent. It cannot validate correctness, detect every defect, render, recalculate, certify compliance or replace Excel open/reopen. For an intentional NA cache value, document its location and expected behavior instead of silently deleting it. Report any unresolved tool limitations.
ابزار بررسی مکمل است؛ محاسبه مجدد، رندر یا گواهی نیست. خطای عمدی NA باید با دلیل ثبت شود. محدودیت ابزار را اعلام کن.
