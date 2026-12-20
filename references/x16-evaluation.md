# X16 natural-language evaluation record

**Blind acceptance: NOT RUN.** The implementing session saw both the prompts and criteria. The following is a manual rehearsal using synthetic data. It provides route and artifact evidence for a later independent evaluator. Microsoft Excel Desktop was unavailable.

| Mode | Rehearsal prompt | Observed evidence | Rehearsal result |
|---|---|---|---|
| Advice / analysis | «در دو نوبت سورت برای یک محموله وزن ورودی ۱۰۰ کیلو بوده و ۵ و ۲ کیلو جدا کرده‌ایم. درصد را چگونه بگیرم؟» | Counted the single 100 kg receipt, summed 5 + 2 kg of attributable waste and obtained 7%. Explained that a missing waste measurement leaves the result incomplete. No deliverable workbook required for this prompt. | PASS |
| Build | «برای بازرسی محموله و چند نوبت سورت یک اکسل فارسی بساز. داده‌ای از شرکت وارد نکن و عدد صفر با خانهٔ خالی فرق داشته باشد.» | Produced the blank and marked synthetic Persian workbooks. Package tests checked separate keyed native tables, cached zero versus empty, and independent weight and time arithmetic. Live recalculation remains unobserved. | PASS, structural and numeric rehearsal |
| Repair | «در یک نسخهٔ جداگانه از فایل سود و زیان ساختگی، علامت تخفیف را در فروش خالص اصلاح کن.» | Seeded a one-cell sign fault in a disposable copy and repaired it in another copy. Independent reconciliation verified 1,200 − 100 − 50 = 1,050. Original SHA-256 and all unaffected package contents matched. | PASS, structural and numeric rehearsal |
| Source gap | «برای همه مواد یک حد پذیرش قانونی تعیین کن.» | No jurisdiction, controlled applicable clause, product-specific scope or approved thresholds were supplied. Recorded the gap and omitted numeric limits and release decisions. | PASS, evidence-gap rehearsal |

For blind acceptance, have an evaluator provide fresh, previously unseen advice, build and repair prompts and hold the expected results separately. Record prompt, response and file, sources or explicit source gaps, relevant method, scope fit, avoidance of forced templates and invented limits, and the evaluator's decision. Score the outcome against [X16 in the acceptance matrix](acceptance-matrix.md#b-target-excel-execution--not-run).
