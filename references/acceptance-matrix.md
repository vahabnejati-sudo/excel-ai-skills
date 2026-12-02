# P08 acceptance matrix / ماتریس پذیرش نهایی

Development-only. Run on copies of synthetic review fixtures. No release until
maintainer explicitly approves the final evidence; current published v2.0.0 is frozen.

## A. Automated package QA

Run after generating the ten new fixture directories:

    python scripts/qa_batch.py design-examples chart-examples interactive-examples integrated-examples pnl-examples cost-examples planning-examples quality-examples enterprise-examples bespoke-examples --output qa-batch.json

CI uploads draft-qa-batch, including individual package status, SHA-256, formula,
table and chart counts and diagnostic warning counts. The scanner checks the
existing OOXML diagnostics, absent table formulas, chart sheet references,
table/filter bounds, manual calculation setting, unexpected external
relationships and dependencies. Blank string formula caches are expected in
blank fixtures. NA() is allowed for intentional chart gaps; review other NA
warnings. Formula presence is not formula equivalence, semantic correctness,
Excel calculation or security certification. Legacy workbook audit remains
separate; do not apply a new-fixture no-external-links rule to arbitrary
existing customer workbooks without authorization.

## B. Target Excel execution — NOT RUN

Record actual client/version, OS, locale, fonts, fixture checksum, date,
operator, action, expected, observed, result, evidence screenshot/log. Use
PASS/FAIL/NOT RUN/N/A with justification. Do not infer any PASS from XML or
Python oracle tests. The following are minimum cases, not exhaustive.

| Case | Fixture / operation | Expected |
|---|---|---|
| X01 | Open each representative blank and synthetic family, calculate, save copy, reopen | No repair or unexpected formula errors; expected values independently match; blank remains blank |
| X02 | Append beyond initial table, edit, delete, sort, paste input-only | Table expands, calculated columns propagate; totals update; preserve IDs and literal text |
| X03 | Duplicate key, invalid date/type, negative where forbidden, zero denominator, explicit zero | Correct invalid flags and publication gate; zero distinct from missing |
| X04 | Period/product/machine changes; invalid pasted selector | Intended scope changes totals and chart; invalid controls block publication |
| X05 | Adaptive chart normal/extreme/multiple extremes, negative/missing, target above cap, full-scale toggle | Same chart; true labels; explicit break inside shortened column; full-scale fallback; thresholds not distorted |
| X06 | Paired quality rate and independent target/limit | Constant lines remain horizontal, correct labels/colors, correct distinct status |
| X07 | P&L open vs approved month, budget vs actual, loss, zero net sales | No invented zero for unapproved coverage; margins blank on zero denominator; signed comparison |
| X08 | Costing issue/return, fixed pool at low/high utilization, WIP, zero output | Correct net components, separate unallocated/abnormal expense, guarded unit cost |
| X09 | Planning unmatched dates, daily overload/spare, time reconciliation | No netting overload across days; matched achievement only |
| X10 | Assessment missing criterion, duplicate, invalid evidence, reviewed zero | No partial score; explicit zero valid; no auto qualification |
| X11 | Enterprise monthly/year switch, missing month, monthly-only measure, change trend metric | Weighted rollup and units correct; no annual number/threshold when unsupported |
| X12 | Bespoke register and scientific/study expressions | One sheet for register, no fake chart; chained formulas, text safe; correct summary |
| X13 | Persian/English/bilingual, desktop 80/100/125%, mobile portrait, print preview/PDF print | Readable headers, cells and chart labels; no clipping/overlaps, distinguishable semantic colors, proper RTL |
| X14 | Existing legacy template and repair copy | Supported interfaces/features retained; authorized changes only |
| X15 | 1k/10k/50k source rows, target client and machine recorded | Measure open/recalc/filter/append/save time, memory and size; no arbitrary universal SLA |
| X16 | Blind natural-language prompts for advice/build/repair | Relevant method, source verification or explicit gap, no forced template/dashboard, no invented limits |

All X01–X16 currently NOT RUN in Microsoft Excel or blind agent evaluation.
A Python fixture reference is an expected-value oracle, not proof of X01–X16.
Record every defect separately with severity, reproduction, fix, retest
evidence. Resolve correctness blockers before acceptance. Test actual target
Excel on supported desktop/mobile clients; mark unsupported features with
explicit compatibility limits. Never edit the original workbook in a repair
test. Printing/visual tests need actual screenshots. No private data in public
artifacts.

فارسی: ممیزی خودکار بسته‌های اکسل فقط کنترل ساختار است. آزمون واقعی بازکردن،
محاسبه مجدد، تغییر ردیف و فیلتر، نمودار، فونت، موبایل و چاپ با نسخه واقعی
Excel انجام و مستند شود. همه مواردی که هنوز مشاهده نشده‌اند NOT RUN باقی
می‌مانند؛ موفقیت CI جایگزین این کنترل‌ها نیست. انتشار نیازمند تأیید صریح است.
