# P08 acceptance matrix / ماتریس پذیرش نهایی

Development-only. Run on copies of synthetic review fixtures. No release until
maintainer explicitly approves the final evidence; current published v2.0.0 is frozen.

## A. Automated package QA

Run after generating the ten new fixture directories:

    python scripts/qa_batch.py design-examples chart-examples interactive-examples integrated-examples pnl-examples cost-examples planning-examples quality-examples enterprise-examples bespoke-examples --manifest references/review-fixtures.txt --output qa-batch.json

The checked-in inventory requires all 72 named fixtures. Missing, unexpected
or repeated paths fail inventory even if all present packages pass structure.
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

X01–X15 remain NOT RUN in Microsoft Excel. The synthetic one-cell finance
repair has independent arithmetic and OOXML evidence for X14. The [X16
rehearsal](x16-evaluation.md) has recorded evidence. Blind acceptance remains
NOT RUN.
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


## C. P08-B1 generation performance / آزمون سرعت ساخت

    python scripts/benchmark_generation.py performance-examples

Six independent worker cases: bespoke study report and integrated paired-rate
report at 1,000 / 10,000 / 50,000 source rows. Data are deterministic synthetic
cycles with unique identifiers, variable denominators and explicit zero.
The benchmark separately measures wall-clock build and audit time, output
bytes, formula count, peak worker process RSS (where supported), environment,
and file checksum. It checks exact table extent, package structure, and
numeric caches against an independent closed-form sum/ratio oracle. Each
worker has a 240-second safety timeout; this is not a promised product SLA.
The report is published as a draft CI JSON artifact (not a release asset).
No pass based solely on elapsed time. A failure or incomplete run is recorded.

These measurements do NOT exercise Excel's own calculation engine. In
particular, the existing native exact-key validation uses SUMPRODUCT/EXACT
across the table for each populated row. Full recalculation can entail
quadratic comparison work as the row count grows. Do not recommend 50,000
live rows as a validated operating capacity based on Python build time.
Preserve case-sensitive exact key semantics, leading zeros and raw identifiers;
do not silently substitute case-insensitive COUNTIF or remove validation.
A scalable alternative requires explicit key/collision semantics, reference
oracle comparison and actual Excel timing. Evaluate exact validation in the
target version and compare to approved staged/import validation or other
compatible methods if needed. Record hardware, calculation mode, cold open,
full recalc, edit/append, filter and save timings and memory independently.

فارسی: آزمون ساخت فایل و تطبیق مقدار ذخیره‌شده در فایل با محاسبه مستقل، با
آزمون محاسبه واقعی اکسل متفاوت است. کنترل کلید یکتا با EXACT و SUMPRODUCT
ممکن است در حجم بالا سنگین باشد؛ کارایی ۵۰ هزار ردیف در اکسل هنوز تأیید
نشده و تغییر معنای کلید یا حذف کنترل مجاز نیست.


## D. Opt-in Windows Excel smoke harness — NOT RUN

On a Windows machine with licensed desktop Excel installed, first generate
the synthetic English performance fixtures with the command in section C.
Use a new empty evidence directory. Save other work and close existing Excel
workbooks before running. The harness uses a disposable copy and records
version/build, original SHA-256, elapsed time and results for open, full
recalculation, append with formula propagation, edit, delete, save and
reopen. It verifies source count and the independent expected sums/ratio.
It never intentionally saves to the original path.

    powershell -NoProfile -File scripts/test_excel_desktop.ps1 -Fixture performance-examples/bespoke-1000.xlsx -OutputDirectory evidence-bespoke-1000 -Family bespoke -Rows 1000

Start with 1,000 rows. Repeat only after review for pair and larger sizes.
The large cases may be slow due to exact-key formula evaluation. The
harness does not impose a universal timing threshold, run unattended
against private files, measure visual correctness, or prove mobile/print
compatibility. It is not executed by the Linux CI job and is itself
pending actual Windows/Excel validation. Inspect the script before use;
record failures and retain the evidence JSON. Do not bypass organizational
PowerShell execution policy. Remaining X01–X16 checks still require
separate evidence.

Where Microsoft Excel is unavailable, record the reason without starting
Excel or requiring a fixture:

    pwsh -NoProfile -File scripts/test_excel_desktop.ps1 -RecordNotRun -Reason "Microsoft Excel Desktop unavailable" -OutputDirectory excel-desktop

This writes `excel-evidence.json` with `NOT RUN`, an empty test list and no
Excel version. Linux CI verifies this evidence schema.

## E. P08-B2 memory and exact-key review

Baseline Linux CI run 46811368489, 137 Python tests: all six synthetic build/audit cases passed. Reported wall time and peak worker RSS:

| Family | Rows | Build s | Audit s | Audit RSS MiB | Bytes |
|---|---:|---:|---:|---:|---:|
| bespoke | 1000 | 0.354 | 0.080 | 38.51 | 48979 |
| bespoke | 10000 | 3.438 | 0.827 | 147.12 | 397497 |
| bespoke | 50000 | 17.113 | 4.401 | 646.12 | 1944579 |
| pair | 1000 | 0.360 | 0.096 | 40.36 | 57043 |
| pair | 10000 | 3.515 | 1.008 | 181.05 | 437343 |
| pair | 50000 | 17.639 | 5.248 | 734.00 | 2120152 |

P08-B2 changes worksheet auditing to incremental row processing; the first scanner still reads each XML member for its existing security check, and batch audit retains compact cell/formula address sets. This is not a constant-memory claim. Compare the same benchmark cases after CI, retaining all structural and oracle gates. Do not weaken existing limits to make benchmarks pass.

Exact live key validation remains unchanged. Case-sensitive identifiers, leading zeros, wildcard characters, whitespace, Unicode, composite-key boundaries, blank/invalid records, duplicate creation/removal and row growth must retain behavior. COUNTIF/COUNTIFS do not provide equivalent case-sensitive matching; hash-only validation risks collisions; import-time validation does not detect subsequent live edits. Evaluate any alternative on the same adversarial dataset and actual Excel clients before opting it in. No silent fallback or unverified capacity claim. All actual Excel gates remain NOT RUN.


### Verified P08-B2 comparison — 2026-12-02

Code head `3c35f008e3f444c087b4c573a6725f995c5ec0ec`: [Skill checks](https://github.com/vahabnejati-sudo/excel-ai-skills/actions/runs/46819140021), job 143248185385, completed successfully. 140 Python tests passed; all 72 batch fixtures passed structural audit; all six benchmark cases passed structure and independent cache arithmetic. Evidence artifact: draft-performance-evidence (15575325502). Baseline is run 46811368489 in section E.

| Family | Rows | Build s | Audit s | Audit RSS MiB | RSS decrease vs baseline | Bytes |
|---|---:|---:|---:|---:|---:|---:|
| bespoke | 1000 | 0.285 | 0.073 | 33.60 | 12.7% | 48978 |
| bespoke | 10000 | 2.666 | 0.691 | 99.86 | 32.1% | 397496 |
| bespoke | 50000 | 13.706 | 3.456 | 396.61 | 38.6% | 1944580 |
| pair | 1000 | 0.294 | 0.084 | 33.70 | 16.5% | 57044 |
| pair | 10000 | 2.774 | 0.789 | 98.61 | 45.5% | 437342 |
| pair | 50000 | 13.613 | 4.027 | 389.43 | 46.9% | 2120152 |

Observed peak worker RSS decreased in all six cases. These are individual Linux CI observations, not controlled repeated timing trials or a universal SLA. RSS includes worker overhead; build and audit timings may vary by runner. Native exact-key formulas were not modified. Excel recalculation, interactions, rendering and X01–X16 remain NOT RUN. No release approval follows from these results.
