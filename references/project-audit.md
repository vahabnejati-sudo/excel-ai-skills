# Project audit / ممیزی پروژه
Version 1.4.0. Audit scope: repository instructions, source registers, data contracts, Python/Node helpers, native workbook generation and regressions. This is a developer self-audit, not an independent certification or assurance engagement.
دامنه: راهنما، منابع، قرارداد داده، ابزارها، ساخت قالب و رگرسیون. خودممیزی توسعه است نه ممیزی مستقل گواهی.

| Finding / یافته | Severity / شدت | Action / اقدام | Verification / آزمون |
|---|---|---|---|
| Favorable waste-target state possible with invalid input rows / وضعیت مطلوب با ورودی نامعتبر | High / بالا | Gate target status on zero invalid rows / شرط نبود نامعتبر | test_production_gate |
| Attainment/efficiency possible with excluded invalid records / تحقق با رکورد حذف‌شده | High / بالا | Gate both on zero invalid plan/actual rows / شرط صحت | test_planning_gates |
| Whitespace-only spec evidence accepted / شاهد فقط فاصله | High / بالا | Nonblank text check / کنترل متن | test_spec_whitespace |
| Missing comprehensive QC/QA / کمبود کیفیت | High / بالا | QC and CAPA templates, expected plan, critical blockers, independent statistics / قالب و کنترل | test_build_quality, test_quality_math |
| Missing repository-wide link/syntax/CSV check / نبود ممیزی ساختار | Medium / متوسط | audit_project.py / ابزار | test_repo |

Run:
```sh
python -m pip install -r requirements.txt
node --test tests/calendar.test.mjs
python -m unittest discover -s tests -v
python scripts/audit_project.py
```
CI generates all supported blank workbook variants and performs structural scans. Check the actual GitHub Actions run for this commit; do not infer success from the presence of a workflow. Formula unit tests and structural inspection are not recalculation or rendering.

## Open acceptance gates / کنترل‌های باز
- Actual Microsoft Excel opening, recalc with realistic and adversarial filled input, refresh, visual layout/print, and target-version compatibility: NOT RUN by CI. Use a copy with synthetic data and verify independently.
- Real product specifications, IFDA/INSO/TTAC applicability, licensing, certification scheme, local accounting and tax: external approval required.
- Finite scheduling/MRP solver, live OPC UA, full branched diagram, full AQL selection/switching, measurement uncertainty decision rules, live SPC charts, full LIMS/QMS and financial statements beyond documented starters: not implemented.
- Preallocated template capacity; no append guarantee, cross-year quality cases need custom scope. Missing expected checks not in the approved-plan import cannot be discovered by workbook alone.
- Dependency and external link checks are not a complete security audit; no guarantee of no bugs. Verify installed Excel version and XlsxWriter/Node versions; review current dependency advisories before deployment.

فارسی: بازکردن و محاسبه مجدد واقعی Excel، داده پرشده و موارد مرزی، ظاهر و چاپ، اعتبار نسخه هدف، اسناد رسمی غذا/مالی، بررسی امنیت مستقل هنوز نیازمند کنترل هستند. حل زمان‌بندی/MRP، اتصال زنده، نمودار انشعابی، انتخاب طرح AQL و SPC کامل، LIMS/QMS و سایر صورت‌های مالی کامل پیاده نشده‌اند. ظرفیت رزرو و دوره یک‌ساله محدودیت قالب هستند. آزمون ساختاری تضمین نبود باگ یا انطباق نیست.

## v2.0.0 extension / توسعه ممیزی
New controls: unique namespaced catalogue IDs, 20 departments/158 definitions, explicit aggregation and factor, missing/zero/sign/count rules, weighted rates, nonadditive refusal, reviewed evidence, conflicting thresholds, protected fixed keys, three language/calendar variants, native chart and structural checks. Run test_enterprise_math and test_build_enterprise plus all legacy regression tests and repository audit. Check actual CI result for commit; real Excel evaluation and visual inspection not performed by these tests. The enterprise layer accepts precomputed monthly components; it does not automate extraction or merge prior generators. Source review is representative, not exhaustive; IFDA/INSO/TTAC/Audit Organization documents unavailable. 
کنترل شناسه، فرهنگ، مخرج، تجمیع، شاهد، هدف و حد متعارض، حفاظت ترتیب و قالب‌ها؛ آزمون جدید و همه آزمون‌های پیشین. اعتبارسنجی محاسبه در Excel واقعی و منابع رسمی ایران همچنان باز است. ورود اجزای ماهانه، نه اتصال خودکار.
