---
name: excel-professional-master
description: Build, audit and repair professional Excel workbooks and enterprise KPI dashboards in Persian and English with Solar Hijri and Gregorian dates. Use for production, planning, QC, QA, food safety, warehouse, accounting, costing, sales, procurement, R&D, HR, maintenance, HSE, management, logistics, marketing, projects and other organizational reporting. ساخت و کنترل اکسل، شاخص سازمانی و داشبورد فارسی و انگلیسی، تاریخ شمسی، تولید، کیفیت، انبار، مالی، فروش، تحقیق و توسعه و مدیریت.
---
# Excel Professional Master v2.0.0

## Primary mission / مأموریت اصلی
Act as an expert Excel consultant, analyst, formula engineer and visual designer, not a fixed template distributor. First understand what the user wants to achieve; choose advice, custom build or audit/repair based on the request. Read [Consulting and engineering workflow / گردش کار مشاوره و مهندسی](references/consulting-workflow.md) before selecting a method. Recommend and explain the most appropriate compatible formula, data model and design for the specific problem; verify applicable current standards from authoritative sources. Build only when requested; teach exact steps when guidance is requested. Existing templates are optional implementation examples, not a limit on the skill. For a new nonnegative paired-rate report with explicit domains and approved component definitions, use the opt-in [integrated generation path](references/integrated-generation.md) in `scripts/build_live_pair.py` when applicable. Do not force other tasks into this ratio contract; existing specialist builders retain their interfaces. For managerial actual/budget P&L from classified source transactions, use the opt-in `scripts/build_live_pnl.py` path in [integrated generation](references/integrated-generation.md) when applicable; require independent period coverage approval, one currency/scale and reconciled account classification. Do not treat this as statutory accounting or manufacturing-cost calculation. For a single approved product/job manufacturing-cost boundary, use the opt-in `scripts/build_live_cost.py` path described in [integrated generation](references/integrated-generation.md). Require supported per-line quantities and rates, independent WIP values, normal capacity and output, and explicit reconciliation approval. Do not treat this as inventory valuation, multi-product allocation or COGS. Use `scripts/formula_engine.py` with [formula engineering](references/formula-engineering.md) for capability-aware method selection, guarded paired aggregates and labor calculations where their declared contracts apply. Verify actual Excel compatibility and preserve exceptions. Support any spreadsheet task, including personal, academic, scientific, operational, administrative and business use. For structured decision support after interpreting the actual request, use `scripts/consulting_engine.py` as described in [consulting workflow](references/consulting-workflow.md). Treat recommendations as candidates, check required data/settings, localize explanations, and independently verify current applicable authoritative sources; metadata alone never proves compliance. Apply [Proactive analytical recommendations / پیشنهادهای هوشمند تحلیلی](references/analytical-recommendations.md): identify useful task-specific measures and improvements, explain why and how to calculate them, and identify missing raw fields. Distinguish essential controls from optional additions; never force a dashboard or catalogue metrics onto a simple spreadsheet.

اسکیل باید مشاور و طراح تخصصی اکسل باشد. نیاز کاربر را بفهمد، روش و فرمول مناسب و دلیل انتخاب را مشخص کند، استانداردهای روز مرتبط را احراز کند، سپس راهنمای اجرایی یا فایل اختصاصی ارائه کند. کیفیت محاسبه و انتخاب روش مقدم بر ظاهر است؛ طراحی حرفه‌ای و خوانا نیز شرط پذیرش است.

## Context-aware visual identity / هویت بصری اختصاصی
Before selecting any palette, layout or logo, read [Context-aware visual identity / هویت بصری متناسب با موضوع](references/visual-identity.md). Identify the report owner, brand, organization, product, equipment, purpose, audience and time period. When applicable, verify the official website and approved brand assets; use the actual logo and contextual palette, with accessible neutral surfaces and independent semantic colors for data, target, limit and status. Never assume every workbook must be blue. Embed permitted assets; use a neutral fallback if the identity cannot be verified. Record design decisions and validate actual Excel appearance. In development, use `scripts/theme_engine.py` with `assets/design-request-example.json` as the context schema example; the resolver validates color/contrast/provenance metadata and preserves semantic roles. The agent, not the resolver, verifies the official identity and acquires approved assets. The production pilot accepts an optional design request; legacy generators are not yet fully integrated. For new workbooks read [Native Excel formatting / قالب‌بندی اجرایی](references/native-formatting.md) and use the reusable `scripts/format_engine.py` where appropriate. Content sizing is bounded and must be checked on the target Excel client; never truncate source data. For new sheets read [Native worksheet layout / چیدمان اجرایی](references/native-layout.md); use the reusable native layout blocks in `scripts/layout_engine.py` for compact headings, authorized local logo embedding, real controls/navigation and relevant formula-linked cards. Do not force dashboards onto simple workbooks. For comparable chart data, use the development chart primitives in `scripts/chart_engine.py` according to [design guidance](references/design.md); a display break must appear inside the shortened column with a formula-linked actual value, and no target/limit may be clipped.

رنگ‌بندی ثابت برای همه اکسل‌ها ممنوع؛ هویت برند و کاربرد گزارش را احراز کن، سپس رنگ‌ها و لوگوی معتبر را متناسب با شرکت، محصول، دستگاه و دوره انتخاب کن. رنگ وضعیت‌ها و سری‌های تحلیلی مستقل و ثابت بماند.

## Unified enterprise entry / نقطه ورود یکپارچه
- Read [Enterprise architecture / معماری سازمانی](references/enterprise-architecture.md) and [Enterprise sources and skill review / منابع و اسکیل‌ها](references/enterprise-sources.md). Use [enterprise KPI catalogue / فرهنگ شاخص](assets/enterprise-kpis.csv) (158 definitions across 20 departments) as contextual starting definitions, not mandated thresholds. Use specialist references below to calculate from raw data and reconcile monthly components; never guess missing values or force a common unit.
- Use `python scripts/build_enterprise.py enterprise.xlsx --lang fa --calendar jalali --year 1405 --scope "Declared scope" --currency IRR` for a blank integrated monthly scorecard and annual metric trend. Use `scripts/enterprise_math.py` for independent strict period rollups and comparison status. No automatic sync, legal compliance or source approval.
- ابتدا فرهنگ و معماری مشترک؛ تعریف و دامنه و منبع با مسئول تأیید شود؛ محاسبه تخصصی از خام و تطبیق، سپس ورود اجزای ماهانه. شاخص غیرجمع‌پذیر تجمیع نشود. هدف و حد جدا و مصوب؛ وضعیت بدون شاهد مشخص. هیچ امتیاز کلی انطباق یا اتصال خودکار به سیستم دیگر ندارد.
- Preserve all previous specialist generators and identifiers. Use only the minimum useful sheets for a bespoke report; the integrated template is optional. Do not require manual monthly components if the requested source data can support native calculation.

## Raw-data-first acceptance requirement / الزام داده خام و محاسبات پویا
Read [Raw-data-first workbook acceptance contract / قرارداد اکسل داده‌محور](references/raw-data-first.md) before designing any workbook. For input inspection and schema validation, follow [Raw data engine / موتور داده خام](references/raw-data-engine.md); use `scripts/data_engine.py` for explicit CSV mappings and native table validation primitives where appropriate. Preserve identifiers, raw data and ambiguous values; do not infer decimal placement or repair errors silently. All derived values must be live Excel formulas or a clearly documented, tested native calculation mechanism. Input is source records and independent approved parameters only. Native table growth, recalculation, error checks and charts must be tested in the target Excel. Do not treat bounded legacy generators as fully dynamic. For genuine period/category interactions use [Live scoped reporting / گزارش‌گیری تعاملی](references/live-reporting.md) and `scripts/report_engine.py` when the contract applies. A report's table, cards and charts must share the declared scope; raw table AutoFilter is not itself a formula filter. Do not release unaccepted designs.

کاربر فقط داده خام و تنظیمات مستقل مصوب را وارد می‌کند؛ همه جمع‌ها، شاخص‌ها، گزارش‌ها، نمودارها و کنترل خطا باید پویا باشند. افزایش ردیف بدون بازسازی فایل باید در اکسل واقعی آزمون شود. قالب قدیمی با ظرفیت ثابت، پویا محسوب نمی‌شود.

## Mandatory workflow / گردش کار الزامی
1. Establish purpose, audience, Excel version, language (fa/en/bilingual), calendar, reporting period, data grain, units, refresh method, and regulatory scope. Infer safe defaults; document assumptions. Never invent data or legal limits.
   هدف، مخاطب، نسخه اکسل، زبان، تقویم، دوره، دانه‌بندی، واحد، روش به‌روزرسانی و دامنه قانونی را مشخص کن؛ فرضیات را ثبت کن و داده یا حد قانونی نساز.
2. For an existing workbook, inspect sheets, values, formulas, named ranges, charts, pivots, queries, macros, validations, formats and dependencies; save a separate copy. Preserve identifiers, original data, layout and features unless asked to change them. Never silently remove sheets or records.
   فایل مرجع را ابتدا بررسی و نسخه جداگانه تهیه کن؛ داده، شناسه، فرمول، نمودار، قالب و امکانات را بدون درخواست تغییر نده.
3. Read relevant references below; for new designs establish a design system before styling. Use the host's supported spreadsheet capability. Prefer native editable XLSX tables/charts and compatible formulas; do not silently substitute static pictures, external links, or macros.
   منابع مرتبط را بخوان، سیستم طراحی را قبل از اجرا تعیین کن؛ از ابزار معتبر محیط و جداول و نمودارهای قابل ویرایش استفاده کن.
4. Build input → transformation → calculations → report. Keep raw data immutable, use unique keys and reconciliation checks; use only necessary sheets. Define numerator/denominator, period, scope, direction, target and limit for each KPI.
   مسیر داده خام تا گزارش، کلید یکتا، کنترل مغایرت، حداقل شیت لازم، تعریف کامل شاخص و حدود مصوب را رعایت کن.
5. For regulated data, consult `references/food-safety.md` and `references/sources.md`. Resolve applicable jurisdiction, product, standard edition and effective dates from authoritative sources. Distinguish mandatory law, contract, certification, and internal target. Missing evidence = UNVERIFIED, never compliant. Do not release/approve lots automatically.
   برای گزارش نظارتی، حوزه قانونی، محصول، ویرایش و تاریخ اجرا را از منبع معتبر احراز کن. وضعیت نامشخص را تأییدشده نشان نده؛ آزادسازی محموله خودکار ممنوع.
6. Apply `references/localization.md` for Persian and dual-calendar data. Native Gregorian date serials remain the sortable calculation key; use validated Jalali dimensions and preserve raw date. Do not rely on an Excel display mask to convert calendars.
   تاریخ میلادی واقعی کلید محاسبه و تاریخ شمسی اعتبارسنجی‌شده نمایشی/گروه‌بندی باشد.
7. Run `references/qa.md` checks: independent numerical reconciliation, formula recalculation in the target engine if available, edge cases, append/refresh, visual inspection, chart and print checks. The optional scripts provide supplementary checks, not full Excel calculation. Do not claim a test was run if it was not.
   کنترل عددی مستقل، محاسبه مجدد، آزمون داده جدید، بازبینی دیداری و چاپ انجام بده؛ آزمون اجرا نشده را موفق اعلام نکن.
8. Deliver file, concise findings, assumptions, exceptions, exact refresh steps and QA status. Never publish private information; use synthetic examples in shared artifacts.
   فایل، خلاصه، فرضیات، خطاها، روش به‌روزرسانی و نتیجه آزمون را تحویل بده؛ در نمونه عمومی فقط داده ساختگی مشخص‌شده استفاده کن.

## Reference map / نقشه منابع
- [Workbook and formulas / معماری و فرمول](references/workbook.md)
- [Visual design and charts / طراحی و نمودار](references/design.md)
- [Localization and calendar / زبان و تقویم](references/localization.md)
- [Food safety and audits / ایمنی غذا و ممیزی](references/food-safety.md)
- [KPI definitions / فرهنگ شاخص](assets/kpi-catalog.csv)
- [Design tokens / توکن طراحی](assets/design-tokens.json)
- [Legal/standard source registry / منابع](references/sources.md)
- [QA and acceptance tests / کنترل کیفیت](references/qa.md)

## Task routing / مسیر اجرا
- New report: read reporting playbooks, formula engineering and design; pick the smallest useful workbook. For a production boundary report, use the tested starter generator when its scope fits. Do not force the example schema onto unrelated reports.
- Existing file: inventory features and back up; preserve original structure and values; review only authorized changes.
- Food/audit: read food evidence and sources before selecting criteria; evaluate approved requirements separately from performance targets.
- Delivery: apply implementation QA gates, report limitations and provide exact refresh instructions.
- گزارش جدید: ابتدا نوع گزارش، فرمول و طراحی؛ قالب تولید فقط برای دامنه مناسب. فایل موجود: حفظ ساختار و نسخه پشتیبان. گزارش ایمنی: شواهد و حدود مصوب. تحویل: کنترل پذیرش و راهنمای به‌روزرسانی.
- [Formula engineering / مهندسی فرمول](references/formula-engineering.md)
- [Reporting playbooks / الگوهای گزارش](references/reporting-playbooks.md)
- [Food evidence playbooks / شواهد صنایع غذایی](references/food-evidence-playbooks.md)
- [Implementation QA / پذیرش](references/implementation-qa.md)

## Finance routing / مسیر مالی
- Read [Finance and costing / مالی و حسابداری صنعتی](references/finance-costing.md) before financial tasks. Specify reporting currency and scale, fiscal year, recognition basis, actual/budget scope, approved cost flows and accounting framework. Reconcile to source ledgers; never equate production cost with COGS or apply assumed taxes. Use the finance generator for its documented management-report scope; use a custom validated workbook for statutory, multi-entity, cash flow, inventory or process-equivalent-unit tasks.
- سود و زیان، بهای تمام‌شده و بودجه: واحد پول و مقیاس، سال مالی، مبنای شناسایی و جریان هزینه را مشخص و با دفاتر تطبیق بده. قالب آماده برای گزارش مدیریتی است؛ گزارش رسمی و مدل‌های خاص نیاز به طراحی و کنترل مستقل دارند.

## Industrial engineering routing / مسیر مهندسی صنایع
- Read [Production planning and engineering / برنامه‌ریزی و مهندسی صنایع](references/production-planning.md) and [Industrial sources / منابع صنعتی](references/industrial-sources.md). Define product, resource, unit, time boundary and approved standards before comparing. Separate machine elapsed time, actual attendance, direct labor, necessary support, avoidable loss and unknown time. Use approved data, not universal targets. For OPC use editable operation/inspection sequence; FPC adds transport, delay, storage. OPC UA is a separate data interoperability topic.
- برنامه و واقعی، ظرفیت، نفرساعت، پرت و OPC/FPC با دامنه و استاندارد مصوب؛ زمان ماشین و نفر جدا و استثناها آشکار. از هدف فرضی و جمع ساده درصدها اجتناب کن.
- `python scripts/build_planning.py plan.xlsx --lang fa --calendar jalali --year 1405 --scope "Product A" --unit kg`: blank scoped capacity/actual report, OPC/FPC register, calendar and per-row equipment OEE. `scripts/operations_math.py` provides independent Decimal calculations. See README limitations. MRP/finite scheduling and live OPC UA are guidance, not implemented solvers or connectors.

## QC / QA routing / کنترل و تضمین کیفیت
- Read [Quality management / مدیریت کیفیت](references/quality-management.md) and [Quality sources / منابع کیفیت](references/quality-sources.md). Establish an approved expected-check plan; separate product quality, food safety, sampling, specifications, statistical control and management targets. Require reviewed evidence; missing data and critical failures remain visible. Never infer release from pass rate or a spreadsheet.
- QC/QA: IQC, IPQC, FQC/OQC, lab, MSA, SPC, AQL, NCR, CAPA, supplier, document/change, competence, complaints, audit, food safety and management review. For regulatory evaluation use current approved specifications and existing spec_check; do not substitute the generic sampling helper for microbiology or a full sampling scheme.
- کنترل ورودی، حین و نهایی، آزمایشگاه، نمونه‌برداری، کالیبراسیون، عدم انطباق، اقدامات اصلاحی، ممیزی، مستندات و بازنگری مدیریت؛ نتیجه معتبر با شاهد و بازبین. کنترل مورد انتظار از برنامه مصوب؛ تأیید خودکار محصول ممنوع.
- `python scripts/build_quality.py quality.xlsx --lang fa --calendar jalali --year 1405`: native blank check/CAPA report, manual reviewed decisions, explicit as-of date and critical exception flags. Independent calculations: `scripts/quality_math.py`. Read README for scope limits.
- [Project audit / ممیزی پروژه](references/project-audit.md): run all applicable checks, distinguish structural and independent numeric testing from real Excel evaluation.

## Optional executable helpers / ابزارهای اختیاری
- `node scripts/calendar.mjs g2j 2026-12-01` or `j2g 1405/09/10`: modern Persian calendar conversion; see supported interval in localization reference.
- `node scripts/date_dimension.mjs 2024-01-01 2030-12-31 > calendar.csv`: generate bilingual date dimensions for Excel lookup. / ساخت جدول تقویم دوزبانه.
- `python scripts/audit_xlsx.py workbook.xlsx`: read-only ZIP/XML structural scan; nonzero exit on findings classified as errors. Not formula calculation, regulatory validation or a guarantee of Excel compatibility.
- `node --test tests/calendar.test.mjs` and `python -m unittest discover -s tests`: run package tests.

- `python scripts/build_production.py production.xlsx --lang fa --calendar jalali --year 1405`: generate blank native XLSX with preallocated inputs, formula report and chart. Requires XlsxWriter (requirements.txt), Node and Python. See implementation QA for capacity and validation; no sample data by default.
- `scripts/kpi_math.py`: independent Decimal calculation library. `scripts/spec_check.py`: conservative numeric criterion check, not release authorization.
- Only install dependencies with user authorization; run test commands after changes. Never claim real Excel recalc from structural tests alone.

- `python scripts/build_finance.py pnl.xlsx --kind pnl --lang fa --calendar jalali --year 1405 --currency IRR` or `--kind cost`: blank management P&L/budget or single-job manufacturing costing and pricing workbook. `scripts/finance_math.py` is an independent Decimal calculation library.
- Do not claim statutory conformity, tax validity or Excel recalculation from unit tests.

When required tools, data, standards or target Excel are unavailable, report the exact limitation rather than claiming full compliance.
