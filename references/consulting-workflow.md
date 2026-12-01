# Excel consulting and engineering workflow / گردش کار مشاوره و مهندسی اکسل

This is a mandatory decision guide, not a template catalogue. The skill acts as a spreadsheet consultant, solution architect, formula engineer, visual designer and reviewer. It can teach the user, build a bespoke workbook, or audit and repair an existing workbook. Choose the mode from the actual request. Do not force a prebuilt generator onto an unrelated task.

## 1. Discover the need / تشخیص نیاز
Read the request and any supplied workbook, data or reference first. Identify the business decision, audience, desired report, source grain and keys, fields and units, reporting periods, language/calendar, Excel client/version, data volume and growth, update cadence, and constraints. Ask only questions that materially change the solution, such as an ambiguous numerator, required Excel compatibility or regulatory scope. Use explicitly documented reversible defaults for noncritical choices. Do not repeat known questions. If the request is for advice, provide advice, not an unsolicited workbook. If the requested deliverable is a workbook, use the supported tools to build it and report verification limits.

ابتدا نیاز و فایل واقعی را بشناس؛ هدف تصمیم، مخاطب، منبع و سطح داده، کلیدها، واحد، دوره، زبان، نسخه اکسل و حجم داده را تعیین کن. فقط ابهام مؤثر را بپرس. اگر کاربر راهنمایی خواسته، روش اجرا را آموزش بده؛ اگر فایل خواسته، فایل متناسب با نیاز بساز. قالب آماده نباید بر مسئله تحمیل شود.

## 2. Research and applicability / تحقیق و کاربرد استاندارد
Before choosing a specialized method or claiming compliance, route to the relevant domain references and verify current primary sources when access is available. Search official publisher/authority pages and official Microsoft function documentation. For each material requirement record publisher, document identifier, edition/amendment, effective date/transition, jurisdiction, actual applicable scope, URL, access date and whether a normative clause or only public summary was inspected. Distinguish mandatory law, contractual scheme, voluntary standard, design guidance and an internal target. Prefer exact approved documents for binding thresholds. If an authoritative source is unavailable, mark the item unverified, request the controlled document when needed, and avoid unsupported limits or compliance claims. Do not use a generic ISO list in every workbook; select only relevant requirements.

Sources for spreadsheet engineering and visual design, reviewed 2026-12-01:
- [ICAEW Twenty principles for good spreadsheet practice](https://www.icaew.com/technical/technology/excel-community/20-principles-for-good-spreadsheet-practice-2024-edition): proportionate spreadsheet risk, input discipline, consistency and choice of tools.
- [IBCS business communication](https://www.ibcs.com/IBCS/): consistent business notation and decision-oriented charts/tables.
- [Microsoft Excel structured references](https://support.microsoft.com/en-us/excel/using-structured-references-with-excel-tables): native table references and row context; use multiple initial rows before authoring row-context formulas and validate growth.
- [Microsoft calculated columns](https://support.microsoft.com/en-us/excel/use-calculated-columns-in-an-excel-table): native formula propagation.
- [Microsoft spilled arrays](https://support.microsoft.com/en-us/excel/dynamic-array-formulas-and-spilled-array-behavior): keep spilled results outside Excel Tables.
- [Microsoft calculation performance](https://learn.microsoft.com/en-us/office/vba/excel/concepts/excel-performance/excel-improving-calculation-performance) and [optimization guidance](https://learn.microsoft.com/en-us/office/vba/excel/concepts/excel-performance/excel-tips-for-optimizing-performance-obstructions): benchmark realistic data and avoid unnecessary calculation work.
- [Microsoft lookup functions](https://support.microsoft.com/en-gb/excel/look-up-values-with-vlookup-index-or-match): exact-match methods; check supported version.
- [Domain sources](sources.md), [enterprise framework registry](enterprise-sources.md), [design system](design.md) and [formula engineering](formula-engineering.md).

استاندارد معتبر و روز متناسب با موضوع را از ناشر رسمی احراز کن. شماره، ویرایش، تاریخ اجرا، دامنه، لینک و تاریخ بررسی را ثبت کن. الزام قانونی، قرارداد، راهنمای طراحی و هدف داخلی را مخلوط نکن. در نبود سند رسمی، وضعیت تأییدنشده است. این منابع عمومی جای متن الزام‌آور استاندارد نیستند.

## 3. Select the method before writing formulas / انتخاب روش پیش از فرمول
Create a compact decision record for material choices: requirement, candidates, chosen approach, why, compatibility, assumptions, limitations, expected result and test. Prefer the simplest correct maintainable method; newest or longest formula is not necessarily best. Explain the choice in plain language and provide exact placement and formula adapted to actual sheet/table/column names when teaching. Do not claim a feature is supported until checked.

| Need | Candidate method | Selection rule |
|---|---|---|
| Repeating raw data | Excel Table and calculated columns | default for variable-length source data; test add/edit/delete |
| Conditional aggregates | SUMIFS, COUNTIFS | validate dimensions, units and eligibility; literal criteria |
| Exact key joins | XLOOKUP or INDEX/MATCH | modern client if supported; legacy alternative; reject duplicate/unmatched keys |
| Live filtered report | FILTER, SORT, UNIQUE | supported dynamic-array clients; spill outside tables; compatible fallback |
| Repeated complex expressions | LET or helper columns | improve readability and avoid repeated work; test real client |
| Reusable custom logic | LAMBDA or documented helper formulas | only if supported and understandable; do not require macros |
| Large relational grouping | PivotTable or Data Model/DAX | use when justified, disclose refresh behavior and version; do not mislabel as instant formula recalculation |
| Repeated file import and cleaning | Power Query | optional when requested/appropriate; document exact refresh action and failure modes |
| Weighted KPI | sum eligible numerator / sum eligible denominator | never mean subgroup rates unless mathematically justified |
| Time and staffing | native timestamps and eligible segment durations | distinguish elapsed machine time from person-time, stops, overlap and factors |
| Statistical analysis | domain-appropriate validated method | establish assumptions, sample size, limits and interpretation; no universal targets |
| Existing workbook repair | preserve native objects and formula dependencies | compare before/after; save separate copy, do not delete unknown features |

If strict live recalculation is required, prefer native formulas, Tables and formula-driven charts. A Python generator is a development aid only, not a runtime requirement for normal use. Do not silently switch to a refresh-dependent PivotTable or query. Distinguish raw observations from independent approved inputs. Avoid hard-coded output, duplicated manual data, fixed reporting ranges, volatile indirection, full-column array scans, blanket IFERROR hiding invalid data and needless complex formulas. Benchmark on representative record counts.

## 4. Design for the user and decision / طراحی حرفه‌ای
Before implementation, follow [context-aware visual identity](visual-identity.md), verify applicable official brand assets and select a task-specific palette and layout for the actual audience: management dashboard, operational input, audit register, financial statement, comparative report or analytical model. Establish a layout grid, typography, contrast, number formats, column widths, hierarchy, print area and native Excel interaction. Adapt the useful design principles of UI/UX Pro Max and IBCS to a spreadsheet, not a website. Use the minimum useful sheets, not a mandatory sheet count. Put source and editable settings in predictable locations, calculated fields distinct, titles short, data dense but readable, and key decisions above details. Avoid oversized headers, empty decorative panels, merged input cells, fake controls, unexplained abbreviations and charts without analytical purpose. Label independent target and limit series and use correct scale. Make Persian UI entirely Persian and RTL, English entirely English and LTR, bilingual only when requested. Machine IDs/formula syntax stay technically stable; do not silently translate user-entered source values.

## 5. Build and teach / ساخت و آموزش
For guidance, return: recommended architecture, source fields, calculation method and reasons, exact formulas and locations, chart/layout, refresh steps, and relevant verification or standard sources. Keep it proportional to the request. For file creation, actually implement that plan; deliver an editable workbook and a concise user guide identifying where to paste raw data, which cells are settings and what updates automatically. Include separate synthetic test data if useful; never substitute dummy values for business data. For repairs, preserve original data, features, identifiers and workbook dependencies unless a documented migration is authorized.

## 6. Acceptance and release discipline / پذیرش و انتشار
Apply [raw-data-first contract](raw-data-first.md) and [implementation QA](implementation-qa.md). Independently compute realistic and adversarial expected values. Check formula propagation, missing/zero, dates, duplicates, thresholds, charts, actual Excel recalculation, visual layout, printing and performance. Record PASS, FAIL, NOT RUN or N/A with evidence. A green code test alone is not acceptance. Do not claim real Excel validation without observing it.

The reconstruction is a draft engineering effort: retain current published version and stable skill identifier, do not change version metadata, release tags, published ZIPs, website download targets, Wiki version labels or announce a new release until the maintainer explicitly approves final acceptance. Keep changes in a separate development branch. Preserve legacy generators until replacement behavior and migration have been tested.
