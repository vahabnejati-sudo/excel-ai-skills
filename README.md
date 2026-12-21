# Excel AI Skills

![Excel AI Skills — Enterprise Edition](assets/branding/social-preview.svg)

[![Release](https://img.shields.io/github/v/release/vahabnejati-sudo/excel-ai-skills?display_name=tag&color=207D66)](https://github.com/vahabnejati-sudo/excel-ai-skills/releases/latest)
[![Skill checks](https://github.com/vahabnejati-sudo/excel-ai-skills/actions/workflows/test.yml/badge.svg?branch=main)](https://github.com/vahabnejati-sudo/excel-ai-skills/actions/workflows/test.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-207D66.svg)](LICENSE)
[![KPI definitions](https://img.shields.io/badge/KPIs-158-17365D)](assets/enterprise-kpis.csv)
[![Languages](https://img.shields.io/badge/Languages-FA%20%7C%20EN-17365D)](README.fa.md)

**AI agent skill for Excel automation, KPI dashboards, business analytics and reporting.** From raw operational data to editable Excel workbooks, with explicit formulas, validation and evidence controls.

[فارسی](README.fa.md) · [Install](INSTALL.md) · [Download v2.0.0](https://github.com/vahabnejati-sudo/excel-ai-skills/releases/tag/v2.0.0) · [KPI dictionary](assets/enterprise-kpis.csv) · [Report an issue](https://github.com/vahabnejati-sudo/excel-ai-skills/issues/new/choose)

### Why use Excel AI Skills?

- **158 KPI definitions across 20 departments**: production, planning, QC/QA, warehouse, finance, sales, R&D, HR, maintenance, HSE and more.
- **Native editable XLSX:** formula-driven reports, input tables, charts, Persian RTL and Jalali/Gregorian calendars.
- **Transparent calculations:** weighted ratios, evidence gates, independent targets and limits, separate missing and zero values.
- **Specialist templates:** enterprise scorecard, production, planning and OEE, quality/CAPA, P&L and manufacturing cost.

![Illustrative scorecard and separate actual, target, limit trend](assets/branding/dashboard-preview.svg)

*Illustrative design, synthetic data — not an Excel screenshot. Release assets contain native blank workbooks.*

Use the [industrial workflows guide](references/industrial-workflows.md) for step-by-step guidance, data analysis, tailored workbook construction, and repair across departments.

## Get started

| Need | Download or guide |
|---|---|
| Install the agent skill | [Step-by-step installation](INSTALL.md) |
| Ready-to-use templates | [Release v2.0.0](https://github.com/vahabnejati-sudo/excel-ai-skills/releases/tag/v2.0.0) |
| KPI catalogue | [158 definitions](assets/enterprise-kpis.csv) |
| Regulatory and engineering sources | [Source review](references/enterprise-sources.md) |
| Contribute | [Contribution guide](CONTRIBUTING.md) |
| Report a vulnerability | [Security policy](SECURITY.md) |

Try asking your agent: **"Use the excel-professional-master skill to build a Persian production dashboard with waste, effective labor hours and separate approved target/limit lines."**

The repository is named `excel-ai-skills`; the stable internal skill ID remains `excel-professional-master` for compatibility. This is not an Excel add-in, live ERP integration, or an automated certification/release system. Official product limits require approval; Excel recalculation and visual review are still required.

---

## Technical guide

An open, bilingual agent skill for professional Excel reporting, management dashboards, formula engineering, Persian (Solar Hijri/Jalali) and Gregorian calendar handling, production KPIs, food-safety audit evidence, financial reporting and manufacturing cost accounting. Version 2.0.0. It is a reusable instruction package with executable utilities, not an Excel add-in or a regulatory certification product.

## Install and use
For Codex, copy this whole folder (not just SKILL.md) to `.agents/skills/excel-professional-master/` within a project or `~/.agents/skills/excel-professional-master/` for user-wide use. On Windows the user directory is `%USERPROFILE%\.agents\skills\excel-professional-master`. Check current client skill-loading rules. For other Agent Skills-compatible clients, use that client's skill directory or import mechanism. See [OpenAI documentation](https://developers.openai.com/plugins/build/skills). No network dependency is required for the instruction files; regulatory verification requires current sources. Node 20+ with full ICU and Python 3.10+ are optional for the helpers. Do not install dependencies automatically on behalf of users.

Example requests:
- Create an English or Persian management dashboard with monthly and quarterly trends, dynamic input tables, weighted production KPIs, targets and exception flags.
- Audit my existing XLSX, preserve its layout and formulas, repair verified issues, and report changes.
- Build a food safety evidence workbook with approved product-specific specifications, HACCP monitoring, traceability, CAPA and audit status. Do not invent limits.

## Contents
`SKILL.md` is the entry point; `references/` contains bilingual engineering, design, localization, food safety, sources and QA; `assets/` contains editable design tokens, KPI and blank evidence registers; `scripts/` provides a read-only XLSX structural scanner and date conversion; `tests/` and GitHub Actions cover utilities.

```sh
node scripts/calendar.mjs g2j 2026-12-01
node scripts/calendar.mjs j2g 1405/09/10
python scripts/audit_xlsx.py workbook.xlsx
node --test tests/calendar.test.mjs
python -m unittest discover -s tests
```

Dates: helper covers Gregorian years 1900–2100 with ICU Persian calendar. Verify legally relevant dates against official calendar. Scanner is not a spreadsheet recalculation engine. Actual Excel opening, rendering, and refresh tests are required for each generated workbook. No legal thresholds are bundled. Official IFDA/TTAC documents were not accessible during baseline review; verify applicable approved requirements before use. Standards and scheme versions change; see the source registry. TÜV refers to certification bodies, not a single standard. No confidential production data or proprietary fonts included.

Design inspiration: UI UX Pro Max (MIT), linked in references. This project's original content is distributed under the MIT license; see LICENSE. Contributions should include bilingual updates, tests for behavior changes, primary source links, and no copyrighted standards text or private data.


## Executable production starter (v1.1.0)
Install optional builder dependency in a user-approved Python environment:
```sh
python -m pip install -r requirements.txt
python scripts/build_production.py production-fa.xlsx --lang fa --calendar jalali --year 1405
python scripts/build_production.py production-en.xlsx --lang en --calendar gregorian --year 2026
python scripts/build_production.py production-dual.xlsx --lang bilingual --calendar jalali --year 1405 --capacity 2000
```
The blank template has a native input table, validation, formula-driven annual/month/quarter selection, weighted KPI summary, editable target chart and date dimension. Enter only input cells; use exact date text from Calendar. Period codes: 0 annual, 1–12 monthly, 13–16 quarterly. Capacity is reserved; rebuild and copy inputs for expansion. Do not overwrite formulas. Target is optional and internal only. No auto-release. Excel opening/recalculation and visual QA remain required. See [acceptance protocol](references/implementation-qa.md).

## Financial workbooks (v1.2.0)
```sh
python scripts/build_finance.py pnl.xlsx --kind pnl --lang en --calendar gregorian --year 2026 --currency USD
python scripts/build_finance.py cost.xlsx --kind cost --lang fa --calendar jalali --year 1405 --currency IRR
```
Choose the actual currency and scale explicitly (e.g. million IRR). Both templates are blank and support fa/en/bilingual independently of calendar choice. P&L uses exactly 12 actual and 12 budget monthly input rows; fill all ten amounts, including explicit zero. Do not sort, move or change the month/scenario keys; protection prevents accidental changes, not unauthorized access. Selected periods require complete months; the native chart displays the full annual monthly series. Cost is a single product/job or reconciled process boundary, with approved cost allocations supplied by the user. Optional COGS, target gross-margin pricing, contribution, break-even and material variance are calculated independently. No automatic link from COGM into P&L. Review [financial guidance](references/finance-costing.md) for cash flow, balance sheet, inventory, budget and standard costing. These are management templates, not a general ledger or statutory report. Actual Excel recalculation and visual QA remain required.

## Production planning and industrial engineering (v1.3.0)
```sh
python scripts/build_planning.py plan.xlsx --lang en --calendar gregorian --year 2026 --scope "Product A" --unit kg
python scripts/build_planning.py plan-fa.xlsx --lang fa --calendar jalali --year 1405 --scope "Product A" --unit kg
```
Blank five-sheet workbook: Report, Plan, OPC_FPC, Calendar, Equipment. Define one homogeneous output scope/unit; one unique resource allocation per row; no overlapping capacity or attendance; standard direct labor excludes separately entered setup. Plan and actual input blocks independent; matched completeness gates attainment. Time categories must reconcile to attendance within 0.000001 person-min. External mass and waste are kg; reconcile inventory and other flows with production template separately. Enter explicit zeros, canonical date text from Calendar (Persian/Arabic digits accepted), and do not overwrite formulas. Capacity defaults to 500 reserved input rows (1–10000); OPC and equipment capped at 500 rows. Rebuild to increase capacity; no automatic append guarantee. OPC/FPC is an editable register with symbol formulas, not a generated branching diagram. Equipment calculates row-level OEE, no cross-row average. Full finite scheduling, MRP and live OPC UA not implemented. See [industrial engineering](references/production-planning.md) and [sources](references/industrial-sources.md). Verify Excel calculation and visual layout before use.

## QC and QA (v1.4.0)
```sh
python scripts/build_quality.py quality-fa.xlsx --lang fa --calendar jalali --year 1405
python scripts/build_quality.py quality-en.xlsx --lang en --calendar gregorian --year 2026
python scripts/audit_project.py
```
Blank quality workbook: Report, Checks, CAPA, Calendar; 500 reserved rows each by default (1–2000). First enter every expected check from the approved plan, including critical Y/N, due date, lot, stage and specification revision. Enter reviewed PASS/FAIL only with evidence ID and authorized reviewer; missing evaluation is UNVERIFIED. All entered valid expected rows are counted irrespective of due date; incomplete or missing expected plan rows cannot be detected automatically. CAPA requested CLOSED requires cause, action, effectiveness evidence, approver and closure date on/before explicit as-of date. Dates must fall in the selected year; use a custom register for cross-year cases. No auto-release. Codes remain stable in all languages. Sheet protection only prevents accidental edits. Separate CSV registers and guidance cover broader QMS; AQL, capability, I-MR and DPMO are independent Python helpers with approved inputs, not integrated live control charts or AQL table lookup. See [quality guidance](references/quality-management.md), [source registry](references/quality-sources.md), [audit](references/project-audit.md). Verify in target Excel; no bug-free or certification guarantee.

## Unified enterprise layer (v2.0.0)
```sh
python -m pip install -r requirements.txt
python scripts/build_enterprise.py enterprise-fa.xlsx --lang fa --calendar jalali --year 1405 --scope "My site" --currency IRR
python scripts/build_enterprise.py enterprise-en.xlsx --lang en --calendar gregorian --year 2026 --scope "My site" --currency USD
```
One catalogue: 158 contextual KPI definitions in 20 departments; one common monthly component contract; one monthly scorecard with department filters and selected-metric annual trend. Five sheets (Scorecard, Trend, Inputs, Catalog, Calendar). Fixed 12 rows per metric; protected IDs/month order, blue inputs only. No raw ERP import or automatic link from specialist builders: map and reconcile reviewed monthly components. Enter explicit zero, evidence ID and Y; ratios need positive denominators, nonadditive monthly values must be calculated by the specialist. Enter percentage values as fractions. Targets/limits optional, supported directional comparisons only, same unit and evidence, no legal certification. Chart shows comparison lines where actual and approved thresholds are valid; percent axis values are fractions. Multi-month rollup is available via independent Python helper for complete additive/ratio periods; not in the scorecard. No averaging snapshots. Scope, currency and scale mandatory. See [architecture](references/enterprise-architecture.md), [sources and skill review](references/enterprise-sources.md). Real Excel recalc/render and official Iranian product/accounting documents remain required.
