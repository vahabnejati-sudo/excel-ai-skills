# Excel Professional Master Skill

[فارسی](README.fa.md) | English

An open, bilingual agent skill for professional Excel reporting, management dashboards, formula engineering, Persian (Solar Hijri/Jalali) and Gregorian calendar handling, production KPIs, and food-safety audit evidence. Version 1.1.0. It is a reusable instruction package with executable utilities, not an Excel add-in or a regulatory certification product.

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
