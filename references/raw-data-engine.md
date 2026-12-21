# P03 — Raw data engine / موتور داده خام

Read the [raw-data-first contract](raw-data-first.md) before selecting the import method. The development module `scripts/data_engine.py` provides read-only preflight for CSV or an explicitly selected XLSX rectangle and a reusable native Excel status formula. Import uses explicit field mappings and leaves refresh, repairs and Excel calculation to their own workflows.

## Input inspection
Inspect the actual workbook and data grain with the host spreadsheet tool; identify headers, merged ranges, units, source positions, identifiers, formulas and original date types. Do not infer meaning just from values. Propose field mappings and verify material ambiguities. In particular, keep leading zeros and case in identifiers; a leading zero in numeric text does not justify inventing a decimal point. Preserve all unmapped columns, blank/ragged records and raw values. Distinguish a CSV record ordinal from a physical line number. A CSV read preserves field text, not original quoting or byte representation; retain the original file for audit.

## Explicit schema
Use fields with name, source, kind and required flag, and a key list specifying the identifier fields. Supported kinds: identifier, text, number, integer, percent, gregorian, jalali. Numeric fields may declare decimal separator, thousands separator, minimum/maximum and a positive conversion factor with an explicit output unit; bounds apply after conversion. Percent inputs must declare fraction (0.025), points (2.5) or marked (2.5%). Never infer percentage convention, unit conversions, ambiguous number separators or a missing decimal. Bounds are user-approved validation rules, not universal legal limits.

Gregorian dates use explicit year/month/day; Jalali text requires the verified calendar dimension from the existing calendar tool. Missing lookup coverage is an issue, not a guessed date. Numeric conversion uses Python Decimal for preflight, not arbitrary precision within Excel. Do not claim Excel can preserve more than its native numeric precision; keep long identifiers as text.

Example schema (synthetic headers):

    {"key":["id"],"fields":[
      {"name":"id","source":"Code","kind":"identifier","required":true},
      {"name":"mass","source":"Weight g","kind":"number","required":true,"factor":"0.001","unit":"kg","minimum":"0"},
      {"name":"date","source":"Date","kind":"jalali","required":true}
    ]}

Run locally:

    node scripts/date_dimension.mjs 2026-03-21 2027-03-20 > calendar.csv
    python scripts/data_engine.py input.csv schema.json --calendar calendar.csv

The JSON report retains raw rows and normalized candidates, issues, unmapped headers, source/valid/invalid/blank counts and duplicate-key groups. Every repeated complete key is flagged, not just later records. Keys are exact, case-sensitive strings. Do not silently choose a winning record. JSON numeric candidates are decimal strings to preserve precision; they are not a replacement for native numeric cells. The current implementation flags bad data, but does not automate approved repairs or assign a financial or quality decision. Do not upload private source data or reports to a public repository.

## Read-only XLSX preflight

    python scripts/data_engine.py inspection.xlsx schema.json --sheet "بازرسی محموله" --range A4:F84

Use the exact sheet name and top-left to bottom-right A1 rectangle. The first selected row must contain unique text headers. Choose the last data row explicitly. The report preserves internal and trailing blank rows within that boundary and uses worksheet row numbers. Select a rectangle without merged cells or array/data-table formula ranges. This reader supports standard XLSX and checks at most 250,000 selected cells per invocation. Unselected rows and columns remain in the original workbook.

Text identifiers and native numeric tokens retain their source types. A numeric cell with a display mask such as `000` is invalid for a text identifier. Native numbers use the stored decimal value, and text uses the declared decimal and grouping conventions. Specify the correct percent convention for the stored value. Numeric date serials require an explicit date conversion workflow. The reported date system and style index document provenance. ISO date cells or date text still have to pass the mapped date rules.

Per-cell metadata records the source address, cell type, stored token, and style index when present. Formula cells retain the formula and cache metadata and trigger `SOURCE_FORMULA` when mapped. Cached formula results are omitted from normalization. Mapped Excel error cells trigger `SOURCE_ERROR`. The reader includes hidden and filtered rows inside the explicit range. It leaves the workbook untouched and does not execute formulas, refresh queries, or follow external relationships.

فارسی: نام شیت و محدوده را صریح مشخص کنید. سطر اولِ محدوده عنوان ستون‌هاست. گزارش، شماره سطر و نشانی سلول را حفظ می‌کند. مقدار ذخیره‌شدهٔ فرمول برای تحلیل داده خام استفاده نمی‌شود و هیچ تغییری در فایل منبع ایجاد نمی‌شود.

## Native Excel checks
`native_checks(table, fields, keys, valid=..., invalid=...)` constructs a formula suitable for a native table calculated column. It checks required text, identifiers, native numeric/integer values and Gregorian serial dates in the 1900 date system, plus case-sensitive composite duplicates using SUMPRODUCT and EXACT. Blank rows are not counted as errors. Optional blanks are allowed. It does not implement text-number conversion, Jalali conversion, all business-specific bounds, or detailed per-row issue explanations inside Excel; callers add the appropriate formulas and validated calendar lookups. Native identifiers reject Excel TRIM changes; offline input rejects leading/trailing or repeated ASCII spaces. Audit the differences for other Unicode whitespace. SUMPRODUCT over the full key columns may be expensive on large data sets; benchmark and choose a different tested method when needed. Native status is a technical input-quality flag, not product release or compliance.

Place checks in native calculated columns, and summary COUNTIF/SUMIFS or other justified formulas referencing the full table. Keep raw cells untouched; actual append/edit/delete/paste and formula propagation require target Excel tests. The existing production pilot continues using its current formulas until a deliberate P07 migration; no generator is silently changed.

Tests:

    python -m unittest discover -s tests -p test_data_engine.py -v

فارسی: ابتدا دانه‌بندی و ارتباط داده‌ها، نوع ستون، واحد، تقویم و کلید یکتا مشخص شود. متن خام و صفر ابتدایی کد کالا محفوظ است. اعداد فارسی و عربی در ستون عددی طبق قرارداد مشخص تبدیل می‌شوند، اما اصلاح حدسی وزن یا تاریخ ممنوع است. درصد، واحد و حد باید صریح باشند. مغایرت، داده مفقود، تکرار و ردیف ناقص به‌جای حذف ثبت می‌شوند. پیش‌بررسی CSV و محدودهٔ مشخص XLSX در دسترس است. اتصال همهٔ مولدها و بررسی در Excel واقعی باقی مانده است.
