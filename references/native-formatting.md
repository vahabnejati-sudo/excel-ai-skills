# P01-B — Native Excel formatting / قالب‌بندی اجرایی

Use [visual identity](visual-identity.md) to resolve the theme first. For new workbooks the reusable `scripts/format_engine.py` provides a per-workbook cache of native XlsxWriter formats and bounded sizing estimates. Existing workbook repairs must preserve unsupported objects, styles and formulas; this is not a general existing-file restyler.

## Format roles
- Title and table header: resolved brand colors, high contrast, concise labels, wrapping, restrained borders.
- Section, label and total: neutral surfaces and thin separator lines, bold totals only when meaningful.
- Input: visibly distinct from calculations; editable protection flag. Calculated: white, locked flag. Protection flags only take effect if the caller protects the sheet; do not lock users out of adding table rows.
- Note: readable muted text. Success, warning, danger, unknown: independent semantic colors plus explicit status text.
- Number formats: integer, decimal number, mass (three decimals), percentage (two decimals), currency (negative in parentheses), date, clock time, elapsed duration, decimal hours, ratio, identifier text. Apply the appropriate format to native numeric values. Percentages are stored as fractions; duration is an Excel day fraction; decimal hours are hours. Do not confuse these units or replace data with display text. Select precision based on domain and source resolution; provided formats are defaults, not a universal standard.

## Sizing
Use `fit_column(header, samples, kind=..., density=...)` for bounded estimated column width and header height. Supply representative displayed values, including long names, large numbers and dates. Use `fit_row(values, widths, ...)` for wrapped text row height; account for filter controls. Width depends on content and role (e.g. identifier, date, description or currency), not one fixed size. Column limits are 10–44 Excel width units depending on role; estimated row height is capped at 90 points. Return an overflow flag when the estimate exceeds the limit; callers must review, shorten labels without losing meaning, wrap, provide detail views or otherwise adapt layout. Never truncate original data. Estimates cannot guarantee absence of clipping because Excel font metrics, zoom and rendering vary. Future pasted values are not automatically resized by this generator; table formulas can grow independently of layout.

## Fonts and language
Declare the fonts available on the target Excel client when known. Prefer B Titr / B Nazanin for Persian and Aptos for English where available; use declared alternatives in the theme. If unknown, select Tahoma or Calibri and disclose the unverified font fallback. Apply RTL or LTR appropriate to language. Number/date display uses native Excel formats and the client locale. Strict language separation remains mandatory for generated UI, without translating user data.

## Pilot
The production builder opt-in `--design-request` path uses cached formats, role-aware widths and wrapped row heights for input and metric labels. The native table keeps its original identifiers, ranges and calculated-column formulas. Suppress the built-in table style in this pilot so it cannot override the custom input/header colors. The legacy path remains unchanged. Dashboard layout, logo embedding, sheet-wide navigation and application to all other builders remain P01-C/P07 work.

Tests:

    python -m unittest discover -s tests -p test_format_engine.py -v

Check native formula equality before/after styling, table range and formula metadata, font selection, cached formats, dimensions, long labels, locale and density. These are structural/unit tests only. Actual Excel screenshots, long populated inputs, font availability, printing and row growth must still be checked. No version change.

فارسی: اندازه سلول بر اساس محتوا و نوع داده تعیین شود؛ سربرگ کوتاه و قابل خواندن، کادر ظریف، داده خام و محاسبه متمایز، تاریخ و عدد و ساعت با قالب واقعی اکسل. فونت فارسی در صورت نصب بی‌تیتر و بی‌نازنین؛ جایگزین در صورت عدم احراز نصب. عرض و ارتفاع سقف دارند و متن طولانی باید بازبینی شود؛ اطلاعات اصلی حذف نشود. تغییر داده بعد از تحویل به معنی تنظیم خودکار عرض ستون نیست. ظاهر در اکسل واقعی شرط پذیرش است.
