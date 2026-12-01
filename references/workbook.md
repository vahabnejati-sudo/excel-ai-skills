# Workbook architecture and formula engineering / معماری و مهندسی فرمول

## Structure / ساختار
Use a small workbook by default: `Data / داده خام` + `Report / گزارش مدیریتی`; add `Parameters / تنظیمات`, `Checks / کنترل`, `Audit / ممیزی` and `Lookups / مراجع` only when justified. Put executive report first for new files, input accessible in one click. Never mix editable inputs and formula results without clear separation. Keep original source export as read-only or immutable snapshot with source, extract timestamp and row count. Use one record per observation, one field per column, one unique header, no merged cells within tables, no blank separator rows. Keep dimensions separate when joins require them; require one-to-many cardinality and check orphan keys.

پیش‌فرض دو شیت داده و گزارش؛ تنظیمات، کنترل، ممیزی و مراجع فقط در صورت نیاز. در فایل جدید گزارش مدیریتی اول باشد. ورودی و محاسبات مشخص و جدا، نسخه منبع همراه زمان استخراج و تعداد ردیف حفظ شود. هر ردیف یک مشاهده، هر ستون یک فیلد، عنوان یکتا، بدون ادغام سلول یا ردیف خالی در جدول. ارتباط جداول با کلید معتبر و کنترل رکورد بدون مرجع انجام شود.

## Data contract / قرارداد داده
Define ID, lot/batch, material/product code, process, site, operator/team, start/end timestamps, unit, quantity, status, source ID and revision as needed. IDs are strings, not quantities; preserve leading zeros and long IDs. Keep numeric values numeric, normalize decimal separators only with known locale; do not guess ambiguous input. Missing, zero, not applicable, not tested, and below detection limit are distinct. Preserve original value and reason for correction. No irreversible duplicate removal: choose the business key and flag ambiguous duplicates for review. Reject external formula injection in untrusted text (`=`, `+`, `-`, `@` when text is expected); avoid macros and external links unless approved.

شناسه، بچ، کد ماده، فرآیند، سایت، اپراتور، زمان، واحد، مقدار، وضعیت و منبع را تعریف کن. صفر ابتدایی و شناسه طولانی حفظ شود. عدد واقعی را متن نکن؛ ورودی مبهم و جداکننده نامعلوم را حدس نزن. صفر، خالی، نامرتبط و زیر حد تشخیص متفاوت‌اند. تغییرات را همراه دلیل ثبت کن؛ حذف تکراری فقط طبق کلید تأییدشده. متن نامطمئن را فرمول اجراشدنی نکن. ماکرو و لینک خارجی فقط با مجوز.

## Formula contract / قرارداد فرمول
- Use structured references and named parameters, e.g. `=SUMIFS(tblData[Input_kg],tblData[Date],">="&StartDate,tblData[Date],"<"&EndExclusive)`. Avoid hard-coded row ranges and unexplained constants. Use half-open periods [start,end), not locale-dependent text comparisons.
- Use `SUMIFS`, `COUNTIFS`, `INDEX/MATCH` for legacy compatibility; `XLOOKUP`, `FILTER`, `UNIQUE`, `LET` only where the target supports them. Avoid volatile `INDIRECT`, `OFFSET`, full-column array formulas and excessive duplicated calculations. Use native formula syntax in XLSX (English function names, invariant separators; correct OOXML prefixes for modern functions if required).
- Return blank or a deliberate `#N/A` for absent/undefined KPI (with a visible status); never turn every error into zero with `IFERROR`. Keep critical calculation errors visible in Checks. Use `IF(denominator>0,numerator/denominator,NA())` for rates and a separate validity flag. Store percent as fraction, format as percentage. Round display, not intermediate results unless the measurement rule demands it.
- Aggregate ratios using SUM(numerator)/SUM(denominator), not average of percentages. Distinguish total labor person-hours from machine elapsed hours. Compute overlaps, overnight shifts, breaks and partial staffing explicitly; no double-counting across processes.
- Use tables for append behavior; formula chart sources may need explicit dynamic named ranges or refreshed pivots. Test append and deletion. If Power Query/pivots are used, document Refresh All, source paths/credentials and offline behavior; do not promise automatic refresh if manual is required. Preserve unsupported native features through lossless editing or report the blocker.

- ارجاع ساختاریافته، پارامتر نام‌دار و دوره نیمه‌باز؛ محدوده ثابت و اعداد جادویی ممنوع. نسخه قدیمی با توابع سازگار؛ توابع جدید فقط در نسخه پشتیبان. تابع‌های فرّار و آرایه کل ستون را محدود کن. فرمول ذخیره‌شده به زبان ثابت اکسل باشد.
- نرخ با مخرج صفر یا داده ناموجود، «نامشخص» است نه صفر. خطای واقعی را با IFERROR پنهان نکن. درصد به صورت کسر عددی ذخیره شود. گرد کردن فقط در نمایش مگر رویه مصوب.
- نرخ تجمیعی نسبت مجموع‌هاست. نفرساعت با ساعت دستگاه متفاوت است؛ هم‌پوشانی، شیفت شب، استراحت، ضریب نیروی کمکی و مراحل متوالی را دقیق لحاظ کن.
- افزودن ردیف، حذف، تغییر فیلتر و به‌روزرسانی نمودار را آزمایش کن. اگر Refresh All لازم است صریح بنویس. قابلیت‌های فایل اصلی که ابزار پشتیبانی نمی‌کند از بین نبر.

## Reporting periods / دوره گزارش
Calendar dimensions: DateKey, GregorianDate, JalaliDate, JalaliYear, MonthNo, QuarterNo, fiscal period, week definition. Separate report date from event date. Capture selected filters and refresh time. Use stable sort keys and explicit fiscal calendar. For incomplete periods compare like-for-like and label partial periods. No data vs zero must remain visible in tables and charts.

ابعاد تاریخ، سال و ماه شمسی، فصل، دوره مالی و تعریف هفته را نگهداری کن. تاریخ رخداد و گزارش جدا باشند. دوره ناقص را فقط با دوره هم‌طول مقایسه و علامت‌گذاری کن.

## Security and print / امنیت و چاپ
Use least privilege, no hidden sensitive data in public examples, keep access control outside Excel sheet protection (protection is not encryption). Set print area, repeating headers, orientation, page numbers and one-page width where readable; never shrink large tables to tiny single-page text. Preserve xlsm only when requested and tooling supports it.

حداقل دسترسی، بدون داده محرمانه در نمونه عمومی، محافظت شیت معادل رمزگذاری نیست. چاپ با تکرار سربرگ، محدوده، شماره صفحه و اندازه خوانا؛ فایل ماکرودار را فقط در صورت پشتیبانی و درخواست حفظ کن.
