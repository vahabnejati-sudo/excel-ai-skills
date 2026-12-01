# Design system and dashboard / سیستم طراحی و داشبورد

Inspired by the design-system, anti-pattern, accessible contrast, RTL and pre-delivery review workflows of [UI UX Pro Max](https://github.com/nextlevelbuilder/ui-ux-pro-max-skill) (MIT). This is original Excel-specific guidance, not a port or copy of their search engine. Web/mobile animation and navigation rules do not automatically apply to Excel.

الهام از رویکرد سیستم طراحی، الگوهای نامناسب، کنتراست، راست‌چین و بازبینی UI UX Pro Max؛ این دستورالعمل مخصوص اکسل است و موتور آن اسکیل را کپی نمی‌کند.

## Design decision record / تصمیم طراحی
Record audience (executive, operator, auditor), task (monitor, compare, investigate, enter), density (compact/comfortable), palette, fonts, units, visual hierarchy, sheet direction, zoom and output medium. Use `assets/design-tokens.json` as neutral baseline; brand overrides require tested contrast. Global tokens → sheet overrides only when justified. Use one accent for navigation/actual series and reserve status hues. For status use text and symbol or line style as well as color. Contrast goal for normal text is 4.5:1 (WCAG-inspired, not workbook WCAG certification). Never use neon, clutter, unnecessary gradients, thick grids, 3D charts or arbitrary icon decoration. Native cells should remain keyboard accessible.

مخاطب، هدف، تراکم، پالت، فونت، واحد، سلسله‌مراتب، جهت و بزرگنمایی را ثبت کن. توکن سراسری و استثنای شیت با دلیل؛ رنگ برند با آزمون کنتراست. رنگ وضعیت تنها علامت نباشد؛ متن و نماد یا نوع خط نیز استفاده شود. حد پیشنهادی کنتراست متن معمولی ۴٫۵:۱؛ ادعای گواهی WCAG نیست. از گرادیان، خطوط ضخیم، سه‌بعدی و تزئینات غیرضروری اجتناب کن.

## Layout / چیدمان
Header: short title, site/scope, calendar and exact period, last refresh and source. Next: 3–6 KPIs when useful (value, unit, target, variance, trend, status). Then main decision chart, exception summary and detail table; show root causes/actions only with evidence. Put filters in predictable locations with labeled input styling; no fake filter controls. For desktop fit priority content at common 100% zoom; inspect 80% and 125%, print view, Persian/English text expansion. Freeze header and identifier columns if useful; don't freeze half the viewport. Wrap labels, widen text columns, and avoid clipped Persian shaping or tiny text. Use full row counts and filters; do not hide data merely to make the dashboard pretty. Native Excel charts and tables remain editable.

سربرگ شامل عنوان کوتاه، دامنه، تقویم و دوره دقیق، آخرین به‌روزرسانی و منبع. سپس ۳ تا ۶ شاخص کلیدی در صورت نیاز، نمودار تصمیم‌ساز، جدول استثناها و جزئیات. فیلتر قابل استفاده نه نمایشی. در بزرگنمایی ۸۰، ۱۰۰ و ۱۲۵ درصد و چاپ بررسی کن؛ سربرگ و شناسه ثابت، شکست متن و اندازه مناسب. داده را برای زیبایی مخفی نکن؛ نمودار و جدول قابل ویرایش باشند.

## Visual encoding / رمزگذاری بصری
| Task / هدف | Preferred / پیشنهاد | Avoid / پرهیز |
|---|---|---|
| Time trend / روند | Line or columns with chronological axis / خطی یا ستونی | unsorted dates / تاریخ نامرتب |
| Compare categories / مقایسه | Sorted horizontal bar; same units / میله‌ای افقی | 3D, many pie slices / سه‌بعدی و دایره شلوغ |
| Target/limit / هدف و حد | Actual columns + independently labeled line(s) / ستون واقعی + خط مستقل | secondary axis hiding limit / محور دوم گمراه‌کننده |
| Cause ranking / علل | Pareto with cumulative % and denominator / پارتو | ranking unsupported by counts / رتبه بی‌مبنا |
| Distribution / توزیع | histogram, box plot when supported / هیستوگرام، جعبه‌ای | averages only / فقط میانگین |
| Process stability / پایداری | appropriate control chart from approved method / نمودار کنترل متناسب | confuse spec limits with control limits / اختلاط حدود |
| Part-to-whole / سهم | stacked bar with totals; pie only few clear parts / انباشته با مجموع | 3D pie / دایره سه‌بعدی |

Use consistent scales for comparable charts, zero baseline for bars (exceptions require justified explicit annotation), labels/units, sensible rounding and distinguish actual, budget, forecast and previous period via consistent notation. Prefer direct labels if legible. Time axes remain chronological, even with RTL text; decide visual direction and verify it intentionally. Target is internal desired performance, specification/critical limit is approved threshold, control limit is statistical: never substitute one for another. Do not average critical safety excursions away. Indicate missing periods, denominator and completeness. Provide underlying table for screen-reader or inspection access.

مقیاس مقایسه‌ای مشترک، محور صفر برای میله‌ها مگر استثنای صریح، واحد و برچسب دقیق، واقعی/بودجه/پیش‌بینی/قبل متمایز. محور زمان به ترتیب واقعی، حتی در RTL. هدف، حد مشخصات/بحرانی و حد کنترل آماری متفاوت‌اند. عبور بحرانی را با میانگین پنهان نکن. داده ناموجود و پوشش داده مشخص باشد؛ جدول مبنا در دسترس باشد.

## Tables and typography / جدول و تایپوگرافی
One header row, descriptive short column names, units in headers, banded rows if helpful, light borders, numeric alignment consistent, text natural RTL/LTR. Use Excel Table, totals where meaningful, conditional formatting plus labels. Weight example format `#,##0.000`; percent `0.0%` or `0.00%`; precision follows measurement. Default body 11–12pt, headers 12pt bold, title 15–18pt. Persian: B Nazanin/B Titr only if installed/licensed and requested; fallback Tahoma/Arial or tested suitable Persian font. English: Aptos/Calibri/Arial. Never distribute proprietary fonts. No merged cells in data regions, no cut-off labels.

یک ردیف عنوان کوتاه با واحد، ردیف متناوب در صورت نیاز، خطوط ظریف، عدد و متن هم‌تراز مناسب؛ جدول استاندارد و مجموع معنادار. تعداد اعشار مطابق دقت اندازه‌گیری. فونت فارسی و انگلیسی با جایگزین موجود و مجاز؛ فایل فونت تجاری منتشر نشود. ادغام در داده ممنوع.
