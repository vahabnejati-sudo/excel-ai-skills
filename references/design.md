# Design system and dashboard / سیستم طراحی و داشبورد

Inspired by the design-system, anti-pattern, accessible contrast, RTL and pre-delivery review workflows of [UI UX Pro Max](https://github.com/nextlevelbuilder/ui-ux-pro-max-skill) (MIT). This is original Excel-specific guidance, not a port or copy of their search engine. Web/mobile animation and navigation rules do not automatically apply to Excel.

الهام از رویکرد سیستم طراحی، الگوهای نامناسب، کنتراست، راست‌چین و بازبینی UI UX Pro Max؛ این دستورالعمل مخصوص اکسل است و موتور آن اسکیل را کپی نمی‌کند.

## Design decision record / تصمیم طراحی
Record audience (executive, operator, auditor), task (monitor, compare, investigate, enter), density (compact/comfortable), palette, fonts, units, visual hierarchy, sheet direction, zoom and output medium. Apply [context-aware visual identity](visual-identity.md) before choosing colors. Use `assets/design-tokens.json` only as a neutral compatibility fallback; brand and contextual overrides require verified sources, stable semantic mappings and tested contrast. Global tokens → sheet overrides only when justified. Use one accent for navigation/actual series and reserve status hues. For status use text and symbol or line style as well as color. Contrast goal for normal text is 4.5:1 (WCAG-inspired, not workbook WCAG certification). Never use neon, clutter, unnecessary gradients, thick grids, 3D charts or arbitrary icon decoration. Native cells should remain keyboard accessible.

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


## Adaptive chart scales / مقیاس هوشمند نمودار

Choose chart semantics before scaling. Compare like units; preserve original observations and numeric labels. A large value is not automatically an erroneous value, and a display threshold is not a target, acceptance limit or statistical outlier test.

- For comparable values, default to a common linear axis and zero-based columns/bars. Check the actual rendered label density and visibility, not only maximum/minimum.
- For a very large isolated positive value that makes other columns illegible, offer a **single-chart readable display** with a clearly marked overflow indicator, the exact original value directly on its label or adjacent table, and a reversible full-scale mode. Use a formula-driven helper series (display height only); never overwrite raw or calculated results. For example, actual values 0.22, 0.51, 0.83, 100, 0.62, 0.91 may be displayed up to 1 with the column for 100 marked as shortened. Every shortened value must be recognizable without relying on color. Chart title/caption must disclose the display clipping. Use a distinct semantic style for overflow, not a red failure status unless the data actually fail an approved criterion.
- A documented configurable ratio (e.g. maximum exceeds 10 times second-largest positive comparable value) can trigger investigation of readability in a simple isolated-outlier example; it is a heuristic, not a statistical test or universal rule. Handle missing, zeros, negatives, ties, multiple extreme values and mixed units. For ambiguous or safety-critical cases preserve full scale and choose a clearly labeled zoom/inset or other honest representation. No separate chart unless requested or necessary and explained; prefer one chart for the requested comparison.
- Formula-derived chart source and annotations must update when source values change. Never hide or remove outliers from the analysis or change units silently. If target/limit lines are present they must remain distinguishable and accurate; if a line exceeds the display range show its exact value and explicitly marked overflow, or use a different truthful scale. Do not clip or distort a limit to make results look acceptable.
- Logarithmic axes only for appropriate positive data when multiplicative comparisons are the task, explicitly marked; not a default business-chart remedy and never for zero/negative values. Secondary axes only for substantively distinct series where justified, with both axes and units explicitly identified; never to conceal disproportionate values within a single series.
- In Excel, implement native editable charts, calculated helper columns, value/overflow labels and an explicit display control where appropriate. Test actual Excel behavior for recalculation, source changes, data labels, blanks, signs, target/limit lines, resizing and printing. Use correct chart type and sensible number formats, avoid crowded labels, and do not claim native Excel supports a broken axis without verifying the actual implementation.

Primary guidance: [IBCS scaling and misleading representations](https://www.ibcs.com/standards/page/3/) and [Microsoft Excel vertical axis scaling](https://support.microsoft.com/en-us/office/change-the-scale-of-the-vertical-value-axis-in-a-chart), reviewed 2026-12-01. The configurable heuristic and helper-series display are local design choices, not prescribed IBCS thresholds.

فارسی: وقتی یک مقدار مثلاً ۱۰۰ و بقیه زیر ۱ هستند، در همان نمودار حالت خوانا با علامت واضح کوتاه‌شدن ستون، عدد واقعی و توضیح مقیاس ارائه شود؛ امکان مشاهده مقیاس واقعی نیز در صورت نیاز وجود داشته باشد. داده و محاسبات اصلی دست‌نخورده بمانند. آستانه نمایش با حد و هدف اشتباه نشود؛ مقادیر صفر، منفی، خالی، چند مقدار بزرگ و خطوط هدف و حد جداگانه آزمون شوند. تغییر داده باید نمودار و نشانه را به‌روزرسانی کند. محور لگاریتمی یا دوم راهکار پیش‌فرض برای یک سری هم‌واحد نیست.


## P02 executable chart preview / موتور اجرایی نمودار

The development module `scripts/chart_engine.py` provides a chart recommendation function and an opt-in native stacked-column display with four helper series (ordinary, lower, white gap, upper), formula-linked source values, cell-linked labels inside the shortened column and exact displayed numeric values in the category labels. The user can select readable/full scale in a native dropdown. The single isolated maximum heuristic uses max > ratio × second largest (default ratio 10) with 10% peer headroom. Require at least three numeric observations, no negatives, positive second largest, and no target or limit outside the display cap. Otherwise use full scale. Zero remains zero; missing values become NA() in chart-only ranges. The cap is a display transform, not a quality limit or statistical outlier detection.

Target and limit are optional native line series on the same value axis, differentiated by label, line style and semantic color. The target/limit formulas are never transformed. Thresholds are included in the cap safety gate; missing thresholds are not zero. Display precision is caller-selected, not proof of exact arbitrary-precision numbers; the source value remains intact. Clipping is intended only for a single comparable nonnegative series, not mixed units, negative data, multi-series clipping or control charts. Use full scale if several large values prevent a safe isolated-maximum comparison. Keep helper data accessible for audit, outside the primary report area.

Example generator:

    python scripts/build_chart_examples.py chart-examples

Tests:

    python -m unittest discover -s tests -p test_chart_engine.py -v

The two synthetic examples use six fixed month categories, additive values from an expandable native source table, editable illustrative thresholds and mode control. Adding a new category outside the declared domain is not automatically supported; the later reporting engine must implement general domain selection. Real Excel recalculation and data-label rendering, row growth, missing-value chart rendering, target/limit crossing, RTL, printing and resize remain NOT RUN. P02 provides reusable chart primitives, not automatic universal chart construction. No release/version change.

فارسی: یک نمودار بومی و قابل ویرایش، با شکست داخل ستون، برچسب عدد اصلی، تغییر خودکار شکاف و امکان بازگشت به مقیاس واقعی. حد و هدف مستقل و بدون دستکاری باقی می‌مانند. اگر حد یا هدف از سقف نمایشی عبور کند، مقیاس واقعی انتخاب می‌شود. در داده‌های منفی، چند مقدار بزرگ یا واحدهای متفاوت، روش مناسب دیگری لازم است. نمونه‌های فارسی و انگلیسی آزمایشی هستند؛ آزمون بصری و محاسبه واقعی اکسل هنوز شرط پذیرش است.
