# Reporting playbooks / الگوهای اجرایی گزارش

## Choose by decision / انتخاب براساس تصمیم
| Type / نوع | Data grain / سطح داده | Main output / خروجی | Must verify / کنترل |
|---|---|---|---|
| Production / تولید | unique completed boundary or shift / مرز یا شیفت یکتا | input, good, waste, labor, variance / ورودی، خروجی، ضایعات، زمان | mass balance and denominator / تراز و مخرج |
| Before-after / قبل و بعد | comparable material, grade, process and cohort / ماده و تیم قابل مقایسه | weighted rates, absolute and relative difference / نرخ وزنی و تغییر | sample sizes, staffing, period, stages / نمونه و مراحل |
| Supplier / تامین | receipt lot and evaluation event / بچ رسید و ارزیابی | rejection rate, quality, delivery, overdue actions / رد، کیفیت، تحویل | approved scoring and missing components / وزن مصوب و فقدان |
| Complaints / شکایت | unique case and shipment denominator / پرونده و مخرج ارسال | trend, Pareto, severity, response time / روند و شدت | distinguish count from rate / تعداد و نرخ |
| Audit/CAPA / ممیزی | finding and action separately / یافته و اقدام | open, overdue, verification, evidence / باز، معوق، اثربخشی | no automatic closure / عدم اختتام خودکار |
| Food safety / ایمنی | individual sample or CCP observation / نمونه یا پایش | deviations, unverified, coverage / انحراف و پوشش | no missing/averaged-away deviations / انحراف پنهان نشود |
| Inventory / موجودی | unique movement and item/lot / گردش یکتا | opening+receipt-issue=closing, ageing / تراز و عمر | units, transfer and WIP / واحد و انتقال |

## Dashboard hierarchy / سلسله مراتب
1. Header: title, plant/product/scope, calendar and period, last verified refresh.
2. Controls: period, relevant cohort/category; use native validation/filter, explain refresh.
3. KPI strip: 3–6 essential values, units, comparison basis, approved target if present. Unknown status displayed explicitly.
4. Primary decision chart: actual versus target or before/after; secondary chart only if it answers another question.
5. Exceptions: count of excluded/unverified and why; critical issues above aggregate scores.
6. Details: one table with filters, meaningful sort, units, denominators and exact records; use drill-down if tool supports it.
7. Action table only when decision owner, due date, evidence and authorized status exist.
سربرگ، کنترل دوره، شاخص‌های اصلی، نمودار تصمیم‌ساز، موارد استثنا، جدول جزئیات و اقدامات مستند. هیچ فیلتر نمایشی، نمودار تکراری یا شیت اضافی ایجاد نشود.

## Period comparisons / مقایسه دوره
Use same calendar and closed reporting boundaries. Partial periods labelled; year-over-year uses same elapsed days where relevant. Use ratios from sums, not average row percentages. Report baseline and current sample size, input volume and labor. Relative change undefined at zero baseline; show absolute difference, and percentage-point change for rates. Never infer causal effect from uncontrolled comparisons.
تقویم و مرز مشابه؛ دوره ناقص مشخص؛ نرخ از مجموع‌ها. اندازه نمونه، حجم و زمان گزارش شوند. تغییر نسبی با مبنای صفر تعریف ندارد؛ تغییر مطلق و واحد درصد نمایش داده شود. رابطه علّی از مقایسه ساده استنباط نشود.

## Chart selection / انتخاب نمودار
| Question / سؤال | Chart / نمودار | Rule / قاعده |
|---|---|---|
| Trend / روند | line or columns / خطی یا ستونی | chronological axis, gaps for absent data / زمان و شکاف |
| Compare categories / مقایسه | horizontal bar / میله افقی | sort, baseline zero, avoid 3D / مرتب و صفر |
| Target / هدف | columns + target line / ستون و خط | independent target series, same units / سری مستقل |
| Defect causes / علت نقص | Pareto / پارتو | descending counts, cumulative denominator, other transparent / نزولی و تجمعی |
| Distribution / توزیع | histogram or box plot / هیستوگرام | bins, sample size and method / طبقه و تعداد |
| Process stability / پایداری | appropriate control chart / نمودار کنترل | select Xbar-R, I-MR, p/np/u/c by data; validated subgrouping and approved method, never equate control limits with specification / نوع متناسب، حد آماری جدا |
| Composition / ترکیب | 100% stacked if exhaustive / انباشته | same denominator, small number of groups / مخرج مشترک |

No dual axis unless necessary and clearly labelled; do not truncate bars; no pie for many or negative categories; no smoothing for actual measurements; no invented trend or limit. Check native chart range after append, visible units, label collisions, legend order, axis limits, print.
محور دوگانه فقط ضرورت، ستون با صفر، بدون نمودار تزئینی یا حد فرضی. بعد از افزودن داده منبع نمودار، واحد، برچسب، محور و چاپ بررسی شود.
