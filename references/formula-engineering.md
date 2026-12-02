# Formula engineering / مهندسی فرمول

## Contract / قرارداد
Each metric must have a stable ID, label in both languages, grain, numerator, denominator, unit, aggregation, period boundary, source, exclusions, validity, direction, owner, target revision and precision. Write the definition before the formula. Store calculations as numeric cells; formats only affect display. Never use a rounded displayed total as a calculation input.
برای هر شاخص شناسه ثابت، عنوان دو زبان، سطح داده، صورت و مخرج، واحد، تجمیع، دوره، منبع، استثنا، اعتبار، جهت، مالک، نسخه هدف و دقت مشخص شود. تعریف قبل از فرمول؛ عدد را متن نکن و نتیجه گرد شده نمایشی را مبنا قرار نده.

| Problem / مسئله | Excel pattern / الگو | Verification / کنترل |
|---|---|---|
| Filtered total / جمع شرطی | =SUMIFS(tbl[kg],tbl[month],Month,tbl[valid],1) | independent grouped sum / جمع مستقل |
| Ratio / نرخ | =IF(AND(ISNUMBER(A2),ISNUMBER(B2),B2>0),A2/B2,"") | zero and missing denominators separately / مخرج صفر و خالی |
| Lookup / جستجو | =IFNA(INDEX(tbl[Value],MATCH(A2,tbl[ID],0)),"") | unique exact keys; unmatched separately / کلید یکتا |
| Duplicate / تکرار | =IF(A2="","",SUMPRODUCT(--(tbl[ID]=A2))>1) | all duplicate rows flagged / همه موارد |
| Date window / دوره | =SUMIFS(tbl[kg],tbl[date],">="&Start,tbl[date],"<"&NextStart) | test midnight at next start / مرز نیمه‌شب |
| Variance / انحراف | =IF(COUNT(B2:C2)=2,B2-C2,"") | direction not sign alone / جهت مطلوب |
| Percent points / واحد درصد | =(Actual-Target)*100 | label pp not % / واحد درصد |
| Weighted rate / نرخ وزنی | =SUM(Numerator)/SUM(Denominator) with positive denominator gate | compare unequal batch sizes / حجم متفاوت |

Use literal formulas above as patterns, not paste-ready formulas until names are resolved. Guard missing values separately from a legitimate zero; use COUNT/COUNTA thoughtfully. COUNTIF/SUMIF interpret wildcards in criteria: validate IDs or escape ~, *, ?; leading comparison characters must not be interpreted as operators. Avoid approximate match unless explicitly needed for sorted bands. Avoid merged cells in data, hidden errors, circular references, full-column array calculation, repeated lookups, unnecessary volatile functions and hard-coded row limits.
الگوها با نام واقعی جایگزین شوند. کنترل داده خالی مستقل از صفر؛ در جستجوی شرطی کاراکترهای wildcard و عملگرها کنترل شوند. از جستجوی تقریبی بدون نیاز، خطای مخفی، مرجع دوری، آرایه کل ستون، توابع فرار و محدوده ثابت بی‌دلیل اجتناب کن.

## Compatibility / سازگاری
Baseline Excel 2016+: SUMIFS, COUNTIFS, INDEX/MATCH, IFNA, IF, date functions, native tables. Modern Excel 365: optional XLOOKUP, LET, FILTER, dynamic arrays outside Tables. Explicitly declare feature requirements for Power Query, Data Model, slicers, dynamic arrays, macros, external links. Never silently downgrade an existing workbook. Use invariant English formulas with comma delimiters when generating XLSX; localized UI can show different separators. Do not introduce _xlfn names manually without verifying the target engine.
پایه اکسل ۲۰۱۶ به بالا؛ توابع جدید برای نسخه سازگار و آرایه پویا خارج جدول. وابستگی به پاورکوئری، مدل داده، ماکرو و لینک خارجی شفاف باشد. فرمول فایل با نام انگلیسی و جداکننده استاندارد ذخیره شود.

## Shift and labor / شیفت و نفرساعت
Prefer full start/end timestamps; for a time-only approved overnight shift use =MOD(End-Start,1)*1440, only when duration <24h is assured. Reject negative and implausible duration, overlaps and stop time exceeding attendance. Distinguish paid attendance, effective processing, machine runtime. Sum each person's actual eligible segment times factor; shared stops apply only to affected people. Report kg per person-hour with explicit kg basis, and person-minutes/kg using the same basis. Do not infer missing times without documented rule and mark imputed data.
زمان کامل شروع/پایان ارجح است. برای شیفت شب با ساعت تنها، MOD فقط در بازه کمتر از ۲۴ ساعت مجاز. توقف بیش از حضور و هم‌پوشانی خطاست. حضور، زمان مؤثر و زمان دستگاه جدا. ضریب نفر و توقف مرتبط دقیق؛ مبنای کیلو برای هر دو شاخص یکسان. زمان برآوردی علامت بخورد.

## Independent checks / کنترل مستقل
Fixture: batches 100 kg / 10 kg waste and 900 kg / 18 kg waste produce 2.8%, not (10%+2%)/2=6%. 120 effective person-minutes for 60 kg gives 2 min/kg and 30 kg/person-hour. For a single boundary with opening 20, input 100, good 90, waste 5, other 10, closing 15, variance is zero. Cross-check expected values with scripts/kpi_math.py. Formula scanning is not recalculation.
نمونه نرخ وزنی ۲٫۸٪ است نه ۶٪. ۱۲۰ نفردقیقه برای ۶۰ کیلو، ۲ دقیقه بر کیلو و ۳۰ کیلو بر نفرساعت. مثال تراز ۲۰+۱۰۰−۹۰−۵−۱۰−۱۵ صفر. کنترل مستقل با ابزار محاسبه، نه صرفاً شمارش فرمول.

## Method selection / انتخاب روش
Use [consulting workflow](consulting-workflow.md) to choose the formula and data model before implementing. Benchmark literal-equality duplicate checks on representative data; per-row SUMPRODUCT over the entire input table can become quadratic, so use an equivalent validated scalable method when needed. Do not introduce modern functions without checking the target Excel version.


## P04 executable formula primitives / موتور اجرایی فرمول
Use `scripts/formula_engine.py` for explicit capability-aware selection (caller verifies target Excel features; unknown support uses compatible baseline), paired component aggregation and time formulas. The method selector differentiates recalculation from refresh. Do not silently use PivotTables, Data Model or Power Query for strictly formula-live deliverables.

The independent weighted_ratio contract requires valid paired components, positive total denominator, explicit sign policy and a positive scale. A zero/zero pair contributes no weight, a nonzero numerator with zero denominator is invalid for this specific contract. The default blocks a rate with any invalid row; a deliberately permitted partial rate must disclose coverage and exceptions. Other domain definitions may need different row eligibility, e.g. cumulative flows: do not impose this paired contract universally.

Native paired_aggregate_formulas returns numerator, denominator, valid and invalid counts, and a guarded ratio using structured SUMIFS/COUNTIFS references and optional start-inclusive/end-exclusive dates. The caller must classify every in-scope record, check unclassified rows and globally invalid dates, verify sign and paired components, and prevent publication when required evidence is missing. COUNTIFS literal criteria escape wildcard/operator characters but are case-insensitive; use an exact alternative when the domain requires case sensitivity. This function is not a complete validation pipeline. Use scalar ratio_formula on already validated component cells. Do not use IFERROR to hide source defects.

labor_summary independently checks full dated local timestamps, attributable stop minutes, approved factors, and overlapping segments for each person. Simultaneous attendance by different people is valid. Use explicit timestamps rather than wrapping arbitrary negative durations; for DST transitions or different time zones use an approved elapsed-time model before calculation. labor_formula calculates a single segment in native Excel; it does not independently detect overlaps. Compare effective person-minutes and person-hours on the same mass basis.

Run:

    python -m unittest discover -s tests -p test_formula_engine.py -v

Native formula generation and independent reference arithmetic are not actual Microsoft Excel recalculation. Domain-specific formulas, performance benchmarks, full generator integration, and real Excel acceptance remain open. No version change.

فارسی: انتخاب فرمول براساس قابلیت واقعی اکسل، داده و نیاز کاربر است؛ روش پیچیده یا جدید همیشه بهتر نیست. نرخ وزنی از مجموع صورت و مخرج معتبر محاسبه شود، نه میانگین ساده. داده نامعتبر در حالت سخت‌گیرانه انتشار نرخ را متوقف می‌کند. شیفت شب با تاریخ کامل، توقف مربوط به همان فرد و ضریب تأییدشده محاسبه شود. هم‌پوشانی یک نفر خطاست؛ حضور هم‌زمان افراد متفاوت خطا نیست. این بخش ابزار مستقل و الگوهای بومی است؛ یکپارچه‌سازی و آزمون واقعی اکسل هنوز لازم است.
