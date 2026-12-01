# Unified enterprise KPI system / سامانه یکپارچه شاخص سازمانی

## One entry point / نقطه ورود واحد
Use SKILL.md as router; existing specialist generators remain supported. The enterprise layer is an additional common semantic contract, not a replacement ERP/WMS/LIMS or a forced physical sheet design. One metric definition, one stable ID, one declared scope, one revision and one reporting grain. Reconcile specialist outputs to the common metric input. Keep raw detailed records and approved calculations in source workbooks; only signed-off monthly components feed the enterprise scorecard. Do not merge multiple plants/SKUs/currencies with incompatible units or methods. No automatic sync to old builders; explicit mapping and reconciliation required.
اسکیل اصلی نقطه ورود؛ ابزارهای تخصصی قبلی حفظ شوند. لایه مشترک جای ERP/WMS/LIMS نیست. برای هر شاخص تعریف، شناسه، دامنه، نسخه و دانه‌بندی ثابت. جزئیات در منبع و فقط اجزای ماهانه تأییدشده وارد داشبورد؛ واحد و ارز و دامنه ناسازگار ادغام نشوند. اتصال خودکار ابزارهای قبلی وجود ندارد؛ نگاشت و تطبیق لازم است.

## Department coverage / پوشش واحدها
| Unit | Raw grain and mandatory controls / دانه‌بندی و کنترل |
|---|---|
| Production/planning / تولید و برنامه | boundary/order-operation; material balance, staffing overlaps, routing, frozen plan, no double counted transfers |
| QC/QA/food / کیفیت و ایمنی | required check/sample/lot/criterion, approved revision, critical exceptions, CAPA evidence; no auto-release |
| Warehouse/procurement / انبار و خرید | item-lot-location-movement and PO line; expiry, FEFO, reservations, count tolerance, unit, actual receipt cohort, supplier approval |
| Finance / مالی | posted account/document/entity/currency; trial balance and subledger reconciliation; recognition basis, WIP/FG, tax/FX approvals |
| Sales / فروش | order line, shipment, invoice/return and customer cohort; recognize net sales once; original due date, exposure and refund attribution |
| R&D / تحقیق و توسعه | project, stage gate, experiment, formulation version; objectives, trial protocol, reviewer, cost scope, legal/safety feasibility, launch definition and no unpublished formulation data |
| HR / منابع انسانی | person-period or event; headcount vs FTE, privacy, scheduled/worked hours, approved cohort and local law |
| Maintenance / تعمیرات | asset/event/work order; run hours, failure definition, restoration time, schedule, calibration/food controls |
| HSE / ایمنی و محیط | event, meter, waste flow, emission boundary; recordability rule, exposure, baseline, emission factor source/version, local legal review |
| Management / مدیریت | objective, owner, due date, approval, action, risk; outcome evidence, no average that masks critical failures |
| IT / فناوری | service/incident/asset, SLA scope, outage, security classification, backup restore evidence, access control |

فارسی: مرز تولید و برنامه ثابت؛ نمونه و کنترل مورد انتظار؛ گردش بچ انبار و سفارش خرید؛ سند و ارز و تطبیق دفاتر؛ سفارش و ارسال و برگشت؛ پروژه و آزمایش و نسخه فرمولاسیون؛ نفر/دوره و حریم خصوصی؛ دارایی و رخداد؛ مصرف و پسماند و دامنه انتشار؛ هدف و اقدام و ریسک؛ خدمت و رخداد فناوری. هیچ داده محرمانه در نمونه عمومی منتشر نشود.

## Semantic model / مدل معنایی
Catalog assets/enterprise-kpis.csv fields: ID, department labels, bilingual metric name, unit, aggregation, direction, numerator/denominator descriptions, source system (suggested), framework family (context, not normative formula), owner role, frequency, revision, threshold policy.
Input: one metric × one month in one selected annual calendar × one declared entity/scope; metric inputs are numeric components, evidence ID, explicit reviewed marker and optional approved comparison thresholds. The actual evidence remains external; a text reference is not proof of authenticity. Negative amounts allowed only for catalog-listed signed concepts; percentage inputs use fractions (0.05 = 5%). No mixing currencies/scale, mass and units. Counts must be integers where they represent observed counts.
فرهنگ و داده ورودی با شناسه و ماه و دامنه یکتا. ارقام، شاهد، تأیید، هدف و حد اختیاری. شاهد متنی خودِ اثبات نیست. درصد کسر اعشاری؛ عدد منفی فقط شاخص مجاز. شمارش صحیح؛ واحدها جدا.

Aggregation:
- sum: sum non-overlapping monthly values.
- ratio: sum numerators / sum positive denominators; scaled modes ratio_million, ratio_thousand, ratio_200k use explicit factor. Each monthly denominator must be positive for the generic tool; if genuine zero exposure, record exception and use specialist model.
- monthly: precomputed specialist value (snapshot or nonadditive; e.g. Cpk, OEE, stock). Never average or roll up automatically.
- Quarter/year: require every month present and reviewed; snapshot/nonadditive return undefined for multi-month aggregation, not zero. The workbook displays monthly scorecard and selected annual trend. Python helper supports strict selected-period rollup; it is not a general consolidation tool.
- Target and limit: approved contextual comparison values, separate sources and series. One direction higher/lower; neutral not scored. For a lower-is-better KPI target ≤ limit; higher target ≥ limit. Contradictory or unapproved comparisons yield review. No legal pass or automatic batch release, no universal weighted total score. Separate period targets from monthly targets.
تجمیع جمع، نسبت مجموع‌ها با ضرایب مشخص، مقدار ماهانه غیرقابل جمع، دوره چندماهه فقط با همه ماه‌های معتبر؛ هدف و حد جدا با ترتیب منطقی. بدون میانگین درصد یا امتیاز سبز کل سازمان. حدود دوطرفه یا حقوقی به ابزار تخصصی ارجاع شود.

## Integration workflow / گردش یکپارچه
1. Choose objective and relevant metric IDs, not every KPI indiscriminately. Confirm business definitions with each owner.
2. Map source fields, grain, scope, time, units, version, keys, evidence and excluded records. If user provides raw input, calculate with specialist references, not guess missing components.
3. Validate source, then compute independently and reconcile. Export monthly approved components to enterprise input; preserve raw files.
4. Select period, compare approved independent target/limit, show missing/invalid and critical cases before performance. For management avoid overcrowding: filtered department view and selected metric trend. Never compare unrelated metric magnitudes on one axis.
5. Deliver workbook plus data dictionary, source and approval notes, refresh steps and QA status. Run project audit and real Excel checks when available.
فارسی: شاخص مرتبط انتخاب؛ تعریف با مسئول؛ نگاشت و صحت منبع؛ محاسبه مستقل؛ ورود اجزا؛ فیلتر واحد و روند یک شاخص؛ استثنا و معیار بحرانی؛ فایل و روش به‌روزرسانی و آزمون.

## Expansion and privacy / توسعه و محرمانگی
Add a metric via catalog, unique namespaced ID, framework mapping, bilingual labels, explicit unit/aggregation/sign and range rules, independent test, and version update. Marketing, legal, customer service, facilities/projects and logistics are included; define attribution, closed cohorts, service SLAs, controlled evidence, EVM baseline and comparable transport exposure before use. Expand further with contextual definitions rather than unsupported universal formulas. Do not publish company data, proprietary recipes, PII, credentials or copyrighted standards. Maintain source access and lineage outside public repo. No autonomous financial, employee or safety decisions.
افزودن با شناسه یکتا، تعریف، واحد، تجمیع، آزمون و نسخه. بازاریابی، حقوقی، خدمات مشتری، پروژه/تاسیسات و لجستیک نیز در فرهنگ شاخص هستند؛ انتساب، گروه بسته، SLA، شاهد، مبنای ارزش کسب‌شده و ظرفیت حمل مشخص شود. اطلاعات محرمانه و تصمیم خودکار ممنوع.
