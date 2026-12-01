# Food sector operational evidence / شواهد اجرایی صنایع غذایی

This is an implementation schema, not a copy of a standard or a certification claim. Obtain controlled, applicable documents and competent approval before deciding conformity.
این طرح اجرایی است نه متن استاندارد یا گواهی. قبل از اعلام انطباق، سند مصوب قابل اعمال و تأیید فرد صلاحیت‌دار لازم است.

| Register / دفتر | Required fields / فیلدهای لازم | Blocking conditions / وضعیت مسدودکننده |
|---|---|---|
| Incoming / ورودی | receipt ID, supplier, material code, grade, lot, expiry, quantity/unit, COA, sample ID, spec revision, disposition authorization / رسید، تامین، کد، بچ، انقضا، مقدار، شاهد | missing lot/spec, expired, hold not resolved / بچ یا حد نامشخص، قرنطینه |
| Sorting/processing / سورت و فرآوری | boundary ID, inputs/outputs, internal transfers, waste categories, by-products, moisture change, WIP, operator segments, machine run/stop, reason / مرز، جریان، ضایعات، محصول جانبی، رطوبت، زمان | duplicate transfer, missing quantities, unexplained balance / تکرار انتقال و مغایرت |
| CCP/OPRP | control ID, hazard, batch, expected frequency, measurement time, value and unit, validated criterion/version, operator, deviation, containment, verification / خطر، بچ، تناوب، مقدار، معیار، اقدام | missing measurement, invalid calibration, failed critical criterion / ثبت ناقص یا انحراف |
| Laboratory / آزمایشگاه | sample and lot, method/revision, matrix, result qualifier, units, LOD/LOQ, uncertainty, approved spec, reviewer / نمونه، روش، واحد، عدم قطعیت، بازبین | units or basis mismatch, invalid or pending result, ambiguous spec / اختلاف واحد و حد |
| Hygiene PRP / بهداشت | location/equipment, activity, plan version, scheduled and actual time, result, verifier, corrective action / محل، برنامه، موعد، ثبت، تأیید | missed required task, unresolved exception / فعالیت انجام نشده |
| Trace/recall / ردیابی | link ID, incoming lot, output batch, quantity, recipient, date, movement type, mock recall scope and reconciliation / پیوند بچ، مقدار، مقصد، نوع گردش | orphan link, unresolved reconciliation, inability to trace / عدم ردیابی |
| CAPA | finding ID, source, severity per scheme, containment, root cause, action owner, due date, evidence, effectiveness verification, closure authorization / یافته، شدت، علت، اقدام، اثربخشی | overdue open, ineffective action, no authorized closure / معوق یا اثربخشی نامشخص |
| Permits / مجوز | authority, permit ID, product/site scope, issue/expiry, official source, reviewer / مرجع، شماره، دامنه، تاریخ، شاهد | expired, scope mismatch, missing proof / انقضا یا فقدان شاهد |

## Regulatory matching / تطبیق مقررات
Match an observation to exactly one approved applicable specification for product/grade, process, matrix, jurisdiction, analytical method, unit, date and revision. If multiple requirements apply, retain all requirements and separate evaluation records; conflicting or overlapping revisions within one criterion require manual resolution. Date interval is [effective_from,effective_to), unless source defines another rule. Preserve numeric inclusivity, precision, detection qualifiers and measurement uncertainty decision rule. No generic safe limits. Status = UNVERIFIED if evidence missing; FAIL only with supported criterion and valid measurement. Calculated result is not batch disposition.
مشاهده با حد معتبر همان محصول، درجه، فرآیند، ماتریس، حوزه، روش، واحد و تاریخ تطبیق یابد. الزامات متعدد مستقل ارزیابی شوند؛ نسخه‌های متعارض یک معیار ارجاع شوند. مرز تاریخ نیمه‌باز مگر سند خلاف آن را تعیین کند. حد عمومی نساز. عدم شاهد = تأیید نشده. نتیجه محاسباتی مجوز آزادسازی نیست.

## Standards transition / گذار نسخه‌ها
- ISO 9001:2026 published 16 Sep 2026: https://committee.iso.org/standard/9001 . Publication does not immediately invalidate an existing certificate. Check current certification transition and contract.
- ISO 19011:2026 audit guidance: https://www.iso.org/standard/19011 . It is guidance, not a stand-alone certification claim.
- FSSC 22000 V7 released 1 May 2026; V6 audits permitted through 30 Apr 2027, per official FAQ https://www.fssc.com/fssc-22000/version-7-faq/ . Resolve actual audit date, sector/category, scheme, applicable PRPs and CB transition.
- Codex CXC 1-1969 and HACCP: https://codex.fao.org/codex-committees/general-subject-committees/CCFH/about . Use approved hazard analysis and jurisdiction-specific rules.
- IFDA/TTAC/INSO: require official controlled product-specific document, identifier, edition, validity, scope and approval. Public search did not establish product-specific limits; do not assume a law from ISO or foreign regulations.
- TÜV: identify issuing body, accreditation scope, scheme, certificate number and validity; audit classification depends on applicable scheme. Never claim TÜV conformity based on a dashboard score.

نسخه جدید ISO 9001 در ۱۶ سپتامبر ۲۰۲۶ منتشر شد؛ اعتبار گواهی قبلی را طبق برنامه گذار بررسی کن. ISO 19011 راهنمای ممیزی است. FSSC 22000 نسخه ۷ از ۱ مه ۲۰۲۶ منتشر شده و طبق FAQ رسمی ممیزی نسخه ۶ تا ۳۰ آوریل ۲۰۲۷ مجاز است. ضوابط مصوب و قابل اعمال سازمان غذا و دارو، تی‌تک و سازمان ملی استاندارد باید برای هر محصول احراز شوند. TÜV نهاد گواهی است و دامنه و اعتبار واقعی گواهی باید ثبت شود.
