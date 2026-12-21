# Industrial Excel workflows / راهنمای اکسل صنعتی

Excel Professional Master covers industrial guidance, data analysis, workbook design and construction, and the audit and repair of existing workbooks. A request can cover one department or a process that crosses production, warehouse, quality and finance. Begin with the decision or operation the workbook has to support.

## Choose the deliverable / انتخاب خروجی

| Request | Deliver |
|---|---|
| Teach me how | State required columns, record grain, method and Excel formulas. Work through a small example and show how to check the answer. |
| Analyze these records | Profile the source, reconcile coverage and totals, compute the answer and report exceptions with a reproducible method. Follow [data analysis](data-analysis.md). |
| Build my workbook | Define source tables, keys, independent settings and derived values. Build an editable XLSX using the smallest suitable structure. Use a matching [specialist builder](integrated-generation.md), the bespoke builder for supported schemas, or a tailored native workbook. |
| Repair my workbook | Inventory formulas, tables, queries, charts, connections, validation, macros and layout before editing. Work on a copy, limit the change to the requested scope and compare affected results and retained features. Follow [consulting workflow](consulting-workflow.md). |

## Practical routes / مسیرهای کاربردی

Each row identifies a starting grain, a calculation or control, and a way to verify it. Choose fields and measures based on the user's actual request.

| Area | Source grain and method | Independent check |
|---|---|---|
| Production and work study / تولید و زمان‌سنجی | Use one record per production run, equipment stop or labor segment as appropriate. Reconcile material input, good output, waste, WIP and other outputs. Aggregate paired numerator and denominator for waste and yield. Keep equipment time and person-hours separate. Follow [production engineering](production-planning.md). | A repeat pass contributes incremental waste. Intake weight is counted at receipt grain. Overlapping stops for one asset cannot consume the same minute twice. |
| Planning and capacity / برنامه‌ریزی و ظرفیت | Use one resource, day and shift per capacity record; reconcile demand, required and available minutes. Use the capacity builder when its resource assumptions fit. Follow [production engineering](production-planning.md). | Show overload and spare by day. Separate missing actuals, zero production, and unmatched plan dates. |
| Quality and traceability / کیفیت و ردیابی | Record lot, inspection and individual test at their own grains. Reference approved specification versions and keep quality decisions with the authorized reviewer. Follow [quality management](quality-management.md). | Reconcile expected tests with actual evidence. Keep untested, zero defects and out-of-limit observations distinct. |
| Maintenance / نگهداری و تعمیرات | Use asset master, work orders and equipment-stop events. Clip stop intervals to the report window and merge overlaps for the same asset before summing duration. Track preventive work against an approved due-date and close rule. | For one asset, stops 08:00–09:00 and 08:30–10:00 represent 120 minutes. An overlapping technician time record belongs to labor reporting. |
| Inventory and warehouse / موجودی و انبار | Record movements by item, site, lot and unit. Establish an opening balance, then sum signed receipts, issues and approved adjustments. Match transfers at both sites and handle unit conversions explicitly. | Reconcile opening + receipts − issues + adjustments against counted closing. Retain unmatched transfers and missing counts. |
| Procurement / خرید | Use purchase-order lines as the parent and receipts as detail. Aggregate accepted receipts by line before computing ordered − approved cancellations − accepted receipts. | An order of 100 with receipts of 30 and 20 and cancellation of 10 leaves 40 open. Keep excess receipts visible. |
| Logistics and sales / لجستیک و فروش | Use a delivery commitment or sales transaction according to the question. For OTIF, evaluate both approved tests at commitment grain, then divide qualifying commitments by eligible commitments. For sales use signed net components and an agreed period. | Multiple shipments can fulfill one commitment. Call out due commitments still open, returns and unclear eligibility according to the declared scope. |
| Finance and costing / مالی و بهای تمام‌شده | Use transaction, production job or cost-pool grain. Declare currency, scale, date basis and allocation policy. Reconcile net sales, inventory flows, WIP and work orders to appropriate ledgers. Follow [finance and costing](finance-costing.md). | Tie components back to source accounts. Mark incomplete periods and suppress unit cost when eligible output is zero. |
| HSE / ایمنی، بهداشت و محیط‌زیست | Track sites, observations, actions and evidence at distinct grains. Count overdue actions as of a declared date. Derive incident rates only with applicable definitions, scope and matched exposure data. | Keep unknown status and unverified evidence visible. Any regulatory threshold requires applicable controlled evidence. |
| Utilities and energy / انرژی و تأسیسات | Use meter and interval or reconciled meter-period records. Resolve resets, boundaries, units and upstream/downstream overlap. Pair energy and eligible output at the same scope before calculating intensity. | Reconcile meter deltas and explain any coverage gap before comparing production periods. |
| Workforce, projects and R&D / نیروی انسانی، پروژه و تحقیق‌وتوسعه | Choose employee-shift, task or trial grain. Keep schedule, actuals, approvals and measurements separate. Use the bespoke builder when the requested schema and expressions fit. | Check overnight shifts, missing actuals, unique sample IDs or repeated measurements according to the problem. |
| Cross-department management / مدیریت بین‌واحدی | Define each metric's source owner, unit, period, aggregation and decision. Reconcile supporting components before scorecard comparisons. Follow [enterprise architecture](enterprise-architecture.md). | Keep ratios weighted, monthly-only measures separate and units explicit. |

## Building and verification / ساخت و آزمون

Map headers and units with [raw-data preflight](raw-data-engine.md). Use one row per declared event and stable keys. When a relationship is one-to-many, aggregate detail before joining values at parent grain. For live calculations, use native tables with structured formulas and separate raw inputs from calculated fields. A refresh-based model needs an explicit refresh path and verified Excel compatibility. For standards, establish jurisdiction and applicability and use controlled evidence before applying a requirement. Follow [formula engineering](formula-engineering.md), [implementation QA](implementation-qa.md) and [source guidance](sources.md).

The consulting engine can suggest methods and report missing prerequisites. Its candidates are illustrative. Where the requested task has a different grain or policy, define a task-specific method and verify it against independently calculated examples. Document exceptions, coverage and actual Excel execution status before delivery.

[Persian shipment inspection and sorting](shipment-sorting-example.md) is a worked application of the production, quality and warehouse routes.
