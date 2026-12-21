"""P06: structured consulting decisions, recommendations and evidence gates.

The calling agent interprets the user's request, inspects source data, and
verifies current authoritative documents. This offline module does NOT infer
intent from free text, authenticate websites, or determine legal applicability.
"""
from dataclasses import dataclass
from datetime import date
from urllib.parse import urlsplit
from formula_engine import select_method

@dataclass(frozen=True)
class Recommendation:
    id: str
    fa: str
    en: str
    fields: tuple
    method: str
    unit: str
    aggregation: str
    display: str
    benefit: str
    priority: str="recommended"
    settings: tuple=()
    direction: str="neutral"

# Illustrative original operational definitions, not normative standards.
RULES={
    "production":(
        Recommendation("waste","درصد ضایعات وزنی","Weighted waste rate",("input_mass","waste_mass"),"weighted_ratio","fraction","sum waste / sum input","column","Compare unequal input quantities",direction="lower"),
        Recommendation("balance","مغایرت تراز مواد","Material balance variance",("opening_mass","input_mass","good_mass","waste_mass","other_output_mass","closing_mass"),"aggregate","mass","opening + input - good - waste - other output - closing","exception table","Find unreconciled material","essential"),
        Recommendation("labor_rate","بهره‌وری نیروی انسانی","Labor productivity",("input_mass","person_id","start","end","stop_minutes","labor_factor"),"labor","mass/person-hour","sum eligible mass / effective person-hours","comparison","Compare eligible processing effort",direction="higher"),
    ),
    "sales":(
        Recommendation("net_sales","فروش خالص","Net sales",("date","gross_sales","returns","discounts"),"aggregate","currency","sum gross sales - returns - discounts","line","Track sales after deductions"),
        Recommendation("return_rate","نرخ مرجوعی","Return rate",("gross_sales","returns"),"weighted_ratio","fraction","sum attributable returns / sum gross sales","column","Track amount-based returns",settings=("return_attribution",),direction="lower"),
    ),
    "inventory":(
        Recommendation("stock","موجودی قابل تطبیق","Reconciled stock",("item_id","opening_quantity","receipts","issues"),"aggregate","quantity","opening + receipts - issues per item/location","table","Reconcile stock movement","essential"),
        Recommendation("expiry","اقلام نزدیک انقضا","Approaching expiry",("item_id","lot_id","expiry_date","stock_quantity"),"aggregate","quantity","sum positive stock within approved warning window","exception table","Prioritize expiry review",settings=("as_of_date","expiry_warning_days")),
    ),
    "maintenance":(
        Recommendation("downtime","زمان توقف تجهیز","Equipment downtime",
            ("asset_id","event_id","start","end","stop_class"),"aggregate","minutes",
            "sum clipped, nonoverlapping stop intervals per asset and period","comparison",
            "Separate downtime from repair labor",settings=("report_period","stop_classification")),
        Recommendation("overdue_pm","سرویس پیشگیرانه معوق","Overdue preventive maintenance",
            ("work_order_id","asset_id","due_date","status"),"aggregate","count",
            "count unique eligible open PM work orders due before the as-of date","exception table",
            "Prioritize overdue work",settings=("as_of_date","open_pm_definition"),direction="lower"),
    ),
    "procurement":(
        Recommendation("open_po","مقدار باز سفارش خرید","Open purchase quantity",
            ("po_line_id","item_id","ordered_qty","cancelled_qty","accepted_received_qty","unit"),
            "aggregate","quantity by unit",
            "ordered less approved cancellation and accepted receipts per purchase line","exception table",
            "Reconcile partial receipts and find over-receipts",priority="essential",
            settings=("receipt_and_cancellation_policy",)),
    ),
    "logistics":(
        Recommendation("otif","تحویل به‌موقع و کامل","On-time in-full delivery",
            ("commitment_id","promised_at","delivered_at","committed_qty","delivered_qty"),
            "weighted_ratio","fraction",
            "count eligible commitments meeting both approved tests / count of eligible commitments",
            "comparison","Identify service shortfalls",
            settings=("eligibility_definition","on_time_rule","in_full_rule"),direction="higher"),
    ),
    "hse":(
        Recommendation("overdue_actions","اقدام اصلاحی معوق ایمنی","Overdue safety actions",
            ("action_id","site_id","due_date","status"),"aggregate","count",
            "count unique open actions due before the approved as-of date","exception table",
            "Follow up outstanding actions",priority="essential",
            settings=("as_of_date","open_status_definition"),direction="lower"),
    ),
    "utilities":(
        Recommendation("energy_intensity","شدت مصرف انرژی","Energy intensity",
            ("period","boundary_id","energy_kwh","eligible_output","output_unit"),"weighted_ratio",
            "kWh per eligible output unit",
            "sum reconciled energy / sum eligible output for a consistent boundary and unit",
            "line","Compare comparable energy intensity",
            settings=("energy_boundary","output_definition","meter_reconciliation"),direction="lower"),
    ),
    "finance":(
        Recommendation("variance","انحراف بودجه","Budget variance",("category","actual_amount"),"aggregate","currency","approved budget - actual amount per category","comparison","Explain budget differences",settings=("budget","currency")),
        Recommendation("expenses","هزینه به تفکیک گروه","Spending by category",("date","category","actual_amount"),"aggregate","currency","sum signed expense per category and period","bar","Identify major expenses",settings=("currency",)),
    ),
    "project":(
        Recommendation("overdue","کارهای باز معوق","Overdue open tasks",("task_id","due_date","status"),"aggregate","count","count open tasks with due date before as-of date","exception table","Prioritize late tasks",settings=("as_of_date","open_status_definition")),
        Recommendation("completion","نرخ تکمیل","Completion rate",("task_id","status"),"weighted_ratio","fraction","completed eligible tasks / eligible tasks","column","Track agreed task completion",settings=("eligible_task_definition","completed_status_definition"),direction="higher"),
    ),
    "research":(
        Recommendation("missing","مشاهدات مفقود","Missing measurements",("sample_id","measurement"),"aggregate","count","count absent required measurements","exception table","Review completeness","essential"),
        Recommendation("distribution","توزیع مشاهدات","Observation distribution",("measurement",),"aggregate","source unit","distribution of eligible observations","histogram","Review spread and shape",settings=("measurement_unit","eligibility_definition")),
    ),
    "quality":(
        Recommendation("nonconformance","نرخ عدم انطباق","Nonconformance rate",("inspected_count","nonconforming_count"),"weighted_ratio","fraction","sum nonconforming units / sum inspected units","comparison","Compare inspection outcomes",direction="lower"),
        Recommendation("limit_review","بررسی حدود مصوب","Approved limit review",("measurement","measurement_unit"),"aggregate","source unit","compare individual observations with applicable approved limits","exception table","Retain individual excursions","essential",settings=("approved_limits","applicable_source")),
    ),
    "register":(
        Recommendation("duplicates","کنترل شناسه تکراری","Duplicate identity check",("record_id",),"lookup","count","flag all records with repeated declared identity","conditional formatting","Prevent duplicate records","essential"),
    ),
    "general":(),
}

SOURCE_ROUTES={
    "production":("manufacturing","report_design"),
    "quality":("quality","measurement"),
    "inventory":("supply_chain",),
    "maintenance":("asset_management","manufacturing"),
    "procurement":("supply_chain","procurement_policy"),
    "logistics":("supply_chain","service_contract"),
    "hse":("occupational_safety",),
    "utilities":("energy_management","measurement"),
    "finance":("accounting",),
    "research":("study_method",),
    "sales":("accounting",),
    "project":(), "register":(), "general":(),
}
def strings(values):
    if not isinstance(values,(list,tuple)) or any(not isinstance(v,str) or not v.strip() for v in values):
        raise ValueError("Expected explicit text list")
    if len(set(values))!=len(values):raise ValueError("Duplicate list entries")
    return set(values)

def source_gate(record, *, as_of):
    """Metadata check only. Public overview never authorizes a binding threshold."""
    if type(as_of) is not date:raise ValueError("Explicit review date required")
    allowed={"publisher","url","document_id","edition","access_date","effective_date",
             "jurisdiction","scope","kind","applicability","access","approved","binding"}
    if not isinstance(record,dict) or set(record)-allowed:raise ValueError("Invalid source record")
    required=("publisher","url","document_id","edition","access_date","effective_date","jurisdiction","scope")
    missing=[k for k in required if not isinstance(record.get(k),str) or not record[k].strip()]
    if missing:return {"status":"unverified","missing":missing,"threshold_ready":False}
    try:
        u=urlsplit(record["url"])
        accessed=date.fromisoformat(record["access_date"])
        effective=date.fromisoformat(record["effective_date"])
        if u.scheme!="https" or not u.hostname or u.username or u.password or accessed>as_of:
            raise ValueError("Invalid source evidence")
    except ValueError:
        return {"status":"unverified","missing":["valid source URL/date"],"threshold_ready":False}
    kind=record.get("kind")
    if kind not in ("law","contract","voluntary_standard","guidance","internal"):
        raise ValueError("Declare source authority type")
    if record.get("applicability")!="confirmed" or effective>as_of:
        return {"status":"applicability_pending","missing":[],"threshold_ready":False}
    access=record.get("access")
    if access not in ("overview","controlled_text"):
        return {"status":"unverified","missing":["inspected evidence"],"threshold_ready":False}
    ready=access=="controlled_text" and record.get("approved") is True and record.get("binding") is True and kind!="guidance"
    return {"status":"recorded_controlled_text" if access=="controlled_text" else "recorded_overview",
            "missing":[],"threshold_ready":ready,"authenticated_by_engine":False}

def consult(request):
    """Return a transparent plan, not a workbook or invented business metric."""
    allowed={"mode","goal","domain","fields","settings","capabilities","live","minimal","language","calendar","jurisdiction","regulated","food","custom"}
    if not isinstance(request,dict) or set(request)-allowed:raise ValueError("Invalid request")
    mode=request.get("mode");domain=request.get("domain")
    if mode not in ("advice","analysis","build","repair") or domain not in RULES:
        raise ValueError("Agent must declare request mode and domain")
    if not isinstance(request.get("goal"),str) or not request["goal"].strip():raise ValueError("Goal required")
    lang=request.get("language","fa")
    if lang not in ("fa","en","bilingual"):raise ValueError("Invalid language")
    calendar=request.get("calendar","gregorian")
    if calendar not in ("gregorian","jalali","none"):raise ValueError("Invalid calendar")
    for k in ("live","minimal","regulated","food"):
        if k in request and type(request[k]) is not bool:raise ValueError("Boolean setting required")
    fields=strings(request.get("fields",[]));settings=strings(request.get("settings",[]))
    caps=request.get("capabilities",[])
    select_method("input_table",capabilities=caps) # validate capability tokens
    rules=list(RULES[domain])
    custom=request.get("custom",[])
    if not isinstance(custom,list):raise ValueError("Custom recommendations must be a list")
    for raw in custom:
        if not isinstance(raw,dict):raise ValueError("Invalid custom recommendation")
        try:
            rule=Recommendation(**raw)
        except TypeError as exc:raise ValueError("Invalid custom definition") from exc
        strings(rule.fields);strings(rule.settings)
        if any(not isinstance(v,str) or not v.strip() for v in (rule.id,rule.fa,rule.en,rule.method,rule.unit,rule.aggregation,rule.display,rule.benefit)):
            raise ValueError("Incomplete custom definition")
        rules.append(rule)
    if len({r.id for r in rules})!=len(rules):raise ValueError("Duplicate recommendation ID")
    suggestions=[]
    for rule in rules:
        if rule.priority not in ("essential","recommended","optional") or rule.direction not in ("higher","lower","neutral"):
            raise ValueError("Invalid priority or direction")
        if request.get("minimal") and rule.priority!="essential":continue
        absent=[x for x in rule.fields if x not in fields]
        pending=[x for x in rule.settings if x not in settings]
        method=select_method(rule.method,capabilities=caps,live=request.get("live",True))
        suggestions.append({"id":rule.id,"label":rule.fa if lang=="fa" else rule.en if lang=="en" else rule.fa+" / "+rule.en,
            "benefit":rule.benefit,"priority":rule.priority,"unit":rule.unit,"direction":rule.direction,
            "definition":rule.aggregation,"method":method.name,"update":method.update,"display":rule.display,
            "required_fields":list(rule.fields),"missing_fields":absent,"missing_settings":pending,
            "status":"prerequisites_missing" if absent or pending else "candidate_ready",
            "threshold":None,"implementation_authorized":False})
    suggestions.sort(key=lambda v:({"essential":0,"recommended":1,"optional":2}[v["priority"]],v["status"]!="candidate_ready"))
    routes=list(SOURCE_ROUTES[domain])
    if request.get("food"):routes.append("food_safety")
    if request.get("regulated"):routes.append("applicable_regulator")
    if request.get("jurisdiction")=="IR":routes.append("iran_authority_if_applicable")
    return {"mode":mode,"goal":request["goal"],"language":lang,"calendar":calendar,"domain":domain,
            "action":{"advice":"teach exact steps","analysis":"reconcile source records and report findings",
                      "build":"build editable workbook","repair":"preserve and audit original; save separate copy"}[mode],
            "recommendations":suggestions[:6],"remaining_recommendation_count":max(0,len(suggestions)-6),
            "source_routes":routes,"source_status":"verification_required" if routes else "no domain source route selected",
            "automatic_dashboard":False,"release_authorized":False}
