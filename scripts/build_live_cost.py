"""P07-B2: single approved product/job costing from native source lines.
Not inventory valuation, statutory accounting, or a multi-product allocator.
"""
import argparse,json
from pathlib import Path
import xlsxwriter
from decimal import Decimal
from finance_math import d,cost,fixed_allocation
from consulting_engine import consult
from theme_engine import resolve
from format_engine import NativeStyles,fit_column
from layout_engine import merge_text,write_selector,approved_logo
from data_engine import native_checks
from formula_engine import ratio_formula,literal_criteria
from report_engine import quoted

CLASSES={
 "material_issue":("مصرف مواد","Material issue"),
 "material_return":("برگشت مواد","Material return"),
 "packaging_issue":("مصرف بسته‌بندی","Packaging issue"),
 "packaging_return":("برگشت بسته‌بندی","Packaging return"),
 "labor":("دستمزد مستقیم","Direct labor"),
 "variable":("سربار متغیر","Variable overhead"),
 "fixed_pool":("سربار ثابت قابل تسهیم","Fixed overhead pool"),
 "abnormal":("هزینه غیرعادی","Abnormal expense"),
}
SETTINGS={
 "opening_wip":("ارزش کار در جریان ابتدا","Opening WIP value"),
 "closing_wip":("ارزش کار در جریان پایان","Closing WIP value"),
 "byproduct_credit":("ارزش مصوب محصول جانبی","Approved by-product credit"),
 "normal_capacity":("ظرفیت نرمال","Normal capacity"),
 "actual_activity":("فعالیت واقعی","Actual activity"),
 "completed_qty":("مقدار سالم تکمیل‌شده","Completed good quantity"),
}

def prepare(req):
    allowed={"consult","design","entity","product","boundary","currency","scale","output_unit","activity_unit","demo_rows","demo_settings","demo_approved"}
    if not isinstance(req,dict) or set(req)-allowed:raise ValueError("Invalid costing request")
    plan=consult(req["consult"])
    if plan["mode"]!="build" or plan["domain"]!="finance" or not req["consult"].get("live",True):
        raise ValueError("Declare a live finance build")
    for k in ("entity","product","boundary","currency","scale","output_unit","activity_unit"):
        if not isinstance(req.get(k),str) or not req[k].strip():raise ValueError("Declare "+k)
    theme=resolve({**req.get("design",{}),"archetype":"finance","locale":plan["language"]})
    return plan,theme

def reference(rows,settings,approved):
    """Independent arithmetic. Approval is explicit, not verified reconciliation."""
    if not approved or set(settings)!=set(SETTINGS):return None
    s={k:d(v) for k,v in settings.items()}
    totals={k:Decimal(0) for k in CLASSES}
    for _,k,_,qty,rate in rows:totals[k]+=d(qty)*d(rate)
    material=totals["material_issue"]-totals["material_return"]
    packaging=totals["packaging_issue"]-totals["packaging_return"]
    if min(material,packaging)<0 or s["normal_capacity"]<=0:return None
    allocated,unallocated=fixed_allocation(totals["fixed_pool"],s["normal_capacity"],s["actual_activity"])
    components={"opening_wip":s["opening_wip"],"materials":material,"packaging":packaging,
        "labor":totals["labor"],"variable_overhead":totals["variable"],
        "allocated_fixed_overhead":allocated,"closing_wip":s["closing_wip"],
        "byproduct_credit":s["byproduct_credit"],"abnormal_expense":totals["abnormal"],
        "unallocated_overhead":unallocated,"completed_qty":s["completed_qty"]}
    try:result=cost(components)
    except ValueError:return None
    return {**result,"fixed_pool":totals["fixed_pool"]}

def build(path,req,*,demo=False):
    plan,theme=prepare(req)
    lang=plan["language"]
    t=lambda fa,en:fa if lang=="fa" else en if lang=="en" else fa+" / "+en
    label=lambda k:t(*CLASSES[k])
    rows=[];seen=set()
    for raw in req.get("demo_rows",[]) if demo else []:
        if not isinstance(raw,list) or len(raw)!=5:raise ValueError("Invalid fixture row")
        ident,k,unit,q,rate=raw
        if not isinstance(ident,str) or not ident.strip() or ident!=ident.strip() or "  " in ident or ident in seen:
            raise ValueError("Invalid unique line identifier")
        if k not in CLASSES or not isinstance(unit,str) or not unit.strip() or type(q) not in (int,float) or type(rate) not in (int,float):
            raise ValueError("Invalid fixture class/unit/value")
        d(q);d(rate);seen.add(ident);rows.append(raw)
    settings=req.get("demo_settings",{}) if demo else {}
    if not isinstance(settings,dict) or set(settings)-set(SETTINGS):raise ValueError("Invalid settings")
    for v in settings.values():
        if type(v) not in (int,float):raise ValueError("Use numeric settings")
        d(v)
    approved=req.get("demo_approved",False) if demo else False
    if type(approved) is not bool:raise ValueError("Approval must be boolean")
    expected=reference(rows,settings,approved)
    path=Path(path)
    if path.exists() or path.suffix.lower()!=".xlsx":raise ValueError("Choose new XLSX output")
    yes,no=t("تأیید شده","Approved"),t("باز","Open")
    valid,invalid=t("معتبر","Valid"),t("نامعتبر","Invalid")
    with xlsxwriter.Workbook(str(path),{"strings_to_formulas":False,"strings_to_urls":False}) as w:
        st=NativeStyles(w,theme)
        report=w.add_worksheet(t("گزارش","Report").replace(" / "," - "))
        data=w.add_worksheet(t("هزینه‌ها","Costs").replace(" / "," - "))
        cfg=w.add_worksheet(t("تنظیمات","Settings").replace(" / "," - "))
        dq="'"+data.name+"'!";cq="'"+cfg.name+"'!"
        for s in (report,data,cfg):
            s.hide_gridlines(2);s.set_zoom(100);s.set_default_row(22)
            s.set_landscape();s.set_paper(9);s.fit_to_pages(1,0);s.set_tab_color(theme["color"]["header"])
            if lang!="en":s.right_to_left()
        report.set_column("A:A",42 if lang=="bilingual" else 33)
        report.set_column("B:B",25);report.set_column("C:C",3);report.set_column("D:J",13)
        title=t("بهای تمام‌شده تولید","Manufacturing cost")
        logo=approved_logo(theme,max_width=135,max_height=36)
        if logo:
            merge_text(report,0,0,1,7,title,st.get("title"));merge_text(report,0,8,1,9,"",st.get("calculated"))
            stream,sx,sy=logo
            if report.insert_image(0,8,"logo",{"image_data":stream,"x_scale":sx,"y_scale":sy,"x_offset":4,"y_offset":4})!=0:
                raise ValueError("Logo embedding failed")
        else:merge_text(report,0,0,1,9,title,st.get("title"))
        report.set_row(0,23);report.set_row(1,16)
        merge_text(report,2,0,2,9," | ".join(req[k] for k in ("entity","product","boundary","currency","scale")),st.get("note"));report.set_row(2,30)
        report.write_url("D5","internal:"+dq+"A1",st.get("input","text"),t("ردیف هزینه","Cost lines"))
        report.write_url("G5","internal:"+cq+"A1",st.get("input","text"),t("تنظیمات","Settings"))
        merge_text(report,5,3,7,9,t("بهای تولید، بهای فروش‌رفته نیست. پس از تغییر داده، تأیید را بازبینی کنید.","Manufacturing cost is not COGS. Re-review approval after source changes."),st.get("note"))
        cfg.set_column("A:A",42);cfg.set_column("B:B",23);cfg.set_column("C:C",34);cfg.set_column("E:E",44)
        merge_text(cfg,0,0,0,2,t("مقادیر مستقل مصوب","Approved independent inputs"),st.get("title"));cfg.set_row(0,32)
        merge_text(cfg,1,0,1,2,t("ارزش موجودی و ظرفیت از سند معتبر؛ صفر را صریح وارد کنید.","Use supported inventory values and capacity; enter explicit zero."),st.get("note"));cfg.set_row(1,32)
        cfg.write_row("A4",[t("پارامتر","Parameter"),t("مقدار","Value"),t("واحد","Unit")],st.get("header"))
        for i,(k,names) in enumerate(SETTINGS.items(),4):
            cfg.write_string(i,0,t(*names),st.get("label"))
            fmt=st.get("input","number" if k in ("normal_capacity","actual_activity","completed_qty") else "currency")
            if k in settings:cfg.write_number(i,1,settings[k],fmt)
            else:cfg.write_blank(i,1,None,fmt)
            cfg.write_string(i,2,req["activity_unit"] if k in ("normal_capacity","actual_activity") else req["output_unit"] if k=="completed_qty" else req["currency"])
        cfg.data_validation("B5:B10",{"validate":"decimal","criteria":">=","value":0})
        cfg.write_string("A12",t("تأیید پوشش و تطبیق","Coverage and reconciliation approval"),st.get("label"))
        write_selector(cfg,11,1,[no,yes],yes if approved else no,st.get("input","text"))
        cfg.write_string("E4",t("طبقه هزینه","Cost class"),st.get("header"))
        for i,k in enumerate(CLASSES,4):cfg.write_string(i,4,label(k))
        w.define_name("CostClasses","="+cq+"$E$5:$E$12")
        names=[t("شناسه سند و ردیف","Document line ID"),t("طبقه هزینه","Cost class"),t("واحد ردیف","Line unit"),
               t("مقدار","Quantity"),t("نرخ واحد","Unit rate"),t("مبلغ","Amount"),t("وضعیت","Status")]
        ident,cl,unit,q,rate,amount,state=names
        merge_text(data,0,0,0,6,t("ردیف‌های خام هزینه","Raw cost lines"),st.get("title"));data.set_row(0,32)
        merge_text(data,1,0,1,6,t("مصرف و برگشت جدا؛ نرخ هم‌واحد با مقدار. هزینه غیرعادی در سایر طبقات تکرار نشود.","Separate issues/returns; rate matches line unit. Do not repeat abnormal cost in eligible classes."),st.get("note"));data.set_row(1,32)
        fmts=[st.get("input","text")]*3+[st.get("input","number"),st.get("input","currency"),st.get("calculated","currency"),st.get("calculated")]
        displayed=[[i,label(k),u,v,p] for i,k,u,v,p in rows]
        specs=[];fits=[]
        for j,h in enumerate(names):
            fit=fit_column(h,[v[j] for v in displayed if j<len(v)],kind=["identifier","description","text","number","currency","currency","status"][j])
            fits.append(fit);data.set_column(j,j,fit.width,fmts[j]);specs.append({"header":h,"header_format":st.get("header"),"format":fmts[j]})
        data.set_row(3,max(f.header_height for f in fits))
        ref=lambda h:"[[#This Row],["+h+"]]"
        base=native_checks("CostLines",[(ident,"identifier",True),(cl,"text",True),(unit,"text",True),(q,"number",True),(rate,"number",True)],[ident],valid=valid,invalid=invalid)
        check="OR("+",".join(f"EXACT({ref(cl)},{quoted(label(k))})" for k in CLASSES)+")"
        empty="COUNTA("+",".join(ref(h) for h in names[:5])+")=0"
        status=f'=IFERROR(IF({empty},"",IF(AND(EXACT({base[1:]},{quoted(valid)}),{check},{ref(q)}>=0,{ref(rate)}>=0,ISNUMBER({ref(q)}*{ref(rate)})),{quoted(valid)},{quoted(invalid)})),{quoted(invalid)})'
        calc=f'=IF(EXACT({ref(state)},{quoted(valid)}),{ref(q)}*{ref(rate)},"")'
        specs[-2]["formula"]=calc;specs[-1]["formula"]=status
        cap=max(2,len(rows));data.add_table(3,0,3+cap,6,{"name":"CostLines","style":None,"columns":specs})
        for i in range(cap):
            row=displayed[i] if i<len(displayed) else None
            if row:
                for j,v in enumerate(row):data.write(i+4,j,v,fmts[j])
            data.write_formula(i+4,5,calc,fmts[5],float(d(row[3])*d(row[4])) if row else "")
            data.write_formula(i+4,6,status,fmts[6],valid if row else "")
        data.data_validation("B5:B1048576",{"validate":"list","source":"=CostClasses"})
        data.data_validation("D5:E1048576",{"validate":"decimal","criteria":">=","value":0})
        data.conditional_format("G5:G1048576",{"type":"cell","criteria":"==","value":quoted(invalid),"format":st.get("danger")})
        data.freeze_panes(4,2);data.repeat_rows(3)
        report.write_string("A5",t("ردیف نامعتبر","Invalid lines"),st.get("label"))
        report.write_formula("B5",f'=COUNTIF(CostLines[{state}],{literal_criteria(invalid)})',st.get("calculated","integer"),0)
        report.conditional_format("B5",{"type":"cell","criteria":">","value":0,"format":st.get("danger")})
        def sumclass(k):return f'SUMIFS(CostLines[{amount}],CostLines[{state}],{literal_criteria(valid)},CostLines[{cl}],{literal_criteria(label(k))})'
        materials=sumclass("material_issue")+"-"+sumclass("material_return")
        packaging=sumclass("packaging_issue")+"-"+sumclass("packaging_return")
        sr=lambda n:cq+"$B$"+str(n)
        fixed=sumclass("fixed_pool")
        allocation=f'({fixed})*MIN({sr(9)}/{sr(8)},1)'
        # B5..B10 are six independently approved values. IFERROR prevents
        # division by zero in the readiness expression on incomplete settings.
        cogm=f'{sr(5)}+({materials})+({packaging})+{sumclass("labor")}+{sumclass("variable")}+({allocation})-{sr(6)}-{sr(7)}'
        gate=f'IFERROR(AND(EXACT({sr(12)},{quoted(yes)}),$B$5=0,COUNT({cq}$B$5:$B$10)=6,MIN({cq}$B$5:$B$10)>=0,{sr(8)}>0,({materials})>=0,({packaging})>=0,({cogm})>=0),FALSE)'
        report.write_string("A6",t("آمادگی گزارش","Report readiness"),st.get("label"))
        report.write_formula("B6","="+gate,None,expected is not None)
        merge_text(report,6,0,6,1,"",st.get("note"))
        report.write_formula("A7",f'=IF($B$6,{quoted(t("آماده","Ready"))},{quoted(t("نیازمند بررسی","Review required"))})',st.get("note"),t("آماده","Ready") if expected is not None else t("نیازمند بررسی","Review required"))
        report.write_row("A9",[t("جزء هزینه / شاخص","Cost component / KPI"),t("مقدار","Value")],st.get("header"));report.set_row(8,34)
        metrics=[
            ("opening_wip",t(*SETTINGS["opening_wip"]),sr(5)),
            ("materials",t("مواد مستقیم خالص","Net direct materials"),materials),
            ("packaging",t("بسته‌بندی خالص","Net packaging"),packaging),
            ("labor",label("labor"),sumclass("labor")),
            ("variable_overhead",label("variable"),sumclass("variable")),
            ("fixed_pool",label("fixed_pool"),fixed),
            ("allocated_fixed_overhead",t("سربار ثابت جذب‌شده","Allocated fixed overhead"),allocation),
            ("closing_wip",t(*SETTINGS["closing_wip"]),sr(6)),
            ("byproduct_credit",t(*SETTINGS["byproduct_credit"]),sr(7)),
            ("cogm",t("بهای تمام‌شده تولید","Cost of goods manufactured"),"SUM(B10:B14)+B16-B17-B18"),
            ("completed_qty",t(*SETTINGS["completed_qty"])+" ("+req["output_unit"]+")",sr(10)),
            ("unit_cost",t("بهای هر واحد","Cost per unit"),ratio_formula("B19","B20")[1:]),
            ("abnormal_expense",label("abnormal"),sumclass("abnormal")),
            ("unallocated_overhead",t("سربار جذب‌نشده","Unallocated overhead"),"B15-B16"),
            ("period_expense",t("هزینه جداگانه دوره","Separate period expense"),"SUM(B22:B23)"),
        ]
        for i,(k,name,expr) in enumerate(metrics,9):
            report.write_string(i,0,name,st.get("total" if k in ("cogm","unit_cost","period_expense") else "label"))
            fmt=st.get("calculated","number" if k=="completed_qty" else "currency")
            value=expected[k] if expected else None
            report.write_formula(i,1,f'=IF($B$6,{expr},"")',fmt,float(value) if value is not None else "")
        # Display positive eligible input cost components only; not a pie of COGM.
        chart=w.add_chart({"type":"bar"})
        cfg.write_row("G4",[t("جزء هزینه","Cost component"),t("مبلغ","Amount")],st.get("header"))
        cfg.set_column("G:G",30);cfg.set_column("H:H",22)
        rq="'"+report.name+"'!"
        for i,(k,rn) in enumerate([("materials",11),("packaging",12),("labor",13),("variable_overhead",14),("allocated_fixed_overhead",16)],4):
            cfg.write_string(i,6,metrics[rn-10][1])
            cfg.write_formula(i,7,f'=IF(ISNUMBER({rq}B{rn}),{rq}B{rn},NA())',None,float(expected[k]) if expected else "#N/A")
        chart.add_series({"name":t("هزینه واجد شرایط","Eligible cost"),"categories":[cfg.name,4,6,8,6],"values":[cfg.name,4,7,8,7],"fill":{"color":theme["color"]["actual"]}})
        chart.set_title({"name":t("اجزای هزینه مستقیم و سربار جذب‌شده","Direct and allocated cost components")})
        chart.set_x_axis({"min":0});chart.set_legend({"none":True});chart.show_blanks_as("gap");chart.set_size({"width":570,"height":320})
        report.insert_chart("D9",chart);report.freeze_panes(9,0);report.print_area("A1:J25")
        cfg.print_area("A1:E12");data.print_area(0,0,3+cap,6)
    return {"expected":expected,"visual_acceptance":"NOT RUN","source_status":plan["source_status"]}

if __name__=="__main__":
    p=argparse.ArgumentParser(description=__doc__);p.add_argument("request",type=Path);p.add_argument("output",type=Path);p.add_argument("--demo",action="store_true")
    a=p.parse_args();print(json.dumps(build(a.output,json.loads(a.request.read_text(encoding="utf-8")),demo=a.demo),ensure_ascii=False,default=str))
