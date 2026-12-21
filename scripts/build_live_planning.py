"""P07-C pilot: one homogeneous resource pool, one nonoverlapping allocation per day.
Capacity analysis, not a finite-capacity scheduler or automatic labor attendance.
"""
import argparse,json
from datetime import date
from decimal import Decimal
from pathlib import Path
import xlsxwriter
from consulting_engine import consult
from theme_engine import resolve
from format_engine import NativeStyles,fit_column
from layout_engine import merge_text,write_selector,approved_logo
from report_engine import Period,validate_periods,quoted
from formula_engine import literal_criteria,ratio_formula,number
from build_live_pair import serial

FIELDS=[
 ("date","تاریخ میلادی","Gregorian date"),
 ("plan","مقدار برنامه","Planned good quantity"),
 ("std","نفردقیقه استاندارد هر واحد","Standard person-min/unit"),
 ("setup","نفردقیقه آماده‌سازی","Setup person-min"),
 ("capacity","نفردقیقه ظرفیت قابل استفاده","Available person-min"),
 ("actual","مقدار سالم واقعی","Actual good quantity"),
 ("attendance","نفردقیقه حضور","Attendance person-min"),
 ("exclusion","نفردقیقه استثنا","Excluded person-min"),
 ("direct","نفردقیقه مستقیم","Direct person-min"),
 ("support","نفردقیقه پشتیبانی ضروری","Necessary support person-min"),
 ("loss","نفردقیقه پرت قابل اجتناب","Avoidable loss person-min"),
 ("unclassified","نفردقیقه نامشخص","Unclassified person-min"),
 ("plan_status","وضعیت برنامه","Plan status"),
 ("actual_status","وضعیت عملکرد","Actual status"),
 ("required","نفردقیقه لازم","Required person-min"),
 ("overload","نفردقیقه کمبود ظرفیت","Overload person-min"),
 ("spare","نفردقیقه ظرفیت مازاد","Spare person-min"),
 ("net","نفردقیقه خالص","Net person-min"),
 ("matched_plan","برنامه دارای عملکرد","Plan with actual"),
 ("matched_actual","عملکرد دارای برنامه","Actual with plan"),
]
def prepare(req):
    if not isinstance(req,dict) or set(req)-{"consult","design","scope","unit","periods","time_tolerance","demo_rows"}:
        raise ValueError("Invalid planning request")
    plan=consult(req["consult"])
    if plan["mode"]!="build" or not req["consult"].get("live",True):raise ValueError("Live build required")
    for k in ("scope","unit"):
        if not isinstance(req.get(k),str) or not req[k].strip():raise ValueError("Declare "+k)
    tol=number(req["time_tolerance"])
    if not 0<=tol<=1:raise ValueError("Declare approved time tolerance, 0..1 person-minute")
    periods=[Period(p["label"],date.fromisoformat(p["start"]),date.fromisoformat(p["end"])) for p in req["periods"]]
    validate_periods(periods)
    if not 3<=len(periods)<=12 or any(a.end!=b.start for a,b in zip(periods,periods[1:])):raise ValueError("3..12 consecutive reporting windows required")
    for p in periods:serial(p.start);serial(p.end)
    return plan,resolve({**req.get("design",{}),"locale":plan["language"],"archetype":"planning"}),periods,tol

def evaluate(row,tol):
    """Independent Decimal calculation. None means a missing whole block."""
    if len(row)!=12:raise ValueError("Wrong row width")
    def block(values):
        if all(v is None for v in values):return None
        nums=[number(v) for v in values]
        if min(nums)<0:raise ValueError("Negative input")
        return nums
    p=block(row[1:5]);a=block(row[5:12])
    if p is None and a is None:raise ValueError("Date without a block")
    out={}
    if p:
        qty,std,setup,cap=p
        if std<=0:raise ValueError("Positive approved standard required")
        required=qty*std+setup
        out.update(plan=qty,capacity=cap,required=required,overload=max(required-cap,0),spare=max(cap-required,0))
    if a:
        qty,att,exc,direct,support,loss,unknown=a
        if exc>att or abs(att-sum(a[2:]))>tol:raise ValueError("Unreconciled attendance")
        out.update(actual=qty,attendance=att,net=att-exc,direct=direct,support=support,loss=loss,unclassified=unknown)
    if p and a:out.update(matched_plan=p[0],matched_actual=a[0])
    return out

def summarize(rows,period,tol):
    data=[evaluate(r,tol) for r in rows if period.start<=r[0]<period.end]
    out={}
    for k in ("plan","capacity","required","overload","spare","actual","attendance","net","direct","support","loss","unclassified","matched_plan","matched_actual"):
        vals=[v[k] for v in data if k in v]
        out[k]=sum(vals,Decimal(0)) if vals else None
    for k,field in (("plan_count","plan"),("actual_count","actual"),("matched_count","matched_plan")):
        out[k]=sum(field in v for v in data)
    for k,num,den in (("load","required","capacity"),("achievement","matched_actual","matched_plan"),("loss_rate","loss","net")):
        out[k]=out[num]/out[den] if out[num] is not None and out[den] is not None and out[den]>0 else None
    return out

def build(path,req,*,demo=False):
    plan,theme,periods,tol=prepare(req);lang=plan["language"]
    t=lambda fa,en:fa if lang=="fa" else en if lang=="en" else fa+" / "+en
    all_label=t("کل دوره","All periods")
    overall=Period(all_label,periods[0].start,periods[-1].end)
    validate_periods([overall]+periods)
    rows=[];seen=set()
    for raw in req.get("demo_rows",[]) if demo else []:
        if not isinstance(raw,list) or len(raw)!=12:raise ValueError("Wrong fixture width")
        dt=date.fromisoformat(raw[0])
        if dt in seen or not overall.start<=dt<overall.end:raise ValueError("Duplicate or out-of-scope day")
        if any(v is not None and type(v) not in (int,float) for v in raw[1:]):raise ValueError("Native numbers required")
        row=[dt,*raw[1:]];evaluate(row,tol);rows.append(row);seen.add(dt)
    expected=summarize(rows,overall,tol)
    path=Path(path)
    if path.exists() or path.suffix.lower()!=".xlsx":raise ValueError("Choose new XLSX")
    h={k:t(fa,en) for k,fa,en in FIELDS};keys=list(h);valid,invalid=t("معتبر","Valid"),t("نامعتبر","Invalid")
    with xlsxwriter.Workbook(str(path),{"strings_to_formulas":False,"strings_to_urls":False}) as w:
        st=NativeStyles(w,theme)
        rep=w.add_worksheet(t("گزارش","Report").replace(" / "," - "))
        data=w.add_worksheet(t("ثبت روزانه","Daily input").replace(" / "," - "))
        cfg=w.add_worksheet(t("دوره‌ها","Periods").replace(" / "," - "))
        rq="'"+rep.name+"'!";dq="'"+data.name+"'!";cq="'"+cfg.name+"'!"
        for s in (rep,data,cfg):
            s.hide_gridlines(2);s.set_zoom(100);s.set_default_row(21);s.set_landscape();s.set_paper(9);s.fit_to_pages(1,0)
            s.set_tab_color(theme["color"]["header"])
            if lang!="en":s.right_to_left()
        rep.set_column("A:A",40 if lang=="bilingual" else 34);rep.set_column("B:B",23);rep.set_column("C:D",19)
        rep.set_column("E:E",3);rep.set_column("F:L",13)
        title=t("برنامه‌ریزی و ظرفیت تولید","Production planning and capacity")
        logo=approved_logo(theme,max_width=140,max_height=36)
        if logo:
            merge_text(rep,0,0,1,9,title,st.get("title"));merge_text(rep,0,10,1,11,"",st.get("calculated"))
            stream,sx,sy=logo
            if rep.insert_image(0,10,"logo",{"image_data":stream,"x_scale":sx,"y_scale":sy})!=0:raise ValueError("Logo embedding failed")
        else:merge_text(rep,0,0,1,11,title,st.get("title"))
        rep.set_row(0,23);rep.set_row(1,16)
        merge_text(rep,2,0,2,11,req["scope"]+" | "+req["unit"]+" | "+(t("نمونه ساختگی","Synthetic example") if demo else t("داده خام","Raw input")),st.get("note"));rep.set_row(2,30)
        rep.write_string("A5",t("دوره","Period"),st.get("label"));rep.write_string("B5",all_label,st.get("input","text"))
        rep.write_url("F5","internal:"+dq+"A1",st.get("input","text"),t("ثبت روزانه","Daily input"))
        merge_text(rep,5,5,7,11,t("یک ردیف برای هر روزِ یک دامنه منابع همگن. گزارش فقط روزهای ثبت‌شده است؛ زمان‌بندی محدود نیست.","One row/day in one homogeneous resource pool. Recorded days only; not finite scheduling."),st.get("note"))
        cfg.set_column("A:C",24);cfg.set_column("E:E",35);cfg.set_column("F:F",22)
        cfg.write_row("A4",[t("دوره","Period"),t("شروع","Start"),t("پایان انحصاری","Exclusive end")],st.get("header"))
        for i,p in enumerate([overall]+periods,4):
            cfg.write_string(i,0,p.label);cfg.write_datetime(i,1,p.start,st.get("calculated","date"));cfg.write_datetime(i,2,p.end,st.get("calculated","date"))
        last=5+len(periods)
        w.define_name("PlanningPeriods","="+cq+"$A$5:$A$"+str(last))
        rep.data_validation("B5",{"validate":"list","source":"=PlanningPeriods","ignore_blank":False})
        cfg.write_string("E5",t("تلورانس تطبیق نفردقیقه","Person-minute reconciliation tolerance"))
        cfg.write_number("F5",float(tol),st.get("calculated","number"))
        checks=[f"SUMPRODUCT(--EXACT(PlanningPeriods,{rq}$B$5))=1",f"{cq}$F$5={float(tol)}"]
        for i,p in enumerate([overall]+periods,5):
            checks.extend([f"EXACT({cq}$A{i},{quoted(p.label)})",f"{cq}$B{i}={serial(p.start)}",f"{cq}$C{i}={serial(p.end)}"])
        cfg.write_formula("F1","=IFERROR(AND("+",".join(checks)+"),FALSE)",None,True)
        ready=cq+"$F$1"
        for col,src,v in (("B","B",overall.start),("D","C",overall.end)):
            rng=cq+"$"+src+"$5:$"+src+"$"+str(last)
            rep.write_formula(col+"6",f'=IF({ready},INDEX({rng},MATCH($B$5,PlanningPeriods,0)),"")',st.get("calculated","date"),serial(v))
        rep.write_string("A6",t("شروع","Start"),st.get("label"));rep.write_string("C6",t("تا قبل از","Before"),st.get("label"))
        merge_text(data,0,0,0,len(keys)-1,t("برنامه و عملکرد روزانه","Daily plan and execution"),st.get("title"));data.set_row(0,32)
        merge_text(data,1,0,1,len(keys)-1,t("بلوک برنامه و عملکرد مستقل است؛ هر بلوک ثبت‌شده باید کامل باشد. صفر صریح مجاز است.","Plan and actual blocks are independent; each entered block must be complete. Explicit zero allowed."),st.get("note"));data.set_row(1,28)
        fmts=[st.get("input","date")]+[st.get("input","number")]*11+[st.get("calculated")]*2+[st.get("calculated","number")]*6
        specs=[];fits=[]
        for j,k in enumerate(keys):
            f=fit_column(h[k],[row[j] for row in rows if j<12],kind="date" if j==0 else "status" if j in (12,13) else "number",density=st.density)
            fits.append(f);data.set_column(j,j,f.width,fmts[j]);specs.append({"header":h[k],"header_format":st.get("header"),"format":fmts[j]})
        data.set_row(3,max(f.header_height for f in fits))
        x=lambda k:"[[#This Row],["+h[k]+"]]"
        col=lambda k:"PlanDaily["+h[k]+"]"
        dt=x("date");pfields=keys[1:5];afields=keys[5:12]
        pvals=",".join(map(x,pfields));avals=",".join(map(x,afields))
        identity=f"AND(ISNUMBER({dt}),{dt}=INT({dt}),{dt}>={serial(overall.start)},{dt}<{serial(overall.end)},COUNTIF({col('date')},{dt})=1)"
        anyraw="COUNTA("+",".join(map(x,keys[:12]))+")"
        pc=f"AND({identity},COUNT({pvals})=4,MIN({pvals})>=0,{x('std')}>0)"
        ac=f"AND({identity},COUNT({avals})=7,MIN({avals})>=0,{x('exclusion')}<={x('attendance')},ABS({x('attendance')}-SUM({','.join(map(x,afields[2:]))}))<={cq}$F$5)"
        formulas={}
        for k,vals,check,other in (("plan_status",pvals,pc,avals),("actual_status",avals,ac,pvals)):
            formulas[k]=f'=IFERROR(IF({anyraw}=0,"",IF(COUNTA({vals})=0,IF(COUNTA({other})=0,{quoted(invalid)},""),IF({check},{quoted(valid)},{quoted(invalid)}))),{quoted(invalid)})'
        pg=f"EXACT({x('plan_status')},{quoted(valid)})";ag=f"EXACT({x('actual_status')},{quoted(valid)})"
        for k,gate,expr in (("required",pg,f"{x('plan')}*{x('std')}+{x('setup')}"),
                            ("overload",pg,f"MAX({x('required')}-{x('capacity')},0)"),
                            ("spare",pg,f"MAX({x('capacity')}-{x('required')},0)"),
                            ("net",ag,f"{x('attendance')}-{x('exclusion')}"),
                            ("matched_plan",f"AND({pg},{ag})",x("plan")),
                            ("matched_actual",f"AND({pg},{ag})",x("actual"))):
            formulas[k]=f'=IF({gate},{expr},"")'
        for k,f in formulas.items():specs[keys.index(k)]["formula"]=f
        cap=max(2,len(rows));data.add_table(3,0,3+cap,len(keys)-1,{"name":"PlanDaily","style":None,"columns":specs})
        for i in range(cap):
            row=rows[i] if i<len(rows) else None;values=evaluate(row,tol) if row else {}
            if row:
                data.write_datetime(i+4,0,row[0],fmts[0])
                for j,v in enumerate(row[1:],1):
                    if v is not None:data.write_number(i+4,j,v,fmts[j])
            for k,f in formulas.items():
                v=(valid if ("plan" if k=="plan_status" else "actual") in values else "") if k.endswith("status") else values.get(k)
                data.write_formula(i+4,keys.index(k),f,fmts[keys.index(k)],float(v) if isinstance(v,Decimal) else v if v is not None else "")
        data.data_validation(4,1,1048575,11,{"validate":"decimal","criteria":">=","value":0})
        data.conditional_format("M5:N1048576",{"type":"cell","criteria":"==","value":quoted(invalid),"format":st.get("danger")})
        data.freeze_panes(4,1);data.repeat_rows(3)
        rep.write_string("A8",t("بلوک‌های نامعتبر کل","All invalid blocks"),st.get("label"))
        rep.write_formula("B8",f'=COUNTIF({col("plan_status")},{literal_criteria(invalid)})+COUNTIF({col("actual_status")},{literal_criteria(invalid)})',st.get("calculated","integer"),0)
        scope=f'{col("date")},">="&$B$6,{col("date")},"<"&$D$6'
        criteria=lambda k:f'{col(k)},{literal_criteria(valid)},{scope}'
        pcrit=criteria("plan_status");acrit=criteria("actual_status");mcrit=f'{col("plan_status")},{literal_criteria(valid)},{acrit}'
        groups={"plan_count":pcrit,"actual_count":acrit,"matched_count":mcrit}
        metrics=[("plan_count",t("روزهای دارای برنامه","Planned days")),("actual_count",t("روزهای دارای عملکرد","Actual days")),("matched_count",t("روزهای مشترک","Matched days")),
                 *[(k,h[k]) for k in ("plan","actual","capacity","required","overload","spare","attendance","net","direct","support","loss","unclassified","matched_plan","matched_actual")],
                 ("load",t("نسبت بار به ظرفیت","Load / capacity")),("achievement",t("تحقق برنامه در روزهای مشترک","Matched plan achievement")),("loss_rate",t("نرخ پرت از زمان خالص","Loss / net time"))]
        pos={k:11+i for i,(k,_) in enumerate(metrics)}
        for k,label in metrics:
            rn=pos[k];rep.write_string(rn-1,0,label,st.get("label"))
            if k in groups:expr=f'IF({ready},COUNTIFS({groups[k]}),"")'
            elif k in ("load","achievement","loss_rate"):
                n,d={"load":("required","capacity"),"achievement":("matched_actual","matched_plan"),"loss_rate":("loss","net")}[k]
                expr=ratio_formula("B"+str(pos[n]),"B"+str(pos[d]))[1:]
            else:
                crit=mcrit if k.startswith("matched_") else pcrit if k in ("plan","capacity","required","overload","spare") else acrit
                expr=f'IF(AND({ready},$B$8=0,COUNTIFS({crit})>0),SUMIFS({col(k)},{crit}),"")'
            v=expected[k];rep.write_formula(rn-1,1,"="+expr,st.get("calculated","integer" if k in groups else "percent" if k in ("load","achievement","loss_rate") else "number"),float(v) if v is not None else "")
        rep.conditional_format("B8",{"type":"cell","criteria":">","value":0,"format":st.get("danger")})
        # Chart uses selected date scope AND each configured trend window.
        cfg.write_row("H4",[t("دوره","Period"),t("ظرفیت","Capacity"),t("بار لازم","Required load")],st.get("header"));cfg.set_column("H:J",20)
        for i,p in enumerate(periods,4):
            cfg.write_string(i,7,p.label)
            crit=f'{col("plan_status")},{literal_criteria(valid)},{col("date")},">="&{rq}$B$6,{col("date")},"<"&{rq}$D$6,{col("date")},">="&{serial(p.start)},{col("date")},"<"&{serial(p.end)}'
            ref=summarize(rows,p,tol)
            for j,k in ((8,"capacity"),(9,"required")):
                v=ref[k];cfg.write_formula(i,j,f'=IF(AND({ready},{rq}$B$8=0,COUNTIFS({crit})>0),SUMIFS({col(k)},{crit}),NA())',None,float(v) if v is not None else "#N/A")
        chart=w.add_chart({"type":"column"})
        for j,k,color in ((8,"capacity",theme["color"]["budget"]),(9,"required",theme["color"]["actual"])):
            chart.add_series({"name":h[k],"categories":[cfg.name,4,7,3+len(periods),7],"values":[cfg.name,4,j,3+len(periods),j],"fill":{"color":color}})
        chart.set_title({"name":t("بار کاری و ظرفیت دوره‌ای","Period load and capacity")});chart.set_y_axis({"min":0});chart.set_legend({"position":"bottom"})
        chart.show_blanks_as("gap");chart.set_size({"width":590,"height":330});rep.insert_chart("F11",chart)
        rep.freeze_panes(10,0);rep.print_area("A1:L30");data.print_area(0,0,3+cap,len(keys)-1)
    return {"expected":expected,"visual_acceptance":"NOT RUN"}

if __name__=="__main__":
    p=argparse.ArgumentParser(description=__doc__);p.add_argument("request",type=Path);p.add_argument("output",type=Path);p.add_argument("--demo",action="store_true")
    a=p.parse_args();print(json.dumps(build(a.output,json.loads(a.request.read_text(encoding="utf-8")),demo=a.demo),ensure_ascii=False,default=str))
