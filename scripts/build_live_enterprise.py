"""P07-E: selected organizational KPIs from reviewed monthly components.
Not a source-system integration or automatic extraction from raw operational logs.
"""
import argparse,json
from pathlib import Path
from decimal import Decimal
import xlsxwriter
from enterprise_math import catalog,evaluate,rollup,number
from consulting_engine import consult
from theme_engine import resolve
from format_engine import NativeStyles,fit_column
from layout_engine import merge_text,approved_logo
from formula_engine import literal_criteria
from report_engine import quoted

def prepare(req):
    allowed={"consult","design","scope","currency","period_label","metrics","months","demo_rows","benchmarks"}
    if not isinstance(req,dict) or set(req)-allowed:raise ValueError("Invalid scorecard request")
    plan=consult(req["consult"])
    if plan["mode"]!="build" or not req["consult"].get("live",True):raise ValueError("Live build required")
    for k in ("scope","currency","period_label"):
        if not isinstance(req.get(k),str) or not req[k].strip():raise ValueError("Declare "+k)
    ids=req["metrics"];registry=catalog()
    if not isinstance(ids,list) or not 1<=len(ids)<=30 or len(set(ids))!=len(ids) or any(k not in registry for k in ids):raise ValueError("Select 1..30 distinct catalogue metrics")
    months=req["months"]
    if not isinstance(months,list) or len(months)!=12 or any(not isinstance(m,str) or not m.strip() or any(c in m for c in "*?~") for m in months) or len({m.casefold() for m in months})!=12:raise ValueError("Declare twelve distinct month labels")
    benchmarks=req.get("benchmarks",{})
    if not isinstance(benchmarks,dict) or set(benchmarks)-set(ids):raise ValueError("Unknown benchmark metric")
    for mid,v in benchmarks.items():
        k=registry[mid]
        if not isinstance(v,dict) or set(v)!={"target","limit","source","approved_by","monthly_scope_confirmed"} or v["monthly_scope_confirmed"] is not True or k["direction"]=="neutral":
            raise ValueError("Approved monthly benchmark contract required")
        if any(not isinstance(v[x],str) or not v[x].strip() for x in ("source","approved_by")):raise ValueError("Evidence required")
        for x in ("target","limit"):
            if type(v[x]) not in (int,float):raise ValueError("Native numeric benchmark required")
            n=number(v[x])
            if k["allow_negative"]!="1" and n<0 or k["bounded_fraction"]=="1" and not 0<=n<=1:raise ValueError("Benchmark outside metric domain")
        if (v["target"]<v["limit"] if k["direction"]=="higher" else v["target"]>v["limit"]):raise ValueError("Target less demanding than limit")
    return plan,resolve({**req.get("design",{}),"locale":plan["language"]}),[registry[k] for k in ids],months

def reference(defs,rows,months):
    """Exact month coverage; no averaging monthly rates or summing snapshots."""
    out={}
    seen=set()
    for row in rows:
        key=(row["metric_id"],row["month"])
        if key in seen:raise ValueError("Duplicate metric/month")
        seen.add(key)
    for k in defs:
        selected=[r for r in rows if r["metric_id"]==k["id"] and r["month"] in months]
        out[k["id"]]={"actual":rollup(k,selected,months),
                       "reviewed":sum(evaluate(k,r)["actual"] is not None for r in selected)}
    return out

def build(path,req,*,demo=False):
    plan,theme,defs,months=prepare(req);lang=plan["language"]
    t=lambda fa,en:fa if lang=="fa" else en if lang=="en" else fa+" / "+en
    ids=[k["id"] for k in defs];byid={k["id"]:k for k in defs};benchmarks=req.get("benchmarks",{})
    all_label=t("کل سال","Full year")
    if all_label.casefold() in {m.casefold() for m in months}:raise ValueError("Reserved period label")
    rows=req.get("demo_rows",[]) if demo else []
    if not isinstance(rows,list):raise ValueError("Invalid fixture")
    fields={"metric_id","month","numerator","denominator","evidence_id","reviewed"}
    for row in rows:
        if not isinstance(row,dict) or set(row)!=fields or row["metric_id"] not in ids or type(row["month"]) is not int or not 1<=row["month"]<=12:raise ValueError("Invalid fixture identity")
        if any(row[k] is not None and type(row[k]) not in (int,float) for k in ("numerator","denominator")):raise ValueError("Use native numbers")
        if evaluate(byid[row["metric_id"]],row)["status"] not in ("REVIEW_NO_THRESHOLD","UNVERIFIED","NO_DATA"):raise ValueError("Invalid fixture components")
    expected=reference(defs,rows,list(range(1,13)))
    path=Path(path)
    if path.exists() or path.suffix.lower()!=".xlsx":raise ValueError("Choose new XLSX")
    valid,invalid,pending=t("معتبر","Valid"),t("نامعتبر","Invalid"),t("تأییدنشده","Unverified")
    with xlsxwriter.Workbook(str(path),{"strings_to_formulas":False,"strings_to_urls":False}) as w:
        st=NativeStyles(w,theme)
        rep=w.add_worksheet(t("گزارش","Report").replace(" / "," - "))
        data=w.add_worksheet(t("داده شاخص","KPI inputs").replace(" / "," - "))
        cfg=w.add_worksheet(t("تعاریف","Definitions").replace(" / "," - "))
        rq="'"+rep.name+"'!";dq="'"+data.name+"'!";cq="'"+cfg.name+"'!"
        for s in (rep,data,cfg):
            s.hide_gridlines(2);s.set_zoom(100);s.set_default_row(22);s.set_landscape();s.set_paper(9);s.fit_to_pages(1,0);s.set_tab_color(theme["color"]["header"])
            if lang!="en":s.right_to_left()
        title=t("گزارش شاخص‌های سازمانی","Organizational scorecard")
        rep.set_column("A:A",22);rep.set_column("B:B",34);rep.set_column("C:E",19);rep.set_column("F:F",32);rep.set_column("G:H",17);rep.set_column("I:I",23);rep.set_column("J:J",3);rep.set_column("K:Q",12)
        logo=approved_logo(theme,max_width=135,max_height=36)
        if logo:
            merge_text(rep,0,0,1,14,title,st.get("title"));merge_text(rep,0,15,1,16,"",st.get("calculated"))
            stream,sx,sy=logo
            if rep.insert_image(0,15,"logo",{"image_data":stream,"x_scale":sx,"y_scale":sy})!=0:raise ValueError("Logo embedding failed")
        else:merge_text(rep,0,0,1,16,title,st.get("title"))
        rep.set_row(0,23);rep.set_row(1,16)
        merge_text(rep,2,0,2,16," | ".join([req["scope"],req["period_label"],req["currency"],t("داده ساختگی","Synthetic data") if demo else t("اجزای ماهانه","Monthly components")]),st.get("note"));rep.set_row(2,28)
        rep.write_string("A5",t("دوره","Period"),st.get("label"));rep.write_string("B5",all_label,st.get("input","text"))
        rep.write_string("A6",t("شاخص روند","Trend metric"),st.get("label"));rep.write_string("B6",ids[0],st.get("input","text"))
        rep.write_url("K5","internal:"+dq+"A1",st.get("input","text"),t("ورود داده","Enter data"))
        rep.write_url("O5","internal:"+cq+"A1",st.get("input","text"),t("تعاریف","Definitions"))
        merge_text(rep,5,10,7,16,t("روند کل سال است؛ جدول از دوره انتخابی پیروی می‌کند. پوشش ناقص عدد نهایی ندارد.","Trend is full-year; table follows selected period. Incomplete coverage has no final value."),st.get("note"))
        # Fixed selected catalogue definition; identifiers retained for interchange.
        ch=[t("شناسه","ID"),t("واحد سازمانی","Department"),t("شاخص","Metric"),t("واحد سنجش","Unit"),t("روش","Aggregation"),t("ضریب","Factor"),t("منفی مجاز","Signed"),t("کسر محدود","Bounded"),t("عدد صحیح","Integer"),t("صورت / مقدار","Numerator / value"),t("مخرج","Denominator"),t("نسخه","Revision"),t("منبع","Source")]
        cfg.write_row("A4",ch,st.get("header"));cfg.set_row(3,38)
        cfg.set_column("A:A",22);cfg.set_column("B:D",25);cfg.set_column("E:I",15);cfg.set_column("J:K",44);cfg.set_column("L:M",24);cfg.set_column("O:P",24)
        checks=[]
        for i,k in enumerate(defs,4):
            unit=k["unit"].replace("currency",req["currency"])
            vals=[k["id"],t(k["department_fa"],k["department_en"]),t(k["title_fa"],k["title_en"]),unit,k["aggregation"],int(k["factor"]),int(k["allow_negative"]),int(k["bounded_fraction"]),int(k["integer_numerator"]),t(k["numerator_fa"],k["numerator_en"]),t(k["denominator_fa"],k["denominator_en"]),k["revision"],k["source_system"]]
            for j,v in enumerate(vals):cfg.write(i,j,v,st.get("calculated","number" if type(v) is int else "text"))
            n=i+1
            for col,v in zip("ABCDEFGHIJKLM", vals):
                ref=cq+"$"+col+"$"+str(n)
                checks.append(f"EXACT({ref},{quoted(v)})" if isinstance(v,str) else f"AND(ISNUMBER({ref}),{ref}={v})")
        cfg.set_column("T:U",18);cfg.set_column("V:W",36)
        cfg.write_row("T4",[t("هدف ماهانه","Monthly target"),t("حد ماهانه","Monthly limit"),t("مرجع","Source"),t("تأییدکننده","Approved by"),t("دارای حدود","Has benchmarks")],st.get("header"))
        for i,k in enumerate(defs,5):
            b=benchmarks.get(k["id"])
            cfg.write_number(i-1,23,int(b is not None))
            checks.append(f"{cq}$X{i}={int(b is not None)}")
            if b:
                for j,key in enumerate(("target","limit","source","approved_by"),19):
                    v=b[key];cfg.write(i-1,j,v,st.get("calculated","percent" if key in ("target","limit") and k["unit"]=="%" else "number" if key in ("target","limit") else "text"))
                    ref=cq+"$"+"TUVW"[j-19]+"$"+str(i)
                    checks.append(f"EXACT({ref},{quoted(v)})" if isinstance(v,str) else f"AND(ISNUMBER({ref}),{ref}={v})")
            else:
                checks.append(f'COUNTA({cq}$T{i}:$W{i})=0')
        cfg.write_string("O4",all_label)
        for i,m in enumerate(months,4):cfg.write_string(i,14,m);checks.append(f"EXACT({cq}$O{i+1},{quoted(m)})")
        checks.append(f"EXACT({cq}$O$4,{quoted(all_label)})")
        # Chunk checks to avoid the Excel 255-argument and 8192-character limits.
        for i in range(0,len(checks),20):cfg.write_formula(i//20,26,"=IFERROR(AND("+",".join(checks[i:i+20])+"),FALSE)",None,True)
        nch=(len(checks)+19)//20
        cfg.write_formula("R1",f'=COUNTIF(AA1:AA{nch},TRUE)={nch}',None,True);config=cq+"$R$1"
        last=4+len(defs)
        w.define_name("OrgMetrics","="+cq+"$A$5:$A$"+str(last))
        w.define_name("OrgPeriods","="+cq+"$O$4:$O$16")
        rep.data_validation("B5",{"validate":"list","source":"=OrgPeriods","ignore_blank":False})
        rep.data_validation("B6",{"validate":"list","source":"=OrgMetrics","ignore_blank":False})
        cfg.write_formula("R2",f'=AND({config},SUMPRODUCT(--EXACT(OrgPeriods,{rq}$B$5))=1)',None,True)
        cfg.write_formula("R3",f'=AND({config},SUMPRODUCT(--EXACT(OrgMetrics,{rq}$B$6))=1)',None,True)
        period_ready=cq+"$R$2";trend_ready=cq+"$R$3"
        cfg.write_formula("R4",f'=IF({period_ready},MATCH({rq}$B$5,OrgPeriods,0)-1,-1)',None,0)
        month=cq+"$R$4"
        names=[t("شناسه شاخص","Metric ID"),t("شماره ماه","Month number"),t("صورت یا مقدار","Numerator or value"),t("مخرج","Denominator"),t("شناسه شاهد","Evidence ID"),t("تأیید Y","Reviewed Y"),t("وضعیت","Status"),t("عملکرد ماه","Monthly actual")]
        mid,mo,num,den,ev,review,state,actual=names
        merge_text(data,0,0,0,7,t("اجزای ماهانه بازبینی‌شده","Reviewed monthly components"),st.get("title"));data.set_row(0,32)
        merge_text(data,1,0,1,7,t("یک ردیف برای هر شاخص و ماه. صورت و مخرج طبق تعریف؛ صفر صریح و شاهد معتبر لازم است.","One row per metric/month. Follow definitions; explicit zeros and evidence required."),st.get("note"));data.set_row(1,32)
        fmts=[st.get("input","text"),st.get("input","integer"),st.get("input","number"),st.get("input","number"),st.get("input","text"),st.get("input","text"),st.get("calculated"),st.get("calculated","number")]
        specs=[]
        for i,h in enumerate(names):
            f=fit_column(h,[],kind="text" if i in (0,4,5,6) else "number",density=st.density)
            data.set_column(i,i,max(f.width,18),fmts[i]);specs.append({"header":h,"header_format":st.get("header"),"format":fmts[i]})
        data.set_row(3,38)
        x=lambda h:"[[#This Row],["+h+"]]"
        col=lambda h:"OrgInput["+h+"]"
        idx=f"MATCH({x(mid)},OrgMetrics,0)"
        lookup=lambda c:"INDEX("+cq+"$"+c+"$5:$"+c+"$"+str(last)+","+idx+")"
        n,d=x(num),x(den)
        ratio=f'LEFT({lookup("E")},5)="ratio"'
        value=f'IF({ratio},{n}/{d}*{lookup("F")},{n})'
        checks=[config,f"SUMPRODUCT(--EXACT(OrgMetrics,{x(mid)}))=1",f"ISNUMBER({x(mo)})",f"{x(mo)}=INT({x(mo)})",f"{x(mo)}>=1",f"{x(mo)}<=12",
                f"SUMPRODUCT(--EXACT({col(mid)},{x(mid)}),--({col(mo)}={x(mo)}))=1",
                f"ISNUMBER({n})",f"OR({lookup('G')}=1,{n}>=0)",f"OR({lookup('I')}=0,{n}=INT({n}))",
                f'IF({ratio},AND(ISNUMBER({d}),{d}>0),{d}="")',
                f'OR(NOT(EXACT({x(mid)},"QC_DPMO")),{n}<={d})',
                f"IF({lookup('H')}=1,AND({value}>=0,{value}<=1),TRUE)"]
        empty="COUNTA("+",".join(map(x,names[:6]))+")=0"
        reviewed=f'AND(EXACT({x(review)},"Y"),ISTEXT({x(ev)}),LEN(TRIM({x(ev)}))>0)'
        sf=f'=IFERROR(IF({empty},"",IF(AND({",".join(checks)}),IF({reviewed},{quoted(valid)},{quoted(pending)}),{quoted(invalid)})),{quoted(invalid)})'
        vf=f'=IF(EXACT({x(state)},{quoted(valid)}),{value},"")'
        specs[6]["formula"]=sf;specs[7]["formula"]=vf
        cap=max(2,len(rows));data.add_table(3,0,3+cap,7,{"name":"OrgInput","style":None,"columns":specs})
        for i in range(cap):
            row=rows[i] if i<len(rows) else None;v=None;status=""
            if row:
                for j,k in enumerate(("metric_id","month","numerator","denominator","evidence_id","reviewed")):
                    if row[k] is not None:data.write(i+4,j,row[k],fmts[j])
                res=evaluate(byid[row["metric_id"]],row);v=res["actual"];status=valid if v is not None else pending
            data.write_formula(i+4,6,sf,fmts[6],status);data.write_formula(i+4,7,vf,fmts[7],float(v) if v is not None else "")
        data.data_validation("A5:A1048576",{"validate":"list","source":"=OrgMetrics"})
        data.data_validation("B5:B1048576",{"validate":"integer","criteria":"between","minimum":1,"maximum":12})
        data.data_validation("F5:F1048576",{"validate":"list","source":["Y","N"]})
        data.conditional_format("G5:G1048576",{"type":"cell","criteria":"==","value":quoted(invalid),"format":st.get("danger")})
        data.freeze_panes(4,2);data.repeat_rows(3)
        rep.write_string("A8",t("ردیف نامعتبر کل","All invalid records"),st.get("label"))
        rep.write_formula("B8",f'=COUNTIF({col(state)},{literal_criteria(invalid)})',st.get("calculated","integer"),0)
        rep.write_row("A10",[t("واحد سازمانی","Department"),t("شاخص","Metric"),t("واحد سنجش","Unit"),t("ماه معتبر","Reviewed months"),t("عملکرد","Actual"),t("وضعیت پوشش","Coverage state"),t("هدف ماهانه","Monthly target"),t("حد ماهانه","Monthly limit"),t("مقایسه","Comparison")],st.get("header"));rep.set_row(9,38)
        complete,incomplete,not_app=t("کامل","Complete"),t("ناقص","Incomplete"),t("فقط ماهانه","Monthly only")
        for i,k in enumerate(defs,10):
            rn=i+1;midcrit=f'{col(mid)},{literal_criteria(k["id"])},{col(state)},{literal_criteria(valid)}'
            args=f'{midcrit},{col(mo)},{month}'
            count=f'IF({month}=0,COUNTIFS({midcrit}),COUNTIFS({args}))'
            rep.write_string(i,0,t(k["department_fa"],k["department_en"]),st.get("label"))
            rep.write_string(i,1,t(k["title_fa"],k["title_en"]),st.get("label"))
            rep.write_string(i,2,k["unit"].replace("currency",req["currency"]))
            v=expected[k["id"]];cache=v["actual"]
            rep.write_formula(i,3,f'=IF({period_ready},{count},"")',st.get("calculated","integer"),v["reviewed"])
            agg=k["aggregation"]
            if agg.startswith("ratio"):
                expr=f'SUMIFS({col(num)},{midcrit})/SUMIFS({col(den)},{midcrit})*{k["factor"]}'
            else:expr=f'SUMIFS({col(num)},{midcrit})'
            full=f'IF(D{rn}=12,{expr},"")' if agg!="monthly" else '""'
            monthly=f'IF(D{rn}=1,SUMIFS({col(actual)},{args}),"")'
            f=f'=IFERROR(IF(AND({period_ready},$B$8=0),IF({month}=0,{full},{monthly}),""),"")'
            rep.write_formula(i,4,f,st.get("calculated","percent" if k["unit"]=="%" else "number"),float(cache) if cache is not None else "")
            status=f'=IF(AND({period_ready},$B$8=0),IF(AND({month}=0,{str(agg=="monthly").upper()}),{quoted(not_app)},IF(ISNUMBER(E{rn}),{quoted(complete)},{quoted(incomplete)})),{quoted(incomplete)})'
            rep.write_formula(i,5,status,st.get("calculated"),not_app if agg=="monthly" else complete if cache is not None else incomplete)
            b=benchmarks.get(k["id"])
            if b:
                cr=i-5
                fmt=st.get("calculated","percent" if k["unit"]=="%" else "number")
                for j,colname in ((6,"T"),(7,"U")):
                    source=cq+"$"+colname+"$"+str(cr)
                    rep.write_formula(i,j,f'=IF(AND({period_ready},{month}>0),{source},"")',fmt,"")
                op=">=" if k["direction"]=="higher" else "<="
                out,met,miss=t("خارج حد","Outside limit"),t("هدف محقق","Target met"),t("هدف محقق نشده","Target missed")
                rep.write_formula(i,8,f'=IF(AND(ISNUMBER(E{rn}),ISNUMBER(G{rn}),ISNUMBER(H{rn})),IF(NOT(E{rn}{op}H{rn}),{quoted(out)},IF(E{rn}{op}G{rn},{quoted(met)},{quoted(miss)})),"")',st.get("calculated"),"")
                for label,role in ((out,"danger"),(met,"success"),(miss,"warning")):
                    rep.conditional_format(i,8,i,8,{"type":"cell","criteria":"==","value":quoted(label),"format":st.get(role)})
        # Trend intentionally shows the selected metric for the entire year.
        # Percent values are displayed in percentage points, with dynamic unit.
        cfg.write_string("O18",t("ماه","Month"));cfg.write_string("P18",t("عملکرد روند","Trend value"))
        trendidx=f"MATCH({rq}$B$6,OrgMetrics,0)"
        unit="INDEX("+cq+"$D$5:$D$"+str(last)+","+trendidx+")"
        cfg.write_formula("P17",f'=IF({trend_ready},INDEX({cq}$C$5:$C$'+str(last)+f',{trendidx})&" | "&IF({unit}="%",{quoted(t("درصد","Percent"))},{unit}),"")',None,t(defs[0]["title_fa"],defs[0]["title_en"])+" | "+(t("درصد","Percent") if defs[0]["unit"]=="%" else defs[0]["unit"].replace("currency",req["currency"])))
        for i,m in enumerate(months,19):
            cfg.write_string(i-1,14,m);mo_n=i-18
            args=f'{col(mid)},"="&{rq}$B$6,{col(mo)},{mo_n},{col(state)},{literal_criteria(valid)}'
            v=next((evaluate(defs[0],row)["actual"] for row in rows if row["metric_id"]==ids[0] and row["month"]==mo_n),None)
            cfg.write_formula(i-1,15,f'=IF(AND({trend_ready},{rq}$B$8=0,COUNTIFS({args})=1),SUMIFS({col(actual)},{args})*IF({unit}="%",100,1),NA())',None,float(v)*(100 if defs[0]["unit"]=="%" else 1) if v is not None else "#N/A")
        for j,role in ((16,"target"),(17,"limit")):
            b=benchmarks.get(ids[0]);source_col="T" if role=="target" else "U"
            rng=cq+"$"+source_col+"$5:$"+source_col+"$"+str(last)
            br=f"INDEX({rng},{trendidx})"
            flag="INDEX("+cq+"$X$5:$X$"+str(last)+","+trendidx+")"
            for i in range(18,30):
                v=b[role] if b else None
                cfg.write_formula(i,j,f'=IF(AND({trend_ready},{flag}=1),{br}*IF({unit}="%",100,1),NA())',None,float(v)*(100 if defs[0]["unit"]=="%" else 1) if v is not None else "#N/A")
        chart=w.add_chart({"type":"column"})
        chart.add_series({"name":t("عملکرد","Actual"),"categories":[cfg.name,18,14,29,14],"values":[cfg.name,18,15,29,15],"fill":{"color":theme["color"]["actual"]}})
        chart.set_title({"name_formula":"="+cq+"$P$17"})
        if benchmarks:
            lines=w.add_chart({"type":"line"})
            for j,role in ((16,"target"),(17,"limit")):
                lines.add_series({"name":t("هدف","Target") if role=="target" else t("حد","Limit"),"categories":[cfg.name,18,14,29,14],"values":[cfg.name,18,j,29,j],"line":{"color":theme["color"][role],"width":2.25,"dash_type":"dash" if role=="target" else "solid"}})
            chart.combine(lines);chart.set_legend({"position":"bottom"})
        else:chart.set_legend({"none":True})
        chart.show_blanks_as("gap");chart.set_size({"width":600,"height":330});rep.insert_chart("K10",chart)
        rep.freeze_panes(10,2);rep.print_area(0,0,max(25,9+len(defs)),16);data.print_area(0,0,3+cap,7)
    return {"expected":expected,"visual_acceptance":"NOT RUN"}

if __name__=="__main__":
    p=argparse.ArgumentParser(description=__doc__);p.add_argument("request",type=Path);p.add_argument("output",type=Path);p.add_argument("--demo",action="store_true")
    a=p.parse_args();print(json.dumps(build(a.output,json.loads(a.request.read_text(encoding="utf-8")),demo=a.demo),ensure_ascii=False,default=str))
