"""P07-A: configurable, formula-live paired-rate workbook.

New opt-in builder; no replacement of existing family generators. Agent supplies
the approved metric contract, labels, reporting boundaries and brand evidence.
A blank workbook is the default. Synthetic rows are allowed only in demo mode.
"""
import argparse
import json
from datetime import date
from pathlib import Path
import xlsxwriter
from consulting_engine import consult
from theme_engine import resolve
from format_engine import NativeStyles, fit_column
from layout_engine import merge_text, write_selector, approved_logo
from data_engine import native_checks
from formula_engine import select_method, weighted_ratio, ratio_formula, number
from report_engine import Period, validate_periods, scope_formula, report_formulas, summarize, quoted
from chart_engine import Observation, adaptive_column, choose_chart

def serial(d):
    if d<date(1900,3,1):raise ValueError("Use dates from 1900-03-01")
    return (d-date(1899,12,30)).days

def prepare(req):
    allowed={"consult","design","title","numerator","denominator","unit","periods","dimensions","demo_rows","subset","metric_id","component_kind","benchmarks"}
    if not isinstance(req,dict) or set(req)-allowed:raise ValueError("Unknown build request field")
    plan=consult(req["consult"])
    if plan["mode"]!="build" or not req["consult"].get("live",True):
        raise ValueError("This generator builds live reports only")
    for k in ("title","numerator","denominator","unit"):
        if not isinstance(req.get(k),str) or not req[k].strip():raise ValueError("Explicit metric labels and unit required")
    if type(req.get("subset")) is not bool:raise ValueError("Explicit numerator-is-subset policy required")
    if req.get("component_kind") not in ("integer","number"):raise ValueError("Declare count or continuous numeric components")
    lang=plan["language"]
    theme=resolve({**req.get("design",{}),"locale":lang})
    periods=[Period(p["label"],date.fromisoformat(p["start"]),date.fromisoformat(p["end"])) for p in req["periods"]]
    validate_periods(periods)
    if not 4<=len(periods)<=13:raise ValueError("Provide an overall period and 3..12 trend windows")
    for p in periods:serial(p.start);serial(p.end)
    # Non-overlapping trend windows: the first option is the enclosing total.
    overall=periods[0];trend=periods[1:]
    if any(p.start<overall.start or p.end>overall.end for p in trend) or any(a.end>b.start for a,b in zip(trend,trend[1:])):
        raise ValueError("Trend periods must be ordered and nonoverlapping within overall period")
    if len(trend)<3:raise ValueError("At least three trend periods required")
    dims=req.get("dimensions",[])
    if not isinstance(dims,list) or len(dims)>2:raise ValueError("At most two dimensions in pilot")
    all_label="همه" if lang=="fa" else "All" if lang=="en" else "همه / All"
    for d in dims:
        if set(d)!={"header","options"} or not isinstance(d["header"],str) or not d["header"].strip():
            raise ValueError("Explicit dimension header and options required")
        opts=d["options"]
        if not isinstance(opts,list) or not opts or len(opts)>30 or any(not isinstance(x,str) or not x.strip() or x==all_label or any(c in x for c in ',\r\n"') for x in opts) or len(set(opts))!=len(opts):
            raise ValueError("Invalid approved dimension options")
        if len(",".join([all_label]+opts).encode("utf-16-le"))//2>255:raise ValueError("Pilot inline domain too long")
    # Confirm an explicit weighted-ratio candidate with declared prerequisites.
    candidates=[x for x in plan["recommendations"] if x["id"]==req.get("metric_id") and x["method"]==select_method("weighted_ratio").name and x["status"]=="candidate_ready"]
    if not candidates:raise ValueError("Declare a suitable paired-rate recommendation with all prerequisites")
    benchmarks=req.get("benchmarks")
    if benchmarks is not None:
        if not isinstance(benchmarks,dict) or set(benchmarks)!={"direction","target","limit","source","approved_by","scope_confirmed"}:
            raise ValueError("Explicit approved benchmark contract required")
        if benchmarks["direction"] not in ("lower","higher") or benchmarks["scope_confirmed"] is not True:
            raise ValueError("Confirm benchmark applicability to all selected periods/dimensions")
        for k in ("source","approved_by"):
            if not isinstance(benchmarks[k],str) or not benchmarks[k].strip():raise ValueError("Benchmark evidence required")
        for k in ("target","limit"):
            if type(benchmarks[k]) not in (int,float) or number(benchmarks[k])<0:
                raise ValueError("Nonnegative numeric benchmark fractions required")
            if req["subset"] and benchmarks[k]>1:raise ValueError("Subset rate cannot exceed one")
        if benchmarks["direction"]=="lower" and benchmarks["target"]>benchmarks["limit"] or benchmarks["direction"]=="higher" and benchmarks["target"]<benchmarks["limit"]:
            raise ValueError("Target must be at least as demanding as acceptance limit")
    return plan,theme,periods,dims,all_label

def build(path,req,*,demo=False):
    plan,theme,periods,dims,all_label=prepare(req)
    lang=plan["language"]
    t=lambda fa,en:fa if lang=="fa" else en if lang=="en" else fa+" / "+en
    rows=req.get("demo_rows",[]) if demo else []
    if not isinstance(rows,list):raise ValueError("Demo rows must be a list")
    if demo and not rows:raise ValueError("No synthetic fixture rows")
    valid,invalid=t("معتبر","Valid"),t("نامعتبر","Invalid")
    names=[t("شناسه","ID"),t("تاریخ میلادی","Gregorian date")]+[d["header"] for d in dims]+[req["numerator"],req["denominator"],t("وضعیت","Status"),t("دامنه","Scope")]
    idh,dh=names[:2];nh,bh,sh,ih=names[-4:]
    ncol=len(names)-4
    kind=req["component_kind"]
    numfmt="integer" if kind=="integer" else "number"
    typed=[]
    seen=set()
    for row in rows:
        if not isinstance(row,list) or len(row)!=len(names)-2:raise ValueError("Invalid fixture row width")
        ident=row[0];dt=date.fromisoformat(row[1])
        if not isinstance(ident,str) or not ident or ident.strip()!=ident or "  " in ident or ident in seen:raise ValueError("Invalid fixture ID")
        seen.add(ident);serial(dt)
        for i,d in enumerate(dims):
            if row[2+i] not in d["options"]:raise ValueError("Unknown fixture dimension")
        n,den=row[-2:]
        if weighted_ratio([(n,den)])["invalid_rows"] or (req["subset"] and n>den):raise ValueError("Invalid fixture components")
        if type(n) not in (int,float) or type(den) not in (int,float):raise ValueError("Native numeric fixture required")
        if kind=="integer" and (n!=int(n) or den!=int(den)):raise ValueError("Count components must be integral")
        typed.append([ident,dt,*row[2:]])
    refs=[{"date":v[1],"numerator":v[-2],"denominator":v[-1],"valid":True,**{d["header"]:v[2+i] for i,d in enumerate(dims)}} for v in typed]
    filters={d["header"]:all_label for d in dims}
    expected=summarize(refs,periods[0],filters,all_label=all_label)
    # Validate structured headers before creating a file, including collisions.
    native_checks("LiveInput",[(h,"identifier" if i==0 else "text",True) for i,h in enumerate(names)],[idh])
    path=Path(path)
    if path.suffix.lower()!=".xlsx" or path.exists():raise ValueError("Choose a new .xlsx output")
    with xlsxwriter.Workbook(str(path),{"strings_to_formulas":False,"strings_to_urls":False}) as w:
        st=NativeStyles(w,theme);report=w.add_worksheet("گزارش" if lang=="fa" else "Report" if lang=="en" else "گزارش - Report");data=w.add_worksheet("داده" if lang=="fa" else "Data" if lang=="en" else "داده - Data")
        rq="'"+report.name+"'!";dq="'"+data.name+"'!"
        for s in (report,data):
            s.hide_gridlines(2);s.set_zoom(100);s.set_default_row(21)
            s.set_landscape();s.set_paper(9);s.fit_to_pages(1,0);s.set_tab_color(theme["color"]["header"])
            if lang!="en":s.right_to_left()
        report.set_column("A:A",26);report.set_column("B:B",24);report.set_column("C:D",19)
        report.set_column("E:E",3);report.set_column("F:L",13)
        logo=approved_logo(theme,max_width=150,max_height=36)
        if logo:
            merge_text(report,0,0,1,9,req["title"],st.get("title"))
            merge_text(report,0,10,1,11,"",st.get("calculated"))
            stream,sx,sy=logo
            if report.insert_image(0,10,"logo",{"image_data":stream,"x_scale":sx,"y_scale":sy,"x_offset":4,"y_offset":4})!=0:
                raise ValueError("Logo embedding failed")
        else:merge_text(report,0,0,1,11,req["title"],st.get("title"))
        report.set_row(0,22);report.set_row(1,16)
        metadata=" | ".join(x for x in [theme["context"].get("owner"),req["unit"],t("داده آزمایشی","Synthetic data") if demo else t("ورود داده خام","Raw input"),t("تاریخ ورودی میلادی","Gregorian input dates")] if x)
        merge_text(report,2,0,2,11,metadata,st.get("note"));report.set_row(2,27)
        report.write_string("A5",t("دوره","Period"),st.get("label"))
        report.write_string("B5",periods[0].label,st.get("input","text"))
        # Period configuration is separate from the growing raw table.
        config_col=12
        last=4+len(periods)
        w.define_name("LivePeriods","="+dq+f"$M$5:$M${last}")
        report.data_validation("B5",{"validate":"list","source":"=LivePeriods","error_type":"stop","ignore_blank":False})
        allowed=lambda ref,opts:"OR("+",".join(f"EXACT({ref},{quoted(x)})" for x in opts)+")"
        exact=f'SUMPRODUCT(--EXACT(LivePeriods,{rq}$B$5))=1'
        match=f"MATCH({rq}$B$5,LivePeriods,0)"
        lo=f"INDEX({dq}$N$5:$N${last},{match})"
        hi=f"INDEX({dq}$O$5:$O${last},{match})"
        controls=[exact,f"ISNUMBER({lo})",f"ISNUMBER({hi})",f"{hi}>{lo}"]
        fl=[]
        for i,d in enumerate(dims,6):
            report.write_string(i-1,0,d["header"],st.get("label"))
            write_selector(report,i-1,1,[all_label]+d["options"],all_label,st.get("input","text"))
            ref=rq+f"$B${i}"
            fl.append((d["header"],ref));controls.append(allowed(ref,[all_label]+d["options"]))
        ready=f'=IFERROR(AND({",".join(controls)}),FALSE)'
        data.write_formula("K1",ready,None,True);readyref=dq+"$K$1"
        report.write_string("A8",t("شروع","Start"),st.get("label"));report.write_string("C8",t("تا قبل از","Before"),st.get("label"))
        report.write_formula("B8",f'=IF({readyref},{lo},"")',st.get("calculated","date"),serial(periods[0].start))
        report.write_formula("D8",f'=IF({readyref},{hi},"")',st.get("calculated","date"),serial(periods[0].end))
        report.write_url("F5","internal:"+dq+"A1",st.get("input","text"),t("داده خام","Source data"))
        merge_text(report,5,5,6,11,t("خطاهای داده مانع انتشار نرخ می‌شوند. ↑ نشانه کوتاه‌شدن ستون است.","Invalid records block the rate. ↑ marks shortened columns."),st.get("note"))
        merge_text(data,0,0,0,len(names)-1,t("داده خام","Source data"),st.get("title"))
        data.set_row(0,32)
        merge_text(data,1,0,1,len(names)-1,t("فقط سلول‌های آبی را وارد کنید.","Enter blue input cells only."),st.get("note"))
        data.set_row(1,28)
        kinds=["identifier","date"]+["text"]*len(dims)+[kind,kind,"status","integer"]
        fmts=[st.get("input","text"),st.get("input","date")]+[st.get("input","text")]*len(dims)+[st.get("input",numfmt)]*2+[st.get("calculated"),st.get("calculated","integer")]
        specs=[];fits=[]
        for i,h in enumerate(names):
            fit=fit_column(h,[v[i] for v in typed if i<len(v)],kind=kinds[i],density=st.density)
            fits.append(fit);data.set_column(i,i,fit.width,fmts[i])
            specs.append({"header":h,"header_format":st.get("header"),"format":fmts[i]})
        data.set_row(3,max(f.header_height for f in fits))
        ref=lambda h:"[[#This Row],["+h+"]]"
        base=native_checks("LiveInput",[(idh,"identifier",True),(dh,"date",True)]+[(d["header"],"text",True) for d in dims]+[(nh,kind,True),(bh,kind,True)],[idh],valid=valid,invalid=invalid)
        checks=[f'EXACT({base[1:]},{quoted(valid)})',f"{ref(nh)}>=0",f"{ref(bh)}>=0",f"OR({ref(bh)}>0,{ref(nh)}=0)"]
        if req["subset"]:checks.append(f"{ref(nh)}<={ref(bh)}")
        checks.extend(allowed(ref(d["header"]),d["options"]) for d in dims)
        empty="COUNTA("+",".join(ref(h) for h in names[:-2])+")=0"
        status=f'=IFERROR(IF({empty},"",IF(AND({",".join(checks)}),{quoted(valid)},{quoted(invalid)})),{quoted(invalid)})'
        scope=scope_formula("LiveInput",date_header=dh,status_header=sh,start=rq+"$B$8",end=rq+"$D$8",filters=fl,controls_valid=readyref,valid_label=valid,all_label=all_label)
        specs[-2]["formula"]=status;specs[-1]["formula"]=scope
        capacity=max(2,len(typed))
        data.add_table(3,0,3+capacity,len(names)-1,{"name":"LiveInput","style":None,"columns":specs})
        for i in range(capacity):
            v=typed[i] if i<len(typed) else None
            if v:
                for j,x in enumerate(v):
                    if j==1:data.write_datetime(i+4,j,x,fmts[j])
                    else:data.write(i+4,j,x,fmts[j])
            selected=bool(v and periods[0].start<=v[1]<periods[0].end)
            data.write_formula(i+4,len(names)-2,status,fmts[-2],valid if v else "")
            data.write_formula(i+4,len(names)-1,scope,fmts[-1],int(selected) if v else "")
        for i,d in enumerate(dims,2):
            data.data_validation(4,i,1048575,i,{"validate":"list","source":d["options"]})
        data.data_validation(4,ncol,1048575,ncol+1,{"validate":"integer" if kind=="integer" else "decimal","criteria":">=","value":0})
        data.conditional_format(4,len(names)-2,1048575,len(names)-2,{"type":"cell","criteria":"==","value":quoted(invalid),"format":st.get("danger")})
        data.freeze_panes(4,2);data.repeat_rows(3)
        data.write_row(3,config_col,[t("دوره","Period"),t("شروع","Start"),t("پایان","End")],st.get("header"))
        data.set_column("M:O",20)
        for i,p in enumerate(periods,4):
            data.write_string(i,12,p.label);data.write_datetime(i,13,p.start,st.get("calculated","date"));data.write_datetime(i,14,p.end,st.get("calculated","date"))
        summary=report_formulas("LiveInput",included=ih,numerator=nh,denominator=bh,controls_valid=readyref)
        metrics=[("count",t("تعداد انتخابی","Selected count"),"integer"),("invalid",t("نامعتبر کل","All invalid"),"integer"),("denominator",bh,numfmt),("numerator",nh,numfmt),("rate",req["title"],"percent")]
        for i,(k,label,kind) in enumerate(metrics,10):
            report.write_string(i,0,label,st.get("label"))
            cache=expected[k];report.write_formula(i,1,summary[k],st.get("calculated",kind),float(cache) if cache is not None else "")
        report.conditional_format("B12",{"type":"cell","criteria":">","value":0,"format":st.get("danger")})
        report.write_row("A18",[t("دوره","Period"),bh,nh,t("نرخ","Rate")],st.get("header"))
        report.set_row(17,34)
        obs=[]
        for i,p in enumerate(periods[1:],19):
            report.write_string(i-1,0,p.label)
            args=f'LiveInput[{ih}],1,LiveInput[{dh}],">="&{serial(p.start)},LiveInput[{dh}],"<"&{serial(p.end)}'
            gate=f"AND({readyref},$B$12=0,COUNTIFS({args})>0)"
            res=summarize(refs,p,filters,all_label=all_label)
            for j,h,k in [(1,bh,"denominator"),(2,nh,"numerator")]:
                v=res[k];report.write_formula(i-1,j,f'=IF({gate},SUMIFS(LiveInput[{h}],{args}),"")',st.get("calculated",numfmt),float(v) if v is not None else "")
            v=res["rate"];rf=ratio_formula(f"C{i}",f"B{i}")
            report.write_formula(i-1,3,rf,st.get("calculated","percent"),float(v) if v is not None else "")
            obs.append(Observation(p.label,f'=IF(ISNUMBER({rq}D{i}),{rq}D{i},NA())',float(v) if v is not None else None))
        thresholds={}
        bench=req.get("benchmarks")
        if bench is not None:
            # Approved benchmark values are independent of observed performance.
            # A changed value is not silently treated as approved; regenerate
            # after review for a new source revision or scope.
            data.set_column("J:K",23)
            data.write_row("J4",[t("حدود مصوب","Approved benchmarks"),t("مقدار","Value")],st.get("header"))
            for rr,role in ((5,"target"),(6,"limit")):
                data.write_string(rr-1,9,t("هدف","Target") if role=="target" else t("حد پذیرش","Acceptance limit"),st.get("label"))
                data.write_number(rr-1,10,bench[role],st.get("calculated","percent"))
            data.write_string("J7",t("مرجع / نسخه","Source / revision"),st.get("label"))
            data.write_string("K7",bench["source"],st.get("note"))
            data.write_string("J8",t("تأییدکننده","Approved by"),st.get("label"))
            data.write_string("K8",bench["approved_by"],st.get("note"))
            guard=f'IFERROR(AND(ISNUMBER({dq}$K$5),ISNUMBER({dq}$K$6),{dq}$K$5={bench["target"]},{dq}$K$6={bench["limit"]},EXACT({dq}$K$7,{quoted(bench["source"])}),EXACT({dq}$K$8,{quoted(bench["approved_by"])})),FALSE)'
            data.write_formula("K9","="+guard,None,True)
            br=dq+"$K$9"
            for rr,role in ((5,"target"),(6,"limit")):
                ref=dq+"$K$"+str(rr)
                thresholds[role]=[Observation(o.label,f'=IF({br},{ref},NA())',bench[role]) for o in obs]
            # Summary status distinguishes target attainment from acceptance.
            op="<=" if bench["direction"]=="lower" else ">="
            for rr,source_row,role in ((16,5,"target"),(17,6,"limit")):
                report.write_string(rr-1,0,t("هدف","Target") if role=="target" else t("حد پذیرش","Acceptance limit"),st.get("label"))
                ref=dq+"$K$"+str(source_row)
                report.write_formula(rr-1,1,f'=IF({br},{ref},"")',st.get("calculated","percent"),bench[role])
                good=t("محقق شده","Met")
                bad=t("محقق نشده","Not met")
                pending=t("نامشخص","Unknown")
                v=expected["rate"]
                cache=pending if v is None else good if (v<=number(bench[role]) if op=="<=" else v>=number(bench[role])) else bad
                report.write_formula(rr-1,2,f'=IF(AND(ISNUMBER($B$15),ISNUMBER(B{rr})),IF($B$15{op}B{rr},{quoted(good)},{quoted(bad)}),{quoted(pending)})',st.get("calculated"),cache)
                for state,style in ((good,"success"),(bad,"danger"),(pending,"unknown")):
                    report.conditional_format(rr-1,2,rr-1,2,{"type":"cell","criteria":"==","value":quoted(state),"format":st.get(style)})
        # The same selected scope powers all summary and trend formulas.
        if choose_chart("comparison",count=len(obs),units=["fraction"])=="column":
            adaptive_column(w,report,data,obs,theme=theme,title=t("نرخ دوره‌ای","Period rate"),unit=t("درصد","Percent"),
                            number="percent",helper_col=16,control_row=7,control_col=5,anchor="F10",width=650,height=350,thresholds=thresholds)
        else:
            chart=w.add_chart({"type":"bar"})
            chart.add_series({"name":t("نرخ","Rate"),"categories":[report.name,18,0,17+len(obs),0],"values":[report.name,18,3,17+len(obs),3],"fill":{"color":theme["color"]["actual"]}})
            chart.set_legend({"none":True});chart.set_title({"name":t("نرخ دوره‌ای","Period rate")});chart.set_x_axis({"min":0,"num_format":"0%"})
            chart.show_blanks_as("gap");chart.set_size({"width":650,"height":500});report.insert_chart("F10",chart)
        report.freeze_panes(9,0);report.print_area(0,0,max(28,17+len(obs)),11)
        data.print_area(0,0,3+capacity,len(names)-1)
    return {"expected":expected,"recommendations":plan["recommendations"],"source_status":plan["source_status"],"visual_acceptance":"NOT RUN"}

if __name__=="__main__":
    p=argparse.ArgumentParser(description=__doc__);p.add_argument("request",type=Path);p.add_argument("output",type=Path);p.add_argument("--demo",action="store_true")
    a=p.parse_args();print(json.dumps(build(a.output,json.loads(a.request.read_text(encoding="utf-8")),demo=a.demo),default=str,ensure_ascii=False))
