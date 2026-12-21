"""P07-D2: evidence-based weighted assessment, one approved evaluation window."""
import argparse,json
from decimal import Decimal
from pathlib import Path
import xlsxwriter
from consulting_engine import consult
from theme_engine import resolve
from format_engine import NativeStyles,fit_column
from layout_engine import merge_text
from data_engine import native_checks
from formula_engine import number,literal_criteria
from report_engine import quoted

def labels(items):
    if not isinstance(items,list) or not items or any(not isinstance(x,str) or not x.strip() or x!=x.strip() or "  " in x or any(c in x for c in "*?~\r\n") for x in items):
        raise ValueError("Use nonempty trimmed labels without wildcard characters")
    if len({x.casefold() for x in items})!=len(items):raise ValueError("Duplicate labels")
    return items

def prepare(req):
    if not isinstance(req,dict) or set(req)-{"consult","design","title","window","subjects","criteria","source","approved_by","demo_rows"}:raise ValueError("Invalid request")
    plan=consult(req["consult"])
    if plan["mode"]!="build" or not req["consult"].get("live",True):raise ValueError("Live build required")
    for k in ("title","window","source","approved_by"):
        if not isinstance(req.get(k),str) or not req[k].strip():raise ValueError("Declare "+k)
    subjects=labels(req["subjects"]);criteria=req["criteria"]
    if not isinstance(criteria,list) or not 2<=len(criteria)<=20 or len(subjects)>40:raise ValueError("1..40 subjects; 2..20 criteria")
    for c in criteria:
        if not isinstance(c,dict) or set(c)!={"label","weight","maximum"}:raise ValueError("Explicit criterion contract")
        if any(type(c[k]) not in (int,float) for k in ("weight","maximum")) or not 0<number(c["weight"])<=1 or number(c["maximum"])<=0:raise ValueError("Positive weight and maximum required")
    labels([c["label"] for c in criteria])
    if sum((number(c["weight"]) for c in criteria),Decimal(0))!=1:raise ValueError("Weights must total 1")
    return plan,resolve({**req.get("design",{}),"locale":plan["language"],"archetype":"quality"}),subjects,criteria

def reference(subjects,criteria,rows):
    bylabel={c["label"]:c for c in criteria};groups={};invalid=0
    for row in rows:
        try:
            s,k,v,e,rev=row
            if s not in subjects or k not in bylabel or not isinstance(e,str) or not e.strip() or not isinstance(rev,str) or not rev.strip():raise ValueError("Evidence or domain missing")
            n=number(v)
            if not 0<=n<=number(bylabel[k]["maximum"]):raise ValueError("Invalid score")
            groups.setdefault((s,k),[]).append(n)
        except (ValueError,TypeError):invalid+=1
    invalid+=sum(len(v) for v in groups.values() if len(v)>1)
    out={}
    for s in subjects:
        present=[c for c in criteria if len(groups.get((s,c["label"]),[]))==1]
        score=sum((groups[s,c["label"]][0]/number(c["maximum"])*number(c["weight"]) for c in present),Decimal(0)) if len(present)==len(criteria) and not invalid else None
        out[s]={"completed":len(present),"score":score}
    return {"invalid":invalid,"subjects":out}

def build(path,req,*,demo=False):
    plan,theme,subjects,criteria=prepare(req);lang=plan["language"]
    t=lambda fa,en:fa if lang=="fa" else en if lang=="en" else fa+" / "+en
    rows=req.get("demo_rows",[]) if demo else []
    if not isinstance(rows,list) or any(not isinstance(r,list) or len(r)!=5 or type(r[2]) not in (int,float) for r in rows):raise ValueError("Native numeric fixture required")
    expected=reference(subjects,criteria,rows)
    if expected["invalid"]:raise ValueError("Invalid synthetic assessment")
    path=Path(path)
    if path.exists() or path.suffix.lower()!=".xlsx":raise ValueError("Choose new XLSX")
    valid,invalid=t("معتبر","Valid"),t("نامعتبر","Invalid")
    with xlsxwriter.Workbook(str(path),{"strings_to_formulas":False,"strings_to_urls":False}) as w:
        st=NativeStyles(w,theme)
        rep=w.add_worksheet(t("گزارش","Report").replace(" / "," - "))
        data=w.add_worksheet(t("ارزیابی","Assessment").replace(" / "," - "))
        cfg=w.add_worksheet(t("معیارها","Criteria").replace(" / "," - "))
        dq="'"+data.name+"'!";cq="'"+cfg.name+"'!";rq="'"+rep.name+"'!"
        for s in (rep,data,cfg):
            s.hide_gridlines(2);s.set_zoom(100);s.set_default_row(22);s.set_landscape();s.set_paper(9);s.fit_to_pages(1,0);s.set_tab_color(theme["color"]["header"])
            if lang!="en":s.right_to_left()
        rep.set_column("A:A",30);rep.set_column("B:C",20);rep.set_column("D:D",30);rep.set_column("E:E",3);rep.set_column("F:K",13)
        merge_text(rep,0,0,0,10,req["title"],st.get("title"));rep.set_row(0,32)
        merge_text(rep,1,0,1,10,req["window"]+" | "+(t("نمونه ساختگی","Synthetic example") if demo else t("داده خام","Raw input")),st.get("note"));rep.set_row(1,28)
        rep.write_url("F5","internal:"+dq+"A1",st.get("input","text"),t("ورود ارزیابی","Enter assessment"))
        rep.write_url("I5","internal:"+cq+"A1",st.get("input","text"),t("معیارها","Criteria"))
        merge_text(rep,5,5,7,10,t("تکمیل همه معیارها لازم است؛ تأیید تأمین‌کننده مستقل است.","All criteria required; supplier qualification is separate."),st.get("note"))
        cfg.set_column("A:A",35);cfg.set_column("B:C",19);cfg.set_column("E:E",30);cfg.set_column("G:G",24);cfg.set_column("H:H",48)
        merge_text(cfg,0,0,0,4,t("معیارها و شواهد مصوب","Approved criteria and evidence"),st.get("title"));cfg.set_row(0,32)
        cfg.write_row("A4",[t("معیار","Criterion"),t("وزن","Weight"),t("حداکثر امتیاز","Maximum points")],st.get("header"))
        cfg.write_string("E4",t("موضوع ارزیابی","Assessment subject"),st.get("header"))
        checks=[]
        for i,c in enumerate(criteria,4):
            cfg.write_string(i,0,c["label"]);cfg.write_number(i,1,c["weight"],st.get("calculated","percent"));cfg.write_number(i,2,c["maximum"],st.get("calculated","number"))
            n=i+1;checks.extend([f"EXACT({cq}$A{n},{quoted(c['label'])})",f"{cq}$B{n}={c['weight']}",f"{cq}$C{n}={c['maximum']}"])
        for i,s in enumerate(subjects,4):
            cfg.write_string(i,4,s);checks.append(f"EXACT({cq}$E{i+1},{quoted(s)})")
        for i,k in enumerate(("source","approved_by","window"),5):
            cfg.write_string(i-1,6,t("مرجع","Source") if k=="source" else t("تأییدکننده","Approved by") if k=="approved_by" else t("دوره","Window"),st.get("label"))
            cfg.write_string(i-1,7,req[k],st.get("note"));checks.append(f"EXACT({cq}$H{i},{quoted(req[k])})")
        cfg.write_formula("J1","=IFERROR(AND("+",".join(checks)+"),FALSE)",None,True);ready=cq+"$J$1"
        end=4+len(criteria)
        w.define_name("AssessmentCriteria","="+cq+"$A$5:$A$"+str(end))
        w.define_name("AssessmentSubjects","="+cq+"$E$5:$E$"+str(4+len(subjects)))
        names=[t("موضوع ارزیابی","Subject"),t("معیار","Criterion"),t("امتیاز کسب‌شده","Awarded points"),t("شناسه شاهد","Evidence ID"),t("بازبین","Reviewer"),t("وضعیت","Status"),t("امتیاز وزنی","Weighted score")]
        sub,cr,pts,ev,rev,state,weighted=names
        merge_text(data,0,0,0,6,t("ردیف‌های ارزیابی","Assessment records"),st.get("title"));data.set_row(0,32)
        merge_text(data,1,0,1,6,t("هر موضوع و معیار یک ردیف؛ صفر معتبر است ولی شاهد و بازبین لازم است.","One row per subject and criterion; zero is valid, evidence and reviewer required."),st.get("note"));data.set_row(1,32)
        fmts=[st.get("input","text"),st.get("input","text"),st.get("input","number"),st.get("input","text"),st.get("input","text"),st.get("calculated"),st.get("calculated","percent")]
        specs=[];fits=[]
        for i,h in enumerate(names):
            f=fit_column(h,[row[i] for row in rows if i<5],kind=["text","description","number","identifier","text","status","percent"][i])
            fits.append(f);data.set_column(i,i,f.width,fmts[i]);specs.append({"header":h,"header_format":st.get("header"),"format":fmts[i]})
        data.set_row(3,max(f.header_height for f in fits))
        x=lambda h:"[[#This Row],["+h+"]]"
        base=native_checks("AssessmentInput",[(sub,"identifier",True),(cr,"identifier",True),(pts,"number",True),(ev,"text",True),(rev,"text",True)],[sub,cr],valid=valid,invalid=invalid)
        match=f"MATCH({x(cr)},AssessmentCriteria,0)"
        maximum="INDEX("+cq+"$C$5:$C$"+str(end)+","+match+")"
        weight="INDEX("+cq+"$B$5:$B$"+str(end)+","+match+")"
        empty="COUNTA("+",".join(map(x,names[:5]))+")=0"
        tests=[ready,f'EXACT({base[1:]},{quoted(valid)})',f"SUMPRODUCT(--EXACT(AssessmentSubjects,{x(sub)}))=1",f"SUMPRODUCT(--EXACT(AssessmentCriteria,{x(cr)}))=1",f"{x(pts)}>=0",f"{x(pts)}<={maximum}"]
        status=f'=IFERROR(IF({empty},"",IF(AND({",".join(tests)}),{quoted(valid)},{quoted(invalid)})),{quoted(invalid)})'
        score=f'=IF(EXACT({x(state)},{quoted(valid)}),{x(pts)}/{maximum}*{weight},"")'
        specs[5]["formula"]=status;specs[6]["formula"]=score
        cap=max(2,len(rows));data.add_table(3,0,3+cap,6,{"name":"AssessmentInput","style":None,"columns":specs})
        cmap={c["label"]:c for c in criteria}
        for i in range(cap):
            row=rows[i] if i<len(rows) else None
            if row:
                for j,v in enumerate(row):data.write(i+4,j,v,fmts[j])
            data.write_formula(i+4,5,status,fmts[5],valid if row else "")
            v=float(number(row[2])/number(cmap[row[1]]["maximum"])*number(cmap[row[1]]["weight"])) if row else ""
            data.write_formula(i+4,6,score,fmts[6],v)
        data.data_validation("A5:A1048576",{"validate":"list","source":"=AssessmentSubjects"})
        data.data_validation("B5:B1048576",{"validate":"list","source":"=AssessmentCriteria"})
        data.data_validation("C5:C1048576",{"validate":"decimal","criteria":">=","value":0})
        data.conditional_format("F5:F1048576",{"type":"cell","criteria":"==","value":quoted(invalid),"format":st.get("danger")})
        data.freeze_panes(4,2);data.repeat_rows(3)
        rep.write_string("A5",t("ردیف نامعتبر کل","All invalid records"),st.get("label"))
        rep.write_formula("B5",f'=COUNTIF(AssessmentInput[{state}],{literal_criteria(invalid)})',st.get("calculated","integer"),0)
        rep.conditional_format("B5",{"type":"cell","criteria":">","value":0,"format":st.get("danger")})
        rep.write_row("A9",[sub,t("معیار تکمیل‌شده","Completed criteria"),t("امتیاز وزنی","Weighted score"),t("وضعیت تکمیل","Completion state")],st.get("header"));rep.set_row(8,34)
        complete,pending,blocked=t("کامل","Complete"),t("نیازمند تکمیل","Incomplete"),t("نیازمند بررسی","Review required")
        for i,s in enumerate(subjects,9):
            rn=i+1;crit=f'AssessmentInput[{sub}],{literal_criteria(s)},AssessmentInput[{state}],{literal_criteria(valid)}'
            v=expected["subjects"][s];cache=v["score"]
            rep.write_string(i,0,s,st.get("calculated","text"))
            rep.write_formula(i,1,f'=IF(AND({ready},EXACT($A{rn},{quoted(s)})),COUNTIFS({crit}),"")',st.get("calculated","integer"),v["completed"])
            rep.write_formula(i,2,f'=IF(AND({ready},$B$5=0,ISNUMBER(B{rn}),B{rn}={len(criteria)}),SUMIFS(AssessmentInput[{weighted}],{crit}),"")',st.get("calculated","percent"),float(cache) if cache is not None else "")
            rep.write_formula(i,3,f'=IF(OR(NOT({ready}),$B$5>0,NOT(ISNUMBER(B{rn}))),{quoted(blocked)},IF(ISNUMBER(C{rn}),{quoted(complete)},{quoted(pending)}))',st.get("calculated"),complete if cache is not None else pending)
        for v,role in ((complete,"success"),(pending,"warning"),(blocked,"danger")):
            rep.conditional_format(9,3,8+len(subjects),3,{"type":"cell","criteria":"==","value":quoted(v),"format":st.get(role)})
        if len(subjects)<=12:
            cfg.set_column("L:L",30);cfg.set_column("M:M",19)
            for i,s in enumerate(subjects,4):
                cfg.write_string(i,11,s);rn=i+6;v=expected["subjects"][s]["score"]
                cfg.write_formula(i,12,f'=IF(ISNUMBER({rq}C{rn}),{rq}C{rn},NA())',None,float(v) if v is not None else "#N/A")
            chart=w.add_chart({"type":"bar"})
            chart.add_series({"name":t("امتیاز وزنی","Weighted score"),"categories":[cfg.name,4,11,3+len(subjects),11],"values":[cfg.name,4,12,3+len(subjects),12],"fill":{"color":theme["color"]["actual"]}})
            chart.set_x_axis({"min":0,"max":1,"num_format":"0%"});chart.set_legend({"none":True});chart.show_blanks_as("gap")
            chart.set_title({"name":t("مقایسه امتیاز تکمیل‌شده","Completed assessment scores")});chart.set_size({"width":530,"height":300});rep.insert_chart("F9",chart)
        rep.freeze_panes(9,1);rep.print_area(0,0,max(24,8+len(subjects)),10);data.print_area(0,0,3+cap,6)
    return {"expected":expected,"release_authorized":False,"visual_acceptance":"NOT RUN"}

if __name__=="__main__":
    p=argparse.ArgumentParser(description=__doc__);p.add_argument("request",type=Path);p.add_argument("output",type=Path);p.add_argument("--demo",action="store_true")
    a=p.parse_args();print(json.dumps(build(a.output,json.loads(a.request.read_text(encoding="utf-8")),demo=a.demo),ensure_ascii=False,default=str))
