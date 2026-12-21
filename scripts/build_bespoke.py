"""P07-F: declarative bespoke register and live numeric report composition.

Agent-owned schema and explicit arithmetic expressions, never arbitrary input
formula strings. New workbooks only. No catalogue KPI or dashboard required.
"""
import argparse,json
from decimal import Decimal
from datetime import date
from pathlib import Path
import xlsxwriter
from consulting_engine import consult
from theme_engine import resolve
from format_engine import NativeStyles,fit_column,fit_row
from layout_engine import merge_text,approved_logo
from data_engine import native_checks
from formula_engine import number,literal_criteria
from report_engine import quoted

TYPES={"identifier","text","number","integer","date","percent","currency"}
NUMERIC={"number","integer","percent","currency"}
OPS={"add":"+","sub":"-","mul":"*","div":"/"}
def header(s):
    if not isinstance(s,str) or not s.strip() or s!=s.strip() or len(s)>100 or any(c in s for c in "[]#'@\r\n"):
        raise ValueError("Unsafe or empty header")
    return s
def native_kind(k):return "number" if k in ("percent","currency") else k
def fmt_kind(k):return "text" if k=="identifier" else k

def expr_refs(node,known,depth=0):
    if depth>6 or not isinstance(node,dict):raise ValueError("Invalid expression tree")
    if set(node)=={"field"}:
        if node["field"] not in known:raise ValueError("Unknown, future or nonnumeric field")
        return {node["field"]}
    if set(node)=={"constant"}:
        if type(node["constant"]) not in (int,float):raise ValueError("Numeric constant required")
        number(node["constant"]);return set()
    if set(node)!={"op","left","right"} or node["op"] not in OPS:raise ValueError("Unsupported arithmetic expression")
    return expr_refs(node["left"],known,depth+1)|expr_refs(node["right"],known,depth+1)

def expr_value(node,values):
    if "field" in node:return values.get(node["field"])
    if "constant" in node:return number(node["constant"])
    a=expr_value(node["left"],values);b=expr_value(node["right"],values)
    if a is None or b is None:return None
    op=node["op"]
    if op=="div" and b==0:return None
    return {"add":lambda:a+b,"sub":lambda:a-b,"mul":lambda:a*b,"div":lambda:a/b}[op]()

def expr_formula(node):
    if "field" in node:return "[[#This Row],["+node["field"]+"]]"
    if "constant" in node:return format(number(node["constant"]),"f")
    a,b=expr_formula(node["left"]),expr_formula(node["right"])
    return "("+a+OPS[node["op"]]+b+")"

def prepare(req):
    if not isinstance(req,dict) or set(req)-{"consult","design","title","note","fields","key","calculations","summaries","demo_rows"}:raise ValueError("Invalid custom request")
    plan=consult(req["consult"])
    if plan["mode"]!="build" or not req["consult"].get("live",True):raise ValueError("Declare live build")
    for k in ("title","note"):
        if not isinstance(req.get(k),str) or not req[k].strip():raise ValueError("Declare "+k)
    fields=req["fields"];calcs=req.get("calculations",[]);summaries=req.get("summaries",[])
    if not isinstance(fields,list) or not 1<=len(fields)<=24 or not isinstance(calcs,list) or len(calcs)>12 or not isinstance(summaries,list) or len(summaries)>12:raise ValueError("Pilot schema size")
    names=[];numeric=set()
    for f in fields:
        if not isinstance(f,dict) or set(f)-{"header","kind","required","minimum","maximum"} or f.get("kind") not in TYPES or type(f.get("required")) is not bool:raise ValueError("Explicit field contract")
        h=header(f["header"]);names.append(h)
        if f["kind"] in NUMERIC:numeric.add(h)
        elif set(f)&{"minimum","maximum"}:raise ValueError("Numeric bounds only")
        for k in ("minimum","maximum"):
            if k in f:
                if type(f[k]) not in (int,float):raise ValueError("Native numeric bound")
                number(f[k])
        if "minimum" in f and "maximum" in f and f["minimum"]>f["maximum"]:raise ValueError("Reversed bounds")
    keys=req.get("key",[])
    if not isinstance(keys,list) or len(set(keys))!=len(keys) or any(k not in {f["header"] for f in fields if f["kind"]=="identifier"} for k in keys):raise ValueError("Keys must be identifier fields")
    for c in calcs:
        if not isinstance(c,dict) or set(c)!={"header","kind","expression"} or c["kind"] not in ("number","percent","currency"):raise ValueError("Explicit numeric calculation")
        h=header(c["header"])
        if h.casefold() in {x.casefold() for x in names}:raise ValueError("Duplicate calculation header")
        expr_refs(c["expression"],numeric);numeric.add(h);names.append(h)
    lang=plan["language"];status="وضعیت" if lang=="fa" else "Status" if lang=="en" else "وضعیت / Status"
    if len({x.casefold() for x in names+[status]})!=len(names)+1:raise ValueError("Duplicate or reserved header")
    for s in summaries:
        if not isinstance(s,dict) or s.get("op") not in ("count","sum","mean","ratio") or not isinstance(s.get("label"),str) or not s["label"].strip():raise ValueError("Explicit summary")
        op=s["op"]
        if op=="count":
            if set(s)!={"label","op"}:raise ValueError("Count records only")
        elif op=="ratio":
            if set(s)!={"label","op","numerator","denominator","kind"} or s["numerator"] not in numeric or s["denominator"] not in numeric or s["kind"] not in ("number","percent","currency"):raise ValueError("Ratio of declared numeric fields required")
        elif set(s)!={"label","op","field","kind"} or s["field"] not in numeric or s["kind"] not in ("number","percent","currency"):raise ValueError("Numeric summary field required")
    if len({s["label"].casefold() for s in summaries})!=len(summaries):raise ValueError("Duplicate summary labels")
    return plan,resolve({**req.get("design",{}),"locale":lang}),fields,keys,calcs,summaries,status

def evaluate_rows(fields,keys,calcs,rows):
    """Independent fixture oracle, no automatic repair or coercion."""
    result=[];seen={}
    for row in rows:
        if not isinstance(row,list) or len(row)!=len(fields):raise ValueError("Invalid fixture width")
        out={};raw=[];bad=False
        if all(v is None for v in row):result.append({"raw":row,"values":{},"state":"blank"});continue
        for f,v in zip(fields,row):
            h,k=f["header"],f["kind"]
            if v is None:
                if f["required"] or h in keys:bad=True
                out[h]=None;raw.append(None);continue
            try:
                if k in ("text","identifier"):
                    if not isinstance(v,str) or not v.strip() or (k=="identifier" and (v!=v.strip() or "  " in v)):raise ValueError("Text required")
                    n=v
                elif k=="date":
                    if not isinstance(v,str):raise ValueError("ISO date required")
                    n=date.fromisoformat(v)
                    if n<date(1900,3,1):raise ValueError("Unsupported date")
                else:
                    if type(v) not in (int,float):raise ValueError("Native numeric input")
                    n=number(v)
                    if k=="integer" and n!=n.to_integral_value() or "minimum" in f and n<number(f["minimum"]) or "maximum" in f and n>number(f["maximum"]):raise ValueError("Numeric constraint")
                out[h]=n;raw.append(n if k=="date" else v)
            except ValueError:
                bad=True;out[h]=None;raw.append(v)
        for c in calcs:
            v=expr_value(c["expression"],out);out[c["header"]]=v
            if v is None:bad=True
        entry={"raw":raw,"values":out,"state":"invalid" if bad else "valid"}
        if keys and all(out.get(k) is not None for k in keys):seen.setdefault(tuple(out[k] for k in keys),[]).append(entry)
        result.append(entry)
    for entries in seen.values():
        if len(entries)>1:
            for e in entries:e["state"]="invalid"
    return result

def reference(entries,summaries):
    good=[e["values"] for e in entries if e["state"]=="valid"]
    invalid=sum(e["state"]=="invalid" for e in entries)
    out={}
    for s in summaries:
        op=s["op"];v=None
        if op=="count":v=len(good)
        elif good and not invalid:
            if op=="ratio":
                pairs=[(r.get(s["numerator"]),r.get(s["denominator"])) for r in good]
                if all(a is not None and b is not None and b>=0 and (b>0 or a==0) for a,b in pairs):
                    n=sum(a for a,b in pairs);d=sum(b for a,b in pairs)
                    if d>0:v=n/d
            else:
                vals=[r.get(s["field"]) for r in good]
                if all(x is not None for x in vals):v=sum(vals) if op=="sum" else sum(vals)/len(vals)
        out[s["label"]]=v
    return {"valid":len(good),"invalid":invalid,"summaries":out}

def build(path,req,*,demo=False):
    plan,theme,fields,keys,calcs,summaries,status=prepare(req);lang=plan["language"]
    t=lambda fa,en:fa if lang=="fa" else en if lang=="en" else fa+" / "+en
    rows=req.get("demo_rows",[]) if demo else []
    if not isinstance(rows,list):raise ValueError("Synthetic rows must be a list")
    entries=evaluate_rows(fields,keys,calcs,rows)
    expected=reference(entries,summaries)
    if expected["invalid"]:raise ValueError("Synthetic fixtures must be valid; test invalid cases with oracle")
    path=Path(path)
    if path.exists() or path.suffix.lower()!=".xlsx":raise ValueError("Choose new XLSX")
    valid,invalid=t("معتبر","Valid"),t("نامعتبر","Invalid")
    with xlsxwriter.Workbook(str(path),{"strings_to_formulas":False,"strings_to_urls":False}) as w:
        st=NativeStyles(w,theme)
        data=w.add_worksheet(t("داده","Data").replace(" / "," - "))
        rep=w.add_worksheet(t("خلاصه","Summary").replace(" / "," - ")) if summaries else None
        names=[f["header"] for f in fields+calcs]+[status]
        for sheet in [data]+([rep] if rep else []):
            sheet.hide_gridlines(2);sheet.set_zoom(100);sheet.set_default_row(21);sheet.set_landscape();sheet.set_paper(9);sheet.fit_to_pages(1,0)
            sheet.set_tab_color(theme["color"]["header"])
            if lang!="en":sheet.right_to_left()
        # Keep a one-sheet register compact, embedding an approved logo where
        # there is sufficient native column space. No decorative sheet.
        logo=approved_logo(theme,max_width=110,max_height=28) if rep is None else None
        if logo and len(names)>=4:
            merge_text(data,0,0,0,len(names)-3,req["title"],st.get("title"))
            stream,sx,sy=logo
            if data.insert_image(0,len(names)-2,"logo",{"image_data":stream,"x_scale":sx,"y_scale":sy})!=0:raise ValueError("Logo embedding failed")
        else:merge_text(data,0,0,0,len(names)-1,req["title"],st.get("title"))
        data.set_row(0,32)
        merge_text(data,1,0,1,len(names)-1,req["note"]+" | "+(t("نمونه ساختگی","Synthetic data") if demo else t("ورود داده خام","Raw input")),st.get("note"));data.set_row(1,32)
        if rep:data.write_url("A3","internal:'"+rep.name+"'!A1",st.get("input","text"),t("خلاصه","Summary"))
        fmts=[st.get("input",fmt_kind(f["kind"])) for f in fields]+[st.get("calculated",c["kind"]) for c in calcs]+[st.get("calculated")]
        specs=[];fits=[]
        for i,h in enumerate(names):
            k=(fields+calcs)[i]["kind"] if i<len(fields)+len(calcs) else "status"
            kind="number" if k=="currency" else k
            fit=fit_column(h,[e["values"].get(h) for e in entries],kind=kind,density=st.density)
            fits.append(fit);data.set_column(i,i,fit.width,fmts[i]);specs.append({"header":h,"header_format":st.get("header"),"format":fmts[i]})
        data.set_row(3,max(f.header_height for f in fits))
        x=lambda h:"[[#This Row],["+h+"]]"
        col=lambda h:"CustomInput["+h+"]"
        base=native_checks("CustomInput",[(f["header"],native_kind(f["kind"]),f["required"]) for f in fields],keys,valid=valid,invalid=invalid)
        checks=[f'EXACT({base[1:]},{quoted(valid)})']
        for f in fields:
            ref=x(f["header"])
            for bound,op in (("minimum",">="),("maximum","<=")):
                if bound in f:checks.append(f'OR({ref}="",{ref}{op}{f[bound]})')
        empty="COUNTA("+",".join(x(f["header"]) for f in fields)+")=0"
        known={f["header"] for f in fields if f["kind"] in NUMERIC}
        formulas={}
        for c in calcs:
            refs=sorted(expr_refs(c["expression"],known));known.add(c["header"])
            gate="AND("+",".join(f"ISNUMBER({x(h)})" for h in refs)+")" if refs else "TRUE"
            formulas[c["header"]]=f'=IFERROR(IF(AND(NOT({empty}),{gate}),{expr_formula(c["expression"])},""),"")'
            checks.append(f'ISNUMBER({x(c["header"])})')
        formulas[status]=f'=IFERROR(IF({empty},"",IF(AND({",".join(checks)}),{quoted(valid)},{quoted(invalid)})),{quoted(invalid)})'
        for h,f in formulas.items():
            if len(f)>8192:raise ValueError("Formula exceeds Excel length limit")
            specs[names.index(h)]["formula"]=f
        cap=max(2,len(entries));data.add_table(3,0,3+cap,len(names)-1,{"name":"CustomInput","style":None,"columns":specs})
        for i in range(cap):
            e=entries[i] if i<len(entries) else {"raw":[None]*len(fields),"values":{},"state":"blank"}
            for j,v in enumerate(e["raw"]):
                if v is not None:
                    if type(v) is date:data.write_datetime(i+4,j,v,fmts[j])
                    else:data.write(i+4,j,v,fmts[j])
            for h,f in formulas.items():
                v=(valid if e["state"]=="valid" else invalid if e["state"]=="invalid" else "") if h==status else e["values"].get(h)
                j=names.index(h);data.write_formula(i+4,j,f,fmts[j],float(v) if isinstance(v,Decimal) else v if v is not None else "")
            if e["state"]!="blank":
                height,_=fit_row([str(e["values"][h]) if e["values"].get(h) is not None else "" for h in names],[f.width for f in fits],density=st.density)
                data.set_row(i+4,height)
        for i,f in enumerate(fields):
            if f["kind"] in NUMERIC:
                low,high=f.get("minimum"),f.get("maximum")
                if low is not None or high is not None:
                    args={"validate":"integer" if f["kind"]=="integer" else "decimal"}
                    if low is not None and high is not None:args.update(criteria="between",minimum=low,maximum=high)
                    elif low is not None:args.update(criteria=">=",value=low)
                    else:args.update(criteria="<=",value=high)
                    data.data_validation(4,i,1048575,i,args)
        data.conditional_format(4,len(names)-1,1048575,len(names)-1,{"type":"cell","criteria":"==","value":quoted(invalid),"format":st.get("danger")})
        data.freeze_panes(4,1);data.repeat_rows(3);data.print_area(0,0,3+cap,len(names)-1)
        if rep:
            rep.set_column("A:A",40);rep.set_column("B:B",23);rep.set_column("C:F",14)
            logo=approved_logo(theme,max_width=130,max_height=36)
            merge_text(rep,0,0,0,3 if logo else 5,req["title"],st.get("title"));rep.set_row(0,34)
            if logo:
                stream,sx,sy=logo
                if rep.insert_image(0,4,"logo",{"image_data":stream,"x_scale":sx,"y_scale":sy})!=0:raise ValueError("Logo embedding failed")
            merge_text(rep,1,0,1,5,t("خلاصه تمام ردیف‌های معتبر؛ مستقل از فیلتر نمایشی جدول.","Summary of all valid records; independent of table view filters."),st.get("note"));rep.set_row(1,30)
            rep.write_url("A3","internal:'"+data.name+"'!A1",st.get("input","text"),t("داده خام","Raw data"))
            cnt=f'COUNTIF({col(status)},{literal_criteria(valid)})';bad=f'COUNTIF({col(status)},{literal_criteria(invalid)})'
            for r,label,expr,v in ((4,t("ردیف معتبر","Valid rows"),cnt,expected["valid"]),(5,t("ردیف نامعتبر","Invalid rows"),bad,expected["invalid"])):
                rep.write_string(r,0,label,st.get("label"));rep.write_formula(r,1,"="+expr,st.get("calculated","integer"),v)
            rep.write_row("A8",[t("شاخص","Measure"),t("مقدار","Value")],st.get("header"))
            for i,s in enumerate(summaries,8):
                op=s["op"];rep.write_string(i,0,s["label"],st.get("label"))
                gate="$B$6=0,$B$5>0"
                crit=f'{col(status)},{literal_criteria(valid)}'
                if op=="count":f="="+cnt
                elif op=="ratio":
                    a,b=col(s["numerator"]),col(s["denominator"])
                    # COUNT of numbers excludes blanks; SUMPRODUCT checks each pair.
                    check=f'SUMPRODUCT(--({col(status)}={quoted(valid)}),--ISNUMBER({a}),--ISNUMBER({b}),--({b}>=0),--((({b}>0)+({a}=0))>0))=$B$5'
                    f=f'=IFERROR(IF(AND({gate},{check},SUMIFS({b},{crit})>0),SUMIFS({a},{crit})/SUMIFS({b},{crit}),""),"")'
                else:
                    c=col(s["field"]);check=f'SUMPRODUCT(--({col(status)}={quoted(valid)}),--ISNUMBER({c}))=$B$5'
                    expr=f'SUMIFS({c},{crit})'+("/$B$5" if op=="mean" else "")
                    f=f'=IFERROR(IF(AND({gate},{check}),{expr},""),"")'
                v=expected["summaries"][s["label"]]
                rep.write_formula(i,1,f,st.get("calculated","integer" if op=="count" else s["kind"]),float(v) if v is not None else "")
            rep.conditional_format("B6",{"type":"cell","criteria":">","value":0,"format":st.get("danger")})
            rep.print_area(0,0,7+len(summaries),5)
            rep.activate()
    return {"expected":expected,"visual_acceptance":"NOT RUN","sheets":2 if summaries else 1,
            "warnings":st.warnings+([ "Approved logo omitted in narrow register; visual review needed." ] if not summaries and logo and len(names)<4 else [])}

if __name__=="__main__":
    p=argparse.ArgumentParser(description=__doc__);p.add_argument("request",type=Path);p.add_argument("output",type=Path);p.add_argument("--demo",action="store_true")
    a=p.parse_args();print(json.dumps(build(a.output,json.loads(a.request.read_text(encoding="utf-8")),demo=a.demo),ensure_ascii=False,default=str))
