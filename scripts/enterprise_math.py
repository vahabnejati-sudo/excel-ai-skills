"""Unified monthly KPI contract. Independent Decimal evaluation; not compliance approval."""
import csv
from pathlib import Path
from decimal import Decimal,InvalidOperation
ROOT=Path(__file__).resolve().parents[1]
def catalog(path=ROOT/"assets/enterprise-kpis.csv"):
    with Path(path).open(encoding="utf-8-sig",newline="") as f: rows=list(csv.DictReader(f))
    if not rows or len({r["id"] for r in rows})!=len(rows):raise ValueError("empty or duplicate catalogue")
    for r in rows:
        if r["aggregation"] not in ("sum","monthly","ratio","ratio_million","ratio_thousand","ratio_200k") or r["direction"] not in ("higher","lower","neutral"):raise ValueError("invalid catalogue")
        if any(r[k] not in ("0","1") for k in ("allow_negative","bounded_fraction","integer_numerator")):raise ValueError("invalid catalogue validation rule")
        if number(r["factor"])<=0:raise ValueError("invalid factor")
    return {r["id"]:r for r in rows}
def blank(x):return x is None or x==""
def evidence(x):return isinstance(x,str) and bool(x.strip())
def number(x):
    if blank(x) or isinstance(x,bool):raise ValueError("numeric input required")
    try:n=Decimal(str(x))
    except (InvalidOperation,ValueError):raise ValueError("invalid number") from None
    if not n.is_finite():raise ValueError("nonfinite value")
    return n
def components(defn,row):
    n=number(row.get("numerator"))
    if defn["allow_negative"]!="1" and n<0:raise ValueError("negative numerator")
    if defn["integer_numerator"]=="1" and n!=n.to_integral_value():raise ValueError("fractional count")
    if defn["aggregation"].startswith("ratio"):
        den=number(row.get("denominator"))
        if den<=0:raise ValueError("positive denominator required")
        if defn["id"]=="QC_DPMO" and n>den:raise ValueError("defects exceed binary opportunities")
        v=n/den*number(defn["factor"])
    else:
        if not blank(row.get("denominator")):raise ValueError("denominator not applicable")
        den=None;v=n
    if defn["bounded_fraction"]=="1" and not 0<=v<=1:raise ValueError("fraction outside [0,1]")
    return n,den,v
def evaluate(defn,row):
    def result(status,value=None):return {"status":status,"actual":value}
    if not any(not blank(row.get(k)) for k in ("numerator","denominator","evidence_id","reviewed","target","limit","threshold_evidence")):
        return result("NO_DATA")
    try:_,_,value=components(defn,row)
    except ValueError:return result("INVALID")
    if row.get("reviewed")!="Y" or not evidence(row.get("evidence_id")):return result("UNVERIFIED")
    target,limit=row.get("target"),row.get("limit")
    if blank(target) and blank(limit):return result("REVIEW_NO_THRESHOLD",value)
    if defn["direction"]=="neutral" or not evidence(row.get("threshold_evidence")):return result("REVIEW_THRESHOLD",value)
    try:
        t=None if blank(target) else number(target);l=None if blank(limit) else number(limit)
        for x in (t,l):
            if x is None:continue
            if defn["allow_negative"]!="1" and x<0:raise ValueError()
            if defn["bounded_fraction"]=="1" and not 0<=x<=1:raise ValueError()
        higher=defn["direction"]=="higher"
        if t is not None and l is not None and (t<l if higher else t>l):raise ValueError()
    except ValueError:return result("REVIEW_THRESHOLD",value)
    if l is not None and (value<l if higher else value>l):return result("OUTSIDE_LIMIT",value)
    if t is not None:return result("TARGET_MET" if (value>=t if higher else value<=t) else "TARGET_MISSED",value)
    return result("WITHIN_LIMIT",value)
def rollup(defn,rows,months):
    """Exact selected month set, one row/month; no threshold aggregation."""
    months=list(months);rows=list(rows)
    if not months or any(type(m) is not int or not 1<=m<=12 for m in months) or len(set(months))!=len(months):raise ValueError("invalid period")
    if any(r.get("metric_id")!=defn["id"] for r in rows):raise ValueError("mixed metric")
    selected=[r for r in rows if r.get("month") in months]
    if len(selected)!=len(months) or {r.get("month") for r in selected}!=set(months):return None
    if defn["aggregation"]=="monthly" and len(months)>1:return None
    values=[]
    for r in selected:
        if r.get("reviewed")!="Y" or not evidence(r.get("evidence_id")):return None
        try:values.append(components(defn,r))
        except ValueError:return None
    n=sum(v[0] for v in values)
    return n/sum(v[1] for v in values)*number(defn["factor"]) if defn["aggregation"].startswith("ratio") else n
