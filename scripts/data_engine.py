"""P03: lossless source profiling and explicit schema validation.

Offline preparation only: this never edits source files, silently repairs records,
or replaces live Excel formulas. CSV inputs remain exact text. JSON output records
source positions, raw values, normalized candidates and validation issues.
"""
import argparse
import csv
import json
import re
from collections import Counter
from dataclasses import dataclass
from datetime import date
from decimal import Decimal, InvalidOperation
from pathlib import Path

DIGITS=str.maketrans("۰۱۲۳۴۵۶۷۸۹٠١٢٣٤٥٦٧٨٩","01234567890123456789")
KINDS={"identifier","text","number","integer","percent","gregorian","jalali"}
DATE_RE=re.compile(r"([0-9]{4})([-/])([0-9]{1,2})\2([0-9]{1,2})")

def missing(v):
    return v is None or isinstance(v,str) and not v.strip()

def decimal_value(v, *, separator=".", thousands=None, percent=False):
    """Explicit source convention, no guess between decimal and grouping."""
    if separator not in (".",",","٫") or thousands not in (None,",",".","٬"," ","\u202f") or separator==thousands:
        raise ValueError("Invalid numeric convention")
    if isinstance(v,bool) or not isinstance(v,(str,int,float,Decimal)):
        raise ValueError("Expected numeric input")
    s=str(v).strip().translate(DIGITS).replace("−","-")
    suffix=s.endswith(("%","٪"))
    if suffix:
        if not percent:raise ValueError("Unexpected percent sign")
        s=s[:-1].strip()
    if thousands:
        sign=""
        if s.startswith(("+","-")):sign,s=s[0],s[1:]
        parts=s.split(separator)
        if len(parts)>2:raise ValueError("Multiple decimal separators")
        groups=parts[0].split(thousands)
        if len(groups)>1 and (not re.fullmatch(r"[0-9]{1,3}",groups[0]) or any(not re.fullmatch(r"[0-9]{3}",g) for g in groups[1:])):
            raise ValueError("Invalid thousands grouping")
        s=sign+"".join(groups)+(separator+parts[1] if len(parts)==2 else "")
    if separator!="." and "." in s:raise ValueError("Unexpected decimal separator")
    s=s.replace(separator,".")
    if not re.fullmatch(r"[+-]?(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)",s):
        raise ValueError("Invalid or ambiguous numeric text")
    try:v=Decimal(s)
    except InvalidOperation as exc:raise ValueError("Invalid number") from exc
    if not v.is_finite():raise ValueError("Nonfinite value")
    return v/100 if suffix else v

def date_key(v,kind,calendar=None):
    if not isinstance(v,str):raise ValueError("Expected explicit date text")
    m=DATE_RE.fullmatch(v.translate(DIGITS).strip())
    if not m:raise ValueError("Expected YYYY/MM/DD or YYYY-MM-DD")
    y,mo,d=int(m[1]),int(m[3]),int(m[4])
    if kind=="gregorian":return date(y,mo,d).isoformat()
    key=f"{y:04d}/{mo:02d}/{d:02d}"
    if calendar is None or key not in calendar:
        raise ValueError("Jalali date not in verified calendar dimension")
    # Existing date_dimension.mjs output supplies the exact mapping.
    return date.fromisoformat(calendar[key]).isoformat()

def read_csv(path, *, delimiter=","):
    if delimiter not in (",",";","\t","|"):raise ValueError("Declare a supported delimiter")
    with Path(path).open("r",encoding="utf-8-sig",newline="") as stream:
        reader=csv.reader(stream,delimiter=delimiter,strict=True)
        headers=next(reader,[])
        if not headers or any(not h.strip() for h in headers) or len(headers)!=len(set(headers)):
            raise ValueError("Missing or duplicate source headers; map them explicitly first")
        # Retain even ragged and blank records; record index is CSV record, not physical line.
        records=[]
        for index,values in enumerate(reader,2):
            records.append({"record":index,"values":values})
    return headers,records

def schema_fields(schema,headers):
    fields=schema.get("fields")
    if not isinstance(fields,list) or not fields:raise ValueError("Declare fields explicitly")
    allowed={"name","source","kind","required","minimum","maximum","decimal","thousands","unit","factor","percent_input"}
    names=set();sources=set()
    for f in fields:
        if not isinstance(f,dict) or set(f)-allowed:raise ValueError("Invalid field definition")
        name,source,kind=f.get("name"),f.get("source"),f.get("kind")
        if not isinstance(name,str) or not name or name in names or source not in headers or source in sources or kind not in KINDS:
            raise ValueError("Missing, duplicate or unknown field mapping")
        if "required" in f and type(f["required"]) is not bool:raise ValueError("Required flag must be boolean")
        if kind in ("identifier","text","gregorian","jalali") and set(f)&{"minimum","maximum","decimal","thousands","factor","percent_input"}:
            raise ValueError("Numeric settings require a numeric field")
        if kind!="percent" and "percent_input" in f:raise ValueError("Percent convention requires a percent field")
        if kind=="percent" and f.get("percent_input") not in ("fraction","points","marked"):
            raise ValueError("Declare fraction, points, or marked percent convention")
        if "factor" in f and (kind not in ("number","integer") or not f.get("unit")):
            raise ValueError("Explicit conversion requires a declared output unit")
        if "factor" in f and decimal_value(f["factor"])<=0:raise ValueError("Conversion factor must be positive")
        for bound in ("minimum","maximum"):
            if bound in f:decimal_value(f[bound])
        if "minimum" in f and "maximum" in f and decimal_value(f["minimum"])>decimal_value(f["maximum"]):
            raise ValueError("Minimum exceeds maximum")
        names.add(name);sources.add(source)
    keys=schema.get("key",[])
    if not isinstance(keys,list) or len(set(keys))!=len(keys) or any(k not in names for k in keys):
        raise ValueError("Invalid declared key")
    if any(f["name"] in keys and f["kind"]!="identifier" for f in fields):
        raise ValueError("Keys must use explicit identifier fields")
    return fields,keys

def normalize(v,f,calendar):
    kind=f["kind"]
    if kind in ("identifier","text"):
        if not isinstance(v,str):raise ValueError("Text expected; do not coerce identifiers")
        if kind=="identifier" and (v!=v.strip() or "  " in v):raise ValueError("Identifier whitespace")
        return v
    if kind in ("gregorian","jalali"):return date_key(v,kind,calendar)
    mode=f.get("percent_input")
    marked=isinstance(v,str) and v.strip().endswith(("%","٪"))
    if kind=="percent" and marked!=(mode=="marked"):raise ValueError("Percent convention mismatch")
    n=v if isinstance(v,Decimal) and v.is_finite() else decimal_value(
        v,separator=f.get("decimal","."),thousands=f.get("thousands"),percent=kind=="percent")
    if mode=="points":n/=100
    if "factor" in f:n*=decimal_value(f["factor"])
    if kind=="integer" and n!=n.to_integral_value():raise ValueError("Expected integer")
    if "minimum" in f and n<decimal_value(f["minimum"]):raise ValueError("Below declared minimum")
    if "maximum" in f and n>decimal_value(f["maximum"]):raise ValueError("Above declared maximum")
    return n

def profile(headers,records,schema,*,calendar=None):
    if not isinstance(schema,dict) or set(schema)-{"fields","key"}:raise ValueError("Invalid schema object")
    if not headers or any(not isinstance(h,str) or not h.strip() for h in headers) or len(set(headers))!=len(headers):raise ValueError("Invalid source headers")
    fields,keys=schema_fields(schema,headers)
    source_indices={header:i for i,header in enumerate(headers)}
    mappings=[(f,source_indices[f["source"]]) for f in fields]
    results=[];key_rows={}
    for record in records:
        raw=list(record["values"])
        row={"record":record["record"],"raw":raw,"normalized":{},"issues":[]}
        issues=row["issues"];out=row["normalized"]
        if len(raw)!=len(headers):
            issues.append({"code":"ROW_WIDTH","field":None})
        source_cells=record.get("cells",{})
        if source_cells:
            row["source_cells"]=source_cells
        if (all(missing(v) for v in raw) and len(raw)==len(headers)
                and not any(cell.get("issue") for cell in source_cells.values())):
            row["status"]="blank";results.append(row);continue
        for f,i in mappings:
            name=f["name"]
            v=raw[i] if i<len(raw) else None
            source_issue=source_cells.get(i,{}).get("issue")
            if source_issue:
                out[name]=None
                issues.append({"code":source_issue,"field":name})
                continue
            if missing(v):
                out[name]=None
                if f.get("required",False) or name in keys:issues.append({"code":"MISSING","field":name})
                continue
            try:out[name]=normalize(v,f,calendar)
            except (ValueError,ArithmeticError):
                out[name]=None;issues.append({"code":"INVALID","field":name})
        if keys and all(out.get(k) is not None for k in keys):
            key_rows.setdefault(tuple(out[k] for k in keys),[]).append(row)
        results.append(row)
    for rows in key_rows.values():
        if len(rows)>1:
            for row in rows:row["issues"].append({"code":"DUPLICATE_KEY","field":None})
    counts=Counter({"blank":0,"valid":0,"invalid":0})
    for row in results:
        row["status"]=row.get("status","invalid" if row["issues"] else "valid")
        counts[row["status"]]+=1
    return {"headers":list(headers),"rows":results,"counts":{"source":len(results),**counts},
            "unmapped_headers":[h for h in headers if h not in {f["source"] for f in fields}],
            "issue_counts":dict(Counter(i["code"] for row in results for i in row["issues"]))}

def native_checks(table,fields,keys,*,valid="Valid",invalid="Invalid"):
    """Native calculated-column status formula for typed Excel input tables.

    fields are (header, kind, required) tuples; kinds are identifier/text/number/
    integer/date (native Gregorian serial). Date text, conversions and business
    limits need explicit additional validation. Case-sensitive keys use EXACT;
    no COUNTIF wildcard collision. All populated invalid records are retained.
    """
    if not re.fullmatch(r"[A-Za-z_][A-Za-z0-9_]*",table):raise ValueError("Invalid table name")
    names=[h for h,_,_ in fields]
    if not names or len(set(names))!=len(names) or any(not isinstance(h,str) or not h or any(ch in h for ch in "[]#'@\n\r") for h in names):
        raise ValueError("Use safe unique table headers")
    if len(set(keys))!=len(keys) or any(k not in names for k in keys):raise ValueError("Invalid key fields")
    if any(type(required) is not bool for _,_,required in fields):raise ValueError("Required flag must be boolean")
    if any(h in keys and kind!="identifier" for h,kind,_ in fields):raise ValueError("Keys must be identifiers")
    ref=lambda h:"[[#This Row],["+h+"]]"
    checks=[]
    for h,kind,required in fields:
        x=ref(h)
        if kind in ("identifier","text"):
            test=f'AND(ISTEXT({x}),LEN(TRIM({x}))>0)'
            if kind=="identifier":test=f'AND({test},EXACT({x},TRIM({x})))'
        elif kind=="number":test=f'ISNUMBER({x})'
        elif kind=="integer":test=f'AND(ISNUMBER({x}),{x}=INT({x}))'
        elif kind=="date":test=f'AND(ISNUMBER({x}),{x}=INT({x}),{x}>=1,{x}<=2958465,{x}<>60)'
        else:raise ValueError("Unsupported native type")
        checks.append(test if required or h in keys else f'OR({x}="",{test})')
    if keys:
        exact="*".join(f'--EXACT({table}[{k}],{ref(k)})' for k in keys)
        checks.append(f'SUMPRODUCT({exact})=1')
    q=lambda s:'"'+s.replace('"','""')+'"'
    empty="AND("+",".join(f'{ref(h)}=""' for h in names)+")"
    return f'=IFERROR(IF({empty},"",IF(AND({",".join(checks)}),{q(valid)},{q(invalid)})),{q(invalid)})'

def main():
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument("source",type=Path);p.add_argument("schema",type=Path)
    p.add_argument("--delimiter");p.add_argument("--calendar",type=Path)
    p.add_argument("--sheet",help="Exact source worksheet name for XLSX")
    p.add_argument("--range",dest="selection",help="Explicit XLSX rectangle including headers, e.g. A3:F24")
    a=p.parse_args()
    source=None
    if a.source.suffix.lower()==".xlsx":
        if a.sheet is None or a.selection is None or a.delimiter is not None:
            p.error("XLSX requires --sheet and --range")
        from xlsx_source import read_xlsx
        headers,records,source=read_xlsx(a.source,a.sheet,a.selection)
    else:
        if a.sheet is not None or a.selection is not None:
            p.error("--sheet and --range require an XLSX source")
        headers,records=read_csv(a.source,delimiter="," if a.delimiter is None else a.delimiter)
    calendar=None
    if a.calendar:
        with a.calendar.open(encoding="utf-8-sig",newline="") as f:
            calendar={r["JalaliDate"]:r["GregorianDate"] for r in csv.DictReader(f)}
    result=profile(headers,records,json.loads(a.schema.read_text(encoding="utf-8")),calendar=calendar)
    if source:
        result["source"]=source
    print(json.dumps(result,ensure_ascii=False,indent=2,default=str))
if __name__=="__main__":main()
