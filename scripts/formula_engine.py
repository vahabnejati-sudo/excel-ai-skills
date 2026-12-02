"""P04 formula decisions, guarded native formulas and independent numeric checks.

Selection is based on caller-verified client capabilities, not a guessed
Excel edition. Reference calculations never replace native workbook formulas.
"""
from dataclasses import dataclass
from decimal import Decimal, InvalidOperation
from datetime import datetime
from collections import defaultdict
import re

@dataclass(frozen=True)
class Method:
    name: str
    reason: str
    update: str
    requirements: tuple=()

def select_method(task, *, capabilities=(), live=True, complex_model=False):
    """Return a maintainable method and its update semantics.

    capabilities are explicitly verified feature tokens: xlookup, dynamic_arrays,
    let, lambda, power_query, pivot, data_model. Unknown support uses baseline
    formulas; optional refresh features are never selected for strict live use.
    """
    known={"xlookup","dynamic_arrays","let","lambda","power_query","pivot","data_model"}
    supported=set(capabilities)
    if supported-known:raise ValueError("Unknown capability")
    if task=="input_table":
        return Method("Excel Table + calculated columns","Expandable structured input","recalculate")
    if task=="aggregate":
        if complex_model and not live and "data_model" in supported:
            return Method("Data Model / DAX","Relational grouping with declared model","refresh",("data_model",))
        if complex_model and not live and "pivot" in supported:
            return Method("PivotTable","Large grouped summary","refresh",("pivot",))
        return Method("SUMIFS / COUNTIFS","Live conditional totals on validated dimensions","recalculate")
    if task=="lookup":
        return Method("XLOOKUP","Exact match after uniqueness validation","recalculate",("xlookup",)) if "xlookup" in supported else Method("INDEX / MATCH","Compatible exact-match lookup after uniqueness validation","recalculate")
    if task=="filter":
        return Method("FILTER / SORT","Native spill outside tables","recalculate",("dynamic_arrays",)) if "dynamic_arrays" in supported else Method("Table filters + SUMIFS / COUNTIFS","Compatible filtering and explicitly scoped summaries; not a spill view","recalculate")
    if task=="repeat_expression":
        return Method("LET","Name reused expressions","recalculate",("let",)) if "let" in supported else Method("Helper columns","Compute once per eligible record","recalculate")
    if task=="reusable_logic":
        return Method("LAMBDA","Named reusable logic","recalculate",("lambda",)) if "lambda" in supported else Method("Documented helper formulas","Compatible reusable pattern","recalculate")
    if task=="import":
        return Method("Power Query","Repeatable external import; explicit refresh","refresh",("power_query",)) if not live and "power_query" in supported else Method("Paste into native Table","No external refresh dependency","manual input / recalculate")
    if task=="weighted_ratio":
        return Method("SUM of eligible numerators / SUM of eligible denominators","Preserve weights and require positive denominator","recalculate")
    if task=="labor":
        return Method("Native timestamps + per-person segments","Separate person-time from machine elapsed time","recalculate")
    raise ValueError("Unsupported method selection task")

def number(value):
    if value is None or value=="" or isinstance(value,bool):raise ValueError("Missing or nonnumeric")
    try:n=Decimal(str(value))
    except (InvalidOperation,ValueError) as exc:raise ValueError("Invalid number") from exc
    if not n.is_finite():raise ValueError("Nonfinite number")
    return n

def weighted_ratio(rows, *, allow_signed=False, block_invalid=True, factor=1):
    """Strict default: any invalid included row blocks the published rate.

    A zero/zero row is valid and contributes no weight. A nonzero numerator
    with zero denominator is invalid for this paired-rate contract. Empty
    selection or zero total denominator gives None, never a fabricated zero.
    """
    factor=number(factor)
    if factor<=0:raise ValueError("Positive scale required")
    n=d=Decimal(0);valid=0;issues=[]
    for i,row in enumerate(rows,1):
        try:
            a,b=number(row[0]),number(row[1])
            if b<0 or (not allow_signed and a<0) or (b==0 and a!=0):
                raise ValueError("Invalid paired components")
        except (ValueError,TypeError,IndexError):
            issues.append(i);continue
        n+=a;d+=b;valid+=1
    rate=n/d*factor if valid and d>0 and not (block_invalid and issues) else None
    return {"numerator":n,"denominator":d,"valid":valid,"invalid_rows":issues,
            "rate":rate,"partial":bool(issues)}

def _cell(ref):
    if not isinstance(ref,str) or not re.fullmatch(r"(?:'[^'\r\n]+'!|[A-Za-z_][A-Za-z0-9_]*!)?\$?[A-Z]{1,3}\$?[1-9][0-9]{0,6}",ref):
        raise ValueError("Expected explicit single-cell reference")
    if "[" in ref or "]" in ref or ":" in ref or "\\" in ref:
        raise ValueError("External or invalid sheet reference")
    address=ref.rsplit("!",1)[-1].replace("$","")
    match=re.fullmatch(r"([A-Z]+)([0-9]+)",address)
    col=0
    for letter in match[1]:
        col=col*26+ord(letter)-64
    if col>16384 or int(match[2])>1048576:
        raise ValueError("Cell reference outside Excel grid")
    return ref

def ratio_formula(numerator,denominator,*,factor=1):
    n,d=_cell(numerator),_cell(denominator)
    f=number(factor)
    if f<=0:raise ValueError("Positive scale required")
    return f'=IF(AND(ISNUMBER({n}),ISNUMBER({d}),{d}>0),{n}/{d}*{format(f,"f")},"")'

def literal_criteria(text):
    """Quote a literal SUMIFS criterion, including wildcard/operator characters."""
    if not isinstance(text,str):raise ValueError("Text criterion required")
    escaped=text.replace("~","~~").replace("*","~*").replace("?","~?")
    # Leading '=' forces equality rather than interpreting >, < or = as operators.
    return '"='+escaped.replace('"','""')+'"'

def _column(table,header):
    if not isinstance(table,str) or not re.fullmatch(r"[A-Za-z_][A-Za-z0-9_]*",table):
        raise ValueError("Invalid table identifier")
    if not isinstance(header,str) or not header or any(c in header for c in "[]#'@\r\n"):
        raise ValueError("Use safe explicit header")
    return table+"["+header+"]"

def paired_aggregate_formulas(table,numerator,denominator,status,*,valid_label="Valid",invalid_label="Invalid",
                              date_column=None,start=None,end=None,block_invalid=True):
    """Aggregate paired components after row-level validation in the same scope.

    The status column MUST certify the pair contract, including zero denominator
    with nonzero numerator, types and sign policy. All in-scope records must be
    explicitly classified valid/invalid; blanks and other states are unclassified.
    Date windows are start-inclusive/end-exclusive. Invalid dates cannot be assigned
    to a period: caller must report global exceptions separately.
    """
    if not isinstance(valid_label,str) or not isinstance(invalid_label,str) or not valid_label or not invalid_label or valid_label.casefold()==invalid_label.casefold():
        raise ValueError("Distinct nonempty status labels required")
    n,d,s=(_column(table,h) for h in (numerator,denominator,status))
    extra=""
    if any(v is not None for v in (date_column,start,end)):
        if any(v is None for v in (date_column,start,end)):raise ValueError("Complete date window required")
        dates=_column(table,date_column)
        extra=f',{dates},">="&{_cell(start)},{dates},"<"&{_cell(end)}'
    valid=literal_criteria(valid_label);invalid=literal_criteria(invalid_label)
    args=f'{s},{valid}{extra}'
    sn=f'SUMIFS({n},{args})';sd=f'SUMIFS({d},{args})'
    cv=f'COUNTIFS({args})';ci=f'COUNTIFS({s},{invalid}{extra})'
    gate=f'AND({cv}>0,{sd}>0'+(f',{ci}=0' if block_invalid else '')+')'
    if date_column is not None:
        gate=f'AND(ISNUMBER({_cell(start)}),ISNUMBER({_cell(end)}),{_cell(end)}>{_cell(start)},{gate})'
    return {"numerator":"="+sn,"denominator":"="+sd,"valid":"="+cv,"invalid":"="+ci,
            "rate":f'=IF({gate},{sn}/{sd},"")'}

def labor_summary(segments, *, block_invalid=True):
    """One person per eligible segment, naive timestamps in one declared zone.

    Overnight is represented by actual dates. Stops are attributable minutes
    inside the segment; factor in [0,1] must be approved. Any overlap for the
    same person invalidates all overlapping segments, not other people.
    """
    accepted=[];issues={};people=defaultdict(list)
    for i,r in enumerate(segments,1):
        try:
            person=r["person"];start=r["start"];end=r["end"]
            if not isinstance(person,str) or not person.strip():raise ValueError("Missing person")
            if not isinstance(start,datetime) or not isinstance(end,datetime) or start.tzinfo is not None or end.tzinfo is not None or end<=start:
                raise ValueError("Invalid local timestamps")
            minutes=number((end-start).total_seconds())/60
            stop=number(r["stop_minutes"]);factor=number(r["factor"])
            if stop<0 or stop>minutes or not 0<=factor<=1:raise ValueError("Invalid stop or factor")
            record=(i,start,end,(minutes-stop)*factor)
            accepted.append(record);people[person].append(record)
        except (KeyError,ValueError,TypeError):issues[i]="INVALID_SEGMENT"
    for records in people.values():
        records.sort(key=lambda x:x[1])
        active=[]
        for row in records:
            active=[r for r in active if r[2]>row[1]]
            if active:
                issues[row[0]]="OVERLAP"
                for prior in active:issues[prior[0]]="OVERLAP"
            active.append(row)
    minutes=sum((r[3] for r in accepted if r[0] not in issues),Decimal(0))
    count=sum(r[0] not in issues for r in accepted)
    return {"person_minutes":None if (block_invalid and issues) or not count else minutes,
            "valid":count,"issues":issues,"eligible_minutes":minutes}

def labor_formula(start,end,stop_minutes,factor):
    a,b,s,f=map(_cell,(start,end,stop_minutes,factor))
    duration=f'({b}-{a})*1440'
    return f'=IF(AND(ISNUMBER({a}),ISNUMBER({b}),ISNUMBER({s}),ISNUMBER({f}),{b}>{a},{s}>=0,{s}<={duration},{f}>=0,{f}<=1),({duration}-{s})*{f},"")'
