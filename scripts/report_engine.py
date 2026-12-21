"""P05: native formula-live scoped reports; no macros or refresh dependency.

Explicit reporting periods and dimension domains are caller-owned configuration.
Source records are retained. Invalid source rows block publication conservatively.
"""
from dataclasses import dataclass
from datetime import date
from decimal import Decimal
from formula_engine import _cell, _column, number

@dataclass(frozen=True)
class Period:
    label: str
    start: date
    end: date

def validate_periods(periods):
    if not periods or len({p.label.casefold() for p in periods})!=len(periods):
        raise ValueError("Use unique nonempty period labels")
    for p in periods:
        if not p.label.strip() or any(c in p.label for c in "*?~") or type(p.start) is not date or type(p.end) is not date or p.start>=p.end:
            raise ValueError("Invalid period definition")

def quoted(value):
    if not isinstance(value,str):raise ValueError("Expected text label")
    return '"'+value.replace('"','""')+'"'

def scope_formula(table, *, date_header, status_header, start, end,
                  filters, controls_valid, valid_label="Valid", all_label="All"):
    """Calculated-column membership: 1 included, 0 outside, -1 invalid, blank unused.

    Caller certifies typed dates, unique keys, business validity, and dimension
    domain through a separate status calculated column. Filters are (header, cell)
    pairs with explicit exact case-sensitive comparisons; all-label is reserved.
    Global invalid rows are conservatively flagged even outside the selected scope.
    """
    if len({h for h,_ in filters})!=len(filters):raise ValueError("Duplicate dimension")
    for h in [date_header,status_header,*[h for h,_ in filters]]:_column(table,h)
    a,b,ready=map(_cell,(start,end,controls_valid))
    row=lambda h:"[[#This Row],["+h+"]]"
    checks=[f"ISNUMBER({row(date_header)})",f"{row(date_header)}>={a}",f"{row(date_header)}<{b}"]
    for h,ref in filters:
        ref=_cell(ref)
        checks.append(f'OR(EXACT({ref},{quoted(all_label)}),EXACT({row(h)},{ref}))')
    status=row(status_header)
    return f'=IFERROR(IF({status}="","",IF(NOT(EXACT({status},{quoted(valid_label)})),-1,IF({ready},IF(AND({",".join(checks)}),1,0),0))),-1)'

def report_formulas(table, *, included, numerator, denominator, controls_valid):
    """Strict scoped summary. Blank when no rows or invalid controls/source."""
    i,n,d=(_column(table,h) for h in (included,numerator,denominator))
    ready=_cell(controls_valid)
    count=f"COUNTIF({i},1)";bad=f"COUNTIF({i},-1)"
    sn=f"SUMIFS({n},{i},1)";sd=f"SUMIFS({d},{i},1)"
    gate=f"AND({ready},{bad}=0,{count}>0)"
    return {"count":f'=IF({ready},{count},"")',"invalid":"="+bad,
            "numerator":f'=IF({gate},{sn},"")',
            "denominator":f'=IF({gate},{sd},"")',
            "rate":f'=IF(AND({gate},{sd}>0),{sn}/{sd},"")'}

def summarize(rows,period,filters,*,all_label="All"):
    """Independent reference evaluation of already validated source records."""
    validate_periods([period])
    invalid=sum(not r["valid"] for r in rows)
    selected=[r for r in rows if r["valid"] and period.start<=r["date"]<period.end
              and all(v==all_label or r[k]==v for k,v in filters.items())]
    n=sum((number(r["numerator"]) for r in selected),Decimal(0))
    d=sum((number(r["denominator"]) for r in selected),Decimal(0))
    return {"count":len(selected),"invalid":invalid,
            "numerator":n if selected and not invalid else None,
            "denominator":d if selected and not invalid else None,
            "rate":n/d if selected and not invalid and d>0 else None}
