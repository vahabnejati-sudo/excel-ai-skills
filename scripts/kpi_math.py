"""Independent Decimal reference calculations, not regulatory disposition."""
from decimal import Decimal, InvalidOperation
from collections import Counter
def number(x):
    if isinstance(x, bool) or x is None: raise ValueError("missing/non-numeric")
    try: n=Decimal(str(x))
    except (InvalidOperation, ValueError): raise ValueError("non-numeric") from None
    if not n.is_finite() or n<0: raise ValueError("negative or nonfinite")
    return n
def ratio(n,d):
    return n/d if d>0 else None
FIELDS=("opening_kg","input_kg","good_kg","waste_kg","other_kg","closing_kg","labor_h")
def summarize(rows):
    """One row per unique system boundary. All seven measures mandatory, zero allowed."""
    rows=list(rows)
    ids=Counter(str(r.get("id") or "").strip().casefold() for r in rows)
    totals={k:Decimal(0) for k in FIELDS}; rejected=[]; accepted=0
    for i,r in enumerate(rows,1):
        key=str(r.get("id") or "").strip().casefold()
        try:
            if not key or ids[key]!=1: raise ValueError("missing or duplicate ID")
            v={k:number(r.get(k)) for k in FIELDS}
        except ValueError as e:
            rejected.append({"row":i,"reason":str(e)});continue
        for k in FIELDS: totals[k]+=v[k]
        accepted+=1
    t=totals
    variance=t["opening_kg"]+t["input_kg"]-t["good_kg"]-t["waste_kg"]-t["other_kg"]-t["closing_kg"]
    return {"accepted":accepted,"rejected":rejected,"totals":t,
            "waste_rate":ratio(t["waste_kg"],t["input_kg"]),
            "yield_rate":ratio(t["good_kg"],t["input_kg"]),
            "kg_per_person_hour":ratio(t["input_kg"],t["labor_h"]),
            "person_minutes_per_kg":ratio(t["labor_h"]*60,t["input_kg"]),
            "mass_balance_kg":variance if accepted else None}
