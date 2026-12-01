"""Conservative numeric criterion check. Does NOT authorize product release.
Only exact product/method/unit/scope matching, approved numeric results, and half-open dates.
Uncertainty, detection qualifiers and sampling interpretation require competent manual review.
"""
from datetime import date
from decimal import Decimal,InvalidOperation
KEYS=("criterion_id","jurisdiction","product","grade","process","matrix","parameter","method","unit")
def check(obs,specs):
    def out(status,reason,spec=None):
        return {"status":status,"reason":reason,"spec_id":None if spec is None else spec.get("spec_id"),"release_authorized":False}
    if any(not isinstance(obs.get(k),str) or not obs[k].strip() for k in KEYS):
        return out("UNVERIFIED","missing scope")
    try: event=date.fromisoformat(obs["date"])
    except (KeyError,ValueError,TypeError): return out("UNVERIFIED","invalid event date")
    matches=[]
    for s in specs:
        if not all(s.get(k)==obs[k] for k in KEYS):continue
        if s.get("status")!="approved": continue
        try:
            start=date.fromisoformat(s["effective_from"])
            end=date.fromisoformat(s["effective_to"]) if s.get("effective_to") else date.max
            if start>=end:raise ValueError()
        except (KeyError,TypeError,ValueError):return out("UNVERIFIED","invalid specification dates")
        if start<=event<end: matches.append(s)
    if len(matches)!=1:return out("UNVERIFIED","missing or overlapping approved criterion")
    s=matches[0]
    if any(not isinstance(s.get(k),str) or not s[k].strip() for k in ("spec_id","revision","document_id","evidence_id","approval_owner","approved_on")):
        return out("UNVERIFIED","missing approval or source",s)
    try:
        if date.fromisoformat(s["approved_on"])>event:return out("UNVERIFIED","approval after event",s)
    except (TypeError,ValueError):return out("UNVERIFIED","invalid approval date",s)
    if obs.get("result_status")!="valid" or obs.get("qualifier")!="=" or obs.get("decision_rule")!="direct_numeric" or s.get("decision_rule")!="direct_numeric":
        return out("UNVERIFIED","measurement or decision rule requires review",s)
    try:
        def dec(v):
            if v is None or isinstance(v,bool):raise ValueError()
            n=Decimal(str(v))
            if not n.is_finite():raise ValueError()
            return n
        v=dec(obs.get("value"));op=s.get("operator")
        if op in ("<","<="):
            upper=dec(s.get("upper_limit"));passed=v<upper if op=="<" else v<=upper
        elif op in (">",">="):
            lower=dec(s.get("lower_limit"));passed=v>lower if op==">" else v>=lower
        elif op=="[]":
            lower,upper=dec(s.get("lower_limit")),dec(s.get("upper_limit"))
            if lower>upper:raise ValueError()
            passed=lower<=v<=upper
        else:raise ValueError()
    except (InvalidOperation,ValueError,TypeError):return out("UNVERIFIED","invalid value, limit or operator",s)
    return out("PASS" if passed else "FAIL","numeric criterion only",s)
