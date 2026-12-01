"""Independent QC statistics and evidence checks. Never authorizes lot release."""
from decimal import Decimal
from statistics import mean,stdev
from finance_math import d,ratio
def whole(v):
    x=d(v)
    if x!=x.to_integral_value():raise ValueError("integer count required")
    return int(x)
def sampling(plan,inspected,nonconforming):
    result=lambda status,reason:dict(status=status,reason=reason,release_authorized=False)
    if not isinstance(plan,dict) or any(not isinstance(plan.get(k),str) or not plan[k].strip() for k in ("revision","evidence","approved_by")) or plan.get("kind")!="single_attribute":
        return result("UNVERIFIED","approved single-attribute plan required")
    try:
        n,ac,re,lot,seen,bad=map(whole,(plan.get("n"),plan.get("ac"),plan.get("re"),plan.get("lot_size"),inspected,nonconforming))
        if not 0<n<=lot or not 0<=ac<re<=n or re!=ac+1 or seen!=n or bad>seen:raise ValueError()
    except ValueError:return result("UNVERIFIED","invalid or incomplete plan or sample")
    return result("PASS" if bad<=ac else "FAIL","sample criterion only")
def capability(values,lsl,usl,within_sigma=None,*,model_approved=False):
    if model_approved is not True:raise ValueError("approved model required")
    x=[d(v,True) for v in values];lo,hi=d(lsl,True),d(usl,True)
    if len(x)<2 or hi<=lo:raise ValueError("sample or specification invalid")
    m=mean(x);overall=stdev(x)
    def indices(s):
        if s<=0:return None,None
        return (hi-lo)/(6*s),min(hi-m,m-lo)/(3*s)
    pp,ppk=indices(overall)
    cp,cpk=indices(d(within_sigma)) if within_sigma is not None else (None,None)
    return dict(n=len(x),mean=m,overall_sigma=overall,pp=pp,ppk=ppk,cp=cp,cpk=cpk)
def imr_baseline(values,*,model_approved=False):
    if model_approved is not True:raise ValueError("approved model required")
    x=[d(v,True) for v in values]
    if len(x)<2:raise ValueError("at least two ordered observations required")
    m=mean(x);mr=mean(abs(b-a) for a,b in zip(x,x[1:]))
    if mr<=0:raise ValueError("zero moving range: investigate measurement/model")
    spread=3*mr/Decimal("1.128")
    return dict(n=len(x),center=m,lcl=m-spread,ucl=m+spread,mr_center=mr,mr_lcl=Decimal(0),mr_ucl=Decimal("3.267")*mr)
def quality_rates(expected,passed,failed,critical_unresolved):
    e,p,f,c=map(whole,(expected,passed,failed,critical_unresolved))
    if p+f>e or c>e-p:raise ValueError("inconsistent counts")
    return dict(coverage=ratio(Decimal(p+f),Decimal(e)),conformity=ratio(Decimal(p),Decimal(p+f)),unverified=e-p-f,critical_unresolved=c,review_required=(e==0 or c>0 or p+f<e or f>0))
def dpmo(defects,opportunities):
    n,m=map(whole,(defects,opportunities))
    if n>m:raise ValueError("defects exceed binary opportunities")
    return ratio(Decimal(n)*1000000,Decimal(m))
