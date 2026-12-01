"""Independent industrial calculations, using explicit Decimal inputs and scope."""
from finance_math import d,ratio
from decimal import Decimal
def plan(qty, standard, setup, capacity):
    q,s,u,c=map(d,(qty,standard,setup,capacity))
    if s<=0: raise ValueError("positive approved standard required")
    required=q*s+u
    return dict(required_person_min=required,gap_person_min=c-required,load_ratio=ratio(required,c),max_good_qty=max(Decimal(0),c-u)/s)
def labor(attendance,exclusions,direct,support,avoidable,unknown):
    a,e,p,s,l,u=map(d,(attendance,exclusions,direct,support,avoidable,unknown))
    if a!=e+p+s+l+u:raise ValueError("time balance mismatch")
    net=a-e
    return dict(net_person_min=net,net_person_h=net/60,direct_person_h=p/60,loss_ratio=ratio(l,net),unknown_ratio=ratio(u,net))
def productivity(qty, person_min):
    q,t=map(d,(qty,person_min))
    return dict(person_min_per_unit=ratio(t,q),units_per_person_hour=ratio(q*60,t))
def oee(planned,run,total,good,ideal_cycle):
    p,r,t,g,i=map(d,(planned,run,total,good,ideal_cycle))
    if r>p or g>t or i<=0 or (r==0 and t>0):raise ValueError("invalid equipment scope")
    a,b,c=ratio(r,p),ratio(i*t,r),ratio(g,t)
    return dict(availability=a,performance=b,quality=c,oee=a*b*c if None not in (a,b,c) else None,performance_above_100=b is not None and b>1)
def standard_time(observed,rating,allowance,basis):
    o,r,a=map(d,(observed,rating,allowance))
    if o<=0 or r<=0:raise ValueError("positive observed and rating required")
    if basis=="standard":
        if a>=1:raise ValueError("allowance must be below 100%")
        return o*r/(1-a)
    if basis=="normal":return o*r*(1+a)
    raise ValueError("explicit allowance basis required")
def net_requirement(demand,safety,available,receipts):
    q,s,a,r=map(d,(demand,safety,available,receipts))
    return max(Decimal(0),q+s-a-r)
def takt(available_elapsed,demand):
    return ratio(d(available_elapsed),d(demand))
