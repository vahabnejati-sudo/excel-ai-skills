"""Independent management-accounting calculations; amounts in one declared currency."""
from decimal import Decimal, InvalidOperation
def d(v, signed=False):
    if v is None or isinstance(v,bool): raise ValueError("missing or nonnumeric")
    try: n=Decimal(str(v))
    except (InvalidOperation,ValueError): raise ValueError("invalid number") from None
    if not n.is_finite() or (not signed and n<0): raise ValueError("invalid sign or nonfinite")
    return n
def ratio(n,den):
    return n/den if den>0 else None
PNL_FIELDS=("sales","returns","discounts","cogs","selling","admin","other_operating","finance","other_nonoperating","tax")
SIGNED={"other_operating","other_nonoperating","tax"}
def pnl(rows):
    rows=list(rows)
    if not rows:return None
    t={k:sum((d(r.get(k),k in SIGNED) for r in rows),Decimal(0)) for k in PNL_FIELDS}
    net=t["sales"]-t["returns"]-t["discounts"]
    gross=net-t["cogs"]; op=gross-t["selling"]-t["admin"]+t["other_operating"]
    pre=op-t["finance"]+t["other_nonoperating"]; profit=pre-t["tax"]
    return dict(**t,net_sales=net,gross_profit=gross,operating_profit=op,pretax_profit=pre,net_profit=profit,gross_margin=ratio(gross,net),net_margin=ratio(profit,net))
COST_FIELDS=("opening_wip","materials","packaging","labor","variable_overhead","allocated_fixed_overhead","closing_wip","byproduct_credit","abnormal_expense","unallocated_overhead","completed_qty")
def cost(row):
    t={k:d(row.get(k)) for k in COST_FIELDS}
    total=sum(t[k] for k in COST_FIELDS[:6])-t["closing_wip"]-t["byproduct_credit"]
    if total<0: raise ValueError("negative COGM: reconcile")
    return dict(**t,cogm=total,unit_cost=ratio(total,t["completed_qty"]),period_expense=t["abnormal_expense"]+t["unallocated_overhead"])
def cogs(opening_fg,cogm,closing_fg,purchases=0):
    result=d(opening_fg)+d(cogm)+d(purchases)-d(closing_fg)
    if result<0:raise ValueError("negative COGS: reconcile")
    return result
def fixed_allocation(pool,normal_capacity,actual_activity):
    pool,normal,actual=map(d,(pool,normal_capacity,actual_activity))
    if normal<=0:raise ValueError("normal capacity required")
    allocated=pool*min(actual/normal,Decimal(1))
    return allocated,pool-allocated
def target_price(cost,margin):
    c,m=d(cost),d(margin)
    if m>=1:raise ValueError("margin must be below 100%")
    return c/(1-m)
def breakeven(fixed,price,variable):
    return ratio(d(fixed),d(price)-d(variable))
def cost_variances(aq,ap,sq,sp):
    aq,ap,sq,sp=map(d,(aq,ap,sq,sp))
    return {"price":aq*(ap-sp),"usage":sp*(aq-sq),"total":aq*ap-sq*sp}
def cash_closing(opening,operating,investing,financing,fx):
    return sum(d(x,True) for x in (opening,operating,investing,financing,fx))
