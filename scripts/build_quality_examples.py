"""Synthetic P07-D review examples."""
import argparse
from pathlib import Path
from build_integrated_examples import request as pair_request
from build_live_pair import build as build_pair
from build_live_assessment import build as build_assessment

def quality_request(lang="fa",complaints=False):
    t=lambda fa,en:fa if lang=="fa" else en if lang=="en" else fa+" / "+en
    r=pair_request(lang,"quality")
    r["benchmarks"]={"direction":"lower","target":.005,"limit":.015,
                     "source":t("قرارداد ساختگی آزمون","Synthetic test contract"),"approved_by":t("بازبین آزمایشی","Fixture reviewer"),"scope_confirmed":True}
    if complaints:
        r["consult"]["fields"]=["eligible_orders","affected_orders"]
        r["consult"]["custom"]=[{"id":"affected_order_rate","fa":"نرخ سفارش دارای شکایت","en":"Complaint-affected order rate",
             "fields":["eligible_orders","affected_orders"],"method":"weighted_ratio","unit":"fraction",
             "aggregation":"sum unique affected orders / sum eligible orders in mutually exclusive cohorts",
             "display":"column","benefit":"Monitor affected eligible orders","direction":"lower"}]
        r["metric_id"]="affected_order_rate"
        r["title"]=t("نرخ سفارش دارای شکایت","Complaint-affected order rate")
        r["numerator"]=t("سفارش دارای شکایت","Affected orders")
        r["denominator"]=t("سفارش مشمول","Eligible orders")
        r["unit"]=t("سفارش","Orders")
    return r

def assessment_request(lang="fa"):
    t=lambda fa,en:fa if lang=="fa" else en if lang=="en" else fa+" / "+en
    a,b=t("تأمین‌کننده الف","Supplier A"),t("تأمین‌کننده ب","Supplier B")
    c,d,e=t("کیفیت","Quality"),t("تحویل","Delivery"),t("مستندات","Documentation")
    return {"consult":{"mode":"build","goal":"Synthetic supplier assessment","domain":"quality","language":lang,"calendar":"none"},
            "design":{"brand":{"kind":"user_selected","primary":"#123456"}},
            "title":t("ارزیابی تأمین‌کنندگان","Supplier assessment"),"window":t("دوره آزمایشی","Synthetic period"),
            "subjects":[a,b],"criteria":[{"label":c,"weight":.5,"maximum":10},{"label":d,"weight":.3,"maximum":5},{"label":e,"weight":.2,"maximum":20}],
            "source":t("روش ساختگی آزمون","Synthetic method"),"approved_by":t("بازبین آزمایشی","Fixture reviewer"),
            "demo_rows":[[a,c,8,"E01","R01"],[a,d,5,"E02","R01"],[a,e,10,"E03","R01"],[b,c,0,"E04","R01"]]}

def generate(directory):
    directory=Path(directory);directory.mkdir(parents=True,exist_ok=True)
    for lang in ("fa","en","bilingual"):
        for demo in (False,True):
            for name,fn,req in (("quality-rate",build_pair,quality_request(lang)),("supplier",build_assessment,assessment_request(lang))):
                p=directory/(name+"-"+lang+("-synthetic" if demo else "-blank")+".xlsx")
                fn(p,req,demo=demo);yield p
    p=directory/"complaints-fa-synthetic.xlsx"
    build_pair(p,quality_request("fa",True),demo=True);yield p

if __name__=="__main__":
    p=argparse.ArgumentParser(description=__doc__);p.add_argument("directory",type=Path)
    for path in generate(p.parse_args().directory):print(path)
