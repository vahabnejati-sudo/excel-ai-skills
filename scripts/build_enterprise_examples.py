"""Synthetic P07-E organizational scorecard review configurations."""
import argparse
from pathlib import Path
from build_live_enterprise import build

def request(lang="fa"):
    t=lambda fa,en:fa if lang=="fa" else en if lang=="en" else fa+" / "+en
    fa=["فروردین","اردیبهشت","خرداد","تیر","مرداد","شهریور","مهر","آبان","آذر","دی","بهمن","اسفند"]
    en=["Farvardin","Ordibehesht","Khordad","Tir","Mordad","Shahrivar","Mehr","Aban","Azar","Dey","Bahman","Esfand"]
    def row(k,m,n,d=None,reviewed="Y"):
        return dict(metric_id=k,month=m,numerator=n,denominator=d,evidence_id="FIX-"+str(m),reviewed=reviewed)
    rows=[row("PROD_WASTE",m,10 if m==1 else 18,100 if m==1 else 900) for m in range(1,13)]
    rows += [row("FIN_REVENUE",m,1000 if m!=2 else -200) for m in range(1,13)]
    rows += [row("PROD_OEE",m,.8) for m in range(1,13)]
    rows += [row("QC_DPMO",1,2,1000),row("QC_DPMO",2,0,1000)]
    return {"consult":{"mode":"build","goal":"Synthetic organizational report","domain":"general","language":lang,"calendar":"jalali"},
            "design":{"brand":{"kind":"user_selected","primary":"#123456"}},
            "scope":t("سازمان آزمایشی","Synthetic organization"),"currency":t("ریال","IRR"),"period_label":"1405",
            "metrics":["PROD_WASTE","FIN_REVENUE","PROD_OEE","QC_DPMO"],"months":[t(a,b) for a,b in zip(fa,en)],
            "benchmarks":{"PROD_WASTE":{"target":.02,"limit":.03,"source":t("قرارداد ساختگی","Synthetic contract"),"approved_by":t("بازبین آزمایشی","Fixture reviewer"),"monthly_scope_confirmed":True}},
            "demo_rows":rows}
def generate(directory):
    directory=Path(directory);directory.mkdir(parents=True,exist_ok=True)
    for lang in ("fa","en","bilingual"):
        for demo in (False,True):
            p=directory/("enterprise-"+lang+("-synthetic" if demo else "-blank")+".xlsx")
            build(p,request(lang),demo=demo);yield p
if __name__=="__main__":
    p=argparse.ArgumentParser(description=__doc__);p.add_argument("directory",type=Path)
    for path in generate(p.parse_args().directory):print(path)
