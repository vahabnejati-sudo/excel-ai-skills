"""Synthetic P07-A review workbooks. Never use as real business data."""
import argparse
from pathlib import Path
from build_live_pair import build

def request(lang="fa",domain="production"):
    def t(fa,en):return fa if lang=="fa" else en if lang=="en" else fa+" / "+en
    quality=domain=="quality"
    product=t("محصول","Product")
    a,b=t("محصول الف","Product A"),t("محصول ب","Product B")
    unit=t("عدد","Count") if quality else t("کیلوگرم","kg")
    return {"consult":{"mode":"build","goal":"Synthetic paired rate","domain":domain,
                       "fields":["inspected_count","nonconforming_count"] if quality else ["input_mass","waste_mass"],
                       "language":lang,"calendar":"gregorian"},
            "design":{"archetype":"quality" if quality else "food","brand":{"kind":"user_selected","primary":"#123456"}},
            "metric_id":"nonconformance" if quality else "waste",
            "title":t("نرخ عدم انطباق","Nonconformance rate") if quality else t("درصد ضایعات","Waste rate"),
            "numerator":t("تعداد نامنطبق","Nonconforming count") if quality else t("ضایعات","Waste"),
            "denominator":t("تعداد بازرسی","Inspected count") if quality else t("ورودی","Input"),
            "unit":unit,"subset":True,"component_kind":"integer" if quality else "number",
            "periods":[{"label":t("سه ماه","Three months"),"start":"2026-01-01","end":"2026-04-01"},
                       {"label":t("ژانویه","January"),"start":"2026-01-01","end":"2026-02-01"},
                       {"label":t("فوریه","February"),"start":"2026-02-01","end":"2026-03-01"},
                       {"label":t("مارس","March"),"start":"2026-03-01","end":"2026-04-01"}],
            "dimensions":[{"header":product,"options":[a,b]}],
            "demo_rows":[["001","2026-01-02",a,1,100],["002","2026-02-02",b,2,400],["003","2026-03-02",a,100,200]]}


def generate(directory):
    folder=Path(directory);folder.mkdir(parents=True,exist_ok=True)
    for lang in ("fa","en","bilingual"):
        for demo in (False,True):
            path=folder/("integrated-"+lang+("-synthetic" if demo else "-blank")+".xlsx")
            build(path,request(lang),demo=demo)
            yield path
    path=folder/"integrated-quality-en-synthetic.xlsx"
    build(path,request("en","quality"),demo=True)
    yield path

if __name__=="__main__":
    parser=argparse.ArgumentParser(description=__doc__);parser.add_argument("directory",type=Path)
    for path in generate(parser.parse_args().directory):print(path)
