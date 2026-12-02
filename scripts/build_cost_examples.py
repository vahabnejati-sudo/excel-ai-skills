"""Synthetic P07-B2 fixtures; no actual company data."""
import argparse
from pathlib import Path
from build_live_cost import build

def request(lang="fa"):
    t=lambda fa,en:fa if lang=="fa" else en if lang=="en" else fa+" / "+en
    return {
      "consult":{"mode":"build","goal":"Synthetic manufacturing costing","domain":"finance","language":lang,"calendar":"none"},
      "design":{"brand":{"kind":"user_selected","primary":"#123456"}},
      "entity":t("شرکت آزمایشی","Synthetic entity"),
      "product":t("محصول آزمایشی","Synthetic product"),
      "boundary":t("سفارش آزمایشی شماره ۱","Synthetic job 1"),
      "currency":t("ریال","IRR"),"scale":t("واحد پول","Currency units"),
      "output_unit":t("کیلوگرم","kg"),"activity_unit":t("ساعت دستگاه","Machine hours"),
      "demo_rows":[["001","material_issue",t("کیلوگرم","kg"),100,5],
                   ["002","material_return",t("کیلوگرم","kg"),10,5],
                   ["003","packaging_issue",t("عدد","pieces"),20,2],
                   ["004","packaging_return",t("عدد","pieces"),2,2],
                   ["005","labor",t("نفرساعت","Person-hours"),10,30],
                   ["006","variable",t("ساعت دستگاه","Machine hours"),5,10],
                   ["007","fixed_pool",t("سند هزینه","Cost document"),1,200],
                   ["008","abnormal",t("سند هزینه","Cost document"),1,20]],
      "demo_settings":{"opening_wip":100,"closing_wip":60,"byproduct_credit":10,
                       "normal_capacity":100,"actual_activity":50,"completed_qty":42},
      "demo_approved":True
    }

def generate(directory):
    directory=Path(directory);directory.mkdir(parents=True,exist_ok=True)
    for lang in ("fa","en","bilingual"):
        for demo in (False,True):
            p=directory/("cost-"+lang+("-synthetic" if demo else "-blank")+".xlsx")
            build(p,request(lang),demo=demo)
            yield p

if __name__=="__main__":
    p=argparse.ArgumentParser(description=__doc__);p.add_argument("directory",type=Path)
    for path in generate(p.parse_args().directory):print(path)
