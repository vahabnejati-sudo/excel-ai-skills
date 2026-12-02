"""Synthetic P07-C review workbooks; no production records."""
import argparse
from pathlib import Path
from build_live_planning import build

def request(lang="fa"):
    t=lambda fa,en:fa if lang=="fa" else en if lang=="en" else fa+" / "+en
    return {
      "consult":{"mode":"build","goal":"Synthetic capacity analysis","domain":"production","language":lang,"calendar":"gregorian"},
      "design":{"brand":{"kind":"user_selected","primary":"#123456"}},
      "scope":t("خط آزمایشی","Synthetic line"),"unit":t("کیلوگرم","kg"),
      "time_tolerance":0.001,
      "periods":[{"label":t("دوره "+str(m),"Period "+str(m)),"start":f"2026-{m:02d}-01","end":f"2026-{m+1:02d}-01"} for m in (1,2,3)],
      "demo_rows":[
        ["2026-01-02",100,2,20,200,90,200,20,140,20,15,5],
        ["2026-02-01",50,2,0,150,None,None,None,None,None,None,None],
        ["2026-03-01",None,None,None,None,40,100,10,70,10,10,0],
        ["2026-03-02",0,2,0,0,0,0,0,0,0,0,0]
      ]
    }

def generate(directory):
    directory=Path(directory);directory.mkdir(parents=True,exist_ok=True)
    for lang in ("fa","en","bilingual"):
        for demo in (False,True):
            p=directory/("planning-"+lang+("-synthetic" if demo else "-blank")+".xlsx")
            build(p,request(lang),demo=demo)
            yield p

if __name__=="__main__":
    p=argparse.ArgumentParser(description=__doc__);p.add_argument("directory",type=Path)
    for path in generate(p.parse_args().directory):print(path)
