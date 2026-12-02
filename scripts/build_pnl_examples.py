"""Synthetic P07-B1 review examples."""
import argparse
from pathlib import Path
from build_live_pnl import build

def request(lang="fa"):
    t=lambda fa,en:fa if lang=="fa" else en if lang=="en" else fa+" / "+en
    periods=[{"label":t(f"دوره {m}",f"Period {m}"),"start":f"2026-{m:02d}-01","end":f"2026-{m+1:02d}-01"} for m in (1,2,3)]
    raw=[
        ["001","2026-01-04","actual","sales",1000],
        ["002","2026-01-05","actual","sales",200],
        ["003","2026-02-01","actual","returns",100],
        ["004","2026-02-01","actual","discounts",50],
        ["005","2026-02-02","actual","cogs",600],
        ["006","2026-02-03","actual","selling",80],
        ["007","2026-02-04","actual","admin",70],
        ["008","2026-02-05","actual","other_operating",-10],
        ["009","2026-03-01","actual","finance",20],
        ["010","2026-03-02","actual","other_nonoperating",5],
        ["011","2026-03-03","actual","tax",25],
        ["B01","2026-01-01","budget","sales",1000],
        ["B02","2026-01-01","budget","cogs",650],
        ["B03","2026-02-01","budget","admin",100],
        ["B04","2026-03-01","budget","tax",40],
    ]
    return {"consult":{"mode":"build","goal":"Synthetic management P&L","domain":"finance","language":lang,"calendar":"gregorian","fields":["date","actual_amount","category"],"settings":["currency","budget"]},
            "design":{"brand":{"kind":"user_selected","primary":"#123456"}},
            "entity":t("شرکت آزمایشی","Synthetic entity"),"currency":t("ریال","IRR"),"scale":t("واحد پول","Currency units"),
            "periods":periods,"demo_rows":raw,"demo_closed":[[i,sc] for i in (1,2,3) for sc in ("actual","budget")]}


def generate(directory):
    directory=Path(directory);directory.mkdir(parents=True,exist_ok=True)
    for lang in ("fa","en","bilingual"):
        for demo in (False,True):
            p=directory/("pnl-"+lang+("-synthetic" if demo else "-blank")+".xlsx")
            build(p,request(lang),demo=demo)
            yield p

if __name__=="__main__":
    p=argparse.ArgumentParser(description=__doc__);p.add_argument("directory",type=Path)
    for path in generate(p.parse_args().directory):print(path)
