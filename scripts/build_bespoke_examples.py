"""P07-F synthetic examples outside fixed business families."""
import argparse
from pathlib import Path
from build_bespoke import build

def request(lang="fa",scenario="study"):
    t=lambda fa,en:fa if lang=="fa" else en if lang=="en" else fa+" / "+en
    def field(h,k,required=True,**kw):return {"header":h,"kind":k,"required":required,**kw}
    def ref(h):return {"field":h}
    def op(name,a,b):return {"op":name,"left":a,"right":b}
    idh=t("شناسه","ID")
    r={"consult":{"mode":"build","goal":"Synthetic bespoke workbook","domain":"general","language":lang,"calendar":"gregorian"},
       "design":{"archetype":"education" if scenario=="study" else "research" if scenario=="research" else "personal"},
       "title":t("دفتر مطالعه","Study log"),"note":t("داده‌های ورودی را در ستون‌های آبی وارد کنید.","Enter raw values in blue columns."),"key":[idh]}
    if scenario=="register":
        r.update(title=t("فهرست کتاب","Book register"),fields=[field(idh,"identifier"),field(t("عنوان","Title"),"text"),field(t("تاریخ دریافت","Received date"),"date",False),field(t("توضیحات","Notes"),"text",False)],
                 demo_rows=[["001",t("کتاب الف","Book A"),"2026-01-02","=literal"],["002",t("کتاب ب","Book B"),None,None]])
    elif scenario=="study":
        a,b,c=t("صفحه خوانده‌شده","Pages read"),t("صفحه برنامه","Planned pages"),t("درصد پیشرفت","Progress")
        r.update(fields=[field(idh,"identifier"),field(t("تاریخ","Date"),"date"),field(a,"integer",minimum=0),field(b,"integer",minimum=1)],
                 calculations=[{"header":c,"kind":"percent","expression":op("div",ref(a),ref(b))}],
                 summaries=[{"label":t("کل صفحات","Total pages"),"op":"sum","field":a,"kind":"number"},
                            {"label":t("پیشرفت وزنی","Weighted progress"),"op":"ratio","numerator":a,"denominator":b,"kind":"percent"}],
                 demo_rows=[["001","2026-01-01",10,20],["002","2026-01-02",40,100],["003","2026-01-03",0,10]])
    elif scenario=="research":
        a,b,c,d=t("جرم ظرف","Tare mass"),t("جرم کل","Gross mass"),t("جرم خالص","Net mass"),t("جرم تبدیل‌شده","Converted mass")
        r.update(title=t("ثبت آزمایش جرم","Mass experiment"),fields=[field(idh,"identifier"),field(a,"number",minimum=0),field(b,"number",minimum=0)],
                 calculations=[{"header":c,"kind":"number","expression":op("sub",ref(b),ref(a))},
                               {"header":d,"kind":"number","expression":op("mul",ref(c),{"constant":1000})}],
                 summaries=[{"label":t("میانگین جرم خالص","Mean net mass"),"op":"mean","field":c,"kind":"number"}],
                 demo_rows=[["S01",2,2.5],["S02",1,2.5],["S03",4,5]])
    else:raise ValueError("Unknown fixture")
    return r

def generate(directory):
    directory=Path(directory);directory.mkdir(parents=True,exist_ok=True)
    for lang in ("fa","en","bilingual"):
        for scenario in ("register","study","research"):
            for demo in (False,True):
                p=directory/(scenario+"-"+lang+("-synthetic" if demo else "-blank")+".xlsx")
                build(p,request(lang,scenario),demo=demo);yield p
if __name__=="__main__":
    p=argparse.ArgumentParser(description=__doc__);p.add_argument("directory",type=Path)
    for path in generate(p.parse_args().directory):print(path)
