"""Synthetic adaptive chart examples for P02 development review."""
import argparse
from pathlib import Path
import xlsxwriter
from chart_engine import Observation, adaptive_column
from theme_engine import resolve
from format_engine import NativeStyles
from layout_engine import merge_text

def build(path,lang="fa"):
    if lang not in ("fa","en"):raise ValueError("Unsupported fixture locale")
    t=lambda fa,en:fa if lang=="fa" else en
    theme=resolve({"locale":lang,"archetype":"food"})
    labels=t(["فروردین","اردیبهشت","خرداد","تیر","مرداد","شهریور"],
             ["April","May","June","July","August","September"])
    values=[.22,.51,.83,100,.62,.91]
    with xlsxwriter.Workbook(str(path),{"strings_to_formulas":False,"strings_to_urls":False}) as w:
        st=NativeStyles(w,theme)
        report=w.add_worksheet(t("گزارش","Report"))
        data=w.add_worksheet(t("داده","Data"))
        for s in (report,data):
            s.hide_gridlines(2);s.set_zoom(100);s.set_default_row(21)
            if lang=="fa":s.right_to_left()
            s.set_landscape();s.set_paper(9);s.fit_to_pages(1,0)
            s.set_tab_color(theme["color"]["header"])
        report.set_column("A:A",24);report.set_column("B:B",22);report.set_column("C:J",12)
        merge_text(report,0,0,0,9,t("مقایسه مقادیر ماهانه","Monthly value comparison"),st.get("title"))
        report.set_row(0,32)
        merge_text(report,1,0,1,9,t("داده ساختگی | واحد کیلوگرم","Synthetic data | unit kg"),st.get("note"))
        merge_text(report,2,0,2,9,t("↑ و شکاف سفید: ارتفاع ستون کوتاه شده؛ برچسب عدد واقعی را نشان می‌دهد.",
            "↑ and white gap: shortened height; label shows the actual value."),st.get("note"))
        report.set_row(2,28)
        report.write_string("A6",t("هدف نمونه","Example target"),st.get("label"))
        report.write_number("B6",.7,st.get("input","number"))
        report.write_string("A7",t("حد نمونه","Example limit"),st.get("label"))
        report.write_number("B7",.95,st.get("input","number"))
        report.data_validation("B6:B7",{"validate":"decimal","criteria":">=","value":0})
        merge_text(report,7,0,7,9,t("هدف و حد صرفاً آزمایشی‌اند. در صورت خروج از سقف، مقیاس واقعی حفظ می‌شود.",
                                  "Illustrative thresholds only. Above-cap thresholds force full scale."),st.get("note"))
        report.set_row(7,28)
        report.write_url("A10","internal:'"+data.name+"'!A1",None,t("ورود داده خام","Edit raw data"))
        data.set_column("A:A",22);data.set_column("B:B",18)
        merge_text(data,0,0,0,1,t("داده خام","Raw data"),st.get("title"))
        data.set_row(0,32)
        data.merge_range("A2:B2",t("مقادیر آبی را تغییر دهید.","Edit blue input cells."),st.get("note"))
        month,value=t("ماه","Month"),t("مقدار","Value")
        data.add_table("A5:B11",{"name":"ChartInput","style":None,"columns":[
            {"header":month,"header_format":st.get("header"),"format":st.get("input","text")},
            {"header":value,"header_format":st.get("header"),"format":st.get("input","number")}]})
        for i,(label,v) in enumerate(zip(labels,values),5):
            data.write_string(i,0,label,st.get("input","text"))
            data.write_number(i,1,v,st.get("input","number"))
        data.data_validation("B6:B1048576",{"validate":"decimal","criteria":"between","minimum":-1e12,"maximum":1e12})
        data.freeze_panes(5,0)
        # Fixed six-month reporting domain; source table can grow with more
        # additive rows within those months. Missing data is not a false zero.
        observations=[]
        for label,v in zip(labels,values):
            criterion='"'+label.replace('"','""')+'"'
            matches=f'ChartInput[{month}]={criterion}'
            numeric=f'ISNUMBER(ChartInput[{value}])'
            total=f'SUMIF(ChartInput[{month}],{criterion},ChartInput[{value}])'
            observations.append(Observation(label,f'=IF(SUMPRODUCT(--({matches}),--({numeric}))>0,{total},NA())',v))
        quoted="'"+report.name.replace("'","''")+"'"
        thresholds={}
        for role,cell,cache in (("target","$B$6",.7),("limit","$B$7",.95)):
            ref=quoted+"!"+cell
            thresholds[role]=[Observation(label,f'=IF(ISNUMBER({ref}),{ref},NA())',cache) for label in labels]
        result=adaptive_column(w,report,data,observations,theme=theme,
                    title=t("مقایسه ماهانه","Monthly comparison"),unit=t("کیلوگرم","kg"),
                    helper_col=4,anchor="A12",thresholds=thresholds,width=780,height=350)
        report.print_area("A1:J25")
        # Technical chart source stays accessible but outside the main report.
        data.print_area("A1:B11")
        return result["initial_scale"]

def generate(directory):
    directory=Path(directory);directory.mkdir(parents=True,exist_ok=True)
    for lang in ("fa","en"):
        p=directory/("adaptive-chart-"+lang+".xlsx")
        if p.exists():raise FileExistsError(p)
        build(p,lang)
        yield p

if __name__=="__main__":
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument("directory",type=Path)
    for path in generate(p.parse_args().directory):print(path)
