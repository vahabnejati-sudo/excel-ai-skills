"""P01-D: representative synthetic design fixtures; not production data or release files."""
import argparse
from pathlib import Path
import xlsxwriter
from theme_engine import resolve
from format_engine import NativeStyles, fit_column, fit_row
from layout_engine import DashboardLayout, card_slots, merge_text

def tr(lang,fa,en):
    return fa if lang=="fa" else en

def new_workbook(path):
    return xlsxwriter.Workbook(str(path),{"strings_to_formulas":False,"strings_to_urls":False})

def basic_sheet(w,theme,name):
    s=w.add_worksheet(name)
    s.hide_gridlines(2);s.set_zoom(100);s.set_default_row(21)
    s.set_paper(9);s.set_landscape();s.fit_to_pages(1,0)
    s.set_margins(.3,.3,.35,.35)
    if theme["layout"]["rtl"]:s.right_to_left()
    s.set_tab_color(theme["color"]["header"])
    return s

def title(s,styles,last,label,note):
    merge_text(s,0,0,0,last,label,styles.get("title"));s.set_row(0,32)
    merge_text(s,1,0,1,last,note,styles.get("note"));s.set_row(1,27)

def table(s,styles,headers,rows,kinds,formats,name,start=4):
    cols=[]
    fits=[]
    for i,h in enumerate(headers):
        fmt=styles.get(*formats[i])
        fit=fit_column(h,[row[i] for row in rows],kind=kinds[i],density=styles.density)
        fits.append(fit)
        s.set_column(i,i,fit.width,fmt)
        cols.append({"header":h,"header_format":styles.get("header"),"format":fmt})
    s.set_row(start,max(f.header_height for f in fits))
    s.add_table(start,0,start+len(rows),len(headers)-1,
                {"name":name,"style":None,"columns":cols})
    for j,row in enumerate(rows,start+1):
        h,_=fit_row(row,[f.width for f in fits],density=styles.density)
        s.set_row(j,h)
        for i,v in enumerate(row):
            if v is not None:
                s.write(j,i,v,styles.get(*formats[i]))
    s.freeze_panes(start+1,0);s.repeat_rows(start)
    return fits

def register(path,lang):
    t=lambda fa,en:tr(lang,fa,en)
    theme=resolve({"locale":lang,"archetype":"maintenance"})
    with new_workbook(path) as w:
        st=NativeStyles(w,theme)
        s=basic_sheet(w,theme,t("ثبت تجهیزات","Equipment register"))
        headers=[t("کد دستگاه","Equipment ID"),t("نام دستگاه","Equipment"),
                 t("وضعیت","Status"),t("شرح اقدام","Action note")]
        status=[t("باز","Open"),t("در حال انجام","In progress"),t("انجام شد","Completed")]
        rows=[["EQ-001",t("دستگاه پرکن","Filling machine"),status[0],t("بررسی دوره‌ای حفاظ ریل","Inspect conveyor guard")],
              ["EQ-002",t("دستگاه لیبل‌زن","Labeling machine"),status[1],t("تنظیم حسگر و کنترل موقعیت برچسب","Adjust sensor and check label position")],
              ["EQ-003",t("دستگاه بسته‌بندی","Packaging machine"),status[2],t("بازرسی و ثبت نتیجه","Inspection recorded")]]
        title(s,st,3,t("دفتر ثبت اقدامات تجهیزات","Equipment action register"),
              t("نمونه ساختگی | فقط داده‌های ورودی را تغییر دهید.","Synthetic example | edit input records only."))
        table(s,st,headers,rows,["identifier","text","status","description"],
              [("input","text")]*4,"EquipmentRegister")
        # Native table filter and data validation, without a decorative dashboard.
        s.data_validation(5,2,1048575,2,{"validate":"list","source":status,"ignore_blank":True})
        for value,role in zip(status,("warning","unknown","success")):
            s.conditional_format(5,2,1048575,2,{"type":"cell","criteria":"==","value":'"'+value+'"',"format":st.get(role)})
        s.print_area(0,0,8,3)

def finance(path,lang):
    t=lambda fa,en:tr(lang,fa,en)
    theme=resolve({"locale":lang,"archetype":"finance"})
    with new_workbook(path) as w:
        st=NativeStyles(w,theme);s=basic_sheet(w,theme,t("بودجه","Budget"))
        title(s,st,3,t("مقایسه بودجه و هزینه","Budget versus expense"),
              t("نمونه ساختگی | مبالغ به ریال","Synthetic example | amounts in IRR"))
        headers=[t("گروه هزینه","Category"),t("بودجه","Budget"),t("هزینه واقعی","Actual expense"),t("مانده بودجه","Remaining budget")]
        rows=[[t("مواد اولیه","Materials"),12000000,10800000,None],
              [t("ملزومات","Supplies"),4000000,4250000,None],
              [t("تعمیرات","Maintenance"),3500000,2800000,None],
              [t("حمل","Transport"),2500000,2400000,None]]
        # All derived values are native table calculated columns.
        formats=[st.get("input","text"),st.get("input","currency"),st.get("input","currency"),st.get("calculated","currency")]
        specs=[]
        formula="=[[#This Row],["+headers[1]+"]]-[[#This Row],["+headers[2]+"]]"
        for i,h in enumerate(headers):
            fit=fit_column(h,[row[i] for row in rows],kind="text" if i==0 else "currency")
            s.set_column(i,i,max(fit.width,18 if i else 20),formats[i])
            spec={"header":h,"header_format":st.get("header"),"format":formats[i]}
            if i==3:spec["formula"]=formula
            specs.append(spec)
        s.set_row(4,34)
        s.add_table(4,0,8,3,{"name":"BudgetData","style":None,"columns":specs})
        for i,row in enumerate(rows,5):
            for j,v in enumerate(row[:3]):s.write(i,j,v,formats[j])
            s.write_formula(i,3,formula,formats[3],row[1]-row[2])
        # Totals above data: growth cannot overwrite the summary.
        merge_text(s,2,0,2,0,t("مجموع","Total"),st.get("total"))
        for j in range(1,4):
            cache=sum(row[j] if j<3 else row[1]-row[2] for row in rows)
            s.write_formula(2,j,"=SUM(BudgetData["+headers[j]+"])",st.get("total","currency"),cache)
        s.set_row(2,26)
        s.conditional_format("D6:D1048576",{"type":"cell","criteria":"<","value":0,"format":st.get("danger","currency")})
        s.freeze_panes(5,1);s.repeat_rows(4);s.print_area(0,0,8,3)

def dashboard(path,lang):
    t=lambda fa,en:tr(lang,fa,en)
    theme=resolve({"locale":lang,"archetype":"food","brand":{"kind":"user_selected","primary":"#234B35","secondary":"#57865A"}})
    months=[t("فروردین","April"),t("اردیبهشت","May"),t("خرداد","June")]
    rows=[[months[0],1250,25],[months[1],2400,84],[months[2],850,42.5]]
    with new_workbook(path) as w:
        st=NativeStyles(w,theme)
        d=w.add_worksheet(t("داشبورد","Dashboard"))
        s=basic_sheet(w,theme,t("داده","Data"))
        title(s,st,2,t("داده خام تولید","Raw production data"),t("نمونه ساختگی | وزن بر حسب کیلوگرم","Synthetic example | weights in kg"))
        headers=[t("ماه","Month"),t("وزن ورودی","Input kg"),t("وزن ضایعات","Waste kg")]
        table(s,st,headers,rows,["text","number","number"],[("input","text"),("input","mass"),("input","mass")],"DemoProduction")
        s.print_area(0,0,7,2)
        l=DashboardLayout(d,theme);l.configure()
        # Three equal-width cards fill the full grid, with one gutter per block.
        for col in range(12):d.set_column_pixels(col,col,14 if col%4==3 else 72)
        l.grid_pixels=3*(3*72+14)
        l.header(t("داشبورد تولید","Production dashboard"),t("نمونه ساختگی | سه دوره | کیلوگرم","Synthetic example | three periods | kg"),st.get("title"),st.get("note"),st.get("calculated"))
        nav=w.add_format({"font_name":st.fonts["body"],"font_color":theme["color"]["inputText"],"bg_color":theme["color"]["inputFill"],"underline":1})
        d.write_url("A5","internal:'"+s.name+"'!A1",nav,t("ورود داده","Edit data"))
        valuefmt=w.add_format({"font_name":st.fonts["body"],"font_size":18,"bold":True,"font_color":theme["color"]["text"],"align":"center","valign":"vcenter","num_format":"#,##0.00"})
        percentfmt=w.add_format({"font_name":st.fonts["body"],"font_size":18,"bold":True,"font_color":theme["color"]["text"],"align":"center","valign":"vcenter","num_format":"0.00%"})
        si="SUM(DemoProduction["+headers[1]+"])";sw="SUM(DemoProduction["+headers[2]+"])"
        n=sum(row[1] for row in rows);v=sum(row[2] for row in rows)
        cards=[(t("ورودی (کیلوگرم)","Input (kg)"),"="+si,valuefmt,n),
               (t("ضایعات (کیلوگرم)","Waste (kg)"),"="+sw,valuefmt,v),
               (t("درصد ضایعات وزنی","Weighted waste rate"),"=IF("+si+">0,"+sw+"/"+si+',"—")',percentfmt,v/n)]
        for slot,(label,formula,fmt,cache) in zip(card_slots(3,columns=3,block_cols=4),cards):
            l.card(slot,label,formula,st.get("label"),fmt,cache)
        # Chart source is on the data sheet, separated from raw entries.
        # Use full-scale bars in P01-D; adaptive overflow belongs to P02.
        s.write_row("E5",[headers[0],t("درصد ضایعات","Waste rate")],st.get("header"))
        for i,row in enumerate(rows,5):
            s.write(i,4,row[0],st.get("calculated"))
            rr=i+1
            den="SUMIF(DemoProduction["+headers[0]+"],E"+str(rr)+",DemoProduction["+headers[1]+"])"
            num="SUMIF(DemoProduction["+headers[0]+"],E"+str(rr)+",DemoProduction["+headers[2]+"])"
            s.write_formula(i,5,"=IF("+den+">0,"+num+"/"+den+",NA())",st.get("calculated","percent"),row[2]/row[1])
        s.set_column("E:F",18)
        chart=w.add_chart({"type":"column"})
        chart.add_series({"name":t("درصد ضایعات","Waste rate"),"categories":[s.name,5,4,7,4],"values":[s.name,5,5,7,5],"fill":{"color":theme["color"]["actual"]},"border":{"none":True},"data_labels":{"value":True,"num_format":"0.00%"}})
        chart.set_title({"name":t("مقایسه دوره‌ای ضایعات","Waste by period")})
        chart.set_y_axis({"min":0,"num_format":"0%"})
        chart.set_legend({"none":True});chart.show_blanks_as("gap")
        l.chart(chart,cell="A12",height=300)
        d.print_area("A1:L26")

def generate(directory):
    directory=Path(directory);directory.mkdir(parents=True,exist_ok=True)
    outputs=[]
    for lang in ("fa","en"):
        for name,fn in (("register",register),("finance",finance),("dashboard",dashboard)):
            p=directory/(name+"-"+lang+".xlsx")
            if p.exists():raise FileExistsError(p)
            fn(p,lang);outputs.append(p)
    return outputs

if __name__=="__main__":
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument("directory",type=Path)
    for path in generate(parser.parse_args().directory):print(path)
