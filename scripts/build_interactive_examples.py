"""P05 synthetic formula-live report, Gregorian 2026, Persian and English UI."""
import argparse
from datetime import date,datetime
from pathlib import Path
import xlsxwriter
from theme_engine import resolve
from format_engine import NativeStyles
from layout_engine import merge_text,write_selector
from data_engine import native_checks
from report_engine import Period,validate_periods,scope_formula,report_formulas,summarize,quoted

YEAR=2026
def serial(d):return (d-date(1899,12,30)).days
def next_month(m):return date(YEAR+1,1,1) if m==12 else date(YEAR,m+1,1)
def build(path,lang="fa"):
    if lang not in ("fa","en"):raise ValueError("Unsupported example language")
    t=lambda fa,en:fa if lang=="fa" else en
    theme=resolve({"locale":lang,"archetype":"food"})
    months=t(["ژانویه","فوریه","مارس","آوریل","مه","ژوئن","ژوئیه","اوت","سپتامبر","اکتبر","نوامبر","دسامبر"],
             ["January","February","March","April","May","June","July","August","September","October","November","December"])
    periods=[Period(t("کل سال","Full year"),date(YEAR,1,1),date(YEAR+1,1,1))]
    periods += [Period(m,date(YEAR,i,1),next_month(i)) for i,m in enumerate(months,1)]
    periods += [Period(t("فصل "+str(q),"Quarter "+str(q)),date(YEAR,3*q-2,1),next_month(3*q)) for q in range(1,5)]
    validate_periods(periods)
    all_label=t("همه","All")
    products=t(["بابونه","چای ترش"],["Chamomile","Hibiscus"])
    machines=t(["خط ۱","خط ۲"],["Line 1","Line 2"])
    rows=[("R001",date(YEAR,1,4),products[0],machines[0],10,100),
          ("R002",date(YEAR,1,8),products[1],machines[1],18,900),
          ("R003",date(YEAR,2,2),products[0],machines[1],5,200),
          ("R004",date(YEAR,4,1),products[0],machines[0],4,100),
          ("R005",date(YEAR,3,9),products[1],machines[0],0,50)]
    names=[t("شناسه","ID"),t("تاریخ","Date"),t("محصول","Product"),t("دستگاه","Machine"),
           t("ضایعات کیلوگرم","Waste kg"),t("ورودی کیلوگرم","Input kg"),t("وضعیت","Status"),t("دامنه گزارش","Scope")]
    ident,dh,ph,mh,nh,bh,sh,ih=names
    valid,invalid=t("معتبر","Valid"),t("نامعتبر","Invalid")
    with xlsxwriter.Workbook(str(path),{"strings_to_formulas":False,"strings_to_urls":False}) as w:
        st=NativeStyles(w,theme)
        report=w.add_worksheet(t("گزارش","Report"))
        data=w.add_worksheet(t("داده","Data"))
        rq="\u0027"+report.name+"\u0027!"
        dq="\u0027"+data.name+"\u0027!"
        for s in (report,data):
            s.hide_gridlines(2);s.set_zoom(100);s.set_default_row(22)
            s.set_landscape();s.set_paper(9);s.fit_to_pages(1,0)
            s.set_tab_color(theme["color"]["header"])
            if lang=="fa":s.right_to_left()
        report.set_column("A:A",25);report.set_column("B:B",24);report.set_column("C:D",15)
        report.set_column("E:E",3);report.set_column("F:L",11)
        merge_text(report,0,0,0,11,t("گزارش پویای تولید","Live production report"),st.get("title"))
        report.set_row(0,32)
        merge_text(report,1,0,1,11,t("نمونه ساختگی | سال میلادی ۲۰۲۶ | کیلوگرم","Synthetic data | Gregorian 2026 | kg"),st.get("note"))
        report.set_row(1,26)
        for i,label in enumerate([t("دوره","Period"),t("محصول","Product"),t("دستگاه","Machine")],3):
            report.write_string(i,0,label,st.get("label"))
        report.write_string("B4",periods[0].label,st.get("input","text"))
        w.define_name("ReportPeriods","="+dq+"$M$5:$M$21")
        report.data_validation("B4",{"validate":"list","source":"=ReportPeriods","error_type":"stop","ignore_blank":False})
        write_selector(report,4,1,[all_label]+products,all_label,st.get("input","text"))
        write_selector(report,5,1,[all_label]+machines,all_label,st.get("input","text"))
        def allowed(ref,options):return "OR("+",".join("EXACT("+ref+","+quoted(x)+")" for x in options)+")"
        period_ok=f'SUMPRODUCT(--EXACT({dq}$M$5:$M$21,{rq}$B$4))=1'
        match=f"MATCH({rq}$B$4,ReportPeriods,0)"
        lo=f"INDEX({dq}$N$5:$N$21,{match})"
        hi=f"INDEX({dq}$O$5:$O$21,{match})"
        ready=f'=IFERROR(AND({period_ok},{allowed(rq+"$B$5",[all_label]+products)},{allowed(rq+"$B$6",[all_label]+machines)},ISNUMBER({lo}),ISNUMBER({hi}),{hi}>{lo}),FALSE)'
        data.write_formula("K1",ready,None,True)
        ready_ref=dq+"$K$1"
        report.write_string("A7",t("از تاریخ","Start"),st.get("label"))
        report.write_string("C7",t("تا قبل از","Before"),st.get("label"))
        for addr,col,cache in [("B7","N",serial(periods[0].start)),("D7","O",serial(periods[0].end))]:
            report.write_formula(addr,f'=IF({ready_ref},INDEX({dq}${col}$5:${col}$21,MATCH($B$4,ReportPeriods,0)),"")',st.get("calculated","date"),cache)
        merge_text(report,8,0,8,3,"",st.get("note"))
        report.write_formula("A9",f'=IF({ready_ref},{quoted(t("دامنه انتخابی معتبر است","Valid selection"))},{quoted(t("انتخاب نامعتبر؛ گزارش متوقف شد","Invalid selection; report blocked"))})',st.get("note"),t("دامنه انتخابی معتبر است","Valid selection"))
        report.write_url("F4","internal:"+dq+"A1",st.get("input","text"),t("ورود داده خام","Edit source"))
        merge_text(report,4,5,6,11,t("فیلترهای گزارش مستقل از فیلتر نمایشی جدول‌اند. وجود ردیف نامعتبر، محاسبات را متوقف می‌کند.","Report selectors are independent of table view filters. Invalid records block totals."),st.get("note"))
        merge_text(data,0,0,0,7,t("داده خام تولید","Raw production data"),st.get("title"))
        data.set_row(0,32)
        merge_text(data,1,0,1,7,t("ستون‌های آبی را تکمیل کنید؛ ستون وضعیت و دامنه فرمولی‌اند.","Edit blue inputs; status and scope are calculated."),st.get("note"))
        data.set_row(1,28)
        widths=[15,15,21,16,19,19,16,16]
        formats=[st.get("input","text"),st.get("input","date"),st.get("input","text"),st.get("input","text"),
                 st.get("input","mass"),st.get("input","mass"),st.get("calculated"),st.get("calculated","integer")]
        for i,(width,fmt) in enumerate(zip(widths,formats)):data.set_column(i,i,width,fmt)
        data.set_row(3,32)
        # Status validates raw types and unique exact identifiers first, then the
        # domain-specific waste/input pair and approved dimension lists.
        ref=lambda h:"[[#This Row],["+h+"]]"
        base=native_checks("ReportInput",[(ident,"identifier",True),(dh,"date",True),(ph,"text",True),(mh,"text",True),(nh,"number",True),(bh,"number",True)],[ident],valid=valid,invalid=invalid)
        checks=",".join([f'EXACT({base[1:]},{quoted(valid)})',allowed(ref(ph),products),allowed(ref(mh),machines),
                         f"{ref(nh)}>=0",f"{ref(bh)}>=0",f"{ref(nh)}<={ref(bh)}"])
        status=f'=IFERROR(IF(COUNTA({ref(ident)},{ref(dh)},{ref(ph)},{ref(mh)},{ref(nh)},{ref(bh)})=0,"",IF(AND({checks}),{quoted(valid)},{quoted(invalid)})),{quoted(invalid)})'
        scope=scope_formula("ReportInput",date_header=dh,status_header=sh,start=rq+"$B$7",end=rq+"$D$7",
                            filters=[(ph,rq+"$B$5"),(mh,rq+"$B$6")],controls_valid=ready_ref,valid_label=valid,all_label=all_label)
        specs=[{"header":h,"header_format":st.get("header"),"format":formats[i]} for i,h in enumerate(names)]
        specs[6]["formula"]=status;specs[7]["formula"]=scope
        data.add_table(3,0,3+len(rows),7,{"name":"ReportInput","style":None,"columns":specs})
        for i,row in enumerate(rows,4):
            for j,v in enumerate(row):
                if type(v) is date:data.write_datetime(i,j,v,formats[j])
                else:data.write(i,j,v,formats[j])
            data.write_formula(i,6,status,formats[6],valid)
            data.write_formula(i,7,scope,formats[7],1)
        data.data_validation("C5:C1048576",{"validate":"list","source":products})
        data.data_validation("D5:D1048576",{"validate":"list","source":machines})
        data.data_validation("E5:F1048576",{"validate":"decimal","criteria":">=","value":0})
        data.conditional_format("G5:G1048576",{"type":"cell","criteria":"==","value":quoted(invalid),"format":st.get("danger")})
        data.freeze_panes(4,2);data.repeat_rows(3)
        data.set_column("J:L",15);data.set_column("M:O",19)
        data.write_row("M4",[t("دوره مجاز","Allowed period"),t("شروع","Start"),t("پایان انحصاری","Exclusive end")],st.get("header"))
        for i,p in enumerate(periods,4):
            data.write_string(i,12,p.label)
            data.write_datetime(i,13,p.start,st.get("calculated","date"))
            data.write_datetime(i,14,p.end,st.get("calculated","date"))
        data.print_area("A1:H9")
        summary=report_formulas("ReportInput",included=ih,numerator=nh,denominator=bh,controls_valid=ready_ref)
        reference=[{"date":v[1],"product":v[2],"machine":v[3],"numerator":v[4],"denominator":v[5],"valid":True} for v in rows]
        expected=summarize(reference,periods[0],{"product":all_label,"machine":all_label},all_label=all_label)
        metrics=[("count",t("ردیف‌های انتخابی","Selected rows"),"integer"),("invalid",t("ردیف نامعتبر کل","All invalid rows"),"integer"),
                 ("denominator",t("وزن ورودی","Input kg"),"mass"),("numerator",t("وزن ضایعات","Waste kg"),"mass"),("rate",t("درصد ضایعات وزنی","Weighted waste rate"),"percent")]
        for i,(key,label,kind) in enumerate(metrics,10):
            report.write_string(i,0,label,st.get("label"))
            report.write_formula(i,1,summary[key],st.get("calculated",kind),float(expected[key]))
        report.conditional_format("B12",{"type":"cell","criteria":">","value":0,"format":st.get("danger")})
        report.write_row("A18",[t("ماه","Month"),t("ورودی","Input kg"),t("ضایعات","Waste kg"),t("درصد ضایعات","Waste rate")],st.get("header"))
        report.set_row(17,32)
        for i,month in enumerate(months,19):
            p=periods[i-18];lo,hi=serial(p.start),serial(p.end)
            scoped=f'ReportInput[{ih}],1,ReportInput[{dh}],">="&{lo},ReportInput[{dh}],"<"&{hi}'
            count=f"COUNTIFS({scoped})"
            gate=f"AND({ready_ref},$B$12=0,{count}>0)"
            report.write_string(i-1,0,month)
            result=summarize(reference,p,{"product":all_label,"machine":all_label},all_label=all_label)
            for col,h,key in [(1,bh,"denominator"),(2,nh,"numerator")]:
                v=result[key];report.write_formula(i-1,col,f'=IF({gate},SUMIFS(ReportInput[{h}],{scoped}),"")',st.get("calculated","mass"),float(v) if v is not None else "")
            v=result["rate"];report.write_formula(i-1,3,f'=IF(AND(ISNUMBER(B{i}),B{i}>0,ISNUMBER(C{i})),C{i}/B{i},NA())',st.get("calculated","percent"),float(v) if v is not None else "#N/A")
        chart=w.add_chart({"type":"column"})
        chart.add_series({"name":t("درصد ضایعات","Waste rate"),"categories":[report.name,18,0,29,0],"values":[report.name,18,3,29,3],"fill":{"color":theme["color"]["actual"]},"border":{"none":True}})
        chart.set_y_axis({"min":0,"num_format":"0%"});chart.set_legend({"none":True})
        chart.set_title({"name":t("روند ماهانه دامنه انتخابی","Monthly trend in selected scope")})
        chart.show_blanks_as("gap");chart.set_size({"width":570,"height":350})
        report.insert_chart("F10",chart)
        report.print_area("A1:L30");report.freeze_panes(9,0)
    return expected

def generate(directory):
    directory=Path(directory);directory.mkdir(parents=True,exist_ok=True)
    for lang in ("fa","en"):
        p=directory/("interactive-report-"+lang+".xlsx")
        if p.exists():raise FileExistsError(p)
        build(p,lang);yield p

if __name__=="__main__":
    p=argparse.ArgumentParser(description=__doc__);p.add_argument("directory",type=Path)
    for path in generate(p.parse_args().directory):print(path)
