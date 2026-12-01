"""Blank scoped capacity, time-loss and OPC/FPC workbook; no finite scheduler."""
import argparse,json
from pathlib import Path
from datetime import date
import xlsxwriter
from workbook_locale import LocalizedWorkbook, calendar_name, currency_name, unit_name, scope_name, persian_terms
from dashboard_design import dashboard, report_label, polish_chart
from build_production import calendar_rows
ROOT=Path(__file__).resolve().parents[1]
COLUMNS=[
("Record ID","شناسه رکورد"),("Date text","تاریخ متنی"),("Plan good qty","مقدار سالم برنامه"),("Standard person-min/unit","نفردقیقه استاندارد بر واحد"),("Setup person-min","نفردقیقه آماده‌سازی"),("Available person-min","نفردقیقه ظرفیت"),
("Actual good qty","مقدار سالم واقعی"),("External input kg","ورودی خارجی کیلوگرم"),("Waste kg","ضایعات کیلوگرم"),("Attendance person-min","نفردقیقه حضور"),("Exclusions person-min","نفردقیقه استثنا"),("Direct person-min","نفردقیقه مستقیم"),("Necessary support person-min","نفردقیقه پشتیبانی ضروری"),("Avoidable loss person-min","نفردقیقه پرت قابل اجتناب"),("Unclassified person-min","نفردقیقه نامشخص"),("Month","ماه"),("Plan status","وضعیت برنامه"),("Actual status","وضعیت عملکرد"),("Required person-min","نفردقیقه لازم"),("Capacity gap person-min","شکاف ظرفیت"),("Net person-min","نفردقیقه خالص"),("Earned person-min","نفردقیقه کسب‌شده")]
def build(output,lang,calendar,year,scope,unit,capacity=500):
    if lang not in ("fa","en","bilingual") or calendar not in ("jalali","gregorian") or not 1<=capacity<=10000:raise ValueError("locale/calendar/capacity")
    if not scope.strip() or not unit.strip() or len(scope)>100 or len(unit)>32:raise ValueError("declare one homogeneous scope and output unit")
    rows=calendar_rows(year,calendar)
    def tr(en,fa):return en if lang=="en" else fa if lang=="fa" else fa+" / "+en
    def q(s):return '"'+s.replace('"','""')+'"'
    names=[tr(*c) for c in COLUMNS];ok=tr("Valid","معتبر");bad=tr("Invalid","نامعتبر")
    tok=json.loads((ROOT/"assets/design-tokens.json").read_text(encoding="utf-8"))["color"]
    with LocalizedWorkbook(str(output),{"strings_to_formulas":False,"strings_to_urls":False},lang=lang,family="planning") as w:
        w.set_calc_mode("auto")
        rep=w.add_worksheet("Report");data=w.add_worksheet("Plan");opc=w.add_worksheet("OPC_FPC");cal=w.add_worksheet("Calendar")
        def f(**kw):return w.add_format({"font_name":"Calibri" if lang=="en" else "Tahoma","font_size":11,"font_color":tok["text"],**kw})
        title=f(bg_color=tok["header"],font_color=tok["headerText"],font_size=16,bold=True)
        hdr=f(bg_color=tok["header"],font_color=tok["headerText"],bold=True,text_wrap=True,valign="vcenter")
        metric_label=report_label(w,lang,tok)
        note=f(text_wrap=True,valign="vcenter")
        inp=f(bg_color=tok["inputFill"],font_color=tok["inputText"],num_format="#,##0.00")
        txt=f(bg_color=tok["inputFill"],font_color=tok["inputText"],num_format="@")
        num=f(num_format="#,##0.00;[Red](#,##0.00);0.00");pct=f(num_format="0.00%");df=f(num_format="yyyy-mm-dd")
        fail=f(bg_color=tok["dangerFill"],font_color=tok["danger"])
        for s in (rep,data,opc,cal):
            if lang!="en":s.right_to_left()
            s.hide_gridlines(2);s.set_zoom(100);s.set_landscape();s.set_paper(9);s.fit_to_pages(1,0);s.set_footer("&C&P / &N")
        cal.write_row(0,0,[tr("Date key","کلید تاریخ"),tr("Gregorian","میلادی"),tr("Month","ماه")],hdr);cal.set_column("A:C",24);cal.freeze_panes(1,0)
        for i,r in enumerate(rows,1):
            gd=date.fromisoformat(r["GregorianDate"]);m=int(r["JalaliMonth"]) if calendar=="jalali" else gd.month
            cal.write_string(i,0,r["JalaliDate"] if calendar=="jalali" else r["GregorianDate"]);cal.write_datetime(i,1,gd,df);cal.write_number(i,2,m)
        keys="Calendar!$A$2:$A$"+str(len(rows)+1);ms="Calendar!$C$2:$C$"+str(len(rows)+1)
        data.merge_range("A1:V1",tr("Plan and execution","ثبت برنامه و عملکرد"),title);data.set_row(0,32)
        data.merge_range("A2:V2",f"{scope_name(scope,lang)} | {unit_name(unit,lang)} | {year} | {calendar_name(calendar,lang)}",note)
        data.merge_range("A3:V3",tr("One unique, non-overlapping resource allocation per row. Same scope and unit. Enter plan or actual independently, explicit zeros and date text from Calendar.","هر ردیف تخصیص یکتای بدون هم‌پوشانی؛ دامنه و واحد ثابت. برنامه یا واقعی مستقل، صفر صریح و تاریخ متنی تقویم."),note);data.set_row(2,32)
        data.merge_range("A4:V4",tr("Standard excludes setup; attendance equals five time categories. Waste and external input in kg. Do not overwrite formulas.","استاندارد بدون آماده‌سازی؛ حضور برابر پنج طبقه زمان. ضایعات و ورودی خارجی به کیلو. فرمول‌ها را بازنویسی نکنید."),note);data.set_row(3,32)
        data.add_table(4,0,4+capacity,21,{"name":"tblPlan","style":"Table Style Medium 2","columns":[{"header":n,"header_format":hdr} for n in names]})
        data.set_column("A:B",22);data.set_column("C:V",22 if lang=="bilingual" else 17);data.set_row(4,54);data.freeze_panes(5,2);data.repeat_rows(4)
        for r in range(5,5+capacity):
            x=r+1
            for j in range(15):data.write_blank(r,j,None,txt if j<2 else inp)
            norm=f"B{x}"
            for digits in ("۰۱۲۳۴۵۶۷۸۹","٠١٢٣٤٥٦٧٨٩"):
                for a,b in zip(digits,"0123456789"):norm=f'SUBSTITUTE({norm},"{a}","{b}")'
            match=f"MATCH({norm},{keys},0)"
            data.write_formula(r,15,f'=IFERROR(IF(AND(ISTEXT(B{x}),{norm}=INDEX({keys},{match})),INDEX({ms},{match}),""),"")',num,"")
            unique=f'AND(ISTEXT(A{x}),LEN(TRIM(A{x}))>0,A{x}=TRIM(A{x}),ISNUMBER(P{x}),SUMPRODUCT(--(tblPlan[{names[0]}]=A{x}))=1)'
            pc=f'AND({unique},COUNT(C{x}:F{x})=4,MIN(C{x}:F{x})>=0,D{x}>0)'
            ac=f'AND({unique},COUNT(G{x}:O{x})=9,MIN(G{x}:O{x})>=0,ABS(J{x}-SUM(K{x}:O{x}))<0.000001)'
            for j,block,condition in ((16,f"C{x}:F{x}",pc),(17,f"G{x}:O{x}",ac)):
                data.write_formula(r,j,f'=IFERROR(IF(COUNTA({block})=0,IF(AND(COUNTA(A{x}:B{x})>0,COUNTA(C{x}:O{x})=0),{q(bad)},""),IF({condition},{q(ok)},{q(bad)})),{q(bad)})',None,"")
            data.write_formula(r,18,f'=IF(Q{x}={q(ok)},C{x}*D{x}+E{x},"")',num,"")
            data.write_formula(r,19,f'=IF(Q{x}={q(ok)},F{x}-S{x},"")',num,"")
            data.write_formula(r,20,f'=IF(R{x}={q(ok)},J{x}-K{x},"")',num,"")
            data.write_formula(r,21,f'=IF(AND(Q{x}={q(ok)},R{x}={q(ok)}),G{x}*D{x},"")',num,"")
        data.data_validation(5,2,4+capacity,14,{"validate":"decimal","criteria":">=","value":0})
        data.conditional_format(5,0,4+capacity,21,{"type":"formula","criteria":f'=OR($Q6={q(bad)},$R6={q(bad)})',"format":fail})
        data.conditional_format(5,19,4+capacity,19,{"type":"formula","criteria":"=AND(ISNUMBER(T6),T6<0)","format":fail})
        rep.set_column("A:A",40 if lang=="bilingual" else 34);rep.set_column("B:D",15);rep.set_column("E:K",12);rep.set_zoom(90)
        rep.merge_range("A1:K1",tr("Capacity and loss dashboard","داشبورد ظرفیت و پرت"),title);rep.set_row(0,34)
        rep.merge_range("A2:K2",f"{scope_name(scope,lang)} | {unit_name(unit,lang)} | {year} | {calendar_name(calendar,lang)}",note)
        rep.write("A3",tr("0=year, 1–12=month, 13–16=quarter","۰=سال، ۱–۱۲=ماه، ۱۳–۱۶=فصل"),hdr);rep.set_row(2,35)
        rep.write_number("B3",0,inp);rep.data_validation("B3",{"validate":"integer","criteria":"between","minimum":0,"maximum":16})
        rep.write_formula("C3",'=IFERROR(IF(AND(ISNUMBER(B3),B3=INT(B3),B3>=0,B3<=16),IF(B3=0,1,IF(B3<=12,B3,(B3-13)*3+1)),99),99)',num,1)
        rep.write_formula("D3",'=IF(C3=99,0,IF(B3=0,12,IF(B3<=12,B3,(B3-13)*3+3)))',num,12)
        rep.merge_range("E3:K4",tr("Review invalid and missing records; annual chart shows all months. Capacity check is not finite scheduling.","ردیف نامعتبر و مفقود بررسی شود؛ نمودار کل سال. ظرفیت‌سنجی جای زمان‌بندی محدود نیست."),note)
        def ref(i):return f"tblPlan[{names[i]}]"
        def criteria(status,month=None):
            a=f'{ref(status)},{q(ok)}'
            return a+(f',{ref(15)},{month}' if month else f',{ref(15)},">="&$C$3,{ref(15)},"<="&$D$3')
        def sums(col,status,month=None):return f"SUMIFS({ref(col)},{criteria(status,month)})"
        def counts(status,month=None):return f"COUNTIFS({criteria(status,month)})"
        def write(r,en,fa,formula,format=num,cache=""):
            rep.write(f"A{r}",tr(en,fa),metric_label);rep.set_row(r-1,23 if lang!="bilingual" else 34);rep.write_formula(f"B{r}","="+formula,format,cache)
        write(6,"Invalid plan rows (all dates)","برنامه نامعتبر (کل)",f'COUNTIF({ref(16)},{q(bad)})',num,0)
        write(7,"Invalid actual rows (all dates)","عملکرد نامعتبر (کل)",f'COUNTIF({ref(17)},{q(bad)})',num,0)
        write(8,"Valid plans","برنامه معتبر",counts(16),num,0);write(9,"Valid actuals","عملکرد معتبر",counts(17),num,0)
        both=criteria(16)+f',{ref(17)},{q(ok)}'
        write(10,"Matched plan and actual","رکورد منطبق",f"COUNTIFS({both})",num,0)
        for r,en,fa,col,st,div in [(11,"Plan good qty","مقدار سالم برنامه",2,16,1),(12,"Actual good qty","مقدار سالم واقعی",6,17,1),(14,"Required hours","نفرساعت لازم",18,16,60),(15,"Available hours","نفرساعت ظرفیت",5,16,60),(19,"Attendance hours","نفرساعت حضور",9,17,60),(20,"Net hours","نفرساعت خالص",20,17,60),(21,"Direct hours","نفرساعت مستقیم",11,17,60),(22,"Necessary support hours","نفرساعت پشتیبانی ضروری",12,17,60),(23,"Avoidable lost hours","نفرساعت پرت قابل اجتناب",13,17,60),(24,"Unclassified hours","نفرساعت نامشخص",14,17,60),(27,"External input kg","ورودی خارجی کیلوگرم",7,17,1),(28,"Waste kg","ضایعات کیلوگرم",8,17,1)]:
            write(r,en,fa,f'IF({counts(st)}>0,{sums(col,st)}/{div},"")')
        write(13,"Plan attainment (matched)","تحقق برنامه (منطبق)",'IF(AND(B6=0,B7=0,B10>0,B8=B10,B9=B10,ISNUMBER(B11),B11>0),B12/B11,"")',pct)
        write(16,"Capacity gap hours","شکاف ظرفیت نفرساعت",'IF(COUNT(B14:B15)=2,B15-B14,"")')
        write(17,"Capacity load ratio","نسبت بار ظرفیت",'IF(AND(ISNUMBER(B15),B15>0),B14/B15,"")',pct)
        write(18,"Overload records","تعداد اضافه‌بار",f'COUNTIFS({criteria(16)},{ref(19)},"<0")',num,0)
        write(25,"Avoidable loss rate","نرخ پرت قابل اجتناب",'IF(AND(ISNUMBER(B20),B20>0),B23/B20,"")',pct)
        write(26,"Unclassified rate","نرخ زمان نامشخص",'IF(AND(ISNUMBER(B20),B20>0),B24/B20,"")',pct)
        write(29,"Waste rate (external kg)","درصد ضایعات (ورودی خارجی)",'IF(AND(ISNUMBER(B27),B27>0),B28/B27,"")',pct)
        write(30,"Good units/direct person-hour","واحد سالم بر نفرساعت مستقیم",'IF(AND(ISNUMBER(B21),B21>0),B12/B21,"")')
        write(31,"Direct person-min/good unit","نفردقیقه مستقیم بر واحد سالم",'IF(AND(ISNUMBER(B12),B12>0),B21*60/B12,"")')
        write(32,"Labor efficiency (matched)","راندمان نفر (منطبق)",f'IF(AND(B6=0,B7=0,B10>0,B8=B10,B9=B10,ISNUMBER(B21),B21>0),SUMIFS({ref(21)},{both})/(B21*60),"")',pct)
        rep.conditional_format("B6:B7",{"type":"cell","criteria":">","value":0,"format":fail})
        rep.conditional_format("B16",{"type":"formula","criteria":"=AND(ISNUMBER(B16),B16<0)","format":fail})
        rep.write_row("E36",[tr("Month","ماه"),tr("Planned","برنامه"),tr("Actual","واقعی")],hdr)
        for i in range(12):
            m=i+1;r=37+i;rep.write_number(f"E{r}",m)
            for c,st,col in (("F",16,2),("G",17,6)):rep.write_formula(f"{c}{r}",f'=IF({counts(st,m)}>0,{sums(col,st,m)},NA())',num,"#N/A")
        chart=w.add_chart({"type":"column"})
        for c,name,color in (("F",tr("Planned","برنامه"),tok["mutedText"]),("G",tr("Actual","واقعی"),tok["actual"])):
            chart.add_series({"name":name,"categories":"=Report!$E$37:$E$48","values":"=Report!$"+c+"$37:$"+c+"$48","fill":{"color":color},"border":{"none":True}})
        chart.set_title({"name":tr("Annual plan vs actual","برنامه و عملکرد سال")});chart.set_y_axis({"min":0});chart.set_legend({"position":"bottom"});chart.set_size({"width":600,"height":330});polish_chart(chart,lang,tok);rep.insert_chart("E6",chart)
        rep.freeze_panes(4,0);rep.print_area("A1:K48")
        opc.merge_range("A1:K1",tr("Editable OPC / FPC register","جدول قابل ویرایش نمودار عملیات و جریان فرآیند"),title);opc.set_row(0,34)
        opc.merge_range("A2:K3",tr("O=operation, I=inspection, T=transport, D=delay, S=storage. OPC uses O/I; FPC all five. Parallel paths require network analysis.","عملیات، بازرسی، حمل، تأخیر و انبارش. نمودار عملیات فقط دو نوع اول و نمودار جریان هر پنج نوع را دارد. مسیر موازی نیازمند تحلیل شبکه."),note);opc.set_row(1,28);opc.set_row(2,28)
        oc=[tr(*a) for a in [("Step ID","شناسه گام"),("Predecessors","پیش‌نیازها"),("Type","کد نوع"),("Symbol","علامت"),("Description","شرح"),("Resource","منبع"),("Standard elapsed min","زمان استاندارد سپری‌شده"),("Actual elapsed min","زمان واقعی سپری‌شده"),("Person-min","نفردقیقه"),("Distance m","فاصله متر"),("Required control / evidence","کنترل ضروری / شاهد")]]
        n=min(capacity,500)
        opc.add_table(4,0,4+n,10,{"name":"tblProcess","style":"Table Style Medium 2","columns":[{"header":a,"header_format":hdr} for a in oc]})
        opc.set_column("A:D",19);opc.set_column("E:F",30);opc.set_column("G:J",20);opc.set_column("K:K",40);opc.set_row(4,44);opc.freeze_panes(5,0)
        delay_symbol="◗" if lang=="fa" else "D"
        for r in range(5,5+n):
            x=r+1
            for j in (0,1,2,4,5,10):opc.write_blank(r,j,None,txt)
            for j in (6,7,8,9):opc.write_blank(r,j,None,inp)
            opc.write_formula(r,3,f'=IF(C{x}="O","○",IF(C{x}="I","□",IF(C{x}="T","→",IF(C{x}="D","{delay_symbol}",IF(C{x}="S","▽","")))))',None,"")
        opc.data_validation(5,2,4+n,2,{"validate":"list","source":["O","I","T","D","S"]})
        opc.data_validation(5,6,4+n,9,{"validate":"decimal","criteria":">=","value":0})
        eq=w.add_worksheet("Equipment")
        if lang!="en":eq.right_to_left()
        eq.hide_gridlines(2);eq.set_landscape();eq.set_paper(9);eq.fit_to_pages(1,0)
        eq.merge_range("A1:K1",tr("Equipment OEE calculation","محاسبه اثربخشی کلی تجهیزات"),title);eq.set_row(0,34)
        eq.merge_range("A2:K3",tr("One machine and one time basis per row; approved ideal cycle. OEE undefined if a denominator is zero. Do not average row percentages; performance above 100% requires review.","هر ردیف یک ماشین و مبنای زمانی، چرخه ایده‌آل مصوب. مخرج صفر نامشخص؛ میانگین درصد ردیف ممنوع. عملکرد بالای ۱۰۰٪ بررسی شود."),note);eq.set_row(1,30);eq.set_row(2,30)
        eqcols=[tr(*a) for a in [("Equipment/period ID","شناسه ماشین/دوره"),("Planned min","دقیقه برنامه"),("Run min","دقیقه کارکرد"),("Total units","تعداد کل"),("Good units","تعداد سالم"),("Ideal cycle min/unit","چرخه ایده‌آل دقیقه/واحد"),("Status","وضعیت"),("Availability","دسترس‌پذیری"),("Performance","عملکرد"),("Quality","کیفیت"),("OEE","اثربخشی کلی")]]
        eq.add_table(4,0,4+n,10,{"name":"tblEquipment","style":"Table Style Medium 2","columns":[{"header":a,"header_format":hdr} for a in eqcols]})
        eq.set_column("A:A",26);eq.set_column("B:K",20);eq.set_row(4,44);eq.freeze_panes(5,1)
        for r in range(5,5+n):
            x=r+1
            eq.write_blank(r,0,None,txt)
            for j in range(1,6):eq.write_blank(r,j,None,inp)
            condition=f'AND(ISTEXT(A{x}),LEN(TRIM(A{x}))>0,A{x}=TRIM(A{x}),SUMPRODUCT(--(tblEquipment[{eqcols[0]}]=A{x}))=1,COUNT(B{x}:F{x})=5,MIN(B{x}:F{x})>=0,C{x}<=B{x},E{x}<=D{x},F{x}>0,OR(C{x}>0,D{x}=0))'
            eq.write_formula(r,6,f'=IFERROR(IF(COUNTA(A{x}:F{x})=0,"",IF({condition},{q(ok)},{q(bad)})),{q(bad)})',None,"")
            for j,den,expr in [(7,f"B{x}",f"C{x}/B{x}"),(8,f"C{x}",f"F{x}*D{x}/C{x}"),(9,f"D{x}",f"E{x}/D{x}")]:
                eq.write_formula(r,j,f'=IF(AND(G{x}={q(ok)},{den}>0),{expr},"")',pct,"")
            eq.write_formula(r,10,f'=IF(COUNT(H{x}:J{x})=3,H{x}*I{x}*J{x},"")',pct,"")
        eq.data_validation(5,1,4+n,5,{"validate":"decimal","criteria":">=","value":0})
        eq.conditional_format(5,0,4+n,10,{"type":"formula","criteria":f'=$G6={q(bad)}',"format":fail})
        eq.conditional_format(5,8,4+n,8,{"type":"formula","criteria":"=AND(ISNUMBER(I6),I6>1)","format":fail})
        dashboard(w,lang,"planning",year,calendar,tok,scope=scope,unit=unit)
    return Path(output)
if __name__=="__main__":
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument("output",type=Path);p.add_argument("--lang",choices=("fa","en","bilingual"),default="fa");p.add_argument("--calendar",choices=("jalali","gregorian"),default="jalali");p.add_argument("--year",type=int,required=True);p.add_argument("--scope",required=True);p.add_argument("--unit",required=True);p.add_argument("--capacity",type=int,default=500)
    a=p.parse_args()
    if a.output.suffix.lower()!=".xlsx" or a.output.exists():p.error("choose a new XLSX")
    build(a.output,a.lang,a.calendar,a.year,a.scope,a.unit,a.capacity);print(a.output)
