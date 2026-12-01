"""Enterprise scorecard and single-metric trend from approved monthly components.
One declared scope, currency and annual calendar. No automatic source sync.
"""
import argparse,json
from datetime import date
from pathlib import Path
import xlsxwriter
from workbook_locale import LocalizedWorkbook, calendar_name, currency_name, unit_name, scope_name, persian_terms, AGGREGATION, DIRECTION, FRAMEWORK, SOURCE
from dashboard_design import dashboard, report_label, polish_chart
from enterprise_math import catalog
from build_production import calendar_rows
ROOT=Path(__file__).resolve().parents[1]
STATUSES={
"NO_DATA":("No data","بدون داده"),"INVALID":("Invalid input","ورودی نامعتبر"),"UNVERIFIED":("Unverified actual","عملکرد تأییدنشده"),
"REVIEW_NO_THRESHOLD":("No comparison threshold","بدون حد مقایسه"),"REVIEW_THRESHOLD":("Threshold requires review","حد نیازمند بررسی"),
"OUTSIDE_LIMIT":("Outside comparison limit","خارج حد مقایسه"),"TARGET_MET":("Target met","هدف محقق"),"TARGET_MISSED":("Target missed","هدف محقق نشده"),"WITHIN_LIMIT":("Within comparison limit","در حد مقایسه")
}
def build(output,lang,calendar,year,scope,currency):
    output=Path(output)
    if output.exists() or output.suffix.lower()!=".xlsx":raise ValueError("choose a new XLSX")
    if lang not in ("fa","en","bilingual") or calendar not in ("jalali","gregorian"):raise ValueError("locale/calendar")
    if not scope.strip() or not currency.strip() or len(scope)>100 or len(currency)>40:raise ValueError("declare scope and currency/scale")
    defs=list(catalog().values());dates=calendar_rows(year,calendar)
    aliases=json.loads((ROOT/"assets/kpi-persian-aliases.json").read_text(encoding="utf-8")) if lang=="fa" else {}
    if lang=="fa" and (set(aliases)!={k["id"] for k in defs} or len(set(aliases.values()))!=len(aliases)):raise ValueError("Persian KPI alias registry mismatch")
    def display_id(k):return aliases.get(k["id"],k["id"])
    def display_unit(k):return unit_name(k["unit"],lang,currency)
    def localized(mapping,value):return mapping[value] if lang=="fa" else value
    def tr(en,fa):return en if lang=="en" else persian_terms(fa) if lang=="fa" else fa+" / "+en
    def q(s):return '"'+s.replace('"','""')+'"'
    def stat(code):return tr(*STATUSES[code])
    def txtcheck(c):return f'AND(ISTEXT({c}),LEN(TRIM({c}))>0)'
    tok=json.loads((ROOT/"assets/design-tokens.json").read_text(encoding="utf-8"))["color"]
    monthnames=[]
    greg_en=["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"];greg_fa=["ژانویه","فوریه","مارس","آوریل","مه","ژوئن","ژوئیه","اوت","سپتامبر","اکتبر","نوامبر","دسامبر"]
    for m in range(1,13):
        r=next(r for r in dates if (int(r["JalaliMonth"]) if calendar=="jalali" else date.fromisoformat(r["GregorianDate"]).month)==m)
        monthnames.append(tr(r["MonthEn"],r["MonthFa"]) if calendar=="jalali" else tr(greg_en[m-1],greg_fa[m-1]))
    with LocalizedWorkbook(str(output),{"strings_to_formulas":False,"strings_to_urls":False},lang=lang,family="enterprise") as w:
        w.set_calc_mode("auto")
        sc=w.add_worksheet("Scorecard");trend=w.add_worksheet("Trend");inp=w.add_worksheet("Inputs");cat=w.add_worksheet("Catalog");cal=w.add_worksheet("Calendar")
        def fmt(**kw):return w.add_format({"font_name":"Calibri" if lang=="en" else "Tahoma","font_size":11,"font_color":tok["text"],**kw})
        title=fmt(bg_color=tok["header"],font_color=tok["headerText"],font_size=16,bold=True,valign="vcenter")
        hdr=fmt(bg_color=tok["header"],font_color=tok["headerText"],bold=True,text_wrap=True,valign="vcenter")
        metric_label=report_label(w,lang,tok)
        note=fmt(text_wrap=True,valign="vcenter")
        inputnum=fmt(locked=False,bg_color=tok["inputFill"],font_color=tok["inputText"],num_format="#,##0.000;[Red](#,##0.000);0.000")
        inputpct=fmt(locked=False,bg_color=tok["inputFill"],font_color=tok["inputText"],num_format="0.00%")
        inputtext=fmt(locked=False,bg_color=tok["inputFill"],font_color=tok["inputText"],num_format="@")
        num=fmt(num_format="#,##0.000;[Red](#,##0.000);0.000")
        pct=fmt(num_format="0.00%")
        integer=fmt(num_format="0")
        red=fmt(bg_color=tok["dangerFill"],font_color=tok["danger"])
        green=fmt(bg_color=tok["successFill"],font_color=tok["success"])
        warning=fmt(bg_color=tok["warningFill"],font_color=tok["warning"])
        df=fmt(num_format="yyyy-mm-dd")
        for s in (sc,trend,inp,cat,cal):
            if lang!="en":s.right_to_left()
            s.hide_gridlines(2);s.set_zoom(100);s.set_landscape();s.set_paper(9);s.fit_to_pages(1,0);s.set_footer("&C&P / &N")
        def heading(s,range1,range2,name,description):
            s.merge_range(range1,name,title);s.set_row(0,34)
            s.merge_range(range2,description,note);s.set_row(1,30);s.set_row(2,30)
        def table(s,lastrow,lastcol,labels,name):
            s.add_table(4,0,lastrow,lastcol,{"name":name,"style":"Table Style Medium 2","columns":[{"header":x,"header_format":hdr} for x in labels]})
            s.set_row(4,44);s.freeze_panes(5,2);s.repeat_rows(4)
        identity=f"{scope_name(scope,lang)} | {currency_name(currency,lang)} | {year} | {calendar_name(calendar,lang)}"
        heading(cat,"A1:O1","A2:O3",tr("Enterprise KPI dictionary","فرهنگ شاخص سازمانی"),identity+" | "+tr("Definitions are contextual; confirm with owners.","تعریف‌ها وابسته به دامنه‌اند؛ با مسئول تأیید شوند."))
        cl=[tr(*x) for x in [("Metric ID","شناسه"),("Department","واحد"),("Metric","شاخص"),("Unit","واحد سنجش"),("Aggregation","تجمیع"),("Direction","جهت"),("Numerator / value","صورت / مقدار"),("Denominator","مخرج"),("Source system","سامانه منبع"),("Framework family","چارچوب"),("Owner role","نقش مسئول"),("Revision","نسخه"),("Signed allowed","منفی مجاز"),("Bounded fraction","کسر محدود"),("Scale factor","ضریب")]]
        table(cat,4+len(defs),14,cl,"tblEnterpriseCatalog")
        cat.set_column("A:B",23);cat.set_column("C:C",38);cat.set_column("D:F",18);cat.set_column("G:H",48);cat.set_column("I:O",24)
        for j,k in enumerate(defs,5):
            unit=display_unit(k)
            vals=[display_id(k),tr(k["department_en"],k["department_fa"]),tr(k["title_en"],k["title_fa"]),unit,localized(AGGREGATION,k["aggregation"]),localized(DIRECTION,k["direction"]),tr(k["numerator_en"],k["numerator_fa"]),tr(k["denominator_en"],k["denominator_fa"]),localized(SOURCE,k["source_system"]),localized(FRAMEWORK,k["framework_id"]),tr(k["owner_role_en"],k["owner_role_fa"]),k["revision"],k["allow_negative"],k["bounded_fraction"],k["factor"]]
            cat.write_row(j,0,vals,note);cat.set_row(j,42 if lang=="bilingual" else 32)
        if lang=="fa":
            # Preserve the source identifiers for interchange without exposing Latin codes in the UI.
            cat.write("P5","Canonical KPI ID",hdr);cat.set_column("P:P",22,None,{"hidden":True})
            for j,k in enumerate(defs,5):cat.write_string(j,15,k["id"])
        cat.protect("",{"autofilter":True})
        w.define_name("MetricIDs",f"=Catalog!$A$6:$A$"+str(len(defs)+5))
        heading(inp,"A1:O1","A2:O3",tr("Approved monthly components","اجزای ماهانه مصوب"),identity+" | "+tr("Fill blue cells only; percentage values/thresholds are fractions. Enter numerator and denominator as Catalog directs; evidence + Y required. Target and limit optional, approved contextual only.","فقط سلول آبی؛ درصد به صورت کسر. صورت/مخرج طبق فرهنگ؛ شاهد و تأیید لازم. هدف و حد اختیاری و مصوب داخلی."))
        il=[tr(*x) for x in [("Metric ID","شناسه شاخص"),("Month","ماه"),("Metric","شاخص"),("Numerator / value","صورت / مقدار"),("Denominator","مخرج"),("Evidence ID","شاهد"),("Reviewed Y","تأیید"),("Target","هدف"),("Limit","حد مقایسه"),("Threshold evidence","شاهد حدود"),("Actual","عملکرد"),("Comparison status","وضعیت مقایسه"),("Display status","شرح وضعیت"),("Approved target","هدف معتبر"),("Approved limit","حد معتبر")]]
        total=len(defs)*12
        table(inp,4+total,14,il,"tblEnterpriseInputs")
        inp.set_column("A:B",19);inp.set_column("C:C",37);inp.set_column("D:K",18);inp.set_column("L:M",31);inp.set_column("N:O",19)
        # Each metric has 12 immutable month slots. No row sorting: lookup uses positions.
        for i,k in enumerate(defs):
            ratio=k["aggregation"].startswith("ratio");factor=int(k["factor"]);direction=k["direction"]
            valuefmt=pct if k["unit"]=="%" else num
            for m in range(1,13):
                r=5+i*12+m-1;x=r+1
                inp.write_string(r,0,display_id(k));inp.write_number(r,1,m,integer);inp.write_string(r,2,tr(k["title_en"],k["title_fa"]),note)
                for j in (3,4):inp.write_blank(r,j,None,inputpct if j==3 and not ratio and k["unit"]=="%" else inputnum)
                for j in (5,6,9):inp.write_blank(r,j,None,inputtext)
                for j in (7,8):inp.write_blank(r,j,None,inputpct if k["unit"]=="%" else inputnum)
                conditions=[f"ISNUMBER(D{x})"]
                if k["allow_negative"]!="1":conditions.append(f"D{x}>=0")
                if k["integer_numerator"]=="1":conditions.append(f"D{x}=INT(D{x})")
                if ratio:
                    conditions.extend([f"ISNUMBER(E{x})",f"E{x}>0"])
                    raw=f"D{x}/E{x}*{factor}"
                else:
                    conditions.append(f'E{x}=""');raw=f"D{x}"
                if k["bounded_fraction"]=="1":conditions.extend([f"{raw}>=0",f"{raw}<=1"])
                if k["id"]=="QC_DPMO":conditions.append(f"D{x}<=E{x}")
                valid="AND("+",".join(conditions)+")"
                reviewed=f'AND(G{x}="Y",{txtcheck(f"F{x}")})'
                inp.write_formula(r,10,f'=IFERROR(IF(AND({valid},{reviewed}),{raw},""),"")',valuefmt,"")
                check=[txtcheck(f"J{x}"),f'OR(H{x}="",ISNUMBER(H{x}))',f'OR(I{x}="",ISNUMBER(I{x}))']
                if direction=="neutral":check.append("FALSE")
                if k["allow_negative"]!="1":
                    check.extend([f'OR(H{x}="",H{x}>=0)',f'OR(I{x}="",I{x}>=0)'])
                if k["bounded_fraction"]=="1":
                    check.extend([f'OR(H{x}="",H{x}<=1)',f'OR(I{x}="",I{x}<=1)'])
                op=">=" if direction=="higher" else "<="
                check.append(f'OR(H{x}="",I{x}="",H{x}{op}I{x})')
                threshold="AND("+",".join(check)+")"
                out=f'IF(AND(ISNUMBER(I{x}),NOT(K{x}{op}I{x})),"OUTSIDE_LIMIT",IF(ISNUMBER(H{x}),IF(K{x}{op}H{x},"TARGET_MET","TARGET_MISSED"),"WITHIN_LIMIT"))'
                status=f'IF(COUNTA(D{x}:J{x})=0,"NO_DATA",IF(NOT(IFERROR({valid},FALSE)),"INVALID",IF(NOT({reviewed}),"UNVERIFIED",IF(AND(H{x}="",I{x}=""),"REVIEW_NO_THRESHOLD",IF(NOT({threshold}),"REVIEW_THRESHOLD",{out})))))'
                inp.write_formula(r,11,f'=IFERROR({status},"INVALID")',None,"NO_DATA")
                # Localized display while stable status codes remain in L.
                display=q(tr("Unknown","نامشخص"))
                for code in reversed(list(STATUSES)):display=f'IF(L{x}="{code}",{q(stat(code))},{display})'
                inp.write_formula(r,12,"="+display,note,stat("NO_DATA"))
                for j,c in [(13,"H"),(14,"I")]:
                    inp.write_formula(r,j,f'=IFERROR(IF(AND(ISNUMBER(K{x}),ISNUMBER({c}{x}),{threshold}),{c}{x},""),"")',valuefmt,"")
        inp.data_validation(5,6,4+total,6,{"validate":"list","source":["Y"]})
        inp.protect("",{"autofilter":True})
        heading(sc,"A1:H1","A2:H3",tr("Enterprise monthly scorecard","کارنامه ماهانه سازمان"),identity+" | "+tr("Filter department; no aggregate compliance score. Review missing data and critical exceptions separately.","واحد را فیلتر کنید؛ امتیاز کلی انطباق ندارد. داده مفقود و موارد بحرانی جدا بررسی شوند."))
        sc.write("A4",tr("Month 1–12","ماه ۱ تا ۱۲"),hdr);sc.write_number("B4",1,fmt(locked=False,bg_color=tok["inputFill"],font_color=tok["inputText"],num_format="0"));sc.data_validation("B4",{"validate":"integer","criteria":"between","minimum":1,"maximum":12})
        sc.write_formula("C4",'=IFERROR(IF(AND(ISNUMBER(B4),B4=INT(B4),B4>=1,B4<=12),B4,0),0)',integer,1)
        sc.write_formula("D4",f'=IF(C4=0,{q(tr("Invalid month","ماه نامعتبر"))},"")',red,"")
        sl=[tr(*x) for x in [("Department","واحد"),("Metric ID","شناسه"),("Metric","شاخص"),("Unit","واحد سنجش"),("Actual","عملکرد"),("Target","هدف"),("Limit","حد مقایسه"),("Status","وضعیت")]]
        table(sc,4+len(defs),7,sl,"tblEnterpriseScorecard")
        sc.set_column("A:A",18);sc.set_column("B:B",20);sc.set_column("C:C",34);sc.set_column("D:D",12);sc.set_column("E:G",15);sc.set_column("H:H",29);sc.set_zoom(90)
        for i,k in enumerate(defs):
            r=5+i;lo=6+i*12;hi=lo+11
            sc.write_row(r,0,[tr(k["department_en"],k["department_fa"]),display_id(k),tr(k["title_en"],k["title_fa"]),display_unit(k)],note)
            sc.set_row(r,31 if lang=="bilingual" else 22)
            def ix(c):return "INDEX(Inputs!$"+c+"$"+str(lo)+":$"+c+"$"+str(hi)+",$C$4)"
            for j,c in [(4,"K"),(5,"N"),(6,"O")]:
                v=ix(c);sc.write_formula(r,j,f'=IF($C$4=0,"",IF(ISNUMBER({v}),{v},""))',pct if k["unit"]=="%" else num,"")
            sc.write_formula(r,7,f'=IF($C$4=0,{q(tr("Invalid month","ماه نامعتبر"))},{ix("M")})',note,stat("NO_DATA"))
        for code,format in [("OUTSIDE_LIMIT",red),("INVALID",red),("UNVERIFIED",warning),("TARGET_MISSED",warning),("REVIEW_THRESHOLD",warning),("TARGET_MET",green)]:
            sc.conditional_format(5,7,4+len(defs),7,{"type":"formula","criteria":f'=$H6={q(stat(code))}',"format":format})
        sc.protect("",{"autofilter":True})
        heading(trend,"A1:J1","A2:J3",tr("Selected KPI annual trend","روند سالانه شاخص منتخب"),identity+" | "+tr("Choose one metric ID. Actual/target/limit separate; no mixing scales. Gaps mean unavailable.","یک شناسه انتخاب کنید. عملکرد، هدف و حد جدا؛ مقیاس‌ها ترکیب نشوند. شکاف یعنی ناموجود."))
        trend.set_column("A:A",24);trend.set_column("B:D",19);trend.set_column("E:J",14)
        trend.write("A4",tr("Metric ID","شناسه شاخص"),hdr);trend.write_string("B4",display_id(defs[0]),inputtext);trend.data_validation("B4",{"validate":"list","source":"=MetricIDs"})
        trend.write_formula("C4",'=IFERROR(IF(INDEX(MetricIDs,MATCH(B4,MetricIDs,0))=B4,MATCH(B4,MetricIDs,0),0),0)',integer,1)
        trend.merge_range("A5:J5","",note)
        catlast=len(defs)+5
        trend.write_formula("A5",'=IF(C4=0,"",INDEX(Catalog!$C$6:$C$'+str(catlast)+',C4)&" | "&INDEX(Catalog!$D$6:$D$'+str(catlast)+',C4))',note,tr(defs[0]["title_en"],defs[0]["title_fa"])+" | "+display_unit(defs[0]))
        trend.write_row("A7",[tr("Month","ماه"),tr("Actual","عملکرد"),tr("Target","هدف"),tr("Limit","حد")],hdr)
        end=total+5
        for m,label in enumerate(monthnames,1):
            r=7+m;trend.write(f"A{r}",label,note)
            for dc,src in [("B","K"),("C","N"),("D","O")]:
                ix="INDEX(Inputs!$"+src+"$6:$"+src+"$"+str(end)+",($C$4-1)*12+"+str(m)+")"
                trend.write_formula(f"{dc}{r}",f'=IFERROR(IF(AND($C$4>0,ISNUMBER({ix})),{ix},NA()),NA())',num,"#N/A")
        trend.conditional_format("B8:D19",{"type":"formula","criteria":'=IFERROR(INDEX(Catalog!$D$6:$D$'+str(catlast)+',$C$4)="'+display_unit({"unit":"%"})+'",FALSE)',"format":pct})
        chart=w.add_chart({"type":"column"})
        chart.add_series({"name":tr("Actual","عملکرد"),"categories":"=Trend!$A$8:$A$19","values":"=Trend!$B$8:$B$19","fill":{"color":tok["actual"]},"border":{"none":True}})
        line=w.add_chart({"type":"line"})
        for c,lab,color,dash in [("C",tr("Target","هدف"),tok["success"],"solid"),("D",tr("Limit","حد"),tok["danger"],"dash")]:
            line.add_series({"name":lab,"categories":"=Trend!$A$8:$A$19","values":"=Trend!$"+c+"$8:$"+c+"$19","line":{"color":color,"width":2,"dash_type":dash}})
        chart.combine(line);chart.set_title({"name":tr("Monthly KPI (fractions for percent)","شاخص ماهانه (درصد به صورت کسر)")});chart.set_legend({"position":"bottom"});chart.show_blanks_as("gap");chart.set_size({"width":580,"height":330});polish_chart(chart,lang,tok);trend.insert_chart("E7",chart);trend.freeze_panes(7,0);trend.print_area("A1:J24");trend.protect()
        cal.write_row(0,0,[tr("Gregorian","میلادی"),tr("Jalali","شمسی"),tr("Reporting month","ماه گزارش")],hdr);cal.set_column("A:C",24);cal.freeze_panes(1,0)
        for j,d in enumerate(dates,1):
            gd=date.fromisoformat(d["GregorianDate"]);cal.write_datetime(j,0,gd,df);cal.write_string(j,1,d["JalaliDate"]);cal.write_number(j,2,int(d["JalaliMonth"]) if calendar=="jalali" else gd.month)
        cal.protect()
        dashboard(w,lang,"enterprise",year,calendar,tok,scope=scope,currency=currency,statuses=STATUSES)
    return output
if __name__=="__main__":
    p=argparse.ArgumentParser(description=__doc__);p.add_argument("output",type=Path);p.add_argument("--lang",choices=("fa","en","bilingual"),default="fa");p.add_argument("--calendar",choices=("jalali","gregorian"),default="jalali");p.add_argument("--year",type=int,required=True);p.add_argument("--scope",required=True);p.add_argument("--currency",required=True)
    a=p.parse_args();build(a.output,a.lang,a.calendar,a.year,a.scope,a.currency);print(a.output)
