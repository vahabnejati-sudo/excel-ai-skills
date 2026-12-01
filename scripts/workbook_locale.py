"""Localize generated workbook UI while preserving Python/API identifiers.

Sheet names are presentation names. References, internal hyperlinks, charts and
defined ranges are translated together at generation time. The English and
bilingual layouts retain their original technical names.
"""
import re
import xlsxwriter
from xlsxwriter.worksheet import Worksheet

SHEETS = {
    "Report":"گزارش", "Data":"داده‌ها", "Calendar":"تقویم", "Plan":"برنامه",
    "OPC_FPC":"ثبت فرآیند", "Equipment":"تجهیزات", "Inputs":"ورودی‌ها",
    "Checks":"کنترل‌ها", "CAPA":"اقدامات اصلاحی", "Scorecard":"کارنامه",
    "Trend":"روند", "Catalog":"فرهنگ شاخص‌ها", "Dashboard":"داشبورد",
}
CODES = {
    "enterprise":{"Y":"بله","NO_DATA":"بدون داده","INVALID":"نامعتبر",
        "UNVERIFIED":"تأییدنشده","REVIEW_NO_THRESHOLD":"بدون حد مقایسه",
        "REVIEW_THRESHOLD":"حد نیازمند بررسی","OUTSIDE_LIMIT":"خارج حد مقایسه",
        "TARGET_MET":"هدف محقق","TARGET_MISSED":"هدف محقق نشده","WITHIN_LIMIT":"در حد مقایسه"},
    "quality":{"Y":"بله","N":"خیر","PASS":"قبول","FAIL":"رد",
        "UNVERIFIED":"تأییدنشده","INVALID":"نامعتبر","OPEN":"باز","CLOSED":"مختومه"},
    "planning":{"O":"عملیات","I":"بازرسی","T":"حمل","D":"تأخیر","S":"انبارش"},
}
UNITS = {
    "kg":"کیلوگرم","%":"٪","h":"ساعت","kg/h":"کیلوگرم بر ساعت",
    "min/kg":"دقیقه بر کیلوگرم","count":"تعداد","min":"دقیقه",
    "DPMO":"عیب در میلیون فرصت","index":"شاخص","per1000":"در هزار",
    "times":"مرتبه","day":"روز","unit":"واحد","order":"سفارش","customer":"مشتری",
    "FTE":"معادل تمام‌وقت","h/person":"ساعت بر نفر","per200k":"در دویست هزار",
    "kWh/kg":"کیلووات‌ساعت بر کیلوگرم","m3/kg":"متر مکعب بر کیلوگرم",
    "tCO2e":"تن معادل دی‌اکسید کربن","lead":"سرنخ فروش",
    "piece":"عدد","pieces":"عدد","ton":"تن","g":"گرم","m":"متر","l":"لیتر",
}
CURRENCIES = {"IRR":"ریال ایران","USD":"دلار آمریکا","EUR":"یورو","GBP":"پوند بریتانیا",
              "AED":"درهم امارات","TRY":"لیر ترکیه","IRT":"تومان ایران"}
AGGREGATION = {"sum":"جمع","ratio":"نسبت","monthly":"ماهانه غیرقابل تجمیع",
               "ratio_million":"نسبت در میلیون","ratio_thousand":"نسبت در هزار",
               "ratio_200k":"نسبت در دویست هزار"}
DIRECTION = {"neutral":"خنثی","higher":"بیشتر بهتر","lower":"کمتر بهتر"}
FRAMEWORK = {"MFG":"مهندسی تولید","QUALITY":"مدیریت کیفیت","FOOD":"ایمنی غذا",
             "SCOR":"مرجع عملیات زنجیره تأمین","IFRS":"استانداردهای گزارشگری مالی",
             "INNOVATION":"مدیریت نوآوری","HR":"منابع انسانی","ASSET":"مدیریت دارایی",
             "HSE":"بهداشت، ایمنی و محیط زیست","APQC":"چارچوب طبقه‌بندی فرآیندها",
             "IT":"فناوری اطلاعات","RISK":"مدیریت ریسک"}
SOURCE = {
    "ERP material movements":"گردش مواد سامانه منابع سازمانی","Production":"تولید",
    "Mass balance":"تراز مواد","Attendance segments":"بازه‌های حضور",
    "Production and labor":"تولید و نیروی انسانی","Time study":"زمان‌سنجی",
    "Equipment analysis":"تحلیل تجهیزات","Production quality":"کیفیت تولید",
    "MPS actual reconciliation":"تطبیق برنامه اصلی تولید با عملکرد","CRP":"برنامه‌ریزی ظرفیت",
    "Schedule":"برنامه زمان‌بندی","Order book":"دفتر سفارش‌ها","MRP":"برنامه‌ریزی نیاز مواد",
    "Matched forecast":"پیش‌بینی منطبق","SMED":"کاهش زمان تعویض و آماده‌سازی",
    "Approved control plan":"برنامه کنترل مصوب","QC":"کنترل کیفیت","Inspection":"بازرسی",
    "SPC study":"مطالعه کنترل آماری فرآیند","LIMS":"سامانه اطلاعات آزمایشگاه",
    "Lot decisions":"تصمیم‌های مربوط به محموله","Lab":"آزمایشگاه","CAPA":"اقدامات اصلاحی و پیشگیرانه",
    "Audit plan":"برنامه ممیزی","NCR":"گزارش عدم انطباق","Calibration":"کالیبراسیون",
    "DMS":"سامانه مدیریت مستندات","CRM":"سامانه ارتباط با مشتری",
    "Quality cost ledger":"دفتر هزینه کیفیت","Training matrix":"ماتریس آموزش",
    "HACCP monitoring":"پایش تحلیل خطر و نقاط کنترل بحرانی","Control plan":"برنامه کنترل",
    "PRP":"برنامه پیش‌نیازی","Traceability":"ردیابی","Recall exercise":"مانور فراخوان",
    "Authorized hold register":"دفتر توقف مجاز","Permit register":"دفتر مجوزها",
    "Allergen plan":"برنامه مواد حساسیت‌زا","Cycle count":"شمارش ادواری",
    "WMS":"سامانه مدیریت انبار","WMS valuation":"ارزش‌گذاری سامانه انبار",
    "Inventory ledger":"دفتر موجودی","GL inventory":"دفتر کل موجودی","GL":"دفتر کل",
    "Purchase orders":"سفارش‌های خرید","IQC":"کنترل کیفیت ورودی","ERP":"سامانه منابع سازمانی",
    "Purchase valuation":"ارزش‌گذاری خرید","AP":"حساب‌های پرداختنی","Supplier master":"اطلاعات پایه تأمین‌کنندگان",
    "SCAR":"درخواست اقدام اصلاحی تأمین‌کننده","Cost ledger":"دفتر هزینه",
    "Bank GL":"دفتر کل بانک","Cash flow":"جریان نقدی","AR":"حساب‌های دریافتنی",
    "Balance sheet":"ترازنامه","Budget":"بودجه","ERP GL":"دفتر کل سامانه منابع سازمانی",
    "Returns":"مرجوعی‌ها","Delivery":"تحویل","Marketing":"بازاریابی","Survey":"نظرسنجی",
    "R&D ledger":"دفتر تحقیق و توسعه","R&D and GL":"تحقیق و توسعه و دفتر کل",
    "Project portfolio":"سبد پروژه‌ها","Stage gate":"دروازه تصمیم مرحله‌ای",
    "Product master":"اطلاعات پایه محصول","Portfolio":"سبد فعالیت‌ها","GL product":"دفتر کل محصول",
    "Experiment register":"دفتر آزمایش‌ها","HRIS":"سامانه اطلاعات منابع انسانی",
    "Attendance":"حضور","Payroll":"حقوق و دستمزد","Training":"آموزش","Skills matrix":"ماتریس مهارت",
    "CMMS":"سامانه مدیریت نگهداری و تعمیرات","Equipment":"تجهیزات",
    "CMMS GL":"دفتر کل نگهداری و تعمیرات","HSE":"بهداشت، ایمنی و محیط زیست",
    "Meters":"کنتورها","Waste register":"دفتر ضایعات","GHG inventory":"سیاهه گازهای گلخانه‌ای",
    "Strategy review":"بازنگری راهبرد","Management review":"بازنگری مدیریت",
    "Risk register":"دفتر ریسک","PMO":"دفتر مدیریت پروژه","Finance":"مالی",
    "QMS":"سامانه مدیریت کیفیت","Monitoring":"پایش","Incident register":"دفتر رخدادها",
    "Service desk":"میز خدمت","Asset inventory":"فهرست دارایی‌ها","Backup":"پشتیبان‌گیری",
    "Data quality":"کیفیت داده","TMS GL":"دفتر کل حمل‌ونقل","TMS":"سامانه مدیریت حمل‌ونقل",
    "Delivery claims":"مطالبات تحویل","Campaign CRM":"سامانه ارتباط با مشتری پویش",
    "Campaign analytics":"تحلیل پویش","Compliance register":"دفتر انطباق",
    "Contract register":"دفتر قراردادها","Legal register":"دفتر حقوقی",
    "Approved EVM":"مدیریت ارزش کسب‌شده مصوب","FM":"مدیریت تأسیسات","FM GL":"دفتر کل تأسیسات",
}
TERMS = {"Cpk":"شاخص قابلیت فرآیند","Ppk":"شاخص عملکرد فرآیند",
         "FEFO":"اولویت خروج نزدیک‌ترین انقضا","SLA":"توافق سطح خدمت",
         "OEE":"اثربخشی کلی تجهیزات","CCP":"نقطه کنترل بحرانی"}
PERSIAN_DIGITS = str.maketrans("0123456789","۰۱۲۳۴۵۶۷۸۹")

def sheet_name(name, lang):
    return SHEETS.get(name, name) if lang == "fa" else name

def calendar_name(calendar, lang):
    if lang == "fa":
        return {"jalali":"شمسی","gregorian":"میلادی"}[calendar]
    return {"jalali":"Jalali","gregorian":"Gregorian"}[calendar]

def currency_name(value, lang):
    if lang != "fa":
        return value
    for code, name in CURRENCIES.items():
        value = re.sub(r"(?<![A-Za-z])"+code+r"(?![A-Za-z])", name, value, flags=re.I)
    return re.sub(r"\b(million|billion|thousand)\b",lambda m:{"million":"میلیون","billion":"میلیارد","thousand":"هزار"}[m.group().lower()],value,flags=re.I)

def unit_name(value, lang, currency=""):
    if lang != "fa":
        return value.replace("currency", currency) if currency else value
    if value.startswith("currency"):
        parts = value.split("/")
        return currency_name(currency,lang) + (" بر "+UNITS[parts[1]] if len(parts)>1 else "")
    return UNITS.get(value, value)

def scope_name(value, lang):
    if lang != "fa":
        return value
    return {"Blank public demo":"نمونه عمومی خام","Blank demo scope":"دامنه نمونه خام"}.get(value,value)

def persian_terms(value):
    for code, translated in TERMS.items():
        value = re.sub(r"(?<![A-Za-z])"+code+r"(?![A-Za-z])",translated,value)
    return value

def translate_formula(formula, lang, family):
    if lang != "fa" or not isinstance(formula,str):
        return formula
    for name, localized in SHEETS.items():
        formula = re.sub(r"(?<![\w'])"+re.escape(name)+r"!|"+re.escape("'"+name+"'!"),
                         lambda _: "'"+localized+"'!", formula)
    # Only exact quoted literals, never Excel functions, addresses or table identifiers.
    for code, label in CODES.get(family,{}).items():
        formula = formula.replace('"'+code+'"','"'+label+'"')
    return formula

class LocalizedWorksheet(Worksheet):
    def _write_formula(self, row, col, formula, cell_format=None, value=0):
        return super()._write_formula(row,col,translate_formula(formula,self.locale,self.family),cell_format,
                                      CODES.get(self.family,{}).get(value,value) if self.locale=="fa" and isinstance(value,str) else value)
    def _write_url(self,row,col,url,cell_format=None,string=None,tip=None):
        if self.locale=="fa" and isinstance(url,str) and url.startswith("internal:"):
            url=translate_formula(url,self.locale,self.family)
        return super()._write_url(row,col,url,cell_format,string,tip)
    def conditional_format(self,*args,**kwargs):
        args,kwargs=self._options(args,kwargs,False)
        return super().conditional_format(*args,**kwargs)
    def data_validation(self,*args,**kwargs):
        args,kwargs=self._options(args,kwargs,True)
        return super().data_validation(*args,**kwargs)
    def _options(self,args,kwargs,validation):
        if self.locale!="fa":
            return args,kwargs
        options=kwargs.get("options",args[-1] if args and isinstance(args[-1],dict) else None)
        if not isinstance(options,dict):
            return args,kwargs
        options=dict(options)
        for key in ("criteria","value","source","minimum","maximum"):
            if isinstance(options.get(key),str):
                options[key]=translate_formula(options[key],self.locale,self.family)
        if validation and isinstance(options.get("source"),list):
            mapping=CODES.get(self.family,{})
            options["source"]=[mapping.get(x,x) for x in options["source"]]
        if "options" in kwargs:
            kwargs=dict(kwargs,options=options)
        else:
            args=(*args[:-1],options)
        return args,kwargs

class LocalizedWorkbook(xlsxwriter.Workbook):
    def __init__(self, filename, options, *, lang, family):
        super().__init__(filename,options)
        self.locale,self.family=lang,family
    def add_worksheet(self,name=None,worksheet_class=None):
        s=super().add_worksheet(sheet_name(name,self.locale),worksheet_class or LocalizedWorksheet)
        s.locale,s.family=self.locale,self.family
        return s
    def define_name(self,name,formula):
        return super().define_name(name,translate_formula(formula,self.locale,self.family))
    def add_chart(self,options):
        chart=super().add_chart(options)
        if chart is None or self.locale!="fa":
            return chart
        original=chart.add_series
        def add_series(opts):
            opts=dict(opts)
            for key in ("categories","values","name"):
                if isinstance(opts.get(key),str):
                    opts[key]=translate_formula(opts[key],self.locale,self.family)
            return original(opts)
        chart.add_series=add_series
        return chart
