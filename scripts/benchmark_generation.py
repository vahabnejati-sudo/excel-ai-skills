"""P08-B1: synthetic generation benchmarks, not Excel recalculation benchmarks.

Isolated worker per family/size. No customer data. Wall-clock time is recorded,
never treated as a universal SLA. Cached values are checked by an independent
closed-form arithmetic oracle; no claim of spreadsheet-engine execution.
"""
import argparse,json,platform,subprocess,sys,time,os,math
from pathlib import Path
from zipfile import ZipFile
import xml.etree.ElementTree as ET
from decimal import Decimal
from build_bespoke import build as bespoke_build
from build_bespoke_examples import request as bespoke_request
from build_live_pair import build as pair_build
from build_integrated_examples import request as pair_request
from qa_batch import inspect
import xlsxwriter

FAMILIES=("bespoke","pair")
SIZES=(1000,10000,50000)
NS={"m":"http://schemas.openxmlformats.org/spreadsheetml/2006/main"}

def fixture(family,n):
    if family not in FAMILIES or type(n) is not int or not 1<=n<=50000:
        raise ValueError("Unsupported benchmark")
    # Repeating four values, includes explicit zero, different denominators.
    # Sum independently via cycle count/remainder, not the generator oracle.
    nums=(0,10,20,30);dens=(10,20,50,100)
    q,rem=divmod(n,4)
    total_n=q*sum(nums)+sum(nums[:rem])
    total_d=q*sum(dens)+sum(dens[:rem])
    if family=="bespoke":
        req=bespoke_request("en","study")
        req["demo_rows"]=[[f"{i+1:08d}","2026-01-02",nums[i%4],dens[i%4]] for i in range(n)]
    else:
        req=pair_request("en")
        product=req["dimensions"][0]["options"][0]
        req["demo_rows"]=[[f"{i+1:08d}",f"2026-{i%3+1:02d}-02",product,nums[i%4],dens[i%4]] for i in range(n)]
    return req,{"rows":n,"numerator":total_n,"denominator":total_d,"ratio":str(Decimal(total_n)/Decimal(total_d))}

def numeric_cell(root,address):
    c=root.find(".//m:c[@r='"+address+"']",NS)
    if c is None or c.find("m:f",NS) is None or c.find("m:v",NS) is None or c.get("t")=="e":
        raise ValueError("Missing numeric formula cache: "+address)
    return float(c.find("m:v",NS).text)

def verify_cache(path,family,expected):
    with ZipFile(path) as z:
        t=ET.fromstring(z.read("xl/tables/table1.xml"))
        expected_ref="A4:"+("F" if family=="bespoke" else "G")+str(expected["rows"]+4)
        if t.get("ref")!=expected_ref:raise ValueError("Unexpected source table extent")
        root=ET.fromstring(z.read("xl/worksheets/sheet2.xml" if family=="bespoke" else "xl/worksheets/sheet1.xml"))
        if family=="bespoke":
            locations={"rows":"B5","numerator":"B9","ratio":"B10"}
        else:
            locations={"rows":"B11","denominator":"B13","numerator":"B14","ratio":"B15"}
        actual={k:numeric_cell(root,v) for k,v in locations.items()}
        for k,v in actual.items():
            if not math.isclose(v,float(expected[k]),rel_tol=1e-12,abs_tol=1e-12):
                raise ValueError(f"Unexpected cached {k}: {v} != {expected[k]}")
        return actual

def rss_mib():
    try:
        import resource
        raw=resource.getrusage(resource.RUSAGE_SELF).ru_maxrss
        return round(raw/(1024**2 if sys.platform=="darwin" else 1024),2)
    except (ImportError,AttributeError):return None

def worker(family,n,output):
    req,expected=fixture(family,n)
    start=time.perf_counter()
    (bespoke_build if family=="bespoke" else pair_build)(output,req,demo=True)
    build_seconds=time.perf_counter()-start
    build_peak=rss_mib()
    start=time.perf_counter()
    actual=verify_cache(output,family,expected)
    report=inspect(output)
    audit_seconds=time.perf_counter()-start
    if report["status"]!="PASS":raise ValueError(str(report["errors"][:10]))
    return {"family":family,"rows":n,"build_seconds":round(build_seconds,3),
            "build_peak_process_rss_mib":build_peak,"audit_seconds":round(audit_seconds,3),
            "audit_peak_process_rss_mib":rss_mib(),"bytes":output.stat().st_size,
            "formula_count":report["stats"]["formulas"],"expected":expected,"cached":actual,
            "sha256":report["sha256"],"structure":"PASS","cache_arithmetic":"PASS",
            "excel_recalculation":"NOT RUN","excel_interactions":"NOT RUN"}

def run(output,sizes=SIZES):
    output=Path(output);output.mkdir(parents=True,exist_ok=True)
    result={"environment":{"platform":platform.platform(),"python":sys.version.split()[0],
                           "xlsxwriter":xlsxwriter.__version__,"logical_cpus":os.cpu_count()},
            "cases":[],"excel_performance":"NOT RUN","universal_sla":None}
    for family in FAMILIES:
        for n in sizes:
            p=output/f"{family}-{n}.xlsx"
            cmd=[sys.executable,str(Path(__file__).resolve()),str(output),"--worker",family,str(n)]
            try:
                proc=subprocess.run(cmd,capture_output=True,text=True,timeout=240,check=True)
                case=json.loads(proc.stdout)
            except (subprocess.SubprocessError,ValueError) as e:
                case={"family":family,"rows":n,"status":"FAIL","error":str(e),
                      "stderr":str(getattr(e,"stderr","") or "")[-2000:]}
            result["cases"].append(case)
            print(json.dumps(case,ensure_ascii=False),flush=True)
    result["status"]="PASS" if all(c.get("structure")=="PASS" for c in result["cases"]) else "FAIL"
    (output/"performance.json").write_text(json.dumps(result,ensure_ascii=False,indent=2),encoding="utf-8")
    return result

if __name__=="__main__":
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument("directory",type=Path)
    p.add_argument("--worker",nargs=2,metavar=("FAMILY","ROWS"))
    a=p.parse_args()
    if a.worker:
        family,n=a.worker;n=int(n)
        print(json.dumps(worker(family,n,a.directory/f"{family}-{n}.xlsx"),ensure_ascii=False))
    else:raise SystemExit(run(a.directory)["status"]!="PASS")
