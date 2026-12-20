"""P08-A independent OOXML review of generated fixtures, not Excel execution.

Only run on the generated synthetic/blank fixture directories. Do not upload
reports containing private workbook paths or data to public CI.
"""
import argparse,json,posixpath,re,hashlib
from collections import Counter
from pathlib import Path
from zipfile import ZipFile
import xml.etree.ElementTree as ET
from audit_xlsx import scan,stream_worksheet
from xlsxwriter.utility import xl_cell_to_rowcol,xl_range

M="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
R="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
P="http://schemas.openxmlformats.org/package/2006/relationships"
C="http://schemas.openxmlformats.org/drawingml/2006/chart"
def tag(ns,name):return "{"+ns+"}"+name
def area(ref):
    parts=ref.split(":")
    if len(parts) not in (1,2) or not all(re.fullmatch(r"[A-Z]{1,3}[1-9][0-9]*",p) for p in parts):raise ValueError("Not an A1 rectangle")
    a,b=xl_cell_to_rowcol(parts[0]),xl_cell_to_rowcol(parts[-1])
    if not(0<=a[0]<=b[0]<1048576 and 0<=a[1]<=b[1]<16384):raise ValueError("Invalid grid bounds")
    return (*a,*b)
def target(part,path):
    return posixpath.normpath(path.lstrip("/") if path.startswith("/") else posixpath.join(posixpath.dirname(part),path))
def rels(z,part):
    folder,base=posixpath.split(part);name=posixpath.join(folder,"_rels",base+".rels")
    if name not in z.namelist():return {}
    return {x.get("Id"):x for x in ET.fromstring(z.read(name))}
def inspect(path):
    findings=scan(path)
    errors=[f for f in findings if f["severity"]=="error"]
    warnings=Counter(f["code"] for f in findings if f["severity"]!="error")
    stats=Counter()
    def issue(code,loc):errors.append({"severity":"error","code":code,"location":loc})
    def warn(code):warnings[code]+=1
    # Stop before parsing again if the existing safety scanner found unsafe XML.
    if errors:return {"file":str(path),"status":"FAIL","errors":errors,"warnings":dict(warnings),"stats":dict(stats)}
    with ZipFile(path) as z:
        names=set(z.namelist())
        if any(n.startswith(("xl/externalLinks/","xl/connections","xl/queryTables/","xl/embeddings/")) or n.lower().endswith("vbaproject.bin") for n in names):issue("UNEXPECTED_DEPENDENCY",str(path))
        for name in sorted(n for n in names if n.endswith(".rels")):
            for rel in ET.fromstring(z.read(name)):
                if rel.get("TargetMode")=="External":issue("EXTERNAL_RELATIONSHIP",name)
        book=ET.fromstring(z.read("xl/workbook.xml"));br=rels(z,"xl/workbook.xml")
        sheets={s.get("name"):s for s in book.findall(".//"+tag(M,"sheet"))}
        if len({n.casefold() for n in sheets})!=len(sheets):issue("DUPLICATE_SHEET","xl/workbook.xml")
        stats["sheets"]=len(sheets)
        calc=book.find(tag(M,"calcPr"))
        if calc is not None and calc.get("calcMode")=="manual":issue("MANUAL_CALCULATION","xl/workbook.xml")
        for label,s in sheets.items():
            rel=br.get(s.get(tag(R,"id")))
            if rel is None:issue("MISSING_SHEET_REL",label);continue
            part=target("xl/workbook.xml",rel.get("Target",""))
            if part not in names:issue("MISSING_SHEET_PART",label);continue
            sr=rels(z,part)
            seen_cells=set();formula_cells=set()
            def visit(c):
                addr=c.get("r")
                if not addr:
                    issue("MISSING_CELL_ADDRESS",label);return
                if addr in seen_cells:
                    issue("DUPLICATE_CELL_ADDRESS",label+"!"+addr);return
                seen_cells.add(addr)
                f=c.find(tag(M,"f"));v=c.find(tag(M,"v"))
                if f is None:return
                formula_cells.add(addr)
                stats["formulas"]+=1
                if len(f.text or "")>8192:issue("FORMULA_LENGTH",label+"!"+addr)
                if c.get("t")=="e" and v is not None and v.text=="#N/A":
                    stats["na_cache"]+=1
                    if "NA()" not in (f.text or "").upper():warn("NA_REQUIRES_REVIEW")
                if v is not None and v.text is None:stats["empty_value_cache"]+=1
                elif v is None:warn("MISSING_FORMULA_CACHE")
            with z.open(part) as source:
                root=stream_worksheet(source,visit)
            stats["cells"]+=len(seen_cells)
            seen_cells.clear()
            # Compare calculated-column metadata to actual formula presence.
            for tp in root.findall(".//"+tag(M,"tablePart")):
                rel=sr.get(tp.get(tag(R,"id")))
                if rel is None:issue("MISSING_TABLE_REL",label);continue
                tablepart=target(part,rel.get("Target",""))
                if tablepart not in names:issue("MISSING_TABLE_PART",label);continue
                tbl=ET.fromstring(z.read(tablepart));stats["tables"]+=1
                try:r0,c0,r1,c1=area(tbl.get("ref",""))
                except ValueError:issue("BAD_TABLE_RANGE",tablepart);continue
                cols=tbl.findall(".//"+tag(M,"tableColumn"))
                if len(cols)!=c1-c0+1:issue("TABLE_WIDTH",tablepart)
                af=tbl.find(tag(M,"autoFilter"))
                if af is None:warn("TABLE_WITHOUT_FILTER")
                elif not tbl.get("totalsRowCount") or tbl.get("totalsRowCount")=="0":
                    if af.get("ref")!=tbl.get("ref"):issue("TABLE_FILTER_RANGE",tablepart)
                headers=int(tbl.get("headerRowCount","1"));totals=int(tbl.get("totalsRowCount","0"))
                for j,c in enumerate(cols):
                    f=c.find(tag(M,"calculatedColumnFormula"))
                    if f is None:continue
                    stats["calculated_columns"]+=1
                    if not f.text:issue("EMPTY_CALCULATED_FORMULA",tablepart)
                    # Large legacy tables are bounded by audit_xlsx safety limit.
                    for row in range(r0+headers,r1+1-totals):
                        addr=xl_range(row,c0+j,row,c0+j)
                        if addr not in formula_cells:issue("MISSING_TABLE_FORMULA",label+"!"+addr)
            for m in root.findall(".//"+tag(M,"mergeCell")):
                try:area(m.get("ref",""))
                except ValueError:issue("BAD_MERGE_RANGE",label)
        for name in sorted(n for n in names if re.fullmatch(r"xl/charts/chart[0-9]+\.xml",n)):
            stats["charts"]+=1
            root=ET.fromstring(z.read(name))
            for f in root.findall(".//"+tag(C,"f")):
                ref=f.text or ""
                if "#REF!" in ref.upper():issue("CHART_BROKEN_REF",name)
                if "!" in ref:
                    sheet=ref.rsplit("!",1)[0].lstrip("=")
                    if sheet.startswith("'") and sheet.endswith("'"):sheet=sheet[1:-1].replace("''","'")
                    if sheet not in sheets:issue("CHART_UNKNOWN_SHEET",name)
        stats["bytes"]=Path(path).stat().st_size
    return {"file":str(path),"status":"FAIL" if errors else "PASS","errors":errors,"warnings":dict(warnings),"stats":dict(stats),"sha256":hashlib.sha256(Path(path).read_bytes()).hexdigest()}

def batch(directories, expected=None):
    reports=[];missing=[];inventory=Counter()
    for root in directories:
        p=Path(root);files=sorted(p.glob("*.xlsx"))
        if not files:missing.append(str(p))
        for f in files:
            inventory[f"{p.name}/{f.name}"]+=1
            reports.append(inspect(f))
    structure="FAIL" if missing or any(r["status"]=="FAIL" for r in reports) else "PASS"
    completeness={"status":"NOT RUN"}
    if expected is not None:
        wanted=set(expected)
        absent=sorted(wanted-inventory.keys())
        unexpected=sorted(inventory.keys()-wanted)
        duplicates=sorted(name for name,count in inventory.items() if count>1)
        completeness={"status":"FAIL" if absent or unexpected or duplicates else "PASS",
                      "expected":len(wanted),"found":len(inventory),"missing":absent,
                      "unexpected":unexpected,"duplicates":duplicates}
    return {"status":"FAIL" if "FAIL" in (structure,completeness["status"]) else "PASS",
            "files":len(reports),"missing_directories":missing,"inventory":completeness,
            "gates":{"package_structure":structure,
                     "excel_recalculation":"NOT RUN","excel_append_edit_delete":"NOT RUN","visual_print_mobile":"NOT RUN","release":"NOT RUN"},
            "reports":reports}

if __name__=="__main__":
    p=argparse.ArgumentParser(description=__doc__);p.add_argument("directories",nargs="+",type=Path);p.add_argument("--output",type=Path,required=True)
    p.add_argument("--manifest",type=Path,help="Expected directory/file.xlsx paths, one per line")
    a=p.parse_args()
    expected=None
    if a.manifest:
        expected=a.manifest.read_text(encoding="utf-8").splitlines()
        if (not expected or len(set(expected))!=len(expected)
                or any(not re.fullmatch(r"[\w-]+/[\w-]+\.xlsx",name) for name in expected)):
            p.error("Manifest must contain unique directory/file.xlsx paths")
    r=batch(a.directories,expected)
    a.output.write_text(json.dumps(r,ensure_ascii=False,indent=2),encoding="utf-8")
    print(json.dumps({k:v for k,v in r.items() if k!="reports"},ensure_ascii=False))
    for f in r["reports"]:
        if f["errors"]:print(f["file"],f["errors"][:10])
    raise SystemExit(r["status"]!="PASS")
