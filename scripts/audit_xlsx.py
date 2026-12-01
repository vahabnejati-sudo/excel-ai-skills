"""Read-only OOXML diagnostic; does not evaluate formulas or assert compliance."""
import argparse
import json
import re
import sys
from pathlib import Path
from zipfile import ZipFile, BadZipFile
import xml.etree.ElementTree as ET

NS = {'m': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
MAX_BYTES = 128 * 1024 * 1024
MAX_MEMBERS = 20000


def scan(path):
    findings = []
    def add(severity, code, location, message):
        findings.append(dict(severity=severity, code=code, location=location, message=message))
    try:
        with ZipFile(path) as z:
            infos = z.infolist()
            names = z.namelist()
            if len(infos)>MAX_MEMBERS or sum(i.file_size for i in infos)>MAX_BYTES:
                add('error','PACKAGE_LIMIT',str(path),'Package exceeds scanner safety limit; use an approved large-file workflow.')
                return findings
            if len(names)!=len(set(names)):
                add('error','DUPLICATE_MEMBER',str(path),'Duplicate archive member')
            for required in ('[Content_Types].xml','_rels/.rels','xl/workbook.xml'):
                if required not in names:
                    add('error','MISSING_PART',required,'Required package part missing')
            seen_tables=set()
            sheets=0
            for name in names:
                if name.startswith('xl/externalLinks/') and name.endswith('.xml'):
                    add('warning','EXTERNAL_LINK',name,'Review external dependency')
                if name.lower().endswith('vbaproject.bin'):
                    add('warning','MACRO',name,'Review macro provenance and authorization')
                if not name.endswith(('.xml','.rels')):
                    continue
                try:
                    raw=z.read(name)
                    if re.search(br'<!\s*(DOCTYPE|ENTITY)\b', raw.replace(b'\x00',b''), re.I):
                        add('error','XML_DECLARATION',name,'DTD/entity declaration rejected')
                        continue
                    root=ET.fromstring(raw)
                except (ET.ParseError, RuntimeError, BadZipFile, OSError) as e:
                    add('error','BAD_XML',name,str(e)); continue
                if re.fullmatch(r'xl/worksheets/[^/]+\.xml',name):
                    sheets+=1
                    for c in root.findall('.//m:sheetData/m:row/m:c',NS):
                        loc=f'{name}:{c.get("r", "?")}'
                        f=c.find('m:f',NS); v=c.find('m:v',NS)
                        if f is not None and '#REF!' in (f.text or '').upper():
                            add('error','FORMULA_REF',loc,'Formula contains #REF!; inspect whether it is intentional text')
                        if c.get('t')=='e':
                            val=v.text if v is not None else '(missing)'
                            add('warning' if val=='#N/A' else 'error','CACHED_ERROR',loc,str(val))
                        elif f is not None and (v is None or v.text is None):
                            add('warning','UNCACHED_FORMULA',loc,'Recalculate in target Excel engine')
                if re.fullmatch(r'xl/tables/[^/]+\.xml',name):
                    tbl=root.get('displayName') or root.get('name') or ''
                    if not tbl or tbl.casefold() in seen_tables:
                        add('error','DUPLICATE_TABLE',name,'Missing or duplicate table name')
                    seen_tables.add(tbl.casefold())
                    headers=[(x.get('name') or '').strip().casefold() for x in root.findall('.//m:tableColumn',NS)]
                    if any(not h for h in headers) or len(headers)!=len(set(headers)):
                        add('error','TABLE_HEADERS',name,'Blank or duplicate table column')
                if name=='xl/workbook.xml':
                    for n in root.findall('.//m:definedName',NS):
                        if '#REF!' in (n.text or '').upper():
                            add('error','NAMED_REF',n.get('name','?'),'Defined name contains #REF!')
            if not sheets:
                add('error','NO_WORKSHEETS',str(path),'No standard worksheet parts found')
    except (OSError,BadZipFile,RuntimeError) as e:
        add('error','BAD_PACKAGE',str(path),str(e))
    return findings


def main():
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument('workbook',type=Path)
    args=p.parse_args()
    findings=scan(args.workbook)
    errors=sum(f['severity']=='error' for f in findings)
    print(json.dumps({'file':str(args.workbook),'errors':errors,'warnings':len(findings)-errors,'findings':findings,'limitation':'Structural scan only; no formula recalculation or compliance determination.'},ensure_ascii=False,indent=2))
    return int(errors>0)

if __name__=='__main__':
    sys.exit(main())
