"""Read-only repository checks; complements tests, not a formal security audit."""
import ast,csv,json,re,sys
from pathlib import Path
ROOT=Path(__file__).resolve().parents[1]
def inspect(root=ROOT):
    errors=[]; counts={}
    def fail(path,msg):errors.append(f"{path.relative_to(root)}: {msg}")
    for folder,ext in [("scripts","*.py"),("tests","*.py")]:
        paths=list((root/folder).glob(ext));counts[folder]=len(paths)
        for p in paths:
            try:ast.parse(p.read_text(encoding="utf-8"),filename=str(p))
            except (SyntaxError,UnicodeError) as e:fail(p,str(e))
    paths=list(root.glob("*.md"))+list((root/"references").glob("*.md"))
    counts["markdown"]=len(paths)
    for p in paths:
        text=p.read_text(encoding="utf-8")
        for target in re.findall(r"\]\(([^)\s]+)\)",text):
            if "://" in target or target.startswith(("#","mailto:")):continue
            rel=target.split("#")[0]
            if rel and not (p.parent/rel).exists():fail(p,"missing local link "+rel)
    assets=list((root/"assets").glob("*.csv"));counts["csv"]=len(assets)
    for p in assets:
        with p.open(encoding="utf-8-sig",newline="") as f:
            rows=list(csv.reader(f,strict=True))
        if not rows or not all(rows[0]) or len(set(rows[0]))!=len(rows[0]):fail(p,"invalid header");continue
        ids=set()
        for row in rows[1:]:
            if len(row)!=len(rows[0]):fail(p,"inconsistent CSV field count");continue
            if rows[0][0]=="id":
                if not row[0] or row[0] in ids:fail(p,"empty/duplicate KPI ID")
                ids.add(row[0])
    required=["LICENSE","README.md","README.fa.md","SKILL.md","requirements.txt",".github/workflows/test.yml"]
    for rel in required:
        if not (root/rel).is_file():fail(root/rel,"required file missing")
    if (root/"SKILL.md").is_file():
        s=(root/"SKILL.md").read_text(encoding="utf-8")
        if not s.startswith("---\nname: excel-professional-master\ndescription: "):fail(root/"SKILL.md","invalid skill header")
        for rel in re.findall(r"(?:scripts|references|assets)/[A-Za-z0-9_.-]+\.(?:py|md|mjs|csv|json)",s):
            if not (root/rel).is_file():fail(root/"SKILL.md","missing referenced file "+rel)
    return {"counts":counts,"errors":errors,"status":"FAIL" if errors else "PASS","limitations":"No Excel engine recalculation, rendering, external link verification, security certification or regulatory certification."}
if __name__=="__main__":
    r=inspect();print(json.dumps(r,ensure_ascii=False,indent=2));sys.exit(bool(r["errors"]))
