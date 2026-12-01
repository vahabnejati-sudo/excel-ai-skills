"""Package exactly the reviewed CI workbook groups; no real company data included."""
import argparse,hashlib,struct,subprocess,zipfile
from pathlib import Path
from audit_xlsx import scan

GROUPS={
    "enterprise":("enterprise-fa.xlsx","enterprise-en.xlsx","enterprise-bilingual.xlsx"),
    "production":("production-fa.xlsx","production-en.xlsx","production-bilingual.xlsx"),
    "planning":("planning-fa.xlsx","planning-en.xlsx","planning-bilingual.xlsx"),
    "quality":("quality-fa.xlsx","quality-en.xlsx","quality-bilingual.xlsx"),
    "finance":("pnl-fa.xlsx","pnl-en.xlsx","pnl-bilingual.xlsx","cost-fa.xlsx","cost-en.xlsx","cost-bilingual.xlsx"),
}
VERSION="v2.0.0"
ROOT=Path(__file__).resolve().parents[1]
def package(inputs,output,png,commit):
    inputs,output,png=map(Path,(inputs,output,png))
    if output.exists() and any(output.iterdir()):raise ValueError("output directory must be empty")
    output.mkdir(parents=True,exist_ok=True)
    data=png.read_bytes()
    if len(data)<24 or len(data)>=1_000_000 or data[:8]!=b"\x89PNG\r\n\x1a\n" or data[12:16]!=b"IHDR" or struct.unpack(">II",data[16:24])!=(1280,640):
        raise ValueError("social preview must be a 1280x640 PNG under 1 MB")
    (output/"social-preview-1280x640.png").write_bytes(data)
    allfiles=[]
    for group,names in GROUPS.items():
        source=inputs/f"blank-{group}-workbooks"
        if not source.is_dir() or {p.name for p in source.iterdir() if p.is_file()}!=set(names):
            raise ValueError(f"unexpected workbook names in {source}")
        with zipfile.ZipFile(output/f"{group}-workbooks.zip","w",zipfile.ZIP_DEFLATED) as z:
            for name in names:
                file=source/name
                if any(x["severity"]=="error" for x in scan(file)):
                    raise ValueError(f"invalid workbook: {file}")
                with zipfile.ZipFile(file) as book:
                    if book.testzip() is not None or "xl/workbook.xml" not in book.namelist():raise ValueError(f"invalid XLSX {file}")
                z.write(file,name)
                allfiles.append((group,file))
    with zipfile.ZipFile(output/f"excel-ai-skills-templates-{VERSION}.zip","w",zipfile.ZIP_DEFLATED) as z:
        for group,file in allfiles:z.write(file,f"{group}/{file.name}")
    package=output/f"excel-ai-skills-{VERSION}.zip"
    subprocess.run(["git","archive","--format=zip","--prefix=excel-professional-master/","-o",str(package.resolve()),commit],cwd=ROOT,check=True)
    with zipfile.ZipFile(package) as z:
        if z.testzip() is not None or not {"excel-professional-master/SKILL.md","excel-professional-master/README.md","excel-professional-master/assets/enterprise-kpis.csv"}.issubset(z.namelist()):
            raise ValueError("skill bundle incomplete")
    files=sorted(p for p in output.iterdir() if p.is_file())
    (output/"SHA256SUMS.txt").write_text("".join(f"{hashlib.sha256(p.read_bytes()).hexdigest()}  {p.name}\n" for p in files),encoding="ascii")
    print(f"Packaged {len(allfiles)} validated blank workbooks and {len(files)+1} release assets.")
if __name__=="__main__":
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument("inputs");p.add_argument("output");p.add_argument("png");p.add_argument("commit")
    a=p.parse_args();package(a.inputs,a.output,a.png,a.commit)
