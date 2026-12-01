"""Build the public static website from reviewed repository sources only."""
import argparse
import csv
import json
import shutil
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SITE_URL = "https://vahabnejati-sudo.github.io/excel-ai-skills/"
REQUIRED = {
    "id", "department", "department_en", "department_fa", "title_en",
    "title_fa", "unit", "aggregation", "direction", "numerator_en",
    "numerator_fa", "denominator_en", "denominator_fa", "source_system",
    "framework_id", "owner_role_en", "owner_role_fa", "factor",
}

def build(destination):
    destination = Path(destination).resolve()
    if destination.exists():
        raise ValueError("Choose a new output directory; existing files are never overwritten.")
    with (ROOT / "assets/enterprise-kpis.csv").open(encoding="utf-8-sig", newline="") as file:
        reader = csv.DictReader(file, strict=True)
        if not REQUIRED.issubset(reader.fieldnames or []):
            raise ValueError("KPI catalogue schema mismatch")
        rows = list(reader)
    if not rows or any(None in row or any(row.get(key) is None for key in REQUIRED) for row in rows):
        raise ValueError("Empty or malformed KPI catalogue")
    ids = [row["id"] for row in rows]
    if any(not ident.strip() for ident in ids) or len(ids) != len(set(ids)):
        raise ValueError("Empty or duplicate KPI identifier")
    departments = {row["department"] for row in rows}
    if len(rows) != 158 or len(departments) != 20:
        raise ValueError("Catalogue counts changed; review versioned site and release metadata.")
    destination.mkdir(parents=True)
    (destination / "data").mkdir()
    (destination / "images").mkdir()
    for filename in ("index.html", "app.js"):
        shutil.copyfile(ROOT / "docs" / filename, destination / filename)
    shutil.copyfile(ROOT / "assets/branding/dashboard-preview.svg", destination / "images/dashboard-preview.svg")
    (destination / "data/kpis.json").write_text(
        json.dumps(rows, ensure_ascii=False, separators=(",", ":")), encoding="utf-8"
    )
    (destination / ".nojekyll").touch()
    (destination / "sitemap.xml").write_text(
        '<?xml version="1.0" encoding="UTF-8"?>\n'
        '<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">'
        f'<url><loc>{SITE_URL}</loc></url></urlset>\n', encoding="utf-8"
    )
    # A project-path robots.txt is informational; crawler rules normally live at origin root.
    (destination / "robots.txt").write_text(
        f"User-agent: *\nAllow: /\nSitemap: {SITE_URL}sitemap.xml\n", encoding="utf-8"
    )
    assert json.loads((destination / "data/kpis.json").read_text(encoding="utf-8")) == rows
    print(f"Built {len(rows)} KPI definitions across {len(departments)} departments at {destination}")

if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("destination", help="New output directory")
    build(parser.parse_args().destination)
