"""Rehearse a single-cell repair on a disposable, generated Persian P&L."""
import argparse
import hashlib
import json
import re
import xml.etree.ElementTree as ET
from pathlib import Path
from xml.sax.saxutils import escape
from zipfile import ZipFile

from build_pnl_examples import build, request
from qa_batch import inspect

SHEET = "xl/worksheets/sheet1.xml"
CELL = "B17"
CELL_XML = re.compile(rb'<c r="B17"[^>]*><f>[^<]*</f><v>[^<]*</v></c>')
CORRECT = 'IF(\'تنظیمات\'!$J$3,B14-B15-B16,"")'
BROKEN = 'IF(\'تنظیمات\'!$J$3,B14-B15+B16,"")'


def checksum(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def values(path, addresses):
    with ZipFile(path) as book:
        root = ET.fromstring(book.read(SHEET))
    return {
        cell.attrib["r"]: (cell.findtext("{*}f"), float(cell.findtext("{*}v")))
        for cell in root.findall(".//{*}c") if cell.attrib["r"] in addresses
    }


def write_copy(source, destination, old_formula, formula, value):
    """Preserve package parts and bytes outside the known numeric formula cell."""
    with ZipFile(source) as original:
        xml = original.read(SHEET)
        cells = list(CELL_XML.finditer(xml))
        if len(cells) != 1 or values(source, {CELL})[CELL][0] != old_formula:
            raise ValueError("Expected exactly one known synthetic net sales cell")
        cell = cells[0]
        start = cell.group().index(b"<f>")
        edited = (cell.group()[:start] + f"<f>{escape(formula)}</f><v>{value}</v></c>".encode())
        with ZipFile(destination, "x") as copy:
            for part in original.infolist():
                content = (xml[:cell.start()] + edited + xml[cell.end():]
                           if part.filename == SHEET else original.read(part))
                copy.writestr(part, content)


def rehearse(directory):
    directory.mkdir(parents=True)
    original = directory / "finance-original-fa.xlsx"
    fault = directory / "finance-defective-copy-fa.xlsx"
    repaired = directory / "finance-repaired-copy-fa.xlsx"
    build(original, request("fa"), demo=True)
    original_hash = checksum(original)

    raw = request("fa")["demo_rows"]
    gross, returns, discounts = (sum(row[4] for row in raw if row[2:4] == ["actual", account])
                                 for account in ("sales", "returns", "discounts"))
    expected = gross - returns - discounts
    write_copy(original, fault, CORRECT, BROKEN, float(gross - returns + discounts))
    fault_hash = checksum(fault)
    write_copy(fault, repaired, BROKEN, CORRECT, float(expected))

    if values(fault, {CELL})[CELL] != (BROKEN, 1150):
        raise ValueError("The seeded sign defect was not reproduced")
    if values(repaired, {CELL})[CELL] != (CORRECT, expected) or expected != 1050:
        raise ValueError("Repaired formula/cache disagrees with raw transaction reconciliation")
    with ZipFile(original) as baseline, ZipFile(fault) as broken, ZipFile(repaired) as final:
        if baseline.namelist() != final.namelist():
            raise ValueError("Package part inventory changed")
        changed = [part for part in final.namelist() if baseline.read(part) != final.read(part)]
        repaired_parts = [part for part in final.namelist() if broken.read(part) != final.read(part)]
        if changed or repaired_parts != [SHEET]:
            raise ValueError("Repair changed parts beyond the intended formula cell")
    if checksum(original) != original_hash or checksum(fault) != fault_hash:
        raise ValueError("A source copy was modified")
    if inspect(repaired)["status"] != "PASS":
        raise ValueError("Repaired workbook failed the structural audit")
    evidence = {
        "status": "PASS", "scope": "synthetic, targeted OOXML repair and independent arithmetic",
        "cell": "گزارش!B17", "original_sha256": original_hash, "defective_sha256": fault_hash,
        "repaired_sha256": checksum(repaired), "faulty_cached_value": 1150,
        "repaired_cached_value": expected, "repaired_parts": repaired_parts,
        "excel_desktop": "NOT RUN",
        "defective_copy_note": "Only B17 was seeded; its dependent caches were not recalculated.",
    }
    (directory / "repair-evidence.json").write_text(json.dumps(evidence, ensure_ascii=False, indent=2), encoding="utf-8")
    return evidence


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("directory", type=Path, help="New directory for generated disposable fixtures")
    print(json.dumps(rehearse(parser.parse_args().directory), ensure_ascii=False))
