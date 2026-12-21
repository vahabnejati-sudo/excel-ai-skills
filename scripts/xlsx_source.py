"""Read an explicitly selected rectangle from a native XLSX for source preflight."""
import io
import posixpath
import re
import xml.etree.ElementTree as ET
from decimal import Decimal, InvalidOperation
from zipfile import ZipFile

from audit_xlsx import MAX_BYTES, MAX_MEMBERS, NS, has_dtd_or_entity, stream_worksheet

REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
CELL = re.compile(r"([A-Z]{1,3})([1-9][0-9]{0,6})")
MAX_SELECTED_CELLS = 250_000


def coordinate(address):
    match = CELL.fullmatch(address or "")
    if not match:
        raise ValueError(f"Expected an A1 cell address: {address!r}")
    column = 0
    for letter in match[1]:
        column = column * 26 + ord(letter) - ord("A") + 1
    row = int(match[2])
    if column > 16384 or row > 1048576:
        raise ValueError(f"Cell outside the Excel grid: {address}")
    return row, column


def rectangle(address):
    ends = address.split(":")
    if len(ends) not in (1, 2):
        raise ValueError("Declare one rectangular A1 range")
    top, left = coordinate(ends[0])
    bottom, right = coordinate(ends[-1])
    if bottom < top or right < left:
        raise ValueError("Range endpoints must run top-left to bottom-right")
    return top, left, bottom, right


def xml_bytes(book, name):
    try:
        raw = book.read(name)
    except KeyError as exc:
        raise ValueError(f"Missing XLSX part: {name}") from exc
    if has_dtd_or_entity(raw):
        raise ValueError(f"DTD/entity declaration in XLSX part: {name}")
    return raw


def relationship_part(relationship, kind):
    if (relationship is None or relationship.get("Type") != f"{REL}/{kind}"
            or relationship.get("TargetMode", "Internal") != "Internal"):
        raise ValueError(f"Expected an internal {kind} relationship")
    target = relationship.get("Target", "")
    if not target or any(char in target for char in "%?#:\\"):
        raise ValueError(f"Unsupported {kind} part path")
    path = posixpath.normpath(target[1:] if target.startswith("/") else f"xl/{target}")
    if not path.startswith("xl/") or not path.endswith(".xml"):
        raise ValueError(f"Unsupported {kind} part path")
    return path


def rich_text(node):
    if node is None:
        return ""
    # Phonetic annotations are separate from the displayed source text.
    return "".join(child.text or "" for child in node.findall("m:t", NS)
                   + node.findall("m:r/m:t", NS))


def read_cell(cell, strings):
    kind = cell.get("t", "n")
    stored = cell.findtext("m:v", None, NS)
    formula = cell.find("m:f", NS)
    info = {"address": cell.get("r"), "type": kind, "stored": stored}
    if "s" in cell.attrib:
        info["style_index"] = cell.get("s")
    if formula is not None:
        info.update(formula=formula.text, formula_attributes=formula.attrib, issue="SOURCE_FORMULA")
        return None, info
    if kind == "s":
        if stored is None or not re.fullmatch(r"[0-9]+", stored) or int(stored) >= len(strings):
            raise ValueError(f"Invalid shared string index at {info['address']}")
        return strings[int(stored)], info
    if kind == "inlineStr":
        return rich_text(cell.find("m:is", NS)), info
    if kind == "str":
        return stored, info
    if kind == "n":
        if stored in (None, ""):
            return None, info
        try:
            numeric = Decimal(stored)
            if numeric.is_finite():
                return numeric, info
        except InvalidOperation:
            pass
    if kind == "b" and stored in ("0", "1"):
        return stored == "1", info
    if kind == "d":
        return stored, info
    info["issue"] = "SOURCE_ERROR" if kind == "e" else "SOURCE_CELL_TYPE"
    return None, info


def read_xlsx(path, sheet, selection):
    """Return profile inputs and provenance without calculating or saving Excel."""
    top, left, bottom, right = rectangle(selection)
    if (bottom - top + 1) * (right - left + 1) > MAX_SELECTED_CELLS:
        raise ValueError(f"Select at most {MAX_SELECTED_CELLS:,} source cells per preflight")
    with ZipFile(path) as book:
        members = book.infolist()
        if (len(members) > MAX_MEMBERS or sum(part.file_size for part in members) > MAX_BYTES
                or len({part.filename for part in members}) != len(members)):
            raise ValueError("XLSX exceeds package limits or contains duplicate parts")
        workbook = ET.fromstring(xml_bytes(book, "xl/workbook.xml"))
        sheets = [item for item in workbook.findall("m:sheets/m:sheet", NS)
                  if item.get("name") == sheet]
        if len(sheets) != 1:
            raise ValueError(f"No unique worksheet named {sheet!r}")
        relationships = ET.fromstring(xml_bytes(book, "xl/_rels/workbook.xml.rels"))
        links = relationships.findall(f"{{{PKG}}}Relationship")
        by_id = {link.get("Id"): link for link in links}
        if len(by_id) != len(links) or None in by_id:
            raise ValueError("Invalid workbook relationship IDs")
        part = relationship_part(by_id.get(sheets[0].get(f"{{{REL}}}id")), "worksheet")
        shared = [link for link in links if link.get("Type") == f"{REL}/sharedStrings"]
        if len(shared) > 1:
            raise ValueError("Duplicate shared string relationships")
        strings = []
        if shared:
            shared_part = relationship_part(shared[0], "sharedStrings")
            strings = [rich_text(node) for node in ET.fromstring(xml_bytes(book, shared_part)).findall("m:si", NS)]
        selected = {}

        def intersects(address):
            r0, c0, r1, c1 = rectangle(address)
            return r0 <= bottom and r1 >= top and c0 <= right and c1 >= left

        def visit(cell):
            row, column = coordinate(cell.get("r"))
            formula = cell.find("m:f", NS)
            if formula is not None and formula.get("t") in ("array", "dataTable"):
                extent = formula.get("ref", cell.get("r"))
                if intersects(extent):
                    raise ValueError(f"Selection intersects an array or data-table formula: {extent}")
            if top <= row <= bottom and left <= column <= right:
                key = row, column
                if key in selected:
                    raise ValueError(f"Repeated source cell: {cell.get('r')}")
                selected[key] = read_cell(cell, strings)

        root = stream_worksheet(io.BytesIO(xml_bytes(book, part)), visit)
        if root.tag != f"{{{NS['m']}}}worksheet":
            raise ValueError("Expected a native worksheet")
        for merge in root.findall("m:mergeCells/m:mergeCell", NS):
            if intersects(merge.get("ref", "")):
                raise ValueError(f"Selection intersects merged cells: {merge.get('ref')}")
        headers = [selected.get((top, col), (None, {}))[0] for col in range(left, right + 1)]
        if any(not isinstance(value, str) or not value.strip() for value in headers) or len(set(headers)) != len(headers):
            raise ValueError("First selected row must contain unique, nonblank text headers")
        records = []
        for row in range(top + 1, bottom + 1):
            cells = [selected.get((row, col), (None, {})) for col in range(left, right + 1)]
            records.append({"record": row, "values": [value for value, _ in cells],
                            "cells": {index: info for index, (_, info) in enumerate(cells) if info}})
        properties = workbook.find("m:workbookPr", NS)
        date1904 = properties is not None and properties.get("date1904") in ("1", "true")
        return headers, records, {"format": "xlsx", "sheet": sheet, "range": selection,
                                  "date_system": "1904" if date1904 else "1900"}
