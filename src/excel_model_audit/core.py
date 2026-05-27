from __future__ import annotations

import re
import xml.etree.ElementTree as ET
import zipfile
from collections import Counter, defaultdict
from pathlib import Path
from typing import Any

NS = {
    "main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
    "office_rel": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}

VOLATILE_FUNCTIONS = {
    "NOW",
    "TODAY",
    "RAND",
    "RANDBETWEEN",
    "OFFSET",
    "INDIRECT",
    "INFO",
    "CELL",
}

CELL_RE = re.compile(r"([A-Z]+)([0-9]+)")
FUNC_RE = re.compile(r"\b([A-Z][A-Z0-9_.]*)\s*\(")
EXTERNAL_RE = re.compile(r"\[[^\]]+\]|https?://|\\\\")


def audit_workbook(path: Path) -> dict[str, Any]:
    if path.suffix.lower() != ".xlsx":
        raise ValueError("Only .xlsx files are supported")
    if not path.exists():
        raise FileNotFoundError(path)

    with zipfile.ZipFile(path) as workbook:
        shared_strings = _shared_strings(workbook)
        workbook_meta = _workbook_meta(workbook)
        rels = _workbook_relationships(workbook)
        sheets = []
        for sheet in workbook_meta["sheets"]:
            target = rels.get(sheet["relationship_id"])
            if not target:
                continue
            sheet_path = "xl/" + target.lstrip("/")
            sheets.append(_audit_sheet(workbook, sheet_path, sheet, shared_strings))

        external_links = sorted(
            name for name in workbook.namelist() if name.startswith("xl/externalLinks/")
        )

    totals = {
        "sheets": len(sheets),
        "cells": sum(sheet["cell_count"] for sheet in sheets),
        "formulas": sum(sheet["formula_count"] for sheet in sheets),
        "numeric_cells": sum(sheet["numeric_count"] for sheet in sheets),
        "text_cells": sum(sheet["text_count"] for sheet in sheets),
        "error_cells": sum(sheet["error_count"] for sheet in sheets),
        "hardcoded_numeric_candidates": sum(len(sheet["hardcoded_numeric_candidates"]) for sheet in sheets),
        "volatile_formula_count": sum(len(sheet["volatile_formulas"]) for sheet in sheets),
        "external_reference_count": sum(len(sheet["external_references"]) for sheet in sheets) + len(external_links),
    }

    return {
        "workbook": str(path),
        "totals": totals,
        "external_link_parts": external_links,
        "sheets": sheets,
        "risk_level": _risk_level(totals),
        "cleanup_plan": _cleanup_plan(totals),
    }


def render_markdown(audit: dict[str, Any]) -> str:
    totals = audit["totals"]
    lines = [
        f"# Excel Model Audit: {Path(audit['workbook']).name}",
        "",
        f"Risk level: **{audit['risk_level']}**",
        "",
        "## Workbook Summary",
        "",
        "| Metric | Count |",
        "| --- | ---: |",
        f"| Sheets | {totals['sheets']} |",
        f"| Cells inspected | {totals['cells']} |",
        f"| Formulas | {totals['formulas']} |",
        f"| Numeric cells | {totals['numeric_cells']} |",
        f"| Text cells | {totals['text_cells']} |",
        f"| Error cells | {totals['error_cells']} |",
        f"| Likely hardcoded numeric inputs | {totals['hardcoded_numeric_candidates']} |",
        f"| Volatile formulas | {totals['volatile_formula_count']} |",
        f"| External references | {totals['external_reference_count']} |",
        "",
        "## Sheet Findings",
        "",
    ]

    for sheet in audit["sheets"]:
        lines.extend(
            [
                f"### {sheet['name']}",
                "",
                f"- Used range: `{sheet['used_range']}`",
                f"- Cells: {sheet['cell_count']}; formulas: {sheet['formula_count']}; numeric: {sheet['numeric_count']}; text: {sheet['text_count']}; errors: {sheet['error_count']}",
            ],
        )
        if sheet["top_formula_functions"]:
            top = ", ".join(f"{name} ({count})" for name, count in sheet["top_formula_functions"])
            lines.append(f"- Top formula functions: {top}")
        if sheet["volatile_formulas"]:
            cells = ", ".join(item["cell"] for item in sheet["volatile_formulas"][:8])
            lines.append(f"- Volatile formulas to review: {cells}")
        if sheet["external_references"]:
            cells = ", ".join(item["cell"] for item in sheet["external_references"][:8])
            lines.append(f"- External references to check: {cells}")
        if sheet["hardcoded_numeric_candidates"]:
            cells = ", ".join(item["cell"] for item in sheet["hardcoded_numeric_candidates"][:12])
            lines.append(f"- Likely hardcoded inputs: {cells}")
        if sheet["error_cells_sample"]:
            cells = ", ".join(item["cell"] for item in sheet["error_cells_sample"])
            lines.append(f"- Error cells sampled: {cells}")
        lines.append("")

    lines.extend(["## Cleanup Plan", ""])
    lines.extend(f"{index}. {step}" for index, step in enumerate(audit["cleanup_plan"], start=1))
    lines.append("")
    return "\n".join(lines)


def _shared_strings(workbook: zipfile.ZipFile) -> list[str]:
    if "xl/sharedStrings.xml" not in workbook.namelist():
        return []
    root = ET.fromstring(workbook.read("xl/sharedStrings.xml"))
    strings = []
    for item in root.findall("main:si", NS):
        strings.append("".join(text.text or "" for text in item.findall(".//main:t", NS)))
    return strings


def _workbook_meta(workbook: zipfile.ZipFile) -> dict[str, Any]:
    root = ET.fromstring(workbook.read("xl/workbook.xml"))
    sheets = []
    for sheet in root.findall("main:sheets/main:sheet", NS):
        sheets.append(
            {
                "name": sheet.attrib["name"],
                "sheet_id": sheet.attrib.get("sheetId"),
                "relationship_id": sheet.attrib.get(f"{{{NS['office_rel']}}}id"),
                "state": sheet.attrib.get("state", "visible"),
            },
        )
    return {"sheets": sheets}


def _workbook_relationships(workbook: zipfile.ZipFile) -> dict[str, str]:
    root = ET.fromstring(workbook.read("xl/_rels/workbook.xml.rels"))
    rels = {}
    for rel in root.findall("rel:Relationship", NS):
        rels[rel.attrib["Id"]] = rel.attrib["Target"]
    return rels


def _audit_sheet(
    workbook: zipfile.ZipFile,
    sheet_path: str,
    sheet_meta: dict[str, str],
    shared_strings: list[str],
) -> dict[str, Any]:
    root = ET.fromstring(workbook.read(sheet_path))
    dimension = root.find("main:dimension", NS)
    used_range = dimension.attrib.get("ref", "-") if dimension is not None else "-"
    counters = Counter()
    formula_functions: Counter[str] = Counter()
    formula_patterns: Counter[str] = Counter()
    hardcoded = []
    volatile = []
    external = []
    errors = []
    numeric_by_row: dict[int, list[str]] = defaultdict(list)

    for cell in root.findall(".//main:c", NS):
        ref = cell.attrib.get("r", "")
        cell_type = cell.attrib.get("t", "")
        formula_node = cell.find("main:f", NS)
        value_node = cell.find("main:v", NS)
        value = value_node.text if value_node is not None else ""
        counters["cells"] += 1

        if formula_node is not None:
            formula = formula_node.text or ""
            counters["formulas"] += 1
            for function in FUNC_RE.findall(formula.upper()):
                formula_functions[function] += 1
                if function in VOLATILE_FUNCTIONS:
                    volatile.append({"cell": ref, "formula": formula, "function": function})
            if EXTERNAL_RE.search(formula):
                external.append({"cell": ref, "formula": formula})
            formula_patterns[_formula_pattern(formula)] += 1
        elif cell_type == "s":
            counters["text"] += 1
        elif cell_type == "e":
            counters["errors"] += 1
            errors.append({"cell": ref, "value": value})
        elif _is_number(value):
            counters["numeric"] += 1
            row = _row_number(ref)
            numeric_by_row[row].append(ref)
        elif value or cell_type in {"str", "inlineStr"}:
            counters["text"] += 1

    for row, refs in numeric_by_row.items():
        if len(refs) <= 8:
            for ref in refs:
                hardcoded.append({"cell": ref, "reason": "numeric value without formula"})

    return {
        "name": sheet_meta["name"],
        "state": sheet_meta.get("state", "visible"),
        "used_range": used_range,
        "cell_count": counters["cells"],
        "formula_count": counters["formulas"],
        "numeric_count": counters["numeric"],
        "text_count": counters["text"],
        "error_count": counters["errors"],
        "top_formula_functions": formula_functions.most_common(8),
        "formula_patterns": formula_patterns.most_common(10),
        "hardcoded_numeric_candidates": hardcoded[:50],
        "volatile_formulas": volatile[:50],
        "external_references": external[:50],
        "error_cells_sample": errors[:20],
    }


def _formula_pattern(formula: str) -> str:
    return CELL_RE.sub("CELL", formula.upper())


def _row_number(ref: str) -> int:
    match = CELL_RE.match(ref)
    return int(match.group(2)) if match else 0


def _is_number(value: str | None) -> bool:
    if value is None or value == "":
        return False
    try:
        float(value)
    except ValueError:
        return False
    return True


def _risk_level(totals: dict[str, int]) -> str:
    score = 0
    if totals["external_reference_count"]:
        score += 2
    if totals["volatile_formula_count"]:
        score += 2
    if totals["error_cells"]:
        score += 2
    if totals["hardcoded_numeric_candidates"] > 20:
        score += 1
    if totals["formulas"] > 100:
        score += 1
    if score >= 5:
        return "high"
    if score >= 2:
        return "medium"
    return "low"


def _cleanup_plan(totals: dict[str, int]) -> list[str]:
    steps = [
        "Confirm workbook purpose, owner, and expected outputs before changing formulas.",
        "Map sheets into inputs, calculations, outputs, and support tabs.",
    ]
    if totals["external_reference_count"]:
        steps.append("Resolve or document external links before handoff so the model is reproducible.")
    if totals["volatile_formula_count"]:
        steps.append("Review volatile formulas because they can slow recalculation and produce changing outputs.")
    if totals["error_cells"]:
        steps.append("Trace sampled error cells back to source formulas and inputs.")
    if totals["hardcoded_numeric_candidates"]:
        steps.append("Label hardcoded numeric inputs and separate them from calculation areas.")
    steps.extend(
        [
            "Add a short change log and assumptions tab.",
            "Create a cleaned copy, then automate only the repeatable import, refresh, and export steps.",
        ],
    )
    return steps
