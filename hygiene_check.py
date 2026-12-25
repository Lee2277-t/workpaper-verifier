"""Workbook hygiene checks and SARIF 2.1.0 export for Workpaper Verifier.

Inspired by open-source spreadsheet auditors (e.g. xlaudit): inspects OOXML
zip entries directly to surface external workbook links, hidden/veryHidden
sheets, and volatile formula functions without launching Excel.
"""

from __future__ import annotations

import re
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Any

_VOLATILE_RE = re.compile(
    r"(?<![A-Z0-9_])(NOW|TODAY|RAND|RANDBETWEEN|INDIRECT|OFFSET)\s*\(",
    re.IGNORECASE,
)
_STRING_LIT_RE = re.compile(r'"(?:[^"]|"")*"')
_EXT_REF_RE = re.compile(r"\[\d+\]")


def _strip_ns(tag: str) -> str:
    return tag.rsplit("}", 1)[-1] if "}" in tag else tag


def check_workbook_hygiene(xlsx_path: str | Path, *, max_volatile_samples: int = 20) -> dict[str, Any]:
    """Scan an .xlsx/.xlsm archive for external links, hidden sheets, and volatile formulas."""
    path = Path(xlsx_path)
    external_links: list[str] = []
    hidden_sheets: list[dict[str, str]] = []
    volatile_samples: list[dict[str, str]] = []
    volatile_count = 0
    external_formula_samples: list[dict[str, str]] = []

    with zipfile.ZipFile(path, "r") as zf:
        names = set(zf.namelist())
        external_links = sorted(
            n for n in names if n.startswith("xl/externalLinks/") and n.endswith(".xml")
        )

        # Map worksheet part names -> display names & hidden states.
        sheet_names_by_part: dict[str, str] = {}
        if "xl/workbook.xml" in names and "xl/_rels/workbook.xml.rels" in names:
            rels_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
            rid_to_target: dict[str, str] = {}
            for rel in rels_root:
                if _strip_ns(rel.tag) == "Relationship":
                    rid = rel.attrib.get("Id", "")
                    target = rel.attrib.get("Target", "").lstrip("/")
                    if target and not target.startswith("xl/"):
                        target = f"xl/{target}"
                    if rid and target:
                        rid_to_target[rid] = target

            wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
            for elem in wb_root.iter():
                if _strip_ns(elem.tag) == "sheet":
                    sname = elem.attrib.get("name", "")
                    state = elem.attrib.get("state", "visible")
                    rid = ""
                    for k, v in elem.attrib.items():
                        if k.endswith("}id") or k == "r:id":
                            rid = v
                            break
                    target = rid_to_target.get(rid, "")
                    if target:
                        sheet_names_by_part[target] = sname
                    if state in ("hidden", "veryHidden"):
                        hidden_sheets.append({"sheet": sname, "state": state})

        # Scan worksheet XML formulas directly (fast, zero openpyxl overhead).
        for ws_part in sorted(n for n in names if n.startswith("xl/worksheets/") and n.endswith(".xml")):
            sname = sheet_names_by_part.get(ws_part, ws_part)
            data = zf.read(ws_part)
            if b"<f" not in data:
                continue
            ws_root = ET.fromstring(data)
            for cell in ws_root.iter():
                if _strip_ns(cell.tag) != "c":
                    continue
                coord = cell.attrib.get("r", "")
                for child in cell:
                    if _strip_ns(child.tag) == "f" and child.text:
                        cleaned = _STRING_LIT_RE.sub("", child.text)
                        hit = _VOLATILE_RE.search(cleaned)
                        if hit:
                            volatile_count += 1
                            if len(volatile_samples) < max_volatile_samples:
                                volatile_samples.append({
                                    "sheet": sname,
                                    "cell": coord,
                                    "function": hit.group(1).upper(),
                                })
                        if _EXT_REF_RE.search(cleaned) and len(external_formula_samples) < max_volatile_samples:
                            external_formula_samples.append({
                                "sheet": sname,
                                "cell": coord,
                            })

    return {
        "externalLinks": {
            "count": len(external_links),
            "parts": external_links,
            "formulaSamples": external_formula_samples,
        },
        "hiddenSheets": {
            "count": len(hidden_sheets),
            "sheets": hidden_sheets,
        },
        "volatileFormulas": {
            "count": volatile_count,
            "samples": volatile_samples,
        },
    }


def result_to_sarif(report: dict[str, Any], delivered_path: str = "", tool_version: str = "1.1.0") -> dict[str, Any]:
    """Convert a verify JSON report into SARIF 2.1.0 for CI code-scanning views."""
    rules: dict[str, dict[str, Any]] = {}
    results: list[dict[str, Any]] = []
    artifact_uri = Path(delivered_path).name if delivered_path else "workbook.xlsx"

    def _emit(items: list[dict[str, Any]], level: str) -> None:
        for item in items:
            rule_id = str(item.get("type") or "workpaper_finding")
            if rule_id not in rules:
                rules[rule_id] = {
                    "id": rule_id,
                    "shortDescription": {"text": rule_id},
                    "defaultConfiguration": {"level": level},
                }
            loc = item.get("location") or ""
            msg = str(item.get("message") or rule_id)
            if loc and loc not in msg:
                msg = f"[{loc}] {msg}"
            entry: dict[str, Any] = {
                "ruleId": rule_id,
                "level": level,
                "message": {"text": msg},
                "locations": [{
                    "physicalLocation": {
                        "artifactLocation": {"uri": artifact_uri},
                    },
                }],
            }
            if loc:
                entry["properties"] = {"location": loc}
            results.append(entry)

    _emit(list(report.get("failures") or []), "error")
    _emit(list(report.get("warnings") or []), "warning")

    return {
        "$schema": "https://json.schemastore.org/sarif-2.1.0.json",
        "version": "2.1.0",
        "runs": [{
            "tool": {
                "driver": {
                    "name": "workpaper-verifier",
                    "version": tool_version,
                    "informationUri": "https://github.com/Lee2277-t/workpaper-verifier",
                    "rules": list(rules.values()),
                },
            },
            "results": results,
        }],
    }
