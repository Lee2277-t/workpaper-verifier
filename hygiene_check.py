"""Workbook hygiene checks and SARIF 2.1.0 export for Workpaper Verifier.

Inspired by open-source spreadsheet auditors (xlaudit, spreadsheet-auditor):
inspects OOXML zip entries directly without launching Excel to surface:
  - external workbook links (xl/externalLinks/)
  - hidden / veryHidden sheets
  - volatile formula functions (NOW/TODAY/RAND/RANDBETWEEN/INDIRECT/OFFSET)
  - intra-sheet circular formula references (DFS cycle detection)
  - hardcoded numeric constants sitting inside formula columns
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
_SHEET_QUOTED_REF_RE = re.compile(r"'(?:[^']|'')*'!\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?", re.IGNORECASE)
_SHEET_PLAIN_REF_RE = re.compile(r"[A-Za-z0-9_.\u4e00-\u9fff]+!\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?", re.IGNORECASE)
_CELL_REF_RE = re.compile(r"(?<![A-Z0-9_!:])\$?([A-Z]{1,3})\$?(\d+)(?!\s*\()", re.IGNORECASE)
_COORD_SPLIT_RE = re.compile(r"^([A-Z]{1,3})(\d+)$", re.IGNORECASE)
_EXT_REF_RE = re.compile(r"\[\d+\]")
_MAX_CYCLE_NODES = 15000
_MAX_HARDCODED_COLS_FORMULA_MIN = 4


def _strip_ns(tag: str) -> str:
    return tag.rsplit("}", 1)[-1] if "}" in tag else tag


def _find_intra_sheet_cycles(sheet_formulas: dict[str, str], max_cycles: int = 20) -> list[list[str]]:
    """Detect simple intra-sheet formula cycles (A1 -> B1 -> A1, or self-refs)."""
    if not sheet_formulas or len(sheet_formulas) > _MAX_CYCLE_NODES:
        return []
    graph: dict[str, list[str]] = {}
    for coord, raw_formula in sheet_formulas.items():
        cleaned = _STRING_LIT_RE.sub("", raw_formula)
        cleaned = _SHEET_QUOTED_REF_RE.sub("", cleaned)
        cleaned = _SHEET_PLAIN_REF_RE.sub("", cleaned)
        deps = []
        for m in _CELL_REF_RE.finditer(cleaned):
            ref = f"{m.group(1).upper()}{int(m.group(2))}"
            if ref in sheet_formulas:
                deps.append(ref)
        if deps:
            graph[coord] = deps

    # Iterative 3-color DFS (0=unvisited, 1=visiting, 2=done) to avoid recursion limits.
    color: dict[str, int] = {}
    cycles: list[list[str]] = []
    seen_sigs: set[tuple[str, ...]] = set()
    for start in sorted(graph):
        if color.get(start, 0) != 0:
            continue
        stack: list[tuple[str, int]] = [(start, 0)]
        path: list[str] = [start]
        path_pos: dict[str, int] = {start: 0}
        color[start] = 1
        while stack:
            node, idx = stack[-1]
            nbrs = graph.get(node, ())
            if idx >= len(nbrs):
                stack.pop()
                path.pop()
                path_pos.pop(node, None)
                color[node] = 2
                continue
            stack[-1] = (node, idx + 1)
            nxt = nbrs[idx]
            st = color.get(nxt, 0)
            if st == 1 and nxt in path_pos:
                cyc = path[path_pos[nxt]:] + [nxt]
                core = cyc[:-1]
                # Canonicalize rotation so duplicate detections collapse cleanly.
                min_i = min(range(len(core)), key=lambda i: core[i])
                sig = tuple(core[min_i:] + core[:min_i])
                if sig not in seen_sigs:
                    seen_sigs.add(sig)
                    cycles.append(cyc)
                    if len(cycles) >= max_cycles:
                        return cycles
            elif st == 0 and nxt in graph:
                color[nxt] = 1
                path_pos[nxt] = len(path)
                path.append(nxt)
                stack.append((nxt, 0))
    return cycles


def _find_hardcoded_in_formula_columns(
    sheet_name: str,
    formula_coords: set[str],
    numeric_constant_coords: dict[str, str],
    max_samples: int = 20,
) -> list[dict[str, str]]:
    """Flag numeric constants sandwiched between formula cells in the same column."""
    if not formula_coords or not numeric_constant_coords:
        return []
    col_formulas: dict[str, list[int]] = {}
    for coord in formula_coords:
        m = _COORD_SPLIT_RE.match(coord)
        if m:
            col_formulas.setdefault(m.group(1).upper(), []).append(int(m.group(2)))
    col_consts: dict[str, list[tuple[int, str]]] = {}
    for coord, raw_val in numeric_constant_coords.items():
        m = _COORD_SPLIT_RE.match(coord)
        if m:
            col_consts.setdefault(m.group(1).upper(), []).append((int(m.group(2)), raw_val))

    hits: list[dict[str, str]] = []
    for col, f_rows in sorted(col_formulas.items()):
        if len(f_rows) < _MAX_HARDCODED_COLS_FORMULA_MIN or col not in col_consts:
            continue
        f_set = set(f_rows)
        for row, raw_val in sorted(col_consts[col]):
            # Only flag constants strictly bounded above and below by formula cells
            # within a tight neighborhood (avoids flagging header inputs or totals).
            has_above = any((row - d) in f_set for d in (1, 2))
            has_below = any((row + d) in f_set for d in (1, 2))
            if has_above and has_below:
                hits.append({
                    "sheet": sheet_name,
                    "cell": f"{col}{row}",
                    "value": raw_val,
                })
                if len(hits) >= max_samples:
                    return hits
    return hits


def check_workbook_hygiene(xlsx_path: str | Path, *, max_volatile_samples: int = 20) -> dict[str, Any]:
    """Scan an .xlsx/.xlsm archive for external links, hidden sheets, volatile formulas, cycles, and hardcoded overrides."""
    path = Path(xlsx_path)
    external_links: list[str] = []
    hidden_sheets: list[dict[str, str]] = []
    volatile_samples: list[dict[str, str]] = []
    volatile_count = 0
    external_formula_samples: list[dict[str, str]] = []
    circular_refs: list[dict[str, Any]] = []
    hardcoded_overrides: list[dict[str, str]] = []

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

        # Scan worksheet XML formulas and numeric constants directly.
        for ws_part in sorted(n for n in names if n.startswith("xl/worksheets/") and n.endswith(".xml")):
            sname = sheet_names_by_part.get(ws_part, ws_part)
            data = zf.read(ws_part)
            if b"<f" not in data:
                continue
            ws_root = ET.fromstring(data)
            sheet_formulas: dict[str, str] = {}
            numeric_constants: dict[str, str] = {}
            for cell in ws_root.iter():
                if _strip_ns(cell.tag) != "c":
                    continue
                coord = cell.attrib.get("r", "").upper()
                cell_type = cell.attrib.get("t", "")
                formula_str: str | None = None
                val_str: str | None = None
                for child in cell:
                    tag = _strip_ns(child.tag)
                    if tag == "f" and child.text:
                        formula_str = child.text
                    elif tag == "v" and child.text is not None:
                        val_str = child.text
                if formula_str is not None:
                    if coord:
                        sheet_formulas[coord] = formula_str
                    cleaned = _STRING_LIT_RE.sub("", formula_str)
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
                elif coord and val_str is not None and cell_type in ("", "n"):
                    numeric_constants[coord] = val_str

            if len(circular_refs) < max_volatile_samples:
                for cyc in _find_intra_sheet_cycles(sheet_formulas, max_cycles=max_volatile_samples - len(circular_refs)):
                    circular_refs.append({
                        "sheet": sname,
                        "cycle": cyc,
                        "location": f"{sname}!{cyc[0]}",
                    })
            if len(hardcoded_overrides) < max_volatile_samples:
                remaining = max_volatile_samples - len(hardcoded_overrides)
                hardcoded_overrides.extend(
                    _find_hardcoded_in_formula_columns(
                        sname, set(sheet_formulas), numeric_constants, max_samples=remaining
                    )
                )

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
        "circularReferences": {
            "count": len(circular_refs),
            "samples": circular_refs,
        },
        "hardcodedInFormulaColumns": {
            "count": len(hardcoded_overrides),
            "samples": hardcoded_overrides,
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
