#!/usr/bin/env python3
"""
高速确定性 XLSX/XLSM 底层读写与无损 XML 补丁库（xlsx_fast.py）

设计借鉴开源 Excel 工程最佳实践：
1. 纯数据与缓存值读取优先走 Rust `python-calamine`（比 openpyxl read_only 快 7~18×），
   不可用或遇异常时自动无缝回退 openpyxl。
2. 公式与 Excel 错误值（#REF!/#DIV/0!/#VALUE!/#NAME?/#N/A/#NUM!）仅在原始 XML
   含 `<f` 或 `t="e"` 时用单遍 `lxml` 稀疏提取（零空对象矩阵），并回填 calamine
   返回空串的错误格，确保 100% 审计报错召回。
3. 模板指纹走 `styles.xml` + `sheetN.xml` 单遍 C 速解析，遇 shared/array 公式自动按表回退。
4. `patch` 子命令执行外科手术式 OOXML `sheetN.xml` 值注入：其余 ZIP 组件
   （样式/合并格/宏/图表/批注/数据验证）字节级原样拷贝，数值保留 Decimal 原串、
   文本使用 `inlineStr` + `xml:space="preserve"` 保前导零，并按严格行列序插节点。
"""

from __future__ import annotations

import hashlib
import html
import json
import os
import re
import sys
import threading
import time
import zipfile
from datetime import date as _date
from datetime import datetime as _datetime
from datetime import timedelta as _timedelta
from decimal import Decimal, InvalidOperation
from io import BytesIO
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple

_COL_LETTERS = {chr(65 + i): i + 1 for i in range(26)}


def column_index_from_string(col: str) -> int:
    """与 openpyxl.utils.column_index_from_string 等价（A..ZZZ），避免启动即导入 openpyxl。"""
    error_msg = f"'{col}' is not a valid column name. Column names are from A to ZZZ"
    if not isinstance(col, str) or len(col) > 3:
        raise ValueError(error_msg)
    idx = 0
    power = 1
    for letter in reversed(col.upper()):
        pos = _COL_LETTERS.get(letter)
        if pos is None:
            raise ValueError(error_msg)
        idx += pos * power
        power *= 26
    if not 0 < idx < 18279:
        raise ValueError(error_msg)
    return idx


def get_column_letter(col_idx: int) -> str:
    """与 openpyxl.utils.get_column_letter 等价（1..18278）。"""
    if not 1 <= col_idx <= 18278:
        raise ValueError(f"Invalid column index {col_idx}")
    result = []
    while col_idx:
        col_idx, remainder = divmod(col_idx, 26)
        if not remainder:
            col_idx -= 1
            remainder = 26
        result.append(chr(64 + remainder))
    return "".join(reversed(result))


_OxTranslator: Any = False  # False=尚未按需加载；None=不可用


def _get_ox_translator() -> Any:
    """结构化引用等罕见语法才加载 openpyxl Translator，普通路径零 openpyxl 导入。"""
    global _OxTranslator
    if _OxTranslator is False:
        try:
            from openpyxl.formula.translate import Translator as _T  # type: ignore

            _OxTranslator = _T
        except Exception:
            _OxTranslator = None
    return _OxTranslator

try:
    from lxml import etree as LET  # type: ignore
except Exception:
    LET = None

try:
    from python_calamine import CalamineWorkbook  # type: ignore
except Exception:
    CalamineWorkbook = None

MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
XML_NS = "http://www.w3.org/XML/1998/namespace"
NS_TAG = f"{{{MAIN_NS}}}"
TAG_SHEET_DATA = NS_TAG + "sheetData"
TAG_ROW = NS_TAG + "row"
TAG_C = NS_TAG + "c"
TAG_F = NS_TAG + "f"
TAG_V = NS_TAG + "v"
TAG_IS = NS_TAG + "is"
TAG_T = NS_TAG + "t"
TAG_MERGE_CELLS = NS_TAG + "mergeCells"
TAG_MERGE_CELL = NS_TAG + "mergeCell"
TAG_DIMENSION = NS_TAG + "dimension"
TAG_CALC_PR = NS_TAG + "calcPr"

CELL_REF_RE = re.compile(r"^([A-Z]{1,3})(\d+)$")
XML_MERGE_RE = re.compile(rb'<mergeCell[^>]*\bref="([A-Z]{1,3}\d+:[A-Z]{1,3}\d+)"')
XML_HF_RE = re.compile(rb"<(oddHeader|oddFooter|firstHeader|firstFooter|evenHeader|evenFooter)>(.*?)</\1>", re.S)
RANGE_REF_RE = re.compile(
    r"(?:(?:'[^']+'|[A-Za-z0-9_\u4e00-\u9fa5]+)!)?(\$?[A-Z]{1,3}\$?\d+)\s*:\s*(\$?[A-Z]{1,3}\$?\d+)"
)
CELL_COORD_RE = re.compile(r"^\$?([A-Z]{1,3})\$?(\d+)$")

TOOLS_DIR = Path(__file__).resolve().parent
EXCEL_BATCH_PS1 = TOOLS_DIR / "excel_batch.ps1"


def _parse_cell_ref(ref: str) -> Optional[Tuple[int, int]]:
    m = CELL_REF_RE.match(ref)
    if not m:
        return None
    return int(m.group(2)), column_index_from_string(m.group(1))


def _resolve_sheet_xml_map(zf: zipfile.ZipFile) -> Tuple[List[Tuple[str, str, str]], bool]:
    """返回 ([(sheet_name, sheet_state, xml_path), ...], has_vba_project)。"""
    names = zf.namelist()
    name_set = set(names)
    has_vba = any(n.lower() == "xl/vbaproject.bin" for n in names)
    if "xl/workbook.xml" not in name_set or "xl/_rels/workbook.xml.rels" not in name_set:
        return [], has_vba

    if LET is not None:
        wb_root = LET.fromstring(zf.read("xl/workbook.xml"))
        rels_root = LET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    else:
        import xml.etree.ElementTree as ET

        wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
        rels_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))

    rid_to_target: Dict[str, str] = {}
    for rel in rels_root:
        rid = rel.attrib.get("Id")
        target = rel.attrib.get("Target", "")
        if rid and target:
            norm_t = target.replace("\\", "/").lstrip("/")
            if norm_t.startswith("xl/"):
                rid_to_target[rid] = norm_t
            else:
                rid_to_target[rid] = "xl/" + norm_t

    out: List[Tuple[str, str, str]] = []
    for elem in wb_root.iter():
        if not elem.tag.endswith("}sheet") and elem.tag != "sheet":
            continue
        sname = elem.attrib.get("name")
        state = elem.attrib.get("state", "visible") or "visible"
        rid = elem.attrib.get(f"{{{REL_NS}}}id") or elem.attrib.get("id")
        if not rid:
            for k, v in elem.attrib.items():
                if k.endswith("}id"):
                    rid = v
                    break
        if sname and rid and rid in rid_to_target:
            xml_path = rid_to_target[rid]
            if xml_path in name_set:
                out.append((sname, state, xml_path))
    return out, has_vba


def inspect_xlsx_xml_meta(path: Path) -> Tuple[List[str], Dict[str, Dict[str, Any]], bool]:
    """一次 ZIP 扫描收集工作表清单、公式/错误/shared 标记、表头合并格与页眉页脚。"""
    sheet_order: List[str] = []
    meta: Dict[str, Dict[str, Any]] = {}
    has_vba = False
    if path.suffix.lower() not in (".xlsx", ".xlsm"):
        return sheet_order, meta, has_vba

    try:
        with zipfile.ZipFile(path, "r") as zf:
            entries, has_vba = _resolve_sheet_xml_map(zf)
            for sname, state, xml_path in entries:
                sheet_order.append(sname)
                raw = zf.read(xml_path)
                has_formulas = (b"<f>" in raw) or (b"<f " in raw)
                has_errors = (b't="e"' in raw) or (b"t='e'" in raw)
                has_shared_or_array = (
                    (b't="shared"' in raw)
                    or (b't="array"' in raw)
                    or (b"t='shared'" in raw)
                    or (b"t='array'" in raw)
                )
                merges: List[Tuple[int, int, int, int]] = []
                for m in XML_MERGE_RE.finditer(raw):
                    ref = m.group(1).decode("ascii", errors="ignore")
                    left, right = ref.split(":", 1)
                    mc1 = CELL_REF_RE.match(left)
                    mc2 = CELL_REF_RE.match(right)
                    if not mc1 or not mc2:
                        continue
                    r1, r2 = int(mc1.group(2)), int(mc2.group(2))
                    if min(r1, r2) > 30:
                        continue
                    c1 = column_index_from_string(mc1.group(1))
                    c2 = column_index_from_string(mc2.group(1))
                    merges.append((min(r1, r2), max(r1, r2), min(c1, c2), max(c1, c2)))

                hf_texts: List[Tuple[str, str]] = []
                for hm in XML_HF_RE.finditer(raw):
                    slot = hm.group(1).decode("ascii", errors="ignore")
                    txt_raw = hm.group(2).decode("utf-8", errors="ignore")
                    txt_clean = html.unescape(re.sub(r"<[^>]+>", " ", txt_raw)).strip()
                    if not txt_clean:
                        continue
                    parts = re.split(r"(&[LCR])", txt_clean)
                    if len(parts) > 1:
                        cur_side = "center"
                        for p in parts:
                            if p == "&L":
                                cur_side = "left"
                            elif p == "&C":
                                cur_side = "center"
                            elif p == "&R":
                                cur_side = "right"
                            elif p.strip():
                                hf_texts.append((f"{slot}.{cur_side}", p.strip()))
                    else:
                        hf_texts.append((f"{slot}.center", txt_clean))

                meta[sname] = {
                    "xmlPath": xml_path,
                    "sheetState": state,
                    "hasFormulas": has_formulas,
                    "hasErrors": has_errors,
                    "hasSharedOrArray": has_shared_or_array,
                    "headerMerges": merges,
                    "headerFooterTexts": hf_texts,
                }
    except Exception:
        return [], {}, has_vba
    return sheet_order, meta, has_vba


def _col_str_to_idx(col_s: str, cache: Dict[str, int]) -> int:
    ci = cache.get(col_s)
    if ci is None:
        val = 0
        for ch in col_s:
            val = val * 26 + (ord(ch) - 64)
        cache[col_s] = val
        return val
    return ci


_FORMULA_TOKEN_RE = re.compile(
    r'("(?:[^"]|"")*"'                     # 1: double-quoted string literal
    r"|'(?:[^']|'')*'"                     # 2: single-quoted sheet name
    r"|(?<![A-Za-z0-9_.\$])(\$?)([A-Z]{1,3})(\$?)(\d+)(?![A-Za-z0-9_\(]))"  # 3..6: A1 ref (not func name)
)
_COL_LETTER_CACHE: List[str] = [""]


def _fast_col_letter(ci: int) -> str:
    while len(_COL_LETTER_CACHE) <= ci:
        _COL_LETTER_CACHE.append(get_column_letter(len(_COL_LETTER_CACHE)))
    return _COL_LETTER_CACHE[ci]


def _compile_shared_formula(
    master_formula: str,
    master_r: int,
    master_c: int,
    col_cache: Dict[str, int],
) -> Tuple[str, List[Any]]:
    """
    预编译 OOXML t='shared' 主公式为 (规范化主公式, 分段指令表)：
    每个元素为纯字面量 str 或 (col_abs_prefix, base_c, row_abs_prefix, base_r)。
    对 25 万个从属格做纯整数加法 + join，比反复 regex.sub 快 5~8 倍且输出字节级等价。
    """
    norm_master = master_formula if master_formula.startswith("=") else ("=" + master_formula)
    if "[" in norm_master and _get_ox_translator() is not None:
        return norm_master, []  # 交由 openpyxl Translator 兜底

    parts: List[Any] = []
    pos = 0
    has_ref = False
    for m in _FORMULA_TOKEN_RE.finditer(norm_master):
        col_s = m.group(3)
        if col_s is None:
            continue  # 字符串字面量或单引号工作表名
        has_ref = True
        if m.start() > pos:
            parts.append(norm_master[pos : m.start()])
        col_abs = m.group(2)
        row_abs = m.group(4)
        base_c = _col_str_to_idx(col_s, col_cache)
        base_r = int(m.group(5))
        # 对绝对引用直接折叠为静态文本，运行期少一次分支
        if col_abs and row_abs:
            parts.append(m.group(0))
        else:
            parts.append((col_abs, base_c, row_abs, base_r))
        pos = m.end()
    if not has_ref:
        return norm_master, [norm_master]
    if pos < len(norm_master):
        parts.append(norm_master[pos:])
    return norm_master, parts


def _eval_compiled_shared(
    compiled: Tuple[str, List[Any]],
    master_r: int,
    master_c: int,
    cur_r: int,
    cur_c: int,
) -> str:
    norm_master, parts = compiled
    dr = cur_r - master_r
    dc = cur_c - master_c
    if dr == 0 and dc == 0:
        return norm_master
    if not parts:
        # 结构化引用回退 openpyxl Translator
        ox_translator = _get_ox_translator()
        if ox_translator is not None:
            try:
                src_coord = f"{_fast_col_letter(master_c)}{master_r}"
                dst_coord = f"{_fast_col_letter(cur_c)}{cur_r}"
                return ox_translator(norm_master, origin=src_coord).translate_formula(dst_coord)
            except Exception:
                pass
        return norm_master
    if len(parts) == 1 and isinstance(parts[0], str):
        return parts[0]

    out: List[str] = []
    out_append = out.append
    cl_cache = _COL_LETTER_CACHE
    for p in parts:
        if type(p) is str:
            out_append(p)
        else:
            col_abs, base_c, row_abs, base_r = p
            nc = base_c if col_abs else (base_c + dc)
            nr = base_r if row_abs else (base_r + dr)
            if nc < 1 or nr < 1:
                out_append("#REF!")
            else:
                if nc < len(cl_cache):
                    cl = cl_cache[nc]
                else:
                    cl = _fast_col_letter(nc)
                out_append(f"{col_abs}{cl}{row_abs}{nr}")
    return "".join(out)


def _shift_shared_formula(master_formula: str, master_r: int, master_c: int, cur_r: int, cur_c: int, col_cache: Dict[str, int]) -> str:
    """兼容旧调用签名：编译并计算共享公式平移结果。"""
    compiled = _compile_shared_formula(master_formula, master_r, master_c, col_cache)
    return _eval_compiled_shared(compiled, master_r, master_c, cur_r, cur_c)


def _extract_formulas_and_errors_from_xml(
    raw: bytes,
    want_formulas: bool = True,
    want_errors: bool = True,
    initial_shared_masters: Optional[List[Tuple[int, int, str, str]]] = None,
) -> Tuple[Dict[Tuple[int, int], str], Dict[Tuple[int, int], str], bool]:
    """
    单遍 lxml 提取稀疏公式（含 OOXML t='shared' 主从展开）与错误格。
    返回 (formulas, errors, has_array_formula)。
    """
    formulas: Dict[Tuple[int, int], str] = {}
    errors: Dict[Tuple[int, int], str] = {}
    has_array = False
    if LET is None:
        return formulas, errors, False

    root = LET.fromstring(raw)
    sdata = root.find(TAG_SHEET_DATA)
    if sdata is None:
        return formulas, errors, False

    col_cache: Dict[str, int] = {}
    shared_masters: Dict[str, Tuple[int, int, Tuple[str, List[Any]]]] = {}
    if initial_shared_masters:
        for mr, mc, si, ft_raw in initial_shared_masters:
            if ft_raw:
                shared_masters[si] = (mr, mc, _compile_shared_formula(ft_raw, mr, mc, col_cache))
    pending_shared_slaves: List[Tuple[int, int, str]] = []

    for row_el in sdata:
        if row_el.tag != TAG_ROW:
            continue
        r_attr = row_el.attrib.get("r")
        r_num = int(r_attr) if r_attr else 0
        c_seq = 0
        for c_el in row_el:
            if c_el.tag != TAG_C:
                continue
            c_seq += 1
            f_el = c_el.find(TAG_F) if want_formulas else None
            has_err = want_errors and (c_el.attrib.get("t") == "e")
            if f_el is None and not has_err:
                continue
            ref = c_el.attrib.get("r")
            if ref:
                i = 0
                ln = len(ref)
                while i < ln and ref[i] >= "A":
                    i += 1
                col_s = ref[:i]
                row_i = int(ref[i:]) if i < ln else r_num
                col_i = _col_str_to_idx(col_s, col_cache)
            else:
                row_i, col_i = r_num, c_seq

            if f_el is not None:
                f_type = f_el.attrib.get("t")
                ft_raw = (f_el.text or "").strip()
                if f_type == "array":
                    has_array = True
                    if ft_raw:
                        formulas[(row_i, col_i)] = ft_raw if ft_raw.startswith("=") else ("=" + ft_raw)
                elif f_type == "shared":
                    si = f_el.attrib.get("si", "")
                    if ft_raw:
                        compiled = _compile_shared_formula(ft_raw, row_i, col_i, col_cache)
                        shared_masters[si] = (row_i, col_i, compiled)
                        formulas[(row_i, col_i)] = compiled[0]
                    elif si in shared_masters:
                        mr, mc, compiled = shared_masters[si]
                        formulas[(row_i, col_i)] = _eval_compiled_shared(compiled, mr, mc, row_i, col_i)
                    elif si:
                        pending_shared_slaves.append((row_i, col_i, si))
                elif ft_raw:
                    formulas[(row_i, col_i)] = ft_raw if ft_raw.startswith("=") else ("=" + ft_raw)

            if has_err:
                v_el = c_el.find(TAG_V)
                errors[(row_i, col_i)] = (v_el.text or "").strip() if v_el is not None else ""

    for row_i, col_i, si in pending_shared_slaves:
        master = shared_masters.get(si)
        if master:
            mr, mc, compiled = master
            formulas[(row_i, col_i)] = _eval_compiled_shared(compiled, mr, mc, row_i, col_i)
    return formulas, errors, has_array


_MP_SPLIT_MIN_BYTES = 4 * 1024 * 1024
_MP_SPLIT_TARGET_BYTES = 2 * 1024 * 1024
_MP_SPLIT_MAX_CHUNKS = 6
_MP_SPLIT_WORKERS = 6

_SHARED_T_ATTR_RE = re.compile(rb"\bt\s*=\s*([\"'])shared\1")
_CELL_REF_BYTE_RE = re.compile(rb"^([A-Z]{1,3})(\d+)$")
_ROW_START_BYTE_RE = re.compile(rb"<row(?=[\s>/])")
_SHEETDATA_OPEN_BYTE_RE = re.compile(rb"<((?:[A-Za-z0-9_]+:)?sheetData)\b[^>]*>")
_WORKSHEET_ROOT_BYTE_RE = re.compile(rb"<((?:[A-Za-z0-9_]+:)?worksheet)\b[^>]*>")
_CELL_R_ATTR_RE = re.compile(rb'\br\s*=\s*"([^"]+)"')
_FORMULA_SI_ATTR_RE = re.compile(rb'\bsi\s*=\s*"([^"]*)"')


def _collect_shared_formula_masters(raw: bytes) -> Optional[List[Tuple[int, int, str, str]]]:
    """仅扫描 `<f t="shared">` 主公式，供分块 worker 解析跨块从属公式；异常格式返回 None 放弃拆分。"""
    markers = list(_SHARED_T_ATTR_RE.finditer(raw))
    if not markers:
        return []
    masters: List[Tuple[int, int, str, str]] = []
    for marker in markers:
        if marker.group(1) != b'"':
            return None
        pos = marker.start()
        cell_start = raw.rfind(b"<c", 0, pos)
        if cell_start < 0 or raw[cell_start + 2:cell_start + 3] not in (b" ", b">", b"\t", b"\r", b"\n"):
            return None
        cell_open_end = raw.find(b">", cell_start)
        if cell_open_end < 0 or pos <= cell_open_end:
            return None
        cell_open = raw[cell_start:cell_open_end + 1]
        ref_m = _CELL_R_ATTR_RE.search(cell_open)
        if not ref_m:
            return None
        ref = ref_m.group(1)
        ref_parts = _CELL_REF_BYTE_RE.match(ref)
        if not ref_parts:
            return None
        row_i = int(ref_parts.group(2))
        try:
            col_i = _col_str_to_idx(ref_parts.group(1).decode("ascii"), {})
        except Exception:
            return None
        f_start = raw.rfind(b"<f", cell_open_end, pos + 1)
        if f_start < 0:
            return None
        f_open_end = raw.find(b">", pos)
        if f_open_end < 0:
            return None
        f_open = raw[f_start:f_open_end + 1]
        if b"shared" not in f_open:
            return None
        si_m = _FORMULA_SI_ATTR_RE.search(f_open)
        if not si_m:
            return None
        si = si_m.group(1).decode("ascii")
        if f_open.endswith(b"/>"):
            continue
        f_close = raw.find(b"</f>", f_open_end)
        if f_close < 0:
            return None
        ft_raw = html.unescape(raw[f_open_end + 1:f_close].decode("utf-8")).strip()
        if ft_raw:
            masters.append((row_i, col_i, si, ft_raw))
    return masters


def _split_sheet_xml_chunks(raw: bytes) -> Optional[Tuple[List[Tuple[int, int, str, str]], List[bytes]]]:
    """把超大 sheetData 按整行切成若干独立 XML 片段，供多进程并行提取公式。"""
    sd_m = _SHEETDATA_OPEN_BYTE_RE.search(raw)
    root_m = _WORKSHEET_ROOT_BYTE_RE.search(raw, 0, sd_m.start() if sd_m else len(raw))
    if not sd_m or not root_m:
        return None
    sd_open = sd_m.group(0)
    sd_tag = sd_m.group(1)
    content_start = sd_m.end()
    content_end = raw.find(b"</" + sd_tag + b">", content_start)
    if content_end < 0:
        return None
    content = raw[content_start:content_end]
    row_starts = [m.start() for m in _ROW_START_BYTE_RE.finditer(content)]
    if len(row_starts) < 2 or content[:row_starts[0]].strip():
        return None
    masters = _collect_shared_formula_masters(raw)
    if masters is None:
        return None
    total = len(content)
    n_chunks = min(_MP_SPLIT_MAX_CHUNKS, max(2, (total + _MP_SPLIT_TARGET_BYTES - 1) // _MP_SPLIT_TARGET_BYTES))
    chunk_target = (total + n_chunks - 1) // n_chunks
    boundaries = row_starts + [total]
    chunks: List[bytes] = []
    cur_start = row_starts[0]
    cur_bytes = 0
    splits = 0
    for i, start in enumerate(row_starts):
        end = boundaries[i + 1]
        seg_len = end - start
        if cur_bytes and cur_bytes + seg_len > chunk_target and splits < n_chunks - 1:
            chunks.append(content[cur_start:start])
            cur_start = start
            cur_bytes = 0
            splits += 1
        cur_bytes += seg_len
    chunks.append(content[cur_start:])
    if len(chunks) < 2:
        return None
    root_open = root_m.group(0)
    root_tag = root_m.group(1)
    wrapper_close = b"</" + sd_tag + b"></" + root_tag + b">"
    return masters, [root_open + sd_open + body + wrapper_close for body in chunks]


def _build_read_sheet_tasks(
    sn: str,
    raw: bytes,
    want_f: bool,
    want_e: bool,
    allow_split: bool = True,
) -> List[Tuple[str, int, bytes, bool, bool, Optional[List[Tuple[int, int, str, str]]]]]:
    base = (sn, -1, raw, want_f, want_e, None)
    if not allow_split or not want_f or len(raw) < _MP_SPLIT_MIN_BYTES:
        return [base]
    split = _split_sheet_xml_chunks(raw)
    if split is None:
        return [base]
    masters, chunks = split
    return [(sn, cid, chunk_raw, want_f, want_e, masters) for cid, chunk_raw in enumerate(chunks)]


def _raise_workers_for_split(workers: int, task_count: int, split_happened: bool) -> int:
    """超大表分块后可多开几个进程（每块一轮），但显式 XLSX_FAST_WORKERS 优先。"""
    if not split_happened or workers <= 1:
        return workers
    env_raw = os.environ.get("XLSX_FAST_WORKERS", "").strip()
    if env_raw:
        try:
            if int(env_raw) > 1:
                return workers
        except ValueError:
            pass
    cpu = os.cpu_count() or 4
    return max(workers, min(_MP_SPLIT_WORKERS, cpu, task_count))


def _merge_chunk_results(
    results: List[Tuple[str, int, Dict[Tuple[int, int], str], Dict[Tuple[int, int], str], bool]]
) -> List[Tuple[str, Dict[Tuple[int, int], str], Dict[Tuple[int, int], str], bool]]:
    merged: Dict[str, List[Any]] = {}
    order: List[str] = []
    for sn, _cid, fm, em, has_arr in results:
        entry = merged.get(sn)
        if entry is None:
            entry = [{}, {}, False]
            merged[sn] = entry
            order.append(sn)
        entry[0].update(fm)
        entry[1].update(em)
        if has_arr:
            entry[2] = True
    return [(sn, merged[sn][0], merged[sn][1], merged[sn][2]) for sn in order]


def _read_sheet_worker(
    task: Tuple[str, int, bytes, bool, bool, Optional[List[Tuple[int, int, str, str]]]],
) -> Tuple[str, int, Dict[Tuple[int, int], str], Dict[Tuple[int, int], str], bool]:
    """进程池工作函数：解析单表（或超大表分块）XML 的公式与错误值。"""
    sn, chunk_id, raw, want_f, want_e, masters = task
    fm, em, has_arr = _extract_formulas_and_errors_from_xml(
        raw, want_formulas=want_f, want_errors=want_e, initial_shared_masters=masters
    )
    return sn, chunk_id, fm, em, has_arr


def _normalize_calamine_grid(rows: List[List[Any]], trim_trailing_empty: bool = False) -> List[List[Any]]:
    if not trim_trailing_empty:
        return [[None if v == "" else v for v in row] for row in rows]
    out: List[List[Any]] = []
    for row in rows:
        vals = [None if v == "" else v for v in row]
        while vals and vals[-1] is None:
            vals.pop()
        out.append(vals)
    return out


def _ensure_cell_in_grid(grid: List[List[Any]], r1: int, c1: int, val: Any) -> None:
    while len(grid) < r1:
        grid.append([])
    row = grid[r1 - 1]
    if len(row) < c1:
        row.extend([None] * (c1 - len(row)))
    row[c1 - 1] = val


def _openpyxl_read_sheets_formulas(path: Path, snames: List[str]) -> Dict[str, Dict[Tuple[int, int], str]]:
    """单次打开 openpyxl 回退读取多个工作表公式（严禁循环重开工作簿）。"""
    import openpyxl
    from openpyxl.worksheet.formula import ArrayFormula

    result: Dict[str, Dict[Tuple[int, int], str]] = {sn: {} for sn in snames}
    if not snames:
        return result
    wb = openpyxl.load_workbook(path, read_only=True, data_only=False)
    try:
        for sname in snames:
            out: Dict[Tuple[int, int], str] = {}
            ws = wb[sname]
            for r_idx, row in enumerate(ws.iter_rows(values_only=True)):
                r1 = r_idx + 1
                for c_idx, vf in enumerate(row):
                    if isinstance(vf, ArrayFormula):
                        txt = vf.text or ""
                        out[(r1, c_idx + 1)] = txt if txt.startswith("=") else ("=" + txt)
                    elif isinstance(vf, str) and vf.startswith("="):
                        out[(r1, c_idx + 1)] = vf
            result[sname] = out
    finally:
        wb.close()
    return result


def _openpyxl_read_sheets_errors(path: Path, snames: List[str]) -> Dict[str, Dict[Tuple[int, int], str]]:
    """单次打开 openpyxl 回退读取多个工作表错误值（严禁循环重开工作簿）。"""
    import openpyxl

    result: Dict[str, Dict[Tuple[int, int], str]] = {sn: {} for sn in snames}
    if not snames:
        return result
    err_tokens = {"#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!", "#SPILL!", "#CALC!"}
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        for sname in snames:
            errs: Dict[Tuple[int, int], str] = {}
            ws = wb[sname]
            for r_idx, row in enumerate(ws.iter_rows(values_only=True)):
                r1 = r_idx + 1
                for c_idx, vd in enumerate(row):
                    if isinstance(vd, str) and vd.strip().upper() in err_tokens:
                        errs[(r1, c_idx + 1)] = vd.strip()
            result[sname] = errs
    finally:
        wb.close()
    return result


def _read_workbook_xml_and_blobs(
    path: Path | BytesIO,
    need_formulas: bool,
    need_errors: bool,
    need_header_meta: bool = True,
) -> Tuple[List[str], Dict[str, Dict[str, Any]], Dict[str, bytes]]:
    """单次 ZipFile 打开同时收集元数据与待解析 XML 原字节，避免二次解压。"""
    sheet_order: List[str] = []
    meta: Dict[str, Dict[str, Any]] = {}
    blobs: Dict[str, bytes] = {}
    if not isinstance(path, BytesIO) and path.suffix.lower() not in (".xlsx", ".xlsm"):
        return sheet_order, meta, blobs
    try:
        with zipfile.ZipFile(path, "r") as zf:
            entries, _ = _resolve_sheet_xml_map(zf)
            for sname, state, xml_path in entries:
                sheet_order.append(sname)
                raw = zf.read(xml_path)
                has_formulas = (b"<f>" in raw) or (b"<f " in raw)
                has_errors = (b't="e"' in raw) or (b"t='e'" in raw)
                has_shared_or_array = (
                    (b't="shared"' in raw)
                    or (b't="array"' in raw)
                    or (b"t='shared'" in raw)
                    or (b"t='array'" in raw)
                )
                merges: List[Tuple[int, int, int, int]] = []
                hf_texts: List[Tuple[str, str]] = []
                if need_header_meta:
                    for m in XML_MERGE_RE.finditer(raw):
                        ref = m.group(1).decode("ascii", errors="ignore")
                        left, right = ref.split(":", 1)
                        mc1 = CELL_REF_RE.match(left)
                        mc2 = CELL_REF_RE.match(right)
                        if not mc1 or not mc2:
                            continue
                        r1, r2 = int(mc1.group(2)), int(mc2.group(2))
                        if min(r1, r2) > 30:
                            continue
                        c1 = column_index_from_string(mc1.group(1))
                        c2 = column_index_from_string(mc2.group(1))
                        merges.append((min(r1, r2), max(r1, r2), min(c1, c2), max(c1, c2)))
                    for hm in XML_HF_RE.finditer(raw):
                        slot = hm.group(1).decode("ascii", errors="ignore")
                        txt_raw = hm.group(2).decode("utf-8", errors="ignore")
                        txt_clean = html.unescape(re.sub(r"<[^>]+>", " ", txt_raw)).strip()
                        if not txt_clean:
                            continue
                        parts = re.split(r"(&[LCR])", txt_clean)
                        if len(parts) > 1:
                            cur_side = "center"
                            for p in parts:
                                if p == "&L":
                                    cur_side = "left"
                                elif p == "&C":
                                    cur_side = "center"
                                elif p == "&R":
                                    cur_side = "right"
                                elif p.strip():
                                    hf_texts.append((f"{slot}.{cur_side}", p.strip()))
                        else:
                            hf_texts.append((f"{slot}.center", txt_clean))
                meta[sname] = {
                    "xmlPath": xml_path,
                    "sheetState": state,
                    "hasFormulas": has_formulas,
                    "hasErrors": has_errors,
                    "hasSharedOrArray": has_shared_or_array,
                    "headerMerges": merges,
                    "headerFooterTexts": hf_texts,
                }
                if (need_formulas and has_formulas) or (need_errors and has_errors):
                    blobs[sname] = raw
    except Exception:
        return [], {}, {}
    return sheet_order, meta, blobs


def read_workbook_values_and_sparse(
    path: Path,
    need_formulas: bool = True,
    need_header_meta: bool = False,
    trim_trailing_empty: bool = False,
) -> Tuple[List[str], Dict[str, List[List[Any]]], Dict[str, Dict[Tuple[int, int], str]], Dict[str, Dict[str, Any]]]:
    """
    返回 (sheetnames, d_grids, f_sparse_by_sheet, meta_by_sheet)。
    - 单次 ZipFile 读取 XML 元数据与公式/错误字节（零重复解压）。
    - d_grids[sname]：2D list（空白格为 None，错误格已修正为 '#REF!' 等原串）。
    - f_sparse_by_sheet[sname]：{(row1, col1): '=FORMULA'}（无公式表为空 dict）。
    """
    sheet_order_xml, xml_meta, xml_blobs = _read_workbook_xml_and_blobs(
        path, need_formulas=need_formulas, need_errors=True, need_header_meta=need_header_meta
    )
    ext = path.suffix.lower()

    # 0. 后台预提取公式/错误值：与 calamine 读值并行，避免串行等待整段 XML 解析
    pre_tasks: List[Tuple[str, int, bytes, bool, bool, Optional[List[Tuple[int, int, str, str]]]]] = []
    pre_results: Optional[
        List[Tuple[str, int, Dict[Tuple[int, int], str], Dict[Tuple[int, int], str], bool]]
    ] = None
    pre_ex = None
    pre_futures = []
    if ext in (".xlsx", ".xlsm") and xml_meta and LET is not None:
        base_pre_tasks: List[Tuple[str, bytes, bool, bool]] = []
        for sn in sheet_order_xml:
            info = xml_meta.get(sn)
            if not info or sn not in xml_blobs:
                continue
            want_f = need_formulas and bool(info.get("hasFormulas"))
            want_e = bool(info.get("hasErrors"))
            if want_f or want_e:
                base_pre_tasks.append((sn, xml_blobs[sn], want_f, want_e))
        pre_workers_guess = _resolve_mp_workers(len(base_pre_tasks), sum(len(t[1]) for t in base_pre_tasks))
        allow_split = pre_workers_guess > 1
        for sn, raw, want_f, want_e in base_pre_tasks:
            pre_tasks.extend(_build_read_sheet_tasks(sn, raw, want_f, want_e, allow_split=allow_split))
        split_happened = len(pre_tasks) > len(base_pre_tasks)
        pre_workers = _resolve_mp_workers(len(pre_tasks), sum(len(t[2]) for t in pre_tasks))
        pre_workers = _raise_workers_for_split(pre_workers, len(pre_tasks), split_happened)
        if pre_workers > 1:
            try:
                from concurrent.futures import ProcessPoolExecutor

                pre_ex = ProcessPoolExecutor(max_workers=pre_workers)
                pre_futures = [pre_ex.submit(_read_sheet_worker, t) for t in pre_tasks]
            except Exception:
                if pre_ex is not None:
                    pre_ex.shutdown(wait=True, cancel_futures=True)
                    pre_ex = None
                pre_futures = []

    try:
        # 1. 值读取：优先 Rust python-calamine
        d_grids: Dict[str, List[List[Any]]] = {}
        sheetnames: List[str] = []
        used_calamine = False

        if CalamineWorkbook is not None and ext in (".xlsx", ".xlsm", ".xls", ".xlsb", ".ods"):
            try:
                cwb = CalamineWorkbook.from_path(str(path))
                sheetnames = list(cwb.sheet_names)
                for sn in sheetnames:
                    raw_rows = cwb.get_sheet_by_name(sn).to_python(skip_empty_area=False)
                    d_grids[sn] = _normalize_calamine_grid(raw_rows, trim_trailing_empty=trim_trailing_empty)
                used_calamine = True
            except Exception:
                d_grids = {}
                sheetnames = []
                used_calamine = False

        if not used_calamine:
            import openpyxl

            wb_d = openpyxl.load_workbook(path, read_only=True, data_only=True)
            try:
                sheetnames = list(wb_d.sheetnames)
                for sn in sheetnames:
                    ws = wb_d[sn]
                    d_grids[sn] = [list(row) for row in ws.iter_rows(values_only=True)]
            finally:
                wb_d.close()

        if pre_ex is not None:
            try:
                pre_results = [f.result() for f in pre_futures]
            except Exception:
                pre_results = None
            finally:
                pre_ex.shutdown(wait=True, cancel_futures=True)
                pre_ex = None
                pre_futures = []
                pre_tasks.clear()
    finally:
        if pre_ex is not None:
            pre_ex.shutdown(wait=True, cancel_futures=True)
            pre_ex = None
            pre_futures = []
            pre_tasks.clear()

    # 2. 公式与错误值稀疏提取（直接复用单次读出的 xml_blobs，不再二次开 ZipFile）
    f_sparse: Dict[str, Dict[Tuple[int, int], str]] = {sn: {} for sn in sheetnames}
    if ext in (".xlsx", ".xlsm") and xml_meta:
        sheets_needing_xml = [
            sn
            for sn in sheetnames
            if sn in xml_blobs
            and (
                (need_formulas and xml_meta.get(sn, {}).get("hasFormulas"))
                or (used_calamine and xml_meta.get(sn, {}).get("hasErrors"))
            )
        ]
        if sheets_needing_xml:
            fallback_f_sheets: List[str] = []
            fallback_e_sheets: List[str] = []
            base_tasks: List[Tuple[str, bytes, bool, bool]] = []
            for sn in sheets_needing_xml:
                info = xml_meta[sn]
                want_f = need_formulas and bool(info.get("hasFormulas"))
                want_e = used_calamine and bool(info.get("hasErrors"))
                if LET is None:
                    if want_f:
                        fallback_f_sheets.append(sn)
                    if want_e:
                        fallback_e_sheets.append(sn)
                    continue
                if want_f or want_e:
                    base_tasks.append((sn, xml_blobs[sn], want_f, want_e))

            tasks: List[Tuple[str, int, bytes, bool, bool, Optional[List[Tuple[int, int, str, str]]]]] = []
            if base_tasks:
                base_workers = _resolve_mp_workers(len(base_tasks), sum(len(t[1]) for t in base_tasks))
                allow_split = base_workers > 1
                for sn, raw, want_f, want_e in base_tasks:
                    tasks.extend(_build_read_sheet_tasks(sn, raw, want_f, want_e, allow_split=allow_split))
            split_happened = len(tasks) > len(base_tasks)

            results = None
            if pre_results is not None:
                pre_merged = _merge_chunk_results(pre_results)
                pre_map = {sn: (fm, em, has_arr) for sn, fm, em, has_arr in pre_merged}
                needed_sns: List[str] = []
                seen_sns = set()
                for t in tasks:
                    if t[0] not in seen_sns:
                        seen_sns.add(t[0])
                        needed_sns.append(t[0])
                if all(sn in pre_map for sn in needed_sns):
                    results = [(sn, pre_map[sn][0], pre_map[sn][1], pre_map[sn][2]) for sn in needed_sns]
            if results is None:
                workers = _resolve_mp_workers(len(tasks), sum(len(t[2]) for t in tasks))
                workers = _raise_workers_for_split(workers, len(tasks), split_happened)
                if workers > 1:
                    try:
                        from concurrent.futures import ProcessPoolExecutor

                        with ProcessPoolExecutor(max_workers=workers) as ex:
                            results = list(ex.map(_read_sheet_worker, tasks, chunksize=1))
                    except Exception:
                        results = None
            if results is None:
                raw_results = []
                for sn, chunk_id, raw, want_f, want_e, masters in tasks:
                    fm, em, has_arr = _extract_formulas_and_errors_from_xml(
                        raw,
                        want_formulas=want_f,
                        want_errors=want_e,
                        initial_shared_masters=masters,
                    )
                    raw_results.append((sn, chunk_id, fm, em, has_arr))
                results = _merge_chunk_results(raw_results)
            else:
                # 分块结果的输出同样需要按工作表合并
                if results and len(results[0]) == 5:
                    results = _merge_chunk_results(results)

            for sn, fm, em, has_arr in results:
                info = xml_meta[sn]
                want_f = need_formulas and bool(info.get("hasFormulas"))
                want_e = used_calamine and bool(info.get("hasErrors"))
                if has_arr and want_f:
                    fallback_f_sheets.append(sn)
                elif want_f:
                    f_sparse[sn] = fm
                if want_e and em:
                    grid = d_grids[sn]
                    for (r1, c1), etxt in em.items():
                        if etxt:
                            _ensure_cell_in_grid(grid, r1, c1, etxt)
            xml_blobs.clear()
            if fallback_f_sheets:
                for sn, fm in _openpyxl_read_sheets_formulas(path, fallback_f_sheets).items():
                    f_sparse[sn] = fm
            if fallback_e_sheets:
                for sn, em in _openpyxl_read_sheets_errors(path, fallback_e_sheets).items():
                    grid = d_grids[sn]
                    for (r1, c1), etxt in em.items():
                        _ensure_cell_in_grid(grid, r1, c1, etxt)
    elif need_formulas and ext in (".xlsx", ".xlsm"):
        # xml_meta 不可用时的兜底
        import openpyxl
        from openpyxl.worksheet.formula import ArrayFormula

        wb_f = openpyxl.load_workbook(path, read_only=True, data_only=False)
        try:
            for sn in sheetnames:
                ws = wb_f[sn]
                fm: Dict[Tuple[int, int], str] = {}
                for r_idx, row in enumerate(ws.iter_rows(values_only=True)):
                    r1 = r_idx + 1
                    for c_idx, vf in enumerate(row):
                        if isinstance(vf, ArrayFormula):
                            txt = vf.text or ""
                            fm[(r1, c_idx + 1)] = txt if txt.startswith("=") else ("=" + txt)
                        elif isinstance(vf, str) and vf.startswith("="):
                            fm[(r1, c_idx + 1)] = vf
                f_sparse[sn] = fm
        finally:
            wb_f.close()

    return sheetnames, d_grids, f_sparse, xml_meta


def read_workbook_formulas_sparse(path: Path | BytesIO) -> Tuple[List[str], Dict[str, List[Tuple[int, int, str]]]]:
    """仅读取模板公式列表（不加载全表值矩阵），供 verify 未命中缓存时极速比对。"""
    sheet_order, xml_meta, xml_blobs = _read_workbook_xml_and_blobs(
        path, need_formulas=True, need_errors=False, need_header_meta=False
    )
    if not sheet_order or not xml_meta:
        import openpyxl
        from openpyxl.worksheet.formula import ArrayFormula

        wb = openpyxl.load_workbook(path, read_only=True, data_only=False)
        try:
            names = list(wb.sheetnames)
            fmap: Dict[str, List[Tuple[int, int, str]]] = {}
            for sn in names:
                ws = wb[sn]
                items: List[Tuple[int, int, str]] = []
                for r_idx, row in enumerate(ws.iter_rows(values_only=True)):
                    r1 = r_idx + 1
                    for c_idx, vf in enumerate(row):
                        if isinstance(vf, ArrayFormula):
                            txt = vf.text or ""
                            items.append((r1, c_idx + 1, txt if txt.startswith("=") else ("=" + txt)))
                        elif isinstance(vf, str) and vf.startswith("="):
                            items.append((r1, c_idx + 1, vf))
                fmap[sn] = items
            return names, fmap
        finally:
            wb.close()

    fmap = {sn: [] for sn in sheet_order}
    need_fallback: List[str] = []
    tasks: List[Tuple[str, bytes, bool, bool]] = []
    for sn in sheet_order:
        info = xml_meta[sn]
        if not info.get("hasFormulas"):
            continue
        if LET is None:
            need_fallback.append(sn)
            continue
        tasks.append((sn, xml_blobs[sn], True, False))

    results: Optional[
        List[Tuple[str, Dict[Tuple[int, int], str], Dict[Tuple[int, int], str], bool]]
    ] = None
    workers = _resolve_mp_workers(len(tasks), sum(len(t[1]) for t in tasks))
    if workers > 1:
        try:
            from concurrent.futures import ProcessPoolExecutor

            with ProcessPoolExecutor(max_workers=workers) as ex:
                results = list(ex.map(_read_sheet_worker, tasks, chunksize=1))
        except Exception:
            results = None
    if results is None:
        results = []
        for sn, raw, want_f, want_e in tasks:
            fm, em, has_arr = _extract_formulas_and_errors_from_xml(
                raw, want_formulas=want_f, want_errors=want_e
            )
            results.append((sn, fm, em, has_arr))

    for sn, fm, _em, has_arr in results:
        if has_arr:
            need_fallback.append(sn)
        else:
            fmap[sn] = sorted((r, c, f) for (r, c), f in fm.items())
    if need_fallback:
        for sn, fm in _openpyxl_read_sheets_formulas(path, need_fallback).items():
            fmap[sn] = sorted((r, c, f) for (r, c), f in fm.items())
    return sheet_order, fmap


# ---------------- 高速模板指纹（styles.xml + sheetN.xml 单遍解析） ----------------


def _parse_white_fill_xfs(zf: zipfile.ZipFile) -> Set[int]:
    """解析 xl/styles.xml，返回背景无填充/白色/theme=0 的 cellXf 索引集合。"""
    if "xl/styles.xml" not in zf.namelist() or LET is None:
        return set()
    root = LET.fromstring(zf.read("xl/styles.xml"))
    fills_el = root.find(NS_TAG + "fills")
    white_fills: Set[int] = set()
    if fills_el is not None:
        for idx, fill_el in enumerate(fills_el):
            pf = fill_el.find(NS_TAG + "patternFill")
            if pf is None:
                white_fills.add(idx)
                continue
            pt = pf.attrib.get("patternType", "none")
            if not pt or pt == "none":
                white_fills.add(idx)
                continue
            fg = pf.find(NS_TAG + "fgColor")
            if fg is None:
                white_fills.add(idx)
                continue
            rgb = fg.attrib.get("rgb")
            theme = fg.attrib.get("theme")
            if rgb in ("00000000", "FFFFFFFF", "ffffffff"):
                white_fills.add(idx)
            elif theme == "0" and rgb is None:
                white_fills.add(idx)
    else:
        white_fills.add(0)

    white_xfs: Set[int] = set()
    cx_el = root.find(NS_TAG + "cellXfs")
    if cx_el is not None:
        for idx, xf_el in enumerate(cx_el):
            fid = int(xf_el.attrib.get("fillId", "0") or "0")
            if fid in white_fills:
                white_xfs.add(idx)
    return white_xfs


def _parse_sum_anchors_from_formulas(formula_cells: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    anchors: List[Dict[str, Any]] = []
    for fc in formula_cells:
        formula_txt = fc["formula"]
        upper = formula_txt.upper()
        if "SUM(" not in upper and "SUBTOTAL(" not in upper:
            continue
        coord = fc["cell"]
        r = fc["row"]
        c = fc["col"]
        for m in RANGE_REF_RE.finditer(formula_txt):
            m1 = CELL_COORD_RE.match(m.group(1))
            m2 = CELL_COORD_RE.match(m.group(2))
            if not m1 or not m2:
                continue
            c1, r1 = column_index_from_string(m1.group(1).upper()), int(m1.group(2))
            c2, r2 = column_index_from_string(m2.group(1).upper()), int(m2.group(2))
            anchors.append(
                {
                    "cell": coord,
                    "row": r,
                    "col": c,
                    "formula": formula_txt,
                    "range": f"{m1.group(1).upper()}{r1}:{m2.group(1).upper()}{r2}",
                    "startCol": min(c1, c2),
                    "endCol": max(c1, c2),
                    "startRow": min(r1, r2),
                    "endRow": max(r1, r2),
                    "vertical": c1 == c2,
                }
            )
    return anchors


def _fingerprint_sheet_info(
    sname: str,
    state: str,
    xml_path: str,
    raw: bytes,
    white_xfs: Set[int],
    ss_blank: Set[int],
    col_cache: Optional[Dict[str, int]] = None,
) -> Dict[str, Any]:
    """解析单张工作表 XML，返回模板指纹中的表信息（供串行与多进程共用）。"""
    if col_cache is None:
        col_cache = {}
    root = LET.fromstring(raw)

    merged_ranges: List[str] = []
    merged_subs: Set[Tuple[int, int]] = set()
    mc_el = root.find(TAG_MERGE_CELLS)
    if mc_el is not None:
        for m in mc_el:
            if m.tag != TAG_MERGE_CELL:
                continue
            ref = m.attrib.get("ref")
            if not ref or ":" not in ref:
                continue
            merged_ranges.append(ref)
            left, right = ref.split(":", 1)
            mc1 = CELL_REF_RE.match(left)
            mc2 = CELL_REF_RE.match(right)
            if not mc1 or not mc2:
                continue
            r1, r2 = int(mc1.group(2)), int(mc2.group(2))
            c1 = column_index_from_string(mc1.group(1))
            c2 = column_index_from_string(mc2.group(1))
            for rr in range(min(r1, r2), max(r1, r2) + 1):
                for cc in range(min(c1, c2), max(c1, c2) + 1):
                    if not (rr == min(r1, r2) and cc == min(c1, c2)):
                        merged_subs.add((rr, cc))

    dim_el = root.find(TAG_DIMENSION)
    dim_ref = dim_el.attrib.get("ref") if dim_el is not None else "A1:A1"
    max_r = 0
    max_c = 0
    if dim_ref and ":" in dim_ref:
        _, d_right = dim_ref.split(":", 1)
        md = CELL_REF_RE.match(d_right)
        if md:
            max_r = int(md.group(2))
            max_c = column_index_from_string(md.group(1))

    formula_cells: List[Dict[str, Any]] = []
    shared_masters: Dict[str, Tuple[int, int, Tuple[str, List[Any]]]] = {}
    pending_shared_slaves: List[Tuple[int, int, str, str]] = []
    explicit_cells: Dict[Tuple[int, int], Tuple[bool, bool]] = {}  # (r,c) -> (is_blank, is_white)
    sdata = root.find(TAG_SHEET_DATA)
    if sdata is not None:
        for row_el in sdata:
            if row_el.tag != TAG_ROW:
                continue
            r_attr = row_el.attrib.get("r")
            r_num = int(r_attr) if r_attr else 0
            if r_num > max_r:
                max_r = r_num
            for c_el in row_el:
                if c_el.tag != TAG_C:
                    continue
                ref = c_el.attrib.get("r")
                if not ref:
                    continue
                i = 0
                ln = len(ref)
                while i < ln and ref[i] >= "A":
                    i += 1
                col_s = ref[:i]
                rr = int(ref[i:]) if i < ln else r_num
                cc = _col_str_to_idx(col_s, col_cache)
                if rr > max_r:
                    max_r = rr
                if cc > max_c:
                    max_c = cc

                f_el = c_el.find(TAG_F)
                if f_el is not None:
                    f_type = f_el.attrib.get("t")
                    ft_raw = (f_el.text or "").strip()
                    if f_type == "shared":
                        si = f_el.attrib.get("si", "")
                        if ft_raw:
                            compiled = _compile_shared_formula(ft_raw, rr, cc, col_cache)
                            shared_masters[si] = (rr, cc, compiled)
                            formula_cells.append({"cell": ref, "row": rr, "col": cc, "formula": compiled[0]})
                        elif si in shared_masters:
                            mr, mc, compiled = shared_masters[si]
                            ftxt = _eval_compiled_shared(compiled, mr, mc, rr, cc)
                            formula_cells.append({"cell": ref, "row": rr, "col": cc, "formula": ftxt})
                        elif si:
                            pending_shared_slaves.append((rr, cc, ref, si))
                    elif ft_raw:
                        ftxt = ft_raw if ft_raw.startswith("=") else ("=" + ft_raw)
                        formula_cells.append({"cell": ref, "row": rr, "col": cc, "formula": ftxt})
                    explicit_cells[(rr, cc)] = (False, False)
                    continue

                t_attr = c_el.attrib.get("t")
                s_attr = c_el.attrib.get("s")
                xf_idx = int(s_attr) if s_attr else 0
                is_white = (xf_idx in white_xfs) if white_xfs else (xf_idx == 0)
                is_blank = True
                if t_attr == "s":
                    v_el = c_el.find(TAG_V)
                    if v_el is not None and v_el.text is not None:
                        is_blank = int(v_el.text) in ss_blank
                elif t_attr == "inlineStr":
                    is_el = c_el.find(TAG_IS)
                    if is_el is not None:
                        is_blank = ("".join(is_el.itertext()).strip() == "")
                else:
                    v_el = c_el.find(TAG_V)
                    if v_el is not None and v_el.text is not None and v_el.text.strip() != "":
                        is_blank = False
                explicit_cells[(rr, cc)] = (is_blank, is_white)

    for rr, cc, ref, si in pending_shared_slaves:
        master = shared_masters.get(si)
        if master:
            mr, mc, compiled = master
            ftxt = _eval_compiled_shared(compiled, mr, mc, rr, cc)
            formula_cells.append({"cell": ref, "row": rr, "col": cc, "formula": ftxt})

    sum_anchors = _parse_sum_anchors_from_formulas(formula_cells)
    anchor_rows = sorted({rr for sa in sum_anchors if sa["vertical"] for rr in range(sa["startRow"], sa["endRow"] + 1)})
    min_data_row = min(anchor_rows) if anchor_rows else 2
    max_data_row = max(anchor_rows) if anchor_rows else max_r

    # 对锚点行区间内的空格判定可填白色输入区（未显式出现的格视作空白无填充）
    eligible_by_col: Dict[int, List[int]] = {}
    scan_r0 = max(2, min_data_row)
    scan_r1 = max_data_row
    if scan_r1 >= scan_r0 and max_c >= 1:
        # 大表（>50000 单元格）只扫显式存在的空格，避免 O(R*C) 浪费
        if (scan_r1 - scan_r0 + 1) * max_c <= 50000:
            for cc in range(1, max_c + 1):
                for rr in range(scan_r0, scan_r1 + 1):
                    if (rr, cc) in merged_subs:
                        continue
                    info_c = explicit_cells.get((rr, cc))
                    if info_c is None:
                        eligible_by_col.setdefault(cc, []).append(rr)
                    elif info_c[0] and info_c[1]:
                        eligible_by_col.setdefault(cc, []).append(rr)
        else:
            for (rr, cc), (is_blank, is_white) in explicit_cells.items():
                if scan_r0 <= rr <= scan_r1 and (rr, cc) not in merged_subs and is_blank and is_white:
                    eligible_by_col.setdefault(cc, []).append(rr)
            for cc in eligible_by_col:
                eligible_by_col[cc].sort()

    zones: List[Dict[str, Any]] = []
    for cc in sorted(eligible_by_col.keys()):
        rows_ok = eligible_by_col[cc]
        if not rows_ok:
            continue
        cl = get_column_letter(cc)
        run_start = rows_ok[0]
        prev_r = rows_ok[0]
        for rr in rows_ok[1:]:
            if rr == prev_r + 1:
                prev_r = rr
            else:
                zones.append(
                    {
                        "col": cc,
                        "colLetter": cl,
                        "startRow": run_start,
                        "endRow": prev_r,
                        "range": f"{cl}{run_start}:{cl}{prev_r}",
                        "cellCount": prev_r - run_start + 1,
                    }
                )
                run_start = rr
                prev_r = rr
        zones.append(
            {
                "col": cc,
                "colLetter": cl,
                "startRow": run_start,
                "endRow": prev_r,
                "range": f"{cl}{run_start}:{cl}{prev_r}",
                "cellCount": prev_r - run_start + 1,
            }
        )

    dims = f"A1:{get_column_letter(max_c)}{max_r}" if (max_r >= 1 and max_c >= 1) else dim_ref
    return {
        "name": sname,
        "sheetState": state,
        "maxRow": max_r,
        "maxCol": max_c,
        "dimensions": dims,
        "formulaCount": len(formula_cells),
        "formulaCoords": [f["cell"] for f in formula_cells],
        "formulaCells": formula_cells,
        "mergedRanges": merged_ranges,
        "sumAnchors": sum_anchors,
        "suspectedInputZones": zones,
    }


_FP_WORKER_WHITE_XFS: Optional[Set[int]] = None
_FP_WORKER_SS_BLANK: Optional[Set[int]] = None


def _fp_worker_init(white_xfs: Set[int], ss_blank: Set[int]) -> None:
    global _FP_WORKER_WHITE_XFS, _FP_WORKER_SS_BLANK
    _FP_WORKER_WHITE_XFS = white_xfs
    _FP_WORKER_SS_BLANK = ss_blank


def _fp_worker_parse(task: Tuple[str, str, str, bytes]) -> Dict[str, Any]:
    sname, state, xml_path, raw = task
    return _fingerprint_sheet_info(
        sname,
        state,
        xml_path,
        raw,
        _FP_WORKER_WHITE_XFS or set(),
        _FP_WORKER_SS_BLANK or set(),
    )


MP_MIN_XML_BYTES = 12 * 1024 * 1024
MP_MIN_TASKS = 32
MP_MAX_WORKERS = 12
_MP_DISABLED = False


def set_mp_disabled(disabled: bool = True) -> None:
    """调用方（如 verify-batch 的进程池工作进程）可显式关闭内部多进程，避免嵌套开池。"""
    global _MP_DISABLED
    _MP_DISABLED = bool(disabled)


def _resolve_mp_workers(task_count: int, total_xml_bytes: int) -> int:
    """
    决定是否启用多进程冷扫：
    - 默认仅在待解析 XML 总量 >= 12MB 且待解析工作表 >= 32 张时启用；
      进程数按表数从 4 递增到 12（43 表/20MB 用 4 进程，297 表/23.7MB 用 12 进程），
      少量表或 XML 较小时保持串行，避免进程启动/回传开销超过收益。
    - 环境变量 XLSX_FAST_WORKERS：<=1 强制关闭；>1 强制指定进程数（测试/大机器用）。
    - 非主线程或守护进程内一律关闭，避免 verify-batch 等多线程场景重复开池/嵌套进程。
    """
    if task_count < 2:
        return 1
    if _MP_DISABLED:
        return 1
    raw = os.environ.get("XLSX_FAST_WORKERS")
    if raw is not None and raw.strip() != "":
        try:
            forced = int(raw.strip())
        except ValueError:
            forced = 0
        if forced <= 1:
            return 1
        return max(1, min(forced, task_count))
    if total_xml_bytes < MP_MIN_XML_BYTES or task_count < MP_MIN_TASKS:
        return 1
    try:
        import multiprocessing as _mp

        if _mp.current_process().daemon:
            return 1
    except Exception:
        pass
    if threading.current_thread() is not threading.main_thread():
        return 1
    cpu = os.cpu_count() or 1
    scaled = max(4, task_count // 24)
    return max(1, min(MP_MAX_WORKERS, cpu, task_count, scaled))


def fingerprint_template_fast(tpl_path: Path, tpl_sha: str) -> Optional[Dict[str, Any]]:
    """
    高速模板指纹（避免 openpyxl full DOM 对象爆炸）。
    若遇 shared/array 公式或缺少 lxml，返回 None 以便调用方无缝回退 openpyxl。
    """
    if LET is None or tpl_path.suffix.lower() not in (".xlsx", ".xlsm"):
        return None
    ext = tpl_path.suffix.lower()
    try:
        with zipfile.ZipFile(tpl_path, "r") as zf:
            entries, has_vba = _resolve_sheet_xml_map(zf)
            if not entries:
                return None
            white_xfs = _parse_white_fill_xfs(zf)
            # 读 sharedStrings 只为判断空串单元格是否实质空白
            ss_blank: Set[int] = set()
            if "xl/sharedStrings.xml" in zf.namelist():
                ss_root = LET.fromstring(zf.read("xl/sharedStrings.xml"))
                for idx, si in enumerate(ss_root):
                    txt = "".join(si.itertext())
                    if txt.strip() == "":
                        ss_blank.add(idx)

            sheets_info: List[Dict[str, Any]] = []
            col_cache: Dict[str, int] = {}
            zip_sizes = {i.filename: i.file_size for i in zf.infolist()}
            total_xml_bytes = sum(zip_sizes.get(xp, 0) for _, _, xp in entries)
            workers = _resolve_mp_workers(len(entries), total_xml_bytes)
            if workers > 1:
                blobs: List[Tuple[str, str, str, bytes]] = []
                for sname, state, xml_path in entries:
                    raw = zf.read(xml_path)
                    if b't="array"' in raw or b"t='array'" in raw:
                        return None
                    blobs.append((sname, state, xml_path, raw))
                try:
                    from concurrent.futures import ProcessPoolExecutor

                    with ProcessPoolExecutor(
                        max_workers=workers,
                        initializer=_fp_worker_init,
                        initargs=(white_xfs, ss_blank),
                    ) as ex:
                        sheets_info = list(ex.map(_fp_worker_parse, blobs, chunksize=1))
                except Exception:
                    # 进程池不可用（受限宿主/交互环境等）时退回串行，保持同一解析口径
                    sheets_info = [
                        _fingerprint_sheet_info(sname, state, xml_path, raw, white_xfs, ss_blank, col_cache)
                        for sname, state, xml_path, raw in blobs
                    ]
            else:
                for sname, state, xml_path in entries:
                    raw = zf.read(xml_path)
                    if b't="array"' in raw or b"t='array'" in raw:
                        return None
                    sheets_info.append(
                        _fingerprint_sheet_info(sname, state, xml_path, raw, white_xfs, ss_blank, col_cache)
                    )

        return {
            "ok": True,
            "command": "template-fingerprint",
            "template": str(tpl_path.resolve()),
            "templateSha256": tpl_sha,
            "cacheHit": False,
            "cacheFile": None,
            "extension": ext,
            "isMacroWorkbook": ext == ".xlsm",
            "hasVbaProject": has_vba,
            "sheetCount": len(sheets_info),
            "sheets": sheets_info,
        }
    except Exception:
        return None


# ---------------- 外科手术式 OOXML 值补丁器（零 COM、字节级保模板） ----------------


def _find_or_insert_row(sdata: Any, row_num: int) -> Any:
    """在 sheetData 中按严格递增行号查找或插入 <row r='N'>。"""
    insert_idx = len(sdata)
    for idx, r_el in enumerate(sdata):
        if r_el.tag != TAG_ROW:
            continue
        r_attr = r_el.attrib.get("r")
        if not r_attr:
            continue
        cur = int(r_attr)
        if cur == row_num:
            return r_el
        if cur > row_num:
            insert_idx = idx
            break
    new_row = LET.Element(TAG_ROW, {"r": str(row_num)})
    sdata.insert(insert_idx, new_row)
    return new_row


def _find_or_insert_cell(row_el: Any, row_num: int, col_num: int) -> Any:
    """在 <row> 中按严格递增列号查找或插入 <c r='XN'>。"""
    coord = f"{get_column_letter(col_num)}{row_num}"
    insert_idx = len(row_el)
    for idx, c_el in enumerate(row_el):
        if c_el.tag != TAG_C:
            continue
        ref = c_el.attrib.get("r", "")
        parsed = _parse_cell_ref(ref)
        if parsed is None:
            continue
        _, cur_c = parsed
        if cur_c == col_num:
            return c_el
        if cur_c > col_num:
            insert_idx = idx
            break
    new_c = LET.Element(TAG_C, {"r": coord})
    row_el.insert(insert_idx, new_c)
    return new_c


def _collect_merged_subcells(root: Any) -> Set[Tuple[int, int]]:
    subs: Set[Tuple[int, int]] = set()
    mc_el = root.find(TAG_MERGE_CELLS)
    if mc_el is None:
        return subs
    for m in mc_el:
        if m.tag != TAG_MERGE_CELL:
            continue
        ref = m.attrib.get("ref", "")
        if ":" not in ref:
            continue
        left, right = ref.split(":", 1)
        p1, p2 = _parse_cell_ref(left), _parse_cell_ref(right)
        if not p1 or not p2:
            continue
        r1, r2 = min(p1[0], p2[0]), max(p1[0], p2[0])
        c1, c2 = min(p1[1], p2[1]), max(p1[1], p2[1])
        for rr in range(r1, r2 + 1):
            for cc in range(c1, c2 + 1):
                if not (rr == r1 and cc == c1):
                    subs.add((rr, cc))
    return subs


def _update_sheet_dimension(root: Any, max_r: int, max_c: int) -> None:
    if max_r < 1 or max_c < 1:
        return
    dim_el = root.find(TAG_DIMENSION)
    if dim_el is None:
        return
    cur = dim_el.attrib.get("ref", "A1:A1")
    cur_r, cur_c = 1, 1
    if ":" in cur:
        _, right = cur.split(":", 1)
        pr = _parse_cell_ref(right)
        if pr:
            cur_r, cur_c = pr
    new_r = max(cur_r, max_r)
    new_c = max(cur_c, max_c)
    if new_r != cur_r or new_c != cur_c:
        dim_el.set("ref", f"A1:{get_column_letter(new_c)}{new_r}")


def _set_workbook_full_calc_on_load(wb_xml_bytes: bytes) -> bytes:
    root = LET.fromstring(wb_xml_bytes)
    cp = root.find(TAG_CALC_PR)
    if cp is None:
        cp = LET.SubElement(root, TAG_CALC_PR)
    cp.set("fullCalcOnLoad", "1")
    return LET.tostring(root, encoding="utf-8", xml_declaration=True)


_EXCEL_DATE_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")
_EXCEL_EPOCH = _date(1899, 12, 30)
_EXCEL_MIN_DATE = _date(1900, 3, 1)
_EXCEL_MAX_DATE = _date(9999, 12, 31)


def _parse_excel_date_serial(val: Any) -> Tuple[_date, int]:
    """把 date: true 的输入严格解析为 (日历日, Excel 1900 序列号)。

    仅接受严格 ISO 'YYYY-MM-DD' 字符串（strip 后）或 datetime.date（非 datetime）。
    拒绝 bool/int/斜杠格式/非法月日等，并限定 1900-03-01..9999-12-31 以规避
    Excel 1900 闰年 bug。序列号与 Excel ToOADate() 完全一致。
    """
    if isinstance(val, _datetime):
        raise ValueError(
            "date: true 仅接受严格 ISO 'YYYY-MM-DD' 字符串或 datetime.date，"
            f"不接受 datetime：{val!r}"
        )
    if isinstance(val, _date):
        dt = val
    elif isinstance(val, str):
        text = val.strip()
        if not _EXCEL_DATE_RE.match(text):
            raise ValueError(
                "date: true 仅接受严格 ISO 'YYYY-MM-DD' 字符串（如 2024-12-31），"
                f"非法日期：{val!r}"
            )
        try:
            y, m, d = int(text[0:4]), int(text[5:7]), int(text[8:10])
            dt = _date(y, m, d)
        except ValueError as exc:
            raise ValueError(
                f"date: true 日期不是合法日历日（{val!r}）：{exc}"
            ) from exc
    else:
        raise ValueError(
            "date: true 仅接受严格 ISO 'YYYY-MM-DD' 字符串或 datetime.date，"
            f"非法类型 {type(val).__name__}：{val!r}"
        )
    if not (_EXCEL_MIN_DATE <= dt <= _EXCEL_MAX_DATE):
        raise ValueError(
            "date: true 日期必须在 1900-03-01 至 9999-12-31 区间内"
            f"（规避 Excel 1900-02-29 闰年 bug），实得：{dt.isoformat()}"
        )
    return dt, (dt - _EXCEL_EPOCH).days


def _workbook_uses_date1904(wb_xml_bytes: bytes) -> bool:
    """检测 xl/workbook.xml 的 <workbookPr date1904="1|true"> 开关。"""
    if not wb_xml_bytes:
        return False
    parser = LET if LET is not None else None
    if parser is not None:
        root = parser.fromstring(wb_xml_bytes)
    else:
        import xml.etree.ElementTree as ET

        root = ET.fromstring(wb_xml_bytes)
    if root is None:
        return False
    wb_pr = root.find(NS_TAG + "workbookPr")
    if wb_pr is None:
        for elem in root.iter():
            if elem.tag == NS_TAG + "workbookPr" or elem.tag.endswith("}workbookPr"):
                wb_pr = elem
                break
    if wb_pr is None:
        return False
    raw = wb_pr.attrib.get("date1904")
    if raw is None:
        return False
    return str(raw).strip().lower() in ("1", "true")


def _values_exact_equal(
    expected: Any, is_text: bool, actual: Any, is_date: bool = False
) -> bool:
    if is_date:
        # expected 为 Excel 1900 序列号（int）；按日期语义严格比对，文本一律拒绝
        if isinstance(actual, bool):
            return False
        if isinstance(actual, _datetime):
            try:
                exp_date = _EXCEL_EPOCH + _timedelta(days=int(expected))
            except (TypeError, ValueError, OverflowError):
                return False
            return (
                actual.date() == exp_date
                and actual.hour == 0
                and actual.minute == 0
                and actual.second == 0
                and actual.microsecond == 0
            )
        if isinstance(actual, _date):
            try:
                exp_date = _EXCEL_EPOCH + _timedelta(days=int(expected))
            except (TypeError, ValueError, OverflowError):
                return False
            return actual == exp_date
        if isinstance(actual, (int, float, Decimal)):
            try:
                return Decimal(str(actual)) == Decimal(str(expected))
            except (InvalidOperation, ValueError, TypeError):
                return False
        if isinstance(actual, str):
            return False
        return False
    if expected is None:
        return actual is None
    if isinstance(expected, bool):
        return isinstance(actual, bool) and actual == expected
    if is_text:
        return isinstance(actual, str) and actual == str(expected)
    try:
        ed = Decimal(str(expected).strip())
        ad = Decimal(str(actual).strip())
        return ed == ad
    except (InvalidOperation, ValueError):
        return str(actual) == str(expected)


def _self_verify_patched_output(
    tpl_full: Path,
    out_full: Path,
    patched_xml_paths: Set[str],
    force_full_calc: bool,
    expected_writes: Dict[str, List[Tuple[int, int, Any, bool, bool]]],
    expected_formulas: Dict[str, Dict[Tuple[int, int], str]],
) -> Dict[str, Any]:
    """100% 正确率回读自检：校验非目标 ZIP 组件 CRC32、全部写入值及全部原公式零改动。"""
    crc_checked = 0
    with zipfile.ZipFile(tpl_full, "r") as zt, zipfile.ZipFile(out_full, "r") as zo:
        t_infos = {i.filename: i for i in zt.infolist()}
        o_infos = {i.filename: i for i in zo.infolist()}
        if set(t_infos.keys()) != set(o_infos.keys()):
            raise RuntimeError("自检失败：输出 ZIP 组件列表与原模板不一致。")
        for fname, ti in t_infos.items():
            if fname in patched_xml_paths:
                continue
            if force_full_calc and fname == "xl/workbook.xml":
                continue
            oi = o_infos[fname]
            if ti.CRC != oi.CRC or ti.file_size != oi.file_size:
                raise RuntimeError(f"自检失败：非目标组件 {fname} 字节校验不一致（模板被意外修改）。")
            crc_checked += 1

    # 快速回读：只加载受影响工作表的 calamine 值 + 直接解析受影响表 XML 公式；
    # 未受影响 ZIP 组件已在上方以 CRC32/大小逐一核对，无需再整本读一遍。
    if CalamineWorkbook is not None and expected_writes:
        try:
            with zipfile.ZipFile(out_full, "r") as zo_fast:
                entries_fast, _ = _resolve_sheet_xml_map(zo_fast)
                out_xml_map = {sn: xp for sn, _, xp in entries_fast}
                cwb = CalamineWorkbook.from_path(str(out_full))
                out_names = set(cwb.sheet_names)
                missing_sheets = [
                    sn for sn in expected_writes if sn not in out_xml_map or sn not in out_names
                ]
                if missing_sheets:
                    raise RuntimeError(f"自检失败：输出缺失工作表 {missing_sheets}。")
                verified_cells_fast = 0
                preserved_formulas_fast = 0
                for sname, items in expected_writes.items():
                    grid = _normalize_calamine_grid(
                        cwb.get_sheet_by_name(sname).to_python(skip_empty_area=False)
                    )
                    for r1, c1, exp_val, exp_is_text, exp_is_date in items:
                        act_val = (
                            grid[r1 - 1][c1 - 1]
                            if (r1 - 1 < len(grid) and c1 - 1 < len(grid[r1 - 1]))
                            else None
                        )
                        if not _values_exact_equal(
                            exp_val, exp_is_text, act_val, is_date=exp_is_date
                        ):
                            raise RuntimeError(
                                f"自检失败：{sname}!{get_column_letter(c1)}{r1} 写入回读不一致"
                                f"（预期 {exp_val!r}，实得 {act_val!r}）。"
                            )
                        verified_cells_fast += 1
                    fm_actual, _, _ = _extract_formulas_and_errors_from_xml(
                        zo_fast.read(out_xml_map[sname]),
                        want_formulas=True,
                        want_errors=False,
                    )
                    exp_fmap = expected_formulas.get(sname) or {}
                    if exp_fmap != fm_actual:
                        missing_f = set(exp_fmap.keys()) - set(fm_actual.keys())
                        changed_f = [k for k in exp_fmap if k in fm_actual and exp_fmap[k] != fm_actual[k]]
                        raise RuntimeError(
                            f"自检失败：{sname} 原模板公式出现差异（丢失 {len(missing_f)} 个，"
                            f"变动 {len(changed_f)} 个）。"
                        )
                    preserved_formulas_fast += len(exp_fmap)
            return {
                "selfVerified": True,
                "crcCheckedEntries": crc_checked,
                "verifiedCells": verified_cells_fast,
                "preservedFormulas": preserved_formulas_fast,
            }
        except RuntimeError:
            raise
        except Exception:
            # 快速回读遇引擎限制时回退下方全表回读（保持原门禁强度）
            pass

    # 校验受影响表的写入值与全部原公式
    sn_out, dg_out, fs_out, _ = read_workbook_values_and_sparse(out_full, need_formulas=True)
    if not sn_out:
        raise RuntimeError("自检失败：无法回读输出工作簿。")
    verified_cells = 0
    preserved_formulas = 0
    for sname, items in expected_writes.items():
        if sname not in dg_out:
            raise RuntimeError(f"自检失败：输出缺失工作表 {sname}。")
        grid = dg_out[sname]
        for r1, c1, exp_val, exp_is_text, exp_is_date in items:
            act_val = grid[r1 - 1][c1 - 1] if (r1 - 1 < len(grid) and c1 - 1 < len(grid[r1 - 1])) else None
            if not _values_exact_equal(
                exp_val, exp_is_text, act_val, is_date=exp_is_date
            ):
                raise RuntimeError(
                    f"自检失败：{sname}!{get_column_letter(c1)}{r1} 写入回读不一致（预期 {exp_val!r}，实得 {act_val!r}）。"
                )
            verified_cells += 1
        exp_fmap = expected_formulas.get(sname) or {}
        act_fmap = fs_out.get(sname) or {}
        if exp_fmap != act_fmap:
            missing = set(exp_fmap.keys()) - set(act_fmap.keys())
            changed = [k for k in exp_fmap if k in act_fmap and exp_fmap[k] != act_fmap[k]]
            raise RuntimeError(
                f"自检失败：{sname} 原模板公式出现差异（丢失 {len(missing)} 个，变动 {len(changed)} 个）。"
            )
        preserved_formulas += len(exp_fmap)

    return {
        "selfVerified": True,
        "crcCheckedEntries": crc_checked,
        "verifiedCells": verified_cells,
        "preservedFormulas": preserved_formulas,
    }


def patch_xlsx_values_fast(
    template_path: Path,
    output_path: Path,
    updates: Dict[str, List[Dict[str, Any]]],
    check_formulas: bool = True,
    force_full_calc: bool = True,
    verify_after: bool = True,
) -> Dict[str, Any]:
    """
    外科手术式更新指定工作表的值单元格：
      updates = {
        "Sheet1": [
          {"cell": "B3", "value": "000123", "text": True},
          {"row": 3, "col": 3, "value": "1234.56"}   # 1-based row/col
        ]
      }
    """
    if LET is None:
        raise RuntimeError("patch 需要安装 lxml。")
    tpl_full = template_path.resolve()
    out_full = output_path.resolve()
    if tpl_full == out_full:
        raise ValueError("output 不能与 template 相同，禁止直接改写原模板。")
    if not tpl_full.exists():
        raise FileNotFoundError(f"找不到模板文件：{tpl_full}")
    ext = tpl_full.suffix.lower()
    if ext not in (".xlsx", ".xlsm"):
        raise ValueError(f"仅支持 .xlsx/.xlsm：{tpl_full}")

    out_full.parent.mkdir(parents=True, exist_ok=True)
    written_cells = 0

    with zipfile.ZipFile(tpl_full, "r") as zin:
        entries, has_vba = _resolve_sheet_xml_map(zin)
        name_to_xml = {sn: xp for sn, _, xp in entries}
        missing_sheets = [sn for sn in updates.keys() if sn not in name_to_xml]
        if missing_sheets:
            raise KeyError(f"模板中找不到工作表：{missing_sheets}")

        has_date_op = any(
            isinstance(op, dict) and bool(op.get("date"))
            for ops in updates.values()
            if isinstance(ops, list)
            for op in ops
        )
        if has_date_op:
            try:
                wb_xml_bytes = zin.read("xl/workbook.xml")
            except KeyError:
                wb_xml_bytes = b""
            if _workbook_uses_date1904(wb_xml_bytes):
                raise ValueError(
                    "模板启用了 1904 日期系统（workbookPr date1904），"
                    "拒绝 date: true 写入（序列号会与 Excel 相差 1462 天/约 4 年）。"
                )

        xml_to_sheet = {name_to_xml[sn]: sn for sn in updates.keys()}
        patched_blobs: Dict[str, bytes] = {}
        expected_writes: Dict[str, List[Tuple[int, int, Any, bool, bool]]] = {}
        expected_formulas: Dict[str, Dict[Tuple[int, int], str]] = {}

        for xml_path, sname in xml_to_sheet.items():
            ops = updates[sname]
            if not ops:
                continue
            raw_tpl_xml = zin.read(xml_path)
            if verify_after:
                orig_fm, _, _ = _extract_formulas_and_errors_from_xml(
                    raw_tpl_xml, want_formulas=True, want_errors=False
                )
                expected_formulas[sname] = orig_fm
                expected_writes[sname] = []
            root = LET.fromstring(raw_tpl_xml)
            sdata = root.find(TAG_SHEET_DATA)
            if sdata is None:
                sdata = LET.SubElement(root, TAG_SHEET_DATA)
            merged_subs = _collect_merged_subcells(root) if check_formulas else set()

            # 建行/格索引（一次遍历，避免大表重复线性查找）
            row_map: Dict[int, Any] = {}
            for r_el in sdata:
                if r_el.tag == TAG_ROW and r_el.attrib.get("r"):
                    row_map[int(r_el.attrib["r"])] = r_el

            max_r_seen = 0
            max_c_seen = 0
            for op in ops:
                if "cell" in op and op["cell"]:
                    parsed = _parse_cell_ref(str(op["cell"]).upper().replace("$", ""))
                    if not parsed:
                        raise ValueError(f"非法单元格坐标：{op['cell']}")
                    r1, c1 = parsed
                else:
                    r1 = int(op["row"])
                    c1 = int(op["col"])
                if r1 < 1 or c1 < 1:
                    raise ValueError(f"单元格坐标须为 1-based 正整数：({r1}, {c1})")
                if check_formulas and (r1, c1) in merged_subs:
                    raise ValueError(f"禁止写入合并从属格：{sname}!{get_column_letter(c1)}{r1}")

                r_el = row_map.get(r1)
                if r_el is None:
                    r_el = _find_or_insert_row(sdata, r1)
                    row_map[r1] = r_el
                c_el = _find_or_insert_cell(r_el, r1, c1)

                if check_formulas and c_el.find(TAG_F) is not None:
                    raise ValueError(f"禁止覆盖原模板公式格：{sname}!{get_column_letter(c1)}{r1}")

                # 清空旧值节点但 100% 保留 s（样式）、r（坐标）等属性
                for child in list(c_el):
                    if child.tag in (TAG_V, TAG_IS):
                        c_el.remove(child)

                val = op.get("value")
                is_date = bool(op.get("date"))
                is_explicit_text = bool(op.get("text"))
                if is_date and is_explicit_text:
                    raise ValueError(
                        "date: true 与 text: true 不能同时设置："
                        f"{sname}!{get_column_letter(c1)}{r1}"
                    )
                if is_date:
                    _, serial = _parse_excel_date_serial(val)
                    c_el.attrib.pop("t", None)
                    v_el = LET.SubElement(c_el, TAG_V)
                    v_el.text = str(serial)
                    exp_val: Any = serial
                    is_text = False
                else:
                    is_text = is_explicit_text or (
                        isinstance(val, str) and not _looks_plain_number(val)
                    )
                    exp_val = val
                    if val is None:
                        c_el.attrib.pop("t", None)
                    elif isinstance(val, bool):
                        c_el.set("t", "b")
                        v_el = LET.SubElement(c_el, TAG_V)
                        v_el.text = "1" if val else "0"
                    elif is_text:
                        c_el.set("t", "inlineStr")
                        is_el = LET.SubElement(c_el, TAG_IS)
                        t_el = LET.SubElement(is_el, TAG_T)
                        t_el.set(f"{{{XML_NS}}}space", "preserve")
                        t_el.text = str(val)
                    else:
                        c_el.attrib.pop("t", None)
                        v_el = LET.SubElement(c_el, TAG_V)
                        v_el.text = str(val).strip()

                if verify_after:
                    expected_writes[sname].append((r1, c1, exp_val, is_text, is_date))
                written_cells += 1
                if r1 > max_r_seen:
                    max_r_seen = r1
                if c1 > max_c_seen:
                    max_c_seen = c1

            _update_sheet_dimension(root, max_r_seen, max_c_seen)
            patched_blobs[xml_path] = LET.tostring(root, encoding="utf-8", xml_declaration=True)

        # 其余 ZIP 组件字节级原样拷贝
        with zipfile.ZipFile(out_full, "w") as zout:
            for item in zin.infolist():
                if item.filename in patched_blobs:
                    zout.writestr(item, patched_blobs[item.filename])
                elif force_full_calc and item.filename == "xl/workbook.xml":
                    zout.writestr(item, _set_workbook_full_calc_on_load(zin.read(item.filename)))
                else:
                    zout.writestr(item, zin.read(item.filename))

    verify_info: Dict[str, Any] = {"selfVerified": False}
    if verify_after and patched_blobs:
        try:
            verify_info = _self_verify_patched_output(
                tpl_full,
                out_full,
                set(patched_blobs.keys()),
                force_full_calc,
                expected_writes,
                expected_formulas,
            )
        except Exception:
            try:
                out_full.unlink(missing_ok=True)
            except Exception:
                pass
            raise

    out_res = {
        "ok": True,
        "command": "patch",
        "templatePath": str(tpl_full),
        "outputPath": str(out_full),
        "writtenCells": written_cells,
        "patchedSheets": sorted(xml_to_sheet.values()),
        "hasVbaProject": has_vba,
    }
    out_res.update(verify_info)
    return out_res


def patch_xlsx_batch_fast(
    jobs: List[Dict[str, Any]],
    *,
    default_check_formulas: bool = True,
    default_force_full_calc: bool = True,
    default_verify_after: bool = True,
) -> Dict[str, Any]:
    """单进程批量无损补丁：逐 job 调用 patch_xlsx_values_fast，单任务异常隔离。"""
    batch_t0 = time.perf_counter()
    if not isinstance(jobs, list) or not jobs:
        return {
            "ok": False,
            "command": "patch-batch",
            "total": len(jobs) if isinstance(jobs, list) else 0,
            "passedCount": 0,
            "failedCount": 0,
            "elapsedMs": int(round((time.perf_counter() - batch_t0) * 1000)),
            "results": [],
            "error": "jobs 必须是非空列表" if not isinstance(jobs, list) else "jobs 不能为空",
        }

    results: List[Dict[str, Any]] = []
    passed = 0
    failed = 0
    for idx, job in enumerate(jobs):
        job_t0 = time.perf_counter()
        tpl_raw: Any = None
        out_raw: Any = None
        try:
            if not isinstance(job, dict):
                raise ValueError(f"job 必须是对象，实得 {type(job).__name__}")
            tpl_raw = job.get("template") or job.get("templatePath")
            out_raw = job.get("output") or job.get("outputPath")
            if not tpl_raw:
                raise ValueError("job 缺少 template/templatePath")
            if not out_raw:
                raise ValueError("job 缺少 output/outputPath")
            updates = job.get("updates")
            if not isinstance(updates, dict):
                raise ValueError("job 缺少 updates 字典")

            check_formulas = default_check_formulas
            if job.get("checkFormulas") is not None:
                check_formulas = bool(job.get("checkFormulas"))
            if job.get("noCheckFormulas"):
                check_formulas = False

            force_full_calc = default_force_full_calc
            if job.get("forceFullCalc") is not None:
                force_full_calc = bool(job.get("forceFullCalc"))
            if job.get("noForceCalc"):
                force_full_calc = False

            verify_after = default_verify_after
            if job.get("verifyAfter") is not None:
                verify_after = bool(job.get("verifyAfter"))
            if job.get("noVerify"):
                verify_after = False

            res = patch_xlsx_values_fast(
                template_path=Path(str(tpl_raw)),
                output_path=Path(str(out_raw)),
                updates=updates,
                check_formulas=check_formulas,
                force_full_calc=force_full_calc,
                verify_after=verify_after,
            )
            res["index"] = idx
            res["elapsedMs"] = int(round((time.perf_counter() - job_t0) * 1000))
            results.append(res)
            passed += 1
        except Exception as exc:
            failed += 1
            results.append(
                {
                    "index": idx,
                    "ok": False,
                    "templatePath": (
                        str(Path(str(tpl_raw)).resolve()) if tpl_raw else None
                    ),
                    "outputPath": (
                        str(Path(str(out_raw)).resolve()) if out_raw else None
                    ),
                    "error": str(exc),
                    "elapsedMs": int(round((time.perf_counter() - job_t0) * 1000)),
                }
            )

    total = len(jobs)
    return {
        "ok": failed == 0 and total > 0,
        "command": "patch-batch",
        "total": total,
        "passedCount": passed,
        "failedCount": failed,
        "elapsedMs": int(round((time.perf_counter() - batch_t0) * 1000)),
        "results": results,
    }


def _looks_plain_number(s: str) -> bool:
    t = s.strip()
    if not t:
        return False
    # 保前导零（如 "000123"）一律按文本处理
    if re.match(r"^-?0\d+", t):
        return False
    return bool(re.match(r"^-?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$", t))


def _sha256(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as fh:
        while True:
            b = fh.read(1024 * 1024)
            if not b:
                break
            h.update(b)
    return h.hexdigest()


def _cmd_patch(args: argparse.Namespace) -> int:
    manifest = json.loads(Path(args.manifest).read_text(encoding="utf-8-sig"))
    updates = manifest.get("updates") if isinstance(manifest, dict) and "updates" in manifest else manifest
    res = patch_xlsx_values_fast(
        template_path=Path(args.template),
        output_path=Path(args.output),
        updates=updates,
        check_formulas=not args.no_check_formulas,
        force_full_calc=True,
    )
    if args.recalc:
        import subprocess

        proc = subprocess.run(
            [
                "powershell",
                "-NoProfile",
                "-ExecutionPolicy",
                "Bypass",
                "-File",
                str(EXCEL_BATCH_PS1),
                "-Action",
                "recalc",
                "-WorkbookPath",
                str(Path(args.output).resolve()),
            ],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="ignore",
            timeout=180,
        )
        res["recalcOk"] = proc.returncode == 0
        if proc.returncode != 0:
            res["recalcError"] = (proc.stdout or proc.stderr or "").strip()[:400]
            res["ok"] = False
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0 if res["ok"] else 1


def _cmd_patch_batch(args: argparse.Namespace) -> int:
    manifest_path = Path(args.manifest).resolve()
    raw = json.loads(manifest_path.read_text(encoding="utf-8-sig"))
    if isinstance(raw, dict):
        jobs = raw.get("jobs")
    else:
        jobs = raw

    base_dir = manifest_path.parent
    resolved_jobs: Any = jobs
    if isinstance(jobs, list):
        resolved_jobs = []
        for job in jobs:
            if not isinstance(job, dict):
                resolved_jobs.append(job)
                continue
            new_job = dict(job)
            for key in ("template", "templatePath", "output", "outputPath"):
                if key in new_job and new_job[key] not in (None, ""):
                    p = Path(str(new_job[key]))
                    if not p.is_absolute():
                        p = base_dir / p
                    new_job[key] = str(p)
            resolved_jobs.append(new_job)

    res = patch_xlsx_batch_fast(
        resolved_jobs,
        default_check_formulas=not args.no_check_formulas,
    )
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0 if res.get("ok") else 1


def _cmd_engine_info(_: argparse.Namespace) -> int:
    print(
        json.dumps(
            {
                "calamineAvailable": CalamineWorkbook is not None,
                "lxmlAvailable": LET is not None,
                "excelBatchPath": str(EXCEL_BATCH_PS1),
            },
            ensure_ascii=False,
            indent=2,
        )
    )
    return 0


def main() -> int:
    import argparse

    parser = argparse.ArgumentParser(description="高速确定性 XLSX 读写与外科手术式 XML 值补丁工具")
    sub = parser.add_subparsers(dest="command", required=True)

    p_info = sub.add_parser("info", help="检测当前可用加速引擎")
    p_info.set_defaults(func=_cmd_engine_info)

    p_patch = sub.add_parser("patch", help="无损 ZIP/XML 值补丁写入（零 COM、保格式/公式/宏）")
    p_patch.add_argument("--template", required=True, help="原始模板 xlsx/xlsm")
    p_patch.add_argument("--output", required=True, help="输出副本 xlsx/xlsm（禁止与模板同路径）")
    p_patch.add_argument("--manifest", required=True, help="更新清单 JSON（{SheetName: [{cell|row+col, value, text?}]}）")
    p_patch.add_argument("--no-check-formulas", action="store_true", help="跳过公式/合并从属格保护（不建议）")
    p_patch.add_argument("--recalc", action="store_true", help="补丁后调用 excel_batch.ps1 -Action recalc 重算公式缓存")
    p_patch.set_defaults(func=_cmd_patch)

    p_pbatch = sub.add_parser("patch-batch", help="单进程批量无损补丁（逐任务异常隔离）")
    p_pbatch.add_argument("--manifest", required=True, help="批量补丁清单 JSON（{\"jobs\": [...]} 或顶层数组）")
    p_pbatch.add_argument("--no-check-formulas", action="store_true", help="跳过公式/合并从属格保护（不建议）")
    p_pbatch.set_defaults(func=_cmd_patch_batch)

    args = parser.parse_args()
    try:
        return args.func(args)
    except Exception as exc:
        print(json.dumps({"ok": False, "command": args.command, "error": str(exc)}, ensure_ascii=False, indent=2))
        return 1


if __name__ == "__main__":
    sys.exit(main())
