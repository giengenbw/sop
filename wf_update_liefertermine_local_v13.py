#!/usr/bin/env python3
# -*- coding: utf-8 -*-
r"""
本地版 V13：WF / AuftragsPSP -> Liefertermine Fahrgestelle gesamt.xlsx

目录：C:\NewProjectSOP
运行：
  第一阶段：python wf_update_liefertermine_local_v13.py
  第二阶段：python wf_update_liefertermine_local_v13.py --apply-approved --gesamt "Liefertermine Fahrgestelle gesamt_updated.xlsx" --out "Liefertermine Fahrgestelle gesamt_final.xlsx"

V13 重点修正：
1. 程序从不排序任何目标表，不重排行，不重建目标表。
2. 新 SOP / Differenz 列只在 SOP 区域处理，能够识别并复用今天的 SOP 列和其右侧 Differenz 列。
3. 不再用“距离今天最近”选择旧 SOP，而是选择今天之前日期最新的 SOP；不存在时才用最右侧 SOP。
4. 插列后立即重新识别所有列，避免列号偏移造成写错列。
5. 写入前后按 PSP 对所有非 SOP / Differenz 字段生成完整性快照。任何金额、备注、项目负责人等错位都会中止保存。
6. 保存到临时文件，重新打开并再次校验，通过后才原子替换正式输出。
7. 第二阶段 ADD 之前再次查重；新增行按表头名称写入，不依赖固定列号。
8. 修复重复 Differenz 列：仅复用今天 SOP 后紧邻的 Differenz；不会重复创建。
9. 修复公式变量名混用问题，统一使用 liefer_col。
10. Terminal 输出输入文件指纹、每条 SOP 状态、新项目候选、ADD 状态和完整性核验结果。
"""

from __future__ import annotations

import argparse
import copy
import datetime as dt
import hashlib
import os
import re
import shutil
import sys
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Set, Tuple

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

SCRIPT_DIR = Path(__file__).resolve().parent
DEFAULT_WF_PATTERN = "export-Datentabelle_*.xlsx"
DEFAULT_GESAMT_FILE = "Liefertermine Fahrgestelle gesamt.xlsx"
DEFAULT_OUTPUT_FILE = "Liefertermine Fahrgestelle gesamt_updated.xlsx"
TODAY = dt.date.today()

WF_MAIN_SHEET = "AuftragsPSP"
REVIEW_SHEET = "Review_NewProjects"
LOG_SHEET = "Automation_Log"
SOP_CHANGES_SHEET = "SOP_Changes"

TARGET_SHEETS = [
    "Liefertermine Fgst.",
    "München",
    "Koblenz BAAINBw",
    "69xLF10 BaWü",
]

# ---------------- 基础工具 ----------------

def msg(text: str) -> None:
    print(f"[{dt.datetime.now().strftime('%H:%M:%S')}] {text}", flush=True)


def to_text(value: Any) -> str:
    if value is None:
        return ""
    return re.sub(r"\s+", " ", str(value).replace("\xa0", " ").strip())


def norm_header(value: Any) -> str:
    text = to_text(value).lower().replace("\n", " ").replace("_", " ").replace("-", " ")
    text = re.sub(r"[^0-9a-zäöüß ]+", "", text)
    return re.sub(r"\s+", " ", text).strip()


def short_cell(value: Any, limit: int = 80) -> str:
    text = to_text(value)
    return text[: limit - 3] + "..." if len(text) > limit else text


def merge_suchbegriff_fzgtyp(suchbegriff: Any, fzg_typ: Any) -> str:
    base = to_text(suchbegriff)
    typ = to_text(fzg_typ)
    if not typ or typ.lower() in {"none", "nan", "#value!", "#n/a"}:
        return base
    if not base:
        return typ
    if typ.lower() in base.lower():
        return base
    return f"{base} / {typ}"


def clean_order(value: Any) -> str:
    text = to_text(value)
    if not text:
        return ""
    m = re.search(r"(?<!\d)(6\d{5,7})(?!\d)", text)
    if m:
        return m.group(1)
    digits = re.sub(r"\D", "", text)
    return digits if 6 <= len(digits) <= 8 and digits.startswith("6") else ""


def psp_tokens(value: Any) -> List[str]:
    return re.findall(r"\d{2}-\d{2}-\d{4,7}(?:-\d{1,2})?", to_text(value))


def normalize_project_key(value: Any) -> str:
    toks = psp_tokens(value)
    if not toks:
        return ""
    return re.sub(r"-(?:0|\d{2})$", "", toks[0])


def base10_project_key(value: Any) -> str:
    key = normalize_project_key(value)
    return key[:10] if re.match(r"^\d{2}-\d{2}-\d{6,7}$", key) else key


def psp_compare_keys(value: Any) -> Set[str]:
    keys: Set[str] = set()
    for tok in psp_tokens(value):
        key = normalize_project_key(tok)
        if key:
            keys.add(key)
            keys.add(base10_project_key(key))
    return keys


def header_map(ws, header_row: int = 1) -> Dict[str, int]:
    result: Dict[str, int] = {}
    for c in range(1, ws.max_column + 1):
        key = norm_header(ws.cell(header_row, c).value)
        if key and key not in result:
            result[key] = c
    return result


def find_col(headers: Dict[str, int], candidates: Iterable[str], contains: bool = False) -> Optional[int]:
    cands = [norm_header(x) for x in candidates]
    for key, col in headers.items():
        for cand in cands:
            if (contains and cand in key) or (not contains and cand == key):
                return col
    return None


def find_psp_col(ws) -> Optional[int]:
    hm = header_map(ws)
    return find_col(hm, ["psp element", "pspelement", "projekt"], contains=True)


def file_sha256(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for block in iter(lambda: f.read(1024 * 1024), b""):
            h.update(block)
    return h.hexdigest()


def print_file_identity(label: str, path: Path) -> None:
    stat = path.stat()
    modified = dt.datetime.fromtimestamp(stat.st_mtime).strftime("%Y-%m-%d %H:%M:%S")
    msg(f"{label}: {path.resolve()}")
    msg(f"{label} 大小={stat.st_size} bytes | 修改时间={modified} | SHA256={file_sha256(path)[:16]}...")

# ---------------- SOP / LT 列 ----------------

def parse_date_from_header(header: Any) -> Optional[dt.date]:
    text = to_text(header).replace("（", "(").replace("）", ")")
    m = re.search(r"(\d{1,2})[./](\d{1,2})(?:[./](\d{2,4}))?", text)
    if not m:
        return None
    day, month = int(m.group(1)), int(m.group(2))
    y = m.group(3)
    year = int(y) if y else TODAY.year
    if year < 100:
        year += 2000
    try:
        return dt.date(year, month, day)
    except ValueError:
        return None


def is_sop_header(value: Any) -> bool:
    return norm_header(value).startswith("sop")


def is_diff_header(value: Any) -> bool:
    h = norm_header(value)
    return "differenz" in h or "differrenz" in h or "sop lt" in h and "differ" in h


def find_previous_sop_col(ws) -> Optional[int]:
    candidates: List[Tuple[int, Optional[dt.date]]] = []
    for c in range(1, ws.max_column + 1):
        if is_sop_header(ws.cell(1, c).value):
            candidates.append((c, parse_date_from_header(ws.cell(1, c).value)))
    if not candidates:
        return None
    before_today = [(c, d) for c, d in candidates if d is not None and d < TODAY]
    if before_today:
        c, d = max(before_today, key=lambda x: (x[1], x[0]))
        msg(f"旧 SOP 列识别: {get_column_letter(c)} = {to_text(ws.cell(1, c).value)} | 日期={d}")
        return c
    undated = [c for c, d in candidates if d is None]
    if undated:
        c = max(undated)
        msg(f"旧 SOP 列识别: 使用最右侧无日期 SOP {get_column_letter(c)}")
        return c
    c, d = min(candidates, key=lambda x: (x[1] or dt.date.max, x[0]))
    msg(f"警告: 没有今天之前的 SOP，使用 {get_column_letter(c)} = {to_text(ws.cell(1, c).value)}")
    return c


def find_today_sop_col(ws) -> Optional[int]:
    for c in range(1, ws.max_column + 1):
        if is_sop_header(ws.cell(1, c).value) and parse_date_from_header(ws.cell(1, c).value) == TODAY:
            return c
    return None


def find_liefertermin_col(ws) -> Optional[int]:
    hm = header_map(ws)
    cols = [c for h, c in hm.items() if h.startswith("liefertermin")]
    return min(cols) if cols else None


def excel_diff_formula(sop_col: int, lt_col: int, row: int) -> str:
    sop = f"{get_column_letter(sop_col)}{row}"
    lt = f"{get_column_letter(lt_col)}{row}"
    parsed = (
        f'IF(ISNUMBER({lt}),{lt},'
        f'DATE(VALUE(MID({lt},FIND(".",{lt})+4,4)),'
        f'VALUE(MID({lt},FIND(".",{lt})+1,2)),'
        f'VALUE(LEFT({lt},FIND(".",{lt})-1))))'
    )
    return f'=IFERROR(IF(OR({sop}="",{lt}=""),"",{sop}-{parsed}),"")'


def copy_cell_style(src, dst) -> None:
    if src.has_style:
        dst._style = copy.copy(src._style)
    dst.number_format = src.number_format
    dst.alignment = copy.copy(src.alignment)
    dst.font = copy.copy(src.font)
    dst.fill = copy.copy(src.fill)
    dst.border = copy.copy(src.border)
    dst.protection = copy.copy(src.protection)


def ensure_today_sop_columns(ws) -> Tuple[int, int]:
    """创建或复用今天 SOP 和其紧邻的 Differenz。此函数不删除任何既有列。"""
    previous = find_previous_sop_col(ws)
    if previous is None:
        raise ValueError(f"{ws.title}: 找不到 SOP 列")

    today_col = find_today_sop_col(ws)
    if today_col is None:
        # 在旧 SOP 之后插入。如果旧 SOP 后已有 Differenz，仍插在 SOP 后，旧 Differenz整体右移。
        ws.insert_cols(previous + 1, 2)
        today_col = previous + 1
        diff_col = previous + 2
        ws.cell(1, today_col).value = f"SOP ({TODAY.strftime('%d.%m.%Y')})"
        ws.cell(1, diff_col).value = "Differenz (SOP - LT)"
        copy_cell_style(ws.cell(1, previous), ws.cell(1, today_col))
        copy_cell_style(ws.cell(1, previous), ws.cell(1, diff_col))
        for r in range(2, ws.max_row + 1):
            copy_cell_style(ws.cell(r, previous), ws.cell(r, today_col))
            copy_cell_style(ws.cell(r, previous), ws.cell(r, diff_col))
            ws.cell(r, today_col).value = ws.cell(r, previous).value
        msg(f"新增 SOP 区域: {get_column_letter(today_col)} / {get_column_letter(diff_col)}")
    else:
        if today_col < ws.max_column and is_diff_header(ws.cell(1, today_col + 1).value):
            diff_col = today_col + 1
        else:
            ws.insert_cols(today_col + 1, 1)
            diff_col = today_col + 1
            ws.cell(1, diff_col).value = "Differenz (SOP - LT)"
            copy_cell_style(ws.cell(1, today_col), ws.cell(1, diff_col))
            for r in range(2, ws.max_row + 1):
                copy_cell_style(ws.cell(r, today_col), ws.cell(r, diff_col))
        msg(f"复用 SOP 区域: {get_column_letter(today_col)} / {get_column_letter(diff_col)}")

    ws.column_dimensions[get_column_letter(today_col)].width = 14
    ws.column_dimensions[get_column_letter(diff_col)].width = 18
    return today_col, diff_col

# ---------------- 文件定位 ----------------

def resolve_wf_path(value: Optional[str]) -> Path:
    if value:
        p = Path(value)
        files = [x for x in p.glob(DEFAULT_WF_PATTERN) if not x.name.startswith("~$")] if p.is_dir() else [p]
    else:
        files = [x for x in SCRIPT_DIR.glob(DEFAULT_WF_PATTERN) if not x.name.startswith("~$")]
    files = [x for x in files if x.exists()]
    if not files:
        raise FileNotFoundError(f"没有找到 WF 文件: {SCRIPT_DIR / DEFAULT_WF_PATTERN}")
    return max(files, key=lambda x: x.stat().st_mtime)


def resolve_gesamt_path(value: Optional[str]) -> Path:
    if value:
        p = Path(value)
        return p / DEFAULT_GESAMT_FILE if p.is_dir() else p
    return SCRIPT_DIR / DEFAULT_GESAMT_FILE


def resolve_output_path(value: Optional[str]) -> Path:
    return Path(value) if value else SCRIPT_DIR / DEFAULT_OUTPUT_FILE


def backup_file(path: Path) -> Path:
    if not path.exists():
        raise FileNotFoundError(str(path))
    d = path.parent / "backup"
    d.mkdir(exist_ok=True)
    stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
    dst = d / f"{path.stem}_backup_{stamp}{path.suffix}"
    shutil.copy2(path, dst)
    return dst

# ---------------- 完整性保护 ----------------

def stable_value(value: Any) -> Tuple[str, str]:
    if isinstance(value, dt.datetime):
        return ("datetime", value.isoformat())
    if isinstance(value, dt.date):
        return ("date", value.isoformat())
    if value is None:
        return ("none", "")
    return (type(value).__name__, str(value))


def column_identities(ws) -> Dict[int, Tuple[str, int]]:
    counts: Dict[str, int] = {}
    result: Dict[int, Tuple[str, int]] = {}
    for c in range(1, ws.max_column + 1):
        raw = ws.cell(1, c).value
        h = norm_header(raw)
        if not h:
            continue
        counts[h] = counts.get(h, 0) + 1
        result[c] = (h, counts[h])
    return result


def protected_snapshot(ws) -> Dict[str, Dict[Tuple[str, int], Tuple[str, str]]]:
    psp_col = find_psp_col(ws)
    if not psp_col:
        raise ValueError(f"{ws.title}: 完整性检查找不到 PSP 列")
    ids = column_identities(ws)
    protected = {
        c: ident for c, ident in ids.items()
        if not is_sop_header(ws.cell(1, c).value) and not is_diff_header(ws.cell(1, c).value)
    }
    snap: Dict[str, Dict[Tuple[str, int], Tuple[str, str]]] = {}
    duplicates: Set[str] = set()
    for r in range(2, ws.max_row + 1):
        psp = to_text(ws.cell(r, psp_col).value)
        if not psp:
            continue
        if psp in snap:
            duplicates.add(psp)
            continue
        snap[psp] = {ident: stable_value(ws.cell(r, c).value) for c, ident in protected.items()}
    if duplicates:
        raise ValueError(f"{ws.title}: PSP 不唯一，无法安全校验: {sorted(duplicates)[:10]}")
    return snap


def compare_snapshots(sheet: str, before, after, allow_missing: bool = False) -> None:
    errors: List[str] = []
    common_psp = set(before) & set(after)
    if not allow_missing:
        missing = set(before) - set(after)
        if missing:
            errors.append(f"PSP 丢失 {len(missing)} 条: {sorted(missing)[:5]}")
    for psp in sorted(common_psp):
        b, a = before[psp], after[psp]
        common_fields = set(b) & set(a)
        for field in common_fields:
            if b[field] != a[field]:
                errors.append(f"PSP={psp} | Feld={field} | Alt={b[field]} | Neu={a[field]}")
                if len(errors) >= 15:
                    break
        if len(errors) >= 15:
            break
    if errors:
        raise RuntimeError(
            f"完整性检查失败: {sheet} 的非 SOP 数据发生变化。输出已阻止。\n" + "\n".join(errors)
        )
    msg(f"完整性检查通过: {sheet} | PSP={len(common_psp)} | 非 SOP 字段未发生错位")


def snapshot_targets(wb) -> Dict[str, Any]:
    return {s: protected_snapshot(wb[s]) for s in TARGET_SHEETS if s in wb.sheetnames}

# ---------------- WF 读取 ----------------

def read_wf_records(wf_path: Path) -> List[Dict[str, Any]]:
    msg(f"读取 WF: {wf_path}")
    wb = load_workbook(wf_path, data_only=True, read_only=True, keep_links=False)
    if WF_MAIN_SHEET not in wb.sheetnames:
        raise ValueError(f"找不到 Sheet {WF_MAIN_SHEET}; 当前={wb.sheetnames}")
    ws = wb[WF_MAIN_SHEET]
    rows = ws.iter_rows(values_only=True)
    header = None
    header_row = 0
    for idx, row in enumerate(rows, 1):
        joined = " | ".join(norm_header(v) for v in row)
        if "projektdefinition" in joined and "psp" in joined:
            header, header_row = row, idx
            break
        if idx >= 30:
            break
    if header is None:
        wb.close()
        raise ValueError("WF 中没有找到表头")
    hm = {norm_header(v): i for i, v in enumerate(header) if to_text(v)}

    def idx(cands: Iterable[str]) -> Optional[int]:
        wanted = {norm_header(x) for x in cands}
        for h, i in hm.items():
            if h in wanted:
                return i
        return None

    cp = idx(["projektdefinition"])
    cpsp = idx(["psp element prod", "psp element", "psp red"])
    cn = idx(["kunde", "suchbegriff"])
    cs = idx(["sop"])
    co = idx(["auftrag"])
    ct = idx(["fzg typ"])
    cf = idx(["fremdfertigung"])
    cfg = idx(["fg-nr.", "fg nr", "fg-nr", "fg nr."])
    missing = [n for n, c in [("Projektdefinition", cp), ("PSP", cpsp), ("Kunde", cn), ("SOP", cs)] if c is None]
    if missing:
        wb.close()
        raise ValueError(f"WF 缺少列: {missing}")

    records: List[Dict[str, Any]] = []
    for excel_row, row in enumerate(rows, header_row + 1):
        def get(i: Optional[int]) -> Any:
            return "" if i is None or i >= len(row) else row[i]
        proj, psp, name = to_text(get(cp)), to_text(get(cpsp)), to_text(get(cn))
        if not proj and not psp and not name:
            continue
        if not name or name.lower() in {"kein projekt", "nan", "none"}:
            continue
        if "kein projekt" in f"{proj} {psp} {name}".lower():
            continue
        key = normalize_project_key(proj or psp)
        if not key:
            continue
        records.append({
            "project_key": key,
            "project_base10": base10_project_key(key),
            "projektdefinition": proj,
            "psp": psp,
            "suchbegriff": name,
            "auftrag": clean_order(get(co)) or clean_order(name),
            "sop": get(cs),
            "fzg_typ": to_text(get(ct)),
            "fg_nr": to_text(get(cfg)),
            "fremdfertigung": to_text(get(cf)),
            "wf_row": excel_row,
        })
    wb.close()
    msg(f"WF 有效记录: {len(records)}")
    return records


def build_sop_maps(records):
    exact: Dict[str, List[Dict[str, Any]]] = {}
    fallback: Dict[str, List[Dict[str, Any]]] = {}
    for rec in records:
        if rec.get("sop") in (None, ""):
            continue
        keys: List[str] = []
        for source in (rec.get("project_key"), rec.get("psp"), rec.get("projektdefinition")):
            key = normalize_project_key(source)
            if key and key not in keys:
                keys.append(key)
        for key in keys:
            exact.setdefault(key, []).append(rec)
            fallback.setdefault(base10_project_key(key), []).append(rec)
    return exact, fallback


def extract_seq_from_psp(value: Any) -> Optional[int]:
    text = to_text(value)
    m = re.search(r"^(\d{2}-\d{2}-\d{4})(\d{2})\d?(?:-|$)", text)
    if m:
        return int(m.group(2))
    m = re.search(r"^\d{2}-\d{2}-(\d{4})(?:-|$)", text)
    return int(m.group(1)[-2:]) if m else None


def extract_seq_from_name(value: Any) -> Optional[int]:
    first = to_text(value).split("/")[0]
    m = re.search(r"(?:^|\s)(\d{1,3})(?:\s*$)", first)
    return int(m.group(1)) if m else None


def resolve_sop_for_target_row(psp_value, such_value, auftrag_value, exact_sop, fallback_sop):
    keys = psp_compare_keys(psp_value)
    if not keys:
        return None, "", "NO_KEY"
    full = sorted([k for k in keys if re.match(r"^\d{2}-\d{2}-\d{6,7}$", k)], key=len, reverse=True)
    bases = sorted({base10_project_key(k) for k in keys if base10_project_key(k)}, key=len, reverse=True)
    candidates: List[Dict[str, Any]] = []
    matched = ""
    for key in full:
        if exact_sop.get(key):
            candidates, matched = exact_sop[key][:], key
            break
    if not candidates:
        for key in bases:
            found = exact_sop.get(key) or fallback_sop.get(key)
            if found:
                candidates, matched = found[:], key
                break
    candidates = [x for x in candidates if x.get("sop") not in (None, "")]
    if not candidates:
        return None, matched, "NO_CANDIDATE"
    if len(candidates) == 1:
        return candidates[0]["sop"], matched, "UNIQUE_KEY"

    seq = extract_seq_from_psp(psp_value) or extract_seq_from_name(such_value)
    if seq is not None:
        matches = [x for x in candidates if extract_seq_from_psp(x.get("psp")) == seq or extract_seq_from_name(x.get("suchbegriff")) == seq]
        if len(matches) == 1:
            return matches[0]["sop"], matched, f"SEQ={seq:02d}"
        if matches:
            candidates = matches

    order = clean_order(such_value) or clean_order(auftrag_value)
    if order:
        matches = [x for x in candidates if x.get("auftrag") == order or clean_order(x.get("suchbegriff")) == order]
        if len(matches) == 1:
            return matches[0]["sop"], matched, f"AUFTRAG={order}"
        if matches:
            candidates = matches

    by_sop = {to_text(x.get("sop")): x for x in candidates}
    if len(by_sop) == 1:
        x = next(iter(by_sop.values()))
        return x["sop"], matched, "UNIQUE_SOP_AFTER_FILTER"
    return None, matched, f"AMBIGUOUS_{len(candidates)}"

# ---------------- Sheet 输出 ----------------

def ensure_fresh_sheet(wb, name: str):
    if name in wb.sheetnames:
        ws = wb[name]
        if ws.max_row:
            ws.delete_rows(1, ws.max_row)
    else:
        ws = wb.create_sheet(name)
    return ws


def style_header_sheet(ws, widths: List[int]) -> None:
    fill = PatternFill("solid", fgColor="1F4E78")
    side = Side(style="thin", color="D9E1F2")
    for cell in ws[1]:
        cell.fill = fill
        cell.font = Font(color="FFFFFF", bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for row in ws.iter_rows():
        for cell in row:
            cell.border = Border(bottom=side)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    for i, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = width
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def collect_existing_keys(wb):
    all_psp: Set[str] = set()
    exact_psp: Set[str] = set()
    orders: Set[str] = set()
    for sheet in TARGET_SHEETS:
        if sheet not in wb.sheetnames:
            continue
        ws = wb[sheet]
        hm = header_map(ws)
        cp = find_col(hm, ["psp element", "pspelement", "projekt"], contains=True)
        co = find_col(hm, ["auftragsnr", "auftragsnummer", "auftrag"], contains=True)
        cs = find_col(hm, ["suchbegriff"], contains=True)
        for r in range(2, ws.max_row + 1):
            if cp:
                val = ws.cell(r, cp).value
                all_psp.update(psp_compare_keys(val))
                key = normalize_project_key(val)
                if key:
                    exact_psp.add(key)
            for col in (co, cs):
                if col:
                    order = clean_order(ws.cell(r, col).value)
                    if order:
                        orders.add(order)
    return all_psp, exact_psp, orders


def write_review_sheet(wb, new_records):
    template = wb["Liefertermine Fgst."]
    ws = ensure_fresh_sheet(wb, REVIEW_SHEET)
    ws.cell(1, 1).value = "Action ADD/NO"
    copy_cell_style(template.cell(1, 1), ws.cell(1, 1))
    ws.cell(1, 1).fill = PatternFill("solid", fgColor="FCE4D6")
    ws.cell(1, 1).font = Font(bold=True)
    ws.column_dimensions["A"].width = 14
    for c in range(1, template.max_column + 1):
        d = c + 1
        ws.cell(1, d).value = template.cell(1, c).value
        copy_cell_style(template.cell(1, c), ws.cell(1, d))
        ws.column_dimensions[get_column_letter(d)].width = template.column_dimensions[get_column_letter(c)].width or 12
    hm = header_map(ws)
    cp = find_col(hm, ["psp element", "pspelement", "projekt"], contains=True)
    cs = find_col(hm, ["suchbegriff"], contains=True)
    co = find_col(hm, ["auftragsnr", "auftragsnummer", "auftrag"], contains=True)
    ca = find_col(hm, ["artikelnummer"], contains=True)
    cb = find_col(hm, ["bemerkung"], contains=True)
    sop = find_today_sop_col(ws) or find_previous_sop_col(ws)
    template_row = 2 if template.max_row >= 2 else 1
    for idx, rec in enumerate(new_records, 1):
        r = idx + 1
        for c in range(1, template.max_column + 1):
            copy_cell_style(template.cell(template_row, c), ws.cell(r, c + 1))
        ws.cell(r, 1).value = ""
        if cp: ws.cell(r, cp).value = rec.get("psp") or rec.get("projektdefinition") or rec.get("project_key")
        if cs: ws.cell(r, cs).value = merge_suchbegriff_fzgtyp(rec.get("suchbegriff"), rec.get("fzg_typ"))
        if co: ws.cell(r, co).value = rec.get("auftrag")
        if ca: ws.cell(r, ca).value = rec.get("fg_nr")
        if sop: ws.cell(r, sop).value = rec.get("sop")
        if cb: ws.cell(r, cb).value = "Bitte mit Vivian prüfen"
        msg(f"新项目候选 {idx}: PSP={rec.get('psp') or rec.get('projektdefinition')} | Auftrag={rec.get('auftrag')} | SOP={short_cell(rec.get('sop'))}")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def write_sop_changes_sheet(wb, changes):
    ws = ensure_fresh_sheet(wb, SOP_CHANGES_SHEET)
    ws.append(["Sheet", "Excel Row", "Matched Key", "PSP/Projekt", "Suchbegriff", "Auftrag", "Alter SOP", "Neuer SOP", "Status"])
    for x in changes:
        ws.append([x["sheet"], x["row"], x["matched_key"], x["psp"], x["suchbegriff"], x["auftrag"], x["old_sop"], x["new_sop"], x["status"]])
    style_header_sheet(ws, [22, 10, 22, 20, 46, 16, 20, 20, 14])


def update_sop_in_targets(wb, exact_sop, fallback_sop):
    changes = []
    matched_count = 0
    for sheet in TARGET_SHEETS:
        if sheet not in wb.sheetnames:
            msg(f"跳过不存在的 Sheet: {sheet}")
            continue
        ws = wb[sheet]
        old_sop_col = find_previous_sop_col(ws)
        if old_sop_col is None or find_psp_col(ws) is None:
            msg(f"SOP 更新跳过 {sheet}: 找不到 PSP 或旧 SOP")
            continue
        new_sop_col, diff_col = ensure_today_sop_columns(ws)
        # 关键修复：插列以后全部重新识别，不使用旧列号加偏移量。
        hm = header_map(ws)
        cp = find_col(hm, ["psp element", "pspelement", "projekt"], contains=True)
        cl = find_liefertermin_col(ws)
        cs = find_col(hm, ["suchbegriff"], contains=True)
        co = find_col(hm, ["auftragsnr", "auftragsnummer", "auftrag"], contains=True)
        old_sop_col = find_previous_sop_col(ws)
        new_sop_col = find_today_sop_col(ws)
        if not cp or not old_sop_col or not new_sop_col:
            raise RuntimeError(f"{sheet}: 插列后无法重新识别关键列")
        msg(f"开始 SOP 检查: {sheet} | Alt={get_column_letter(old_sop_col)} | Neu={get_column_letter(new_sop_col)} | Diff={get_column_letter(diff_col)}")
        for r in range(2, ws.max_row + 1):
            psp = ws.cell(r, cp).value
            such = ws.cell(r, cs).value if cs else ""
            auftrag = ws.cell(r, co).value if co else ""
            new_sop, key, method = resolve_sop_for_target_row(psp, such, auftrag, exact_sop, fallback_sop)
            if new_sop is None:
                if method.startswith("AMBIGUOUS"):
                    msg(f"SOP 跳过-多候选: {sheet} Zeile {r} | Key={key} | {method} | PSP={short_cell(psp, 30)}")
                continue
            old_sop = ws.cell(r, old_sop_col).value
            status = "UNCHANGED" if to_text(old_sop) == to_text(new_sop) else "CHANGED"
            ws.cell(r, new_sop_col).value = new_sop
            if cl:
                ws.cell(r, diff_col).value = excel_diff_formula(new_sop_col, cl, r)
                ws.cell(r, diff_col).number_format = "0"
            matched_count += 1
            msg(f"SOP {status}: {sheet} Zeile {r} | Key={key} | Method={method} | Alt={short_cell(old_sop, 20)} | Neu={short_cell(new_sop, 20)}")
            if status == "CHANGED":
                changes.append({"sheet": sheet, "row": r, "matched_key": f"{key} [{method}]", "psp": psp, "suchbegriff": such, "auftrag": auftrag, "old_sop": old_sop, "new_sop": new_sop, "status": status})
    return changes, matched_count


def write_log(wb, rows: List[List[Any]]) -> None:
    ws = ensure_fresh_sheet(wb, LOG_SHEET)
    for row in rows:
        ws.append(row)
    ws.column_dimensions["A"].width = 34
    ws.column_dimensions["B"].width = 100


def safe_save_and_verify(wb, out_path: Path, expected_snapshots: Dict[str, Any]) -> Path:
    out_path.parent.mkdir(parents=True, exist_ok=True)
    temp = out_path.with_name(f".{out_path.stem}.v13_tmp{out_path.suffix}")
    if temp.exists():
        temp.unlink()
    msg(f"先保存临时文件: {temp}")
    wb.save(temp)
    wb.close()
    check = load_workbook(temp, data_only=False, keep_links=False)
    try:
        for sheet, before in expected_snapshots.items():
            if sheet not in check.sheetnames:
                raise RuntimeError(f"保存后 Sheet 丢失: {sheet}")
            compare_snapshots(sheet, before, protected_snapshot(check[sheet]))
    finally:
        check.close()
    if out_path.exists():
        out_path.unlink()
    os.replace(temp, out_path)
    msg(f"安全保存完成: {out_path}")
    return out_path

# ---------------- 主流程 ----------------

def prepare_review_and_update_sop(wf_path: Path, gesamt_path: Path, out_path: Path) -> Path:
    msg("开始第一阶段 V13")
    if out_path.resolve() == gesamt_path.resolve():
        raise ValueError("输出文件不能覆盖输入总表")
    print_file_identity("WF", wf_path)
    print_file_identity("总表输入", gesamt_path)
    wf_backup = backup_file(wf_path)
    gesamt_backup = backup_file(gesamt_path)
    records = read_wf_records(wf_path)
    exact_sop, fallback_sop = build_sop_maps(records)
    wb = load_workbook(gesamt_path, data_only=False, keep_links=False)
    before = snapshot_targets(wb)
    all_psp, exact_psp, orders = collect_existing_keys(wb)
    new_records = []
    seen: Set[Tuple[str, str]] = set()
    for rec in records:
        order = rec.get("auftrag") or clean_order(rec.get("suchbegriff"))
        key = rec.get("project_key", "")
        base = rec.get("project_base10", "")
        duplicate = bool(order and order in orders) or bool(key and key in exact_psp) or bool(not order and base and base in all_psp)
        token = (key, order)
        if not duplicate and token not in seen:
            new_records.append(rec)
            seen.add(token)
    write_review_sheet(wb, new_records)
    changes, matched = update_sop_in_targets(wb, exact_sop, fallback_sop)
    # 内存中先校验一次。
    for sheet, snap in before.items():
        compare_snapshots(sheet, snap, protected_snapshot(wb[sheet]))
    write_sop_changes_sheet(wb, changes)
    write_log(wb, [
        ["Zeitpunkt", dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")],
        ["Version", "V13"],
        ["WF-Datei", str(wf_path.resolve())],
        ["Gesamt-Datei", str(gesamt_path.resolve())],
        ["WF Backup", str(wf_backup)],
        ["Gesamt Backup", str(gesamt_backup)],
        ["Neue Kandidaten", len(new_records)],
        ["SOP matched/geprueft", matched],
        ["SOP wirklich geaendert", len(changes)],
        ["Integritaetspruefung", "OK - keine Nicht-SOP-Felder veraendert"],
    ])
    return safe_save_and_verify(wb, out_path, before)


def apply_approved(gesamt_path: Path, out_path: Path, target_sheet: str = "Liefertermine Fgst.") -> Path:
    msg("开始第二阶段 V13: 应用 ADD")
    if out_path.resolve() == gesamt_path.resolve():
        raise ValueError("输出文件不能覆盖输入文件")
    print_file_identity("ADD 输入", gesamt_path)
    backup = backup_file(gesamt_path)
    wb = load_workbook(gesamt_path, data_only=False, keep_links=False)
    if REVIEW_SHEET not in wb.sheetnames or target_sheet not in wb.sheetnames:
        raise ValueError(f"找不到 {REVIEW_SHEET} 或目标 Sheet {target_sheet}")
    before = snapshot_targets(wb)
    review, target = wb[REVIEW_SHEET], wb[target_sheet]
    rh, th = header_map(review), header_map(target)
    action = find_col(rh, ["action addno"], contains=False)
    if action is None:
        raise ValueError("Review 中找不到 Action ADD/NO")
    col_map = {rc: th[key] for key, rc in rh.items() if rc != action and key in th}
    if not col_map:
        raise ValueError("Review 和目标表没有匹配表头")

    # ADD 前实时查重。
    all_psp, exact_psp, orders = collect_existing_keys(wb)
    r_psp = find_col(rh, ["psp element", "pspelement", "projekt"], contains=True)
    r_order = find_col(rh, ["auftragsnr", "auftragsnummer", "auftrag"], contains=True)
    r_such = find_col(rh, ["suchbegriff"], contains=True)
    added = skipped = 0
    for r in range(2, review.max_row + 1):
        act = to_text(review.cell(r, action).value).upper()
        if act != "ADD":
            if act: skipped += 1
            continue
        psp_val = review.cell(r, r_psp).value if r_psp else ""
        order = clean_order(review.cell(r, r_order).value if r_order else "") or clean_order(review.cell(r, r_such).value if r_such else "")
        key = normalize_project_key(psp_val)
        if (key and key in exact_psp) or (order and order in orders):
            skipped += 1
            msg(f"ADD 跳过-已存在: Review Row {r} | PSP={psp_val} | Auftrag={order}")
            continue
        next_row = target.max_row + 1
        style_row = max(2, next_row - 1)
        for c in range(1, target.max_column + 1):
            copy_cell_style(target.cell(style_row, c), target.cell(next_row, c))
            target.cell(next_row, c).value = None
        for rc, tc in col_map.items():
            target.cell(next_row, tc).value = review.cell(r, rc).value
        if key: exact_psp.add(key)
        if order: orders.add(order)
        added += 1
        msg(f"ADD 成功: Review Row {r} -> {target_sheet} Zeile {next_row} | PSP={psp_val} | Auftrag={order}")

    # 非目标 Sheet 必须完全不变；目标 Sheet 的旧 PSP 也必须不变。
    for sheet, snap in before.items():
        compare_snapshots(sheet, snap, protected_snapshot(wb[sheet]), allow_missing=False)
    log = wb[LOG_SHEET] if LOG_SHEET in wb.sheetnames else wb.create_sheet(LOG_SHEET)
    log.append([])
    log.append(["Apply ADD Zeitpunkt", dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")])
    log.append(["Version", "V13"])
    log.append(["Backup", str(backup)])
    log.append(["Hinzugefuegte ADD-Projekte", added])
    log.append(["Uebersprungene Projekte", skipped])
    log.append(["Ziel-Sheet", target_sheet])
    return safe_save_and_verify(wb, out_path, before)


def main() -> int:
    parser = argparse.ArgumentParser(description="V13: sicherer lokaler SOP-Update für Liefertermine Fahrgestelle")
    parser.add_argument("--wf", default=None, help="WF 文件或文件夹")
    parser.add_argument("--gesamt", default=None, help="总表文件或文件夹")
    parser.add_argument("--out", default=None, help="输出文件")
    parser.add_argument("--apply-approved", action="store_true", help="应用 Review 中 Action=ADD 的项目")
    parser.add_argument("--target-sheet", default="Liefertermine Fgst.", help="ADD 目标 Sheet")
    args = parser.parse_args()
    try:
        gesamt = resolve_gesamt_path(args.gesamt)
        out = resolve_output_path(args.out)
        msg(f"脚本目录: {SCRIPT_DIR}")
        if args.apply_approved:
            result = apply_approved(gesamt, out, args.target_sheet)
        else:
            wf = resolve_wf_path(args.wf)
            result = prepare_review_and_update_sop(wf, gesamt, out)
        msg(f"完成。输出文件: {result}")
        return 0
    except Exception as exc:
        print("\n程序出错：", file=sys.stderr)
        print(str(exc), file=sys.stderr)
        print("\nV13 已阻止输出。请使用 backup 文件夹中的原始备份检查。", file=sys.stderr)
        print("建议检查：Excel 文件是否关闭、输入文件是否正确、PSP 是否重复、是否有写入权限。", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
