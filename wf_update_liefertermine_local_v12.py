#!/usr/bin/env python3
# -*- coding: utf-8 -*-
r"""
本地版 V12：WF / AuftragsPSP -> Liefertermine Fahrgestelle gesamt.xlsx

目录：C:\NewProjectSOP
运行：python wf_update_liefertermine_local_v12.py

V12 修正点：
1. München / Koblenz BAAINBw / 69xLF10 BaWü 等批量项目，不再只按 base Projektdefinition 套同一个 SOP。
2. 同 key 多候选时，优先按 6 开头 Auftrag 匹配，再按 PSP/项目号序号匹配。
3. 四个目标表都会新增/复用今天日期的 SOP 列，并在右侧新增/复用 Differenz (SOP - LT)。
4. Review_NewProjects 会对四个目标表同时按 PSP 精确 key 和 Suchbegriff/Auftragsnr. 中 6 开头 Auftrag 查重。
5. Terminal 输出每条 SOP 检查、跳过原因、新项目候选、ADD 是否成功。
"""

from __future__ import annotations

import argparse
import copy
import datetime as dt
import re
import shutil
import sys
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Tuple

from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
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

# ---------------------------------------------------------------------------
# 基础工具
# ---------------------------------------------------------------------------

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




def merge_suchbegriff_fzgtyp(suchbegriff: Any, fzg_typ: Any) -> str:
    """把 Fzg-Typ 合并到 Suchbegriff。

    例：
    - Guangzhou / 6630705 + Z6 -> Guangzhou / 6630705 / Z6
    - HLF München/Augsburg 已经在 Suchbegriff 中时，不重复追加
    - Fzg-Typ 为空、#VALUE!、None 时，不追加
    """
    base_text = to_text(suchbegriff)
    typ_text = to_text(fzg_typ)

    if not typ_text or typ_text.lower() in {"none", "nan", "#value!", "#n/a"}:
        return base_text
    if not base_text:
        return typ_text

    # 避免重复，例如 Suchbegriff 已经包含 Z6 或 HLF München/Augsburg。
    if typ_text.lower() in base_text.lower():
        return base_text

    return f"{base_text} / {typ_text}"

def short_cell(value: Any, limit: int = 80) -> str:
    text = to_text(value)
    return text[:limit - 3] + "..." if len(text) > limit else text


def clean_order(value: Any) -> str:
    """提取 6 开头的 Auftrag，例如 6606645。"""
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


def psp_compare_keys(value: Any) -> set[str]:
    keys = set()
    for tok in psp_tokens(value):
        k = normalize_project_key(tok)
        if k:
            keys.add(k)
            keys.add(base10_project_key(k))
    return keys


def header_map(ws, header_row: int = 1) -> Dict[str, int]:
    return {
        norm_header(ws.cell(header_row, c).value): c
        for c in range(1, ws.max_column + 1)
        if to_text(ws.cell(header_row, c).value)
    }


def find_col(headers: Dict[str, int], candidates: Iterable[str], contains: bool = False) -> Optional[int]:
    cands = [norm_header(c) for c in candidates]
    for key, col in headers.items():
        for cand in cands:
            if (contains and cand in key) or (not contains and cand == key):
                return col
    return None

# ---------------------------------------------------------------------------
# SOP / Liefertermin 列识别
# ---------------------------------------------------------------------------

def parse_date_from_header(header: str) -> Optional[dt.date]:
    text = to_text(header).replace("（", "(").replace("）", ")")
    m = re.search(r"(\d{1,2})[./](\d{1,2})(?:[./](\d{2,4}))?", text)
    if not m:
        return None
    day = int(m.group(1))
    month = int(m.group(2))
    year_text = m.group(3)
    year = int(year_text) if year_text else TODAY.year
    if year < 100:
        year += 2000
    try:
        return dt.date(year, month, day)
    except ValueError:
        return None


def find_sop_col(headers: Dict[str, int], raw_headers: Optional[Dict[int, Any]] = None) -> Optional[int]:
    candidates = []
    for key, col in headers.items():
        if not key.startswith("sop"):
            continue
        raw = raw_headers.get(col, key) if raw_headers else key
        d = parse_date_from_header(str(raw)) or parse_date_from_header(key)
        candidates.append((col, raw, d))
    if not candidates:
        return None
    dated = [x for x in candidates if x[2] is not None]
    if dated:
        dated.sort(key=lambda x: (abs((x[2] - TODAY).days), -x[0]))
        col, raw, d = dated[0]
        msg(f"SOP 列识别: 选择列 {get_column_letter(col)} = {to_text(raw)}，日期 {d} 距今天最近")
        return col
    col, raw, _ = max(candidates, key=lambda x: x[0])
    msg(f"SOP 列识别: 未找到日期，使用最右侧 SOP 列 {get_column_letter(col)} = {to_text(raw)}")
    return col


def find_liefertermin_col(headers: Dict[str, int]) -> Optional[int]:
    cols = [col for key, col in headers.items() if key.startswith("liefertermin")]
    return min(cols) if cols else None




def excel_diff_formula(sop_col: int, lt_col: int, row: int) -> str:
    """生成 Differenz (SOP - LT) 公式。

    支持 Liefertermin 为 Excel 日期，或以 dd.mm.yyyy 开头且后面带文字的文本，
    例如 "01.05.2026 (AZG)" / "01.06.2026 (Kutina)"。
    如果 Liefertermin 是 "am Lager (AZG)" 这类没有日期的文本，则显示空白。
    """
    sop_l = get_column_letter(sop_col)
    lt_l = get_column_letter(lt_col)
    sop_ref = f"{sop_l}{row}"
    lt_ref = f"{lt_l}{row}"
    parsed_lt = (
        f'IF(ISNUMBER({lt_ref}),{lt_ref},'
        f'DATE(VALUE(MID({lt_ref},FIND(".",{lt_ref})+4,4)),'
        f'VALUE(MID({lt_ref},FIND(".",{lt_ref})+1,2)),'
        f'VALUE(LEFT({lt_ref},FIND(".",{lt_ref})-1))))'
    )
    return f'=IFERROR(IF(OR({sop_ref}="",{lt_ref}=""),"",{sop_ref}-{parsed_lt}),"")'

def copy_cell_style(src, dst) -> None:
    if src.has_style:
        dst._style = copy.copy(src._style)
    dst.number_format = src.number_format
    dst.alignment = copy.copy(src.alignment)
    dst.font = copy.copy(src.font)
    dst.fill = copy.copy(src.fill)
    dst.border = copy.copy(src.border)


def create_or_get_new_sop_columns(ws, old_sop_col: int, liefer_col: Optional[int]) -> Tuple[int, int, int]:
    """在 old_sop_col 右侧创建/复用新 SOP 和差值列。

    返回：new_sop_col, diff_col, inserted_count
    """
    new_sop_header = f"SOP ({TODAY.strftime('%d.%m.%Y')})"
    diff_header = "Differenz (SOP - LT)"

    existing_sop_col = None
    for c in range(1, ws.max_column + 1):
        if norm_header(ws.cell(1, c).value).startswith("sop") and parse_date_from_header(str(ws.cell(1, c).value)) == TODAY:
            existing_sop_col = c
            break

    inserted_count = 0
    if existing_sop_col:
        new_sop_col = existing_sop_col
        next_header = norm_header(ws.cell(1, new_sop_col + 1).value) if new_sop_col + 1 <= ws.max_column else ""
        if "differenz" in next_header or "differrenz" in next_header:
            diff_col = new_sop_col + 1
        else:
            ws.insert_cols(new_sop_col + 1, 1)
            inserted_count = 1
            diff_col = new_sop_col + 1
            ws.cell(1, diff_col).value = diff_header
            copy_cell_style(ws.cell(1, new_sop_col), ws.cell(1, diff_col))
        msg(f"SOP 新列已存在，复用列 {get_column_letter(new_sop_col)} = {to_text(ws.cell(1, new_sop_col).value)}")
    else:
        ws.insert_cols(old_sop_col + 1, 2)
        inserted_count = 2
        new_sop_col = old_sop_col + 1
        diff_col = old_sop_col + 2
        ws.cell(1, new_sop_col).value = new_sop_header
        ws.cell(1, diff_col).value = diff_header
        copy_cell_style(ws.cell(1, old_sop_col), ws.cell(1, new_sop_col))
        if diff_col + 1 <= ws.max_column:
            copy_cell_style(ws.cell(1, diff_col + 1), ws.cell(1, diff_col))
        else:
            copy_cell_style(ws.cell(1, new_sop_col), ws.cell(1, diff_col))
        msg(f"已新增列: {get_column_letter(new_sop_col)} = {new_sop_header}, {get_column_letter(diff_col)} = {diff_header}")

    for r in range(2, ws.max_row + 1):
        copy_cell_style(ws.cell(r, old_sop_col), ws.cell(r, new_sop_col))
        copy_cell_style(ws.cell(r, new_sop_col), ws.cell(r, diff_col))
        if ws.cell(r, new_sop_col).value in (None, ""):
            ws.cell(r, new_sop_col).value = ws.cell(r, old_sop_col).value
        if liefer_col:
            sop_l = get_column_letter(new_sop_col)
            lt_l = get_column_letter(liefer_col)
            ws.cell(r, diff_col).value = excel_diff_formula(new_sop_col, liefer_col if 'liefer_col' in locals() else col_liefer, r)
            ws.cell(r, diff_col).number_format = '0'

    ws.column_dimensions[get_column_letter(new_sop_col)].width = max(ws.column_dimensions[get_column_letter(old_sop_col)].width or 12, 14)
    ws.column_dimensions[get_column_letter(diff_col)].width = 18
    return new_sop_col, diff_col, inserted_count

# ---------------------------------------------------------------------------
# 文件定位与备份
# ---------------------------------------------------------------------------

def resolve_wf_path(value: Optional[str]) -> Path:
    files: List[Path]
    if value:
        p = Path(value)
        files = [x for x in p.glob(DEFAULT_WF_PATTERN) if not x.name.startswith("~$")] if p.is_dir() else [p]
    else:
        files = [x for x in SCRIPT_DIR.glob(DEFAULT_WF_PATTERN) if not x.name.startswith("~$")]
    if not files:
        raise FileNotFoundError(f"没有找到 WF 文件：{SCRIPT_DIR / DEFAULT_WF_PATTERN}")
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
    backup_dir = path.parent / "backup"
    backup_dir.mkdir(exist_ok=True)
    stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
    dst = backup_dir / f"{path.stem}_backup_{stamp}{path.suffix}"
    shutil.copy2(path, dst)
    return dst

# ---------------------------------------------------------------------------
# WF 读取和 SOP 候选匹配
# ---------------------------------------------------------------------------

def read_wf_records(wf_path: Path) -> List[Dict[str, Any]]:
    msg(f"读取 WF: {wf_path}")
    wb = load_workbook(wf_path, data_only=True, read_only=True, keep_links=False)
    if WF_MAIN_SHEET not in wb.sheetnames:
        raise ValueError(f"找不到 Sheet: {WF_MAIN_SHEET}; 当前 Sheet: {wb.sheetnames}")
    ws = wb[WF_MAIN_SHEET]
    rows_iter = ws.iter_rows(values_only=True)

    header_values = None
    header_row_num = None
    for idx, row in enumerate(rows_iter, start=1):
        normalized = [norm_header(v) for v in row]
        joined = " | ".join(normalized)
        if "projektdefinition" in joined and "psp" in joined:
            header_values = row
            header_row_num = idx
            break
        if idx >= 30:
            break
    if header_values is None or header_row_num is None:
        wb.close()
        raise ValueError("WF 中没有找到 AuftragsPSP 的表头行。")

    hm = {norm_header(v): i for i, v in enumerate(header_values) if to_text(v)}
    msg(f"WF 表头行: {header_row_num}")

    def idx_col(candidates: Iterable[str]) -> Optional[int]:
        cands = [norm_header(c) for c in candidates]
        for key, i in hm.items():
            if key in cands:
                return i
        return None

    col_proj = idx_col(["projektdefinition"])
    col_psp = idx_col(["psp element prod", "psp element", "psp red"])
    col_name = idx_col(["kunde", "suchbegriff"])
    col_sop = idx_col(["sop"])
    col_order = idx_col(["auftrag"])
    col_typ = idx_col(["fzg typ"])
    col_fremd = idx_col(["fremdfertigung"])
    col_fg_nr = idx_col(["fg-nr.", "fg nr", "fg-nr", "fg nr."])
    missing = [n for n, c in [("Projektdefinition", col_proj), ("PSP", col_psp), ("Kunde/Suchbegriff", col_name), ("SOP", col_sop)] if c is None]
    if missing:
        wb.close()
        raise ValueError(f"WF 缺少列: {missing}; headers={list(hm.keys())[:40]}")

    records: List[Dict[str, Any]] = []
    for excel_row, row in enumerate(rows_iter, start=header_row_num + 1):
        if excel_row % 500 == 0:
            msg(f"WF 读取进度: 第 {excel_row} 行，已识别 {len(records)} 条有效记录")

        def get(i: Optional[int]) -> Any:
            return "" if i is None or i >= len(row) else row[i]

        proj = to_text(get(col_proj))
        psp = to_text(get(col_psp))
        name = to_text(get(col_name))
        sop = get(col_sop)
        order_raw = get(col_order)
        if not proj and not psp and not name:
            continue
        if not name or name.lower() in {"kein projekt", "nan", "none"}:
            continue
        if "kein projekt" in (proj + " " + psp + " " + name).lower():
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
            "auftrag": clean_order(order_raw) or clean_order(name),
            "sop": sop,
            "fzg_typ": to_text(get(col_typ)),
            "fg_nr": to_text(get(col_fg_nr)),
            "fremdfertigung": to_text(get(col_fremd)),
            "wf_row": excel_row,
        })
    wb.close()
    msg(f"WF 有效记录: {len(records)}")
    return records


def build_sop_maps(records: List[Dict[str, Any]]) -> Tuple[Dict[str, List[Dict[str, Any]]], Dict[str, List[Dict[str, Any]]]]:
    exact: Dict[str, List[Dict[str, Any]]] = {}
    fallback: Dict[str, List[Dict[str, Any]]] = {}
    for rec in records:
        if rec.get("sop") in (None, ""):
            continue

        # Koblenz old batch: Projektdefinition 可能都是 00-23-0200，
        # 但 PSP-Element-Prod 是 00-23-0200104 / 00-23-0200114 等，
        # 所以必须同时用 PSP-Element-Prod 建 exact index。
        keys = []
        for source in (rec.get("project_key"), rec.get("psp"), rec.get("projektdefinition")):
            k = normalize_project_key(source)
            if k and k not in keys:
                keys.append(k)

        for k in keys:
            exact.setdefault(k, []).append(rec)
            b = base10_project_key(k)
            if b:
                fallback.setdefault(b, []).append(rec)
    return exact, fallback


def extract_seq_from_psp(value: Any) -> Optional[int]:
    text = to_text(value)
    # München: 00-24-011101-07 -> 01
    # Koblenz old pattern: 00-23-0200104 -> 10, trailing 4 is not the vehicle sequence.
    m = re.search(r"^(\d{2}-\d{2}-\d{4})(\d{2})\d?(?:-|$)", text)
    if m:
        try:
            return int(m.group(2))
        except ValueError:
            pass
    # Koblenz newer single project: 00-26-0211-05 -> 11
    m = re.search(r"^\d{2}-\d{2}-(\d{4})(?:-|$)", text)
    if m:
        try:
            return int(m.group(1)[-2:])
        except ValueError:
            return None
    return None


def extract_seq_from_name(value: Any) -> Optional[int]:
    first_part = to_text(value).split("/")[0]
    m = re.search(r"(?:^|\s)(\d{1,3})(?:\s*$)", first_part)
    if not m:
        return None
    try:
        return int(m.group(1))
    except ValueError:
        return None


def resolve_sop_for_target_row(psp_value: Any, such_value: Any, auftrag_value: Any,
                               exact_sop: Dict[str, List[Dict[str, Any]]],
                               fallback_sop: Dict[str, List[Dict[str, Any]]]) -> Tuple[Optional[Any], str, str]:
    keys = psp_compare_keys(psp_value)
    if not keys:
        return None, "", "NO_KEY"
    full_keys = sorted([k for k in keys if re.match(r"^\d{2}-\d{2}-\d{6,7}$", k)], key=len, reverse=True)
    base_keys = sorted({base10_project_key(k) for k in keys if base10_project_key(k)}, key=len, reverse=True)

    candidates: List[Dict[str, Any]] = []
    matched_key = ""
    for k in full_keys:
        if exact_sop.get(k):
            candidates = exact_sop[k][:]
            matched_key = k
            break
    if not candidates:
        for k in base_keys:
            if exact_sop.get(k) or fallback_sop.get(k):
                candidates = (exact_sop.get(k) or fallback_sop.get(k))[:]
                matched_key = k
                break
    candidates = [c for c in candidates if c.get("sop") not in (None, "")]
    if not candidates:
        return None, matched_key, "NO_CANDIDATE"
    if len(candidates) == 1:
        return candidates[0].get("sop"), matched_key, "UNIQUE_KEY"

    # 批量项目先按序号匹配，再按 Auftrag 匹配。
    # Koblenz old batch 中很多行 Suchbegriff 都含同一个 Auftrag 6595583，
    # 但真正区分车辆的是 Koblenz BAAINBw 10 / 11 / 12 或 PSP 00-23-0200104 的 10。
    target_seq = extract_seq_from_psp(psp_value) or extract_seq_from_name(such_value)
    if target_seq is not None:
        matches = [
            c for c in candidates
            if extract_seq_from_psp(c.get("psp")) == target_seq
            or extract_seq_from_name(c.get("suchbegriff")) == target_seq
        ]
        if len(matches) == 1:
            return matches[0].get("sop"), matched_key, f"SEQ={target_seq:02d}"
        if len(matches) > 1:
            candidates = matches

    target_order = clean_order(such_value) or clean_order(auftrag_value)
    if target_order:
        matches = [c for c in candidates if c.get("auftrag") == target_order or clean_order(c.get("suchbegriff")) == target_order]
        if len(matches) == 1:
            return matches[0].get("sop"), matched_key, f"AUFTRAG={target_order}"
        if len(matches) > 1:
            candidates = matches

    unique = {}
    for c in candidates:
        unique[to_text(c.get("sop"))] = c
    if len(unique) == 1:
        c = next(iter(unique.values()))
        return c.get("sop"), matched_key, "UNIQUE_SOP_AFTER_FILTER"
    return None, matched_key, f"AMBIGUOUS_{len(candidates)}"

# ---------------------------------------------------------------------------
# 查重和写入 Sheet
# ---------------------------------------------------------------------------

def collect_existing_keys(wb) -> Tuple[set[str], set[str], set[str]]:
    existing_psp_all: set[str] = set()
    existing_psp_exact: set[str] = set()
    existing_orders: set[str] = set()
    for sheet in TARGET_SHEETS:
        if sheet not in wb.sheetnames:
            msg(f"跳过不存在的 Sheet: {sheet}")
            continue
        ws = wb[sheet]
        hm = header_map(ws, 1)
        col_psp = find_col(hm, ["psp element", "pspelement", "projekt"], contains=True)
        col_order = find_col(hm, ["auftragsnr", "auftragsnummer", "auftrag"], contains=True)
        col_such = find_col(hm, ["suchbegriff"], contains=True)
        for r in range(2, ws.max_row + 1):
            if col_psp:
                psp_value = ws.cell(r, col_psp).value
                existing_psp_all.update(psp_compare_keys(psp_value))
                exact = normalize_project_key(psp_value)
                if exact:
                    existing_psp_exact.add(exact)
            if col_order:
                order = clean_order(ws.cell(r, col_order).value)
                if order:
                    existing_orders.add(order)
            if col_such:
                order = clean_order(ws.cell(r, col_such).value)
                if order:
                    existing_orders.add(order)
        msg(f"已扫描查重 Sheet: {sheet} | PSP精确={len(existing_psp_exact)} | PSP比较={len(existing_psp_all)} | Auftrag={len(existing_orders)}")
    return existing_psp_all, existing_psp_exact, existing_orders


def ensure_fresh_sheet(wb, name: str):
    if name in wb.sheetnames:
        ws = wb[name]
        ws.delete_rows(1, ws.max_row)
    else:
        ws = wb.create_sheet(name)
    return ws


def style_header_sheet(ws, widths: List[int]) -> None:
    header_fill = PatternFill("solid", fgColor="1F4E78")
    thin_gray = Side(style="thin", color="D9E1F2")
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = Font(color="FFFFFF", bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=ws.max_column):
        for cell in row:
            cell.border = Border(bottom=thin_gray)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    for idx, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = width
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def write_review_sheet(wb, new_records: List[Dict[str, Any]]) -> None:
    """生成接近 'Liefertermine Fgst.' 格式的 Review_NewProjects。

    A 列为 Action ADD/NO；B 列开始复制 Liefertermine Fgst. 的表头和样式。
    这样 Vivian 确认后，可以更方便地追加到总表。
    """
    if "Liefertermine Fgst." not in wb.sheetnames:
        raise ValueError("找不到模板 Sheet: Liefertermine Fgst.")

    template_ws = wb["Liefertermine Fgst."]
    ws = ensure_fresh_sheet(wb, REVIEW_SHEET)

    # A 列为确认列。
    ws.cell(1, 1).value = "Action ADD/NO"
    copy_cell_style(template_ws.cell(1, 1), ws.cell(1, 1))
    ws.cell(1, 1).fill = PatternFill("solid", fgColor="FCE4D6")
    ws.cell(1, 1).font = Font(bold=True)
    ws.column_dimensions["A"].width = 14

    # B 列开始复制 Liefertermine Fgst. 的完整表头。
    for c in range(1, template_ws.max_column + 1):
        dst_col = c + 1
        ws.cell(1, dst_col).value = template_ws.cell(1, c).value
        copy_cell_style(template_ws.cell(1, c), ws.cell(1, dst_col))
        src_letter = get_column_letter(c)
        dst_letter = get_column_letter(dst_col)
        ws.column_dimensions[dst_letter].width = template_ws.column_dimensions[src_letter].width or 12

    review_hm = header_map(ws, 1)

    def review_col(candidates: Iterable[str], contains: bool = True) -> Optional[int]:
        return find_col(review_hm, candidates, contains=contains)

    col_psp = review_col(["psp element", "pspelement", "projekt"])
    col_such = review_col(["suchbegriff"])
    col_auftrag = review_col(["auftragsnr", "auftragsnummer", "auftrag"])
    col_artikel = review_col(["artikelnummer"])
    col_sop = find_sop_col(review_hm, {c: ws.cell(1, c).value for c in range(1, ws.max_column + 1)})
    col_bem = review_col(["bemerkung"], contains=True)

    for idx, rec in enumerate(new_records, start=1):
        r = idx + 1
        # 复制模板第二行的样式，让 Review 看起来像总表。
        template_row = 2 if template_ws.max_row >= 2 else 1
        for c in range(1, template_ws.max_column + 1):
            copy_cell_style(template_ws.cell(template_row, c), ws.cell(r, c + 1))
        copy_cell_style(ws.cell(1, 1), ws.cell(r, 1))
        ws.cell(r, 1).value = ""

        if col_psp:
            ws.cell(r, col_psp).value = rec.get("psp") or rec.get("projektdefinition") or rec.get("project_key")
        if col_such:
            ws.cell(r, col_such).value = merge_suchbegriff_fzgtyp(rec.get("suchbegriff"), rec.get("fzg_typ"))
        if col_auftrag:
            ws.cell(r, col_auftrag).value = rec.get("auftrag")
        if col_artikel:
            ws.cell(r, col_artikel).value = rec.get("fg_nr")
        if col_sop:
            ws.cell(r, col_sop).value = rec.get("sop")
        if col_bem:
            existing = to_text(ws.cell(r, col_bem).value)
            note = "Bitte mit Vivian prüfen"
            ws.cell(r, col_bem).value = f"{existing} | {note}" if existing else note

        msg(
            f"新项目候选 {idx}: PSP={rec.get('psp') or rec.get('projektdefinition')} | "
            f"Auftrag={rec.get('auftrag')} | SOP={short_cell(rec.get('sop'))} | {short_cell(merge_suchbegriff_fzgtyp(rec.get('suchbegriff'), rec.get('fzg_typ')))}"
        )

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

def write_sop_changes_sheet(wb, changes: List[Dict[str, Any]]) -> None:
    ws = ensure_fresh_sheet(wb, SOP_CHANGES_SHEET)
    ws.append(["Sheet", "Excel Row", "Matched Key", "PSP/Projekt", "Suchbegriff", "Auftrag", "Alter SOP", "Neuer SOP", "Status"])
    for ch in changes:
        ws.append([ch["sheet"], ch["row"], ch["matched_key"], ch["psp"], ch["suchbegriff"], ch["auftrag"], ch["old_sop"], ch["new_sop"], ch["status"]])
    style_header_sheet(ws, [22, 10, 20, 18, 46, 16, 20, 20, 14])


def update_sop_in_targets(wb, exact_sop: Dict[str, List[Dict[str, Any]]], fallback_sop: Dict[str, List[Dict[str, Any]]]) -> Tuple[List[Dict[str, Any]], int]:
    changed_rows: List[Dict[str, Any]] = []
    matched_count = 0
    for sheet in TARGET_SHEETS:
        if sheet not in wb.sheetnames:
            continue
        ws = wb[sheet]
        hm = header_map(ws, 1)
        raw_hm = {c: ws.cell(1, c).value for c in range(1, ws.max_column + 1)}
        col_psp = find_col(hm, ["psp element", "pspelement", "projekt"], contains=True)
        old_sop_col = find_sop_col(hm, raw_hm)
        col_liefer = find_liefertermin_col(hm)
        col_such = find_col(hm, ["suchbegriff"], contains=True)
        col_auftrag = find_col(hm, ["auftragsnr", "auftragsnummer", "auftrag"], contains=True)
        if not col_psp or not old_sop_col:
            msg(f"SOP 更新跳过 {sheet}: 找不到 PSP 或 SOP 列")
            continue
        if not col_liefer:
            msg(f"注意: {sheet} 未找到 Liefertermin 列，差值列会创建但不写公式")
        msg(f"开始检查 SOP Sheet: {sheet}")
        msg(f"旧 SOP 列: {get_column_letter(old_sop_col)} = {to_text(ws.cell(1, old_sop_col).value)}")
        if col_liefer:
            msg(f"Liefertermin 列: {get_column_letter(col_liefer)} = {to_text(ws.cell(1, col_liefer).value)}")
        new_sop_col, diff_col, inserted_count = create_or_get_new_sop_columns(ws, old_sop_col, col_liefer)

        if inserted_count:
            def shift(col: Optional[int]) -> Optional[int]:
                return col + inserted_count if col and col > old_sop_col else col
            col_psp = shift(col_psp)
            col_liefer = shift(col_liefer)
            col_such = shift(col_such)
            col_auftrag = shift(col_auftrag)

        msg(f"本次写入新 SOP 列: {get_column_letter(new_sop_col)}；差值列: {get_column_letter(diff_col)}")
        for r in range(2, ws.max_row + 1):
            psp_value = ws.cell(r, col_psp).value
            such = ws.cell(r, col_such).value if col_such else ""
            auftrag = ws.cell(r, col_auftrag).value if col_auftrag else ""
            new_sop, matched_key, method = resolve_sop_for_target_row(psp_value, such, auftrag, exact_sop, fallback_sop)
            if new_sop is None:
                if method.startswith("AMBIGUOUS"):
                    msg(f"SOP 跳过-多候选: {sheet} Zeile {r} | Key={matched_key} | Method={method} | PSP={short_cell(psp_value,30)} | {short_cell(such,60)}")
                continue
            old_sop = ws.cell(r, old_sop_col).value
            same = to_text(old_sop) == to_text(new_sop)
            status = "UNCHANGED" if same else "CHANGED"
            matched_count += 1
            ws.cell(r, new_sop_col).value = new_sop
            if col_liefer:
                sop_l = get_column_letter(new_sop_col)
                lt_l = get_column_letter(col_liefer)
                ws.cell(r, diff_col).value = excel_diff_formula(new_sop_col, liefer_col if 'liefer_col' in locals() else col_liefer, r)
                ws.cell(r, diff_col).number_format = '0'
            msg(f"SOP {status}: {sheet} Zeile {r} | Key={matched_key} | Method={method} | PSP={short_cell(psp_value,30)} | Alt={short_cell(old_sop,25)} | Neu={short_cell(new_sop,25)} | 写入列={get_column_letter(new_sop_col)} | 差值列={get_column_letter(diff_col)} | {short_cell(such,60)}")
            if not same:
                changed_rows.append({"sheet": sheet, "row": r, "matched_key": f"{matched_key} [{method}]", "psp": psp_value, "suchbegriff": such, "auftrag": auftrag, "old_sop": old_sop, "new_sop": new_sop, "status": status})
        msg(f"完成 SOP Sheet: {sheet}")
    return changed_rows, matched_count


def write_log(wb, wf_path: Path, gesamt_path: Path, backups: List[Path], new_count: int, sop_changed_count: int, sop_matched_count: int, added: int) -> None:
    ws = ensure_fresh_sheet(wb, LOG_SHEET)
    rows = [["Zeitpunkt", dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")], ["WF-Datei", str(wf_path)], ["Gesamt-Datei", str(gesamt_path)]]
    for idx, b in enumerate(backups, 1):
        rows.append([f"Backup {idx}", str(b)])
    rows += [["Neue Kandidaten", new_count], ["SOP matched/geprueft", sop_matched_count], ["SOP wirklich geaendert", sop_changed_count], ["Hinzugefuegte ADD-Projekte", added], ["SOP Change Sheet", SOP_CHANGES_SHEET]]
    for row in rows:
        ws.append(row)
    for col in range(1, 4):
        ws.column_dimensions[get_column_letter(col)].width = 34

# ---------------------------------------------------------------------------
# 主流程
# ---------------------------------------------------------------------------

def prepare_review_and_update_sop(wf_path: Path, gesamt_path: Path, out_path: Path) -> Path:
    msg("开始第一阶段：生成 Review_NewProjects + 更新 SOP")
    if out_path.exists() and out_path.resolve() == gesamt_path.resolve():
        raise ValueError("输出文件不能直接覆盖原始总表。请使用不同的 --out 文件名。")
    wf_backup = backup_file(wf_path)
    gesamt_backup = backup_file(gesamt_path)
    msg(f"已备份 WF: {wf_backup}")
    msg(f"已备份总表: {gesamt_backup}")
    records = read_wf_records(wf_path)
    exact_sop, fallback_sop = build_sop_maps(records)
    msg(f"打开总表: {gesamt_path}")
    wb = load_workbook(gesamt_path)
    existing_psp_all, existing_psp_exact, existing_orders = collect_existing_keys(wb)
    msg(f"总表已有 PSP精确 keys: {len(existing_psp_exact)}, PSP比较 keys: {len(existing_psp_all)}, Auftragsnummer: {len(existing_orders)}")

    new_records: List[Dict[str, Any]] = []
    seen: set[Tuple[str, str]] = set()
    msg("开始筛选新项目候选")
    for rec in records:
        order = rec.get("auftrag", "") or clean_order(rec.get("suchbegriff"))
        project_key = rec.get("project_key", "")
        base_key = rec.get("project_base10", "")
        exists_by_order = bool(order and order in existing_orders)
        exists_by_exact_psp = bool(project_key and project_key in existing_psp_exact)
        exists_by_base_without_order = bool((not order) and base_key and base_key in existing_psp_all)
        dupe_key = (project_key, order)
        if not (exists_by_order or exists_by_exact_psp or exists_by_base_without_order) and dupe_key not in seen:
            new_records.append(rec)
            seen.add(dupe_key)
    write_review_sheet(wb, new_records)
    msg(f"新项目候选已写入 {REVIEW_SHEET}: {len(new_records)} 条")

    sop_changes, sop_matched_count = update_sop_in_targets(wb, exact_sop, fallback_sop)
    write_sop_changes_sheet(wb, sop_changes)
    msg(f"SOP 匹配检查数量: {sop_matched_count}")
    msg(f"SOP 实际修改数量: {len(sop_changes)}，已写入 Sheet: {SOP_CHANGES_SHEET}")
    write_log(wb, wf_path, gesamt_path, [wf_backup, gesamt_backup], len(new_records), len(sop_changes), sop_matched_count, 0)
    msg(f"保存输出文件，可能需要几分钟: {out_path}")
    wb.save(out_path)
    wb.close()
    msg("第一阶段完成")
    return out_path


def apply_approved(gesamt_path: Path, out_path: Path, target_sheet: str = "Liefertermine Fgst.") -> Path:
    """把 Review_NewProjects 中 Action=ADD 的行追加到目标 Sheet。

    支持 V10 的 Review 格式：A 列 Action，B 列开始为 Liefertermine Fgst. 风格数据列。
    写入时按表头名称匹配目标 Sheet 的列。
    """
    msg("开始第二阶段：应用 ADD 项目")
    if out_path.exists() and out_path.resolve() == gesamt_path.resolve():
        raise ValueError("输出文件不能直接覆盖输入文件。请使用不同的 --out 文件名。")

    backup = backup_file(gesamt_path)
    msg(f"已备份输入总表: {backup}")

    wb = load_workbook(gesamt_path)
    if REVIEW_SHEET not in wb.sheetnames:
        raise ValueError(f"找不到 {REVIEW_SHEET}。请先运行第一阶段并在该 Sheet 中填写 ADD/NO。")
    if target_sheet not in wb.sheetnames:
        raise ValueError(f"找不到目标 Sheet: {target_sheet}")

    ws_review = wb[REVIEW_SHEET]
    ws_target = wb[target_sheet]

    # Review A 列固定为 Action ADD/NO。
    action_col = None
    for c in range(1, ws_review.max_column + 1):
        if norm_header(ws_review.cell(1, c).value) == norm_header("Action ADD/NO"):
            action_col = c
            break
    if action_col is None:
        raise ValueError("Review_NewProjects 中找不到 Action ADD/NO 列。")

    target_hm = header_map(ws_target, 1)
    review_hm = header_map(ws_review, 1)

    # 建立 Review 列 -> Target 列映射。Action 列不写入。
    col_map: Dict[int, int] = {}
    for r_key, r_col in review_hm.items():
        if r_col == action_col or r_key == norm_header("Action ADD/NO"):
            continue
        if r_key in target_hm:
            col_map[r_col] = target_hm[r_key]

    if not col_map:
        raise ValueError("Review_NewProjects 和目标 Sheet 没有可匹配的表头列。")

    added = 0
    skipped = 0
    msg("开始读取 Review_NewProjects 中的 ADD/NO")

    for r in range(2, ws_review.max_row + 1):
        action = to_text(ws_review.cell(r, action_col).value).upper()
        if action != "ADD":
            if action:
                skipped += 1
                msg(f"跳过项目 Row {r}: Action={action}")
            continue

        next_row = ws_target.max_row + 1
        prev_row = max(2, next_row - 1)

        # 先复制目标表上一行样式。
        for c in range(1, ws_target.max_column + 1):
            copy_cell_style(ws_target.cell(prev_row, c), ws_target.cell(next_row, c))

        # 按表头匹配写值。
        for r_col, t_col in col_map.items():
            ws_target.cell(next_row, t_col).value = ws_review.cell(r, r_col).value

        added += 1
        # 尝试取几个关键信息输出。
        rh = header_map(ws_review, 1)
        psp_col = find_col(rh, ["psp element", "pspelement", "projekt"], contains=True)
        such_col = find_col(rh, ["suchbegriff"], contains=True)
        auftrag_col = find_col(rh, ["auftragsnr", "auftragsnummer", "auftrag"], contains=True)
        sop_col = find_sop_col(rh, {c: ws_review.cell(1, c).value for c in range(1, ws_review.max_column + 1)})
        msg(
            f"ADD 成功: Review Row {r} -> {target_sheet} Zeile {next_row} | "
            f"PSP={short_cell(ws_review.cell(r, psp_col).value if psp_col else '')} | "
            f"Auftrag={short_cell(ws_review.cell(r, auftrag_col).value if auftrag_col else '')} | "
            f"SOP={short_cell(ws_review.cell(r, sop_col).value if sop_col else '')} | "
            f"{short_cell(ws_review.cell(r, such_col).value if such_col else '')}"
        )

    ws_log = wb[LOG_SHEET] if LOG_SHEET in wb.sheetnames else wb.create_sheet(LOG_SHEET)
    ws_log.append([])
    ws_log.append(["Apply ADD Zeitpunkt", dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")])
    ws_log.append(["Hinzugefuegte ADD-Projekte", added])
    ws_log.append(["Uebersprungene Nicht-ADD", skipped])
    ws_log.append(["Ziel-Sheet", target_sheet])

    msg(f"ADD 项目已追加: {added} 条；跳过非 ADD: {skipped} 条")
    msg(f"保存输出文件，可能需要几分钟: {out_path}")
    wb.save(out_path)
    wb.close()
    msg("第二阶段完成")
    return out_path

def main() -> int:
    parser = argparse.ArgumentParser(description="本地更新 Liefertermine Fahrgestelle gesamt.xlsx")
    parser.add_argument("--wf", default=None, help="WF 文件或文件夹。默认使用脚本目录中最新 export-Datentabelle_*.xlsx")
    parser.add_argument("--gesamt", default=None, help="总表文件或文件夹。默认使用脚本目录中的 Liefertermine Fahrgestelle gesamt.xlsx")
    parser.add_argument("--out", default=None, help="输出文件。默认 Liefertermine Fahrgestelle gesamt_updated.xlsx")
    parser.add_argument("--apply-approved", action="store_true", help="第二阶段：把 Review_NewProjects 中 ADD 的项目追加进目标 Sheet")
    parser.add_argument("--target-sheet", default="Liefertermine Fgst.", help="ADD 项目的目标 Sheet，默认 Liefertermine Fgst.")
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
        print("\n建议检查：文件是否关闭、文件名是否正确、是否有写入权限。", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
