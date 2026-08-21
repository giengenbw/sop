#!/usr/bin/env python3
# -*- coding: utf-8 -*-
r"""
本地版 V6：WF / AuftragsPSP -> Liefertermine Fahrgestelle gesamt.xlsx

适合目录：C:\NewProjectSOP
把以下三个文件放在同一文件夹后，直接运行：
    python wf_update_liefertermine_local_v6.py

默认读取：
    export-Datentabelle_*.xlsx 中最新的文件
    Liefertermine Fahrgestelle gesamt.xlsx

默认输出：
    Liefertermine Fahrgestelle gesamt_updated.xlsx

V6 重点修改：
1. SOP 列识别修正：只识别表头以 SOP 开头的列，避免误选 Differrenz (SOP - LT)。
2. 如果同一 Sheet 有多个 SOP 日期列，例如 SOP (03.07.2026) / SOP (09.07.2026)，选择距离今天日期最近的一列。
3. Terminal 会输出每条 SOP 匹配检查情况，无论前后 SOP 是否相同。
4. 生成 Sheet: SOP_Changes，只记录 SOP 确实发生变化的项目。
5. Terminal 会逐条输出新项目候选。
6. 第二阶段 --apply-approved 时，Terminal 会逐条输出 ADD 项目是否添加成功。
7. WF 读取使用 iter_rows 流式读取，避免 read_only + ws.cell 导致卡住。
8. 不再覆盖原 SOP 列，而是在原 SOP 列右侧新增今天日期的 SOP 列，并在其右侧新增差值列。
9. Debug 修正 München 等批量项目：同一个 Projektdefinition 下多个车辆时，优先按 Suchbegriff 里的 6 开头 Auftrag 匹配，再按 PSP 后两位/München 01 这类序号匹配，避免整列被同一个 SOP 覆盖。

注意：SAP/CJ20N 信息无法从 Excel 自动取得，Artikelnummer、Hersteller、Winde 等字段仍需人工或 SAP 接口补充。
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
    text = str(value).replace("\xa0", " ").strip()
    return re.sub(r"\s+", " ", text)


def norm_header(value: Any) -> str:
    text = to_text(value).lower().replace("\n", " ").replace("_", " ").replace("-", " ")
    text = re.sub(r"[^0-9a-zäöüß ]+", "", text)
    return re.sub(r"\s+", " ", text).strip()


def clean_order(value: Any) -> str:
    """提取 6 开头的 Auftrag，例如 6591234。"""
    text = to_text(value)
    if not text:
        return ""
    m = re.search(r"(?<!\d)(6\d{5,7})(?!\d)", text)
    if m:
        return m.group(1)
    digits = re.sub(r"\D", "", text)
    if 6 <= len(digits) <= 8 and digits.startswith("6"):
        return digits
    return ""


def psp_tokens(value: Any) -> List[str]:
    text = to_text(value)
    if not text:
        return []
    # 00-25-0012, 00-25-001202, 00-25-0012-05, 00-25-0012-0
    return re.findall(r"\d{2}-\d{2}-\d{4,6}(?:-\d{1,2})?", text)


def normalize_project_key(value: Any) -> str:
    """
    PSP/Projektdefinition 规范化。
    - 00-25-0012-05 -> 00-25-0012
    - 00-25-0012-0  -> 00-25-0012
    - 00-25-001202  保持完整 key，不缩短
    """
    toks = psp_tokens(value)
    if not toks:
        return ""
    tok = toks[0]
    tok = re.sub(r"-(?:0|\d{2})$", "", tok)
    return tok


def base10_project_key(value: Any) -> str:
    key = normalize_project_key(value)
    if re.match(r"^\d{2}-\d{2}-\d{6}$", key):
        return key[:10]
    return key


def psp_compare_keys(value: Any) -> set[str]:
    keys: set[str] = set()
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


def parse_date_from_header(header: str) -> Optional[dt.date]:
    """从 SOP 表头中解析日期。

    支持：
    - SOP (09.07.2026)
    - SOP \n(09.07.2026）
    - SOP (09.07) -> 默认使用当前年份
    """
    text = to_text(header).replace("（", "(").replace("）", ")")
    m = re.search(r"(\d{1,2})[./](\d{1,2})(?:[./](\d{2,4}))?", text)
    if not m:
        return None

    day = int(m.group(1))
    month = int(m.group(2))
    year_text = m.group(3)

    if year_text:
        year = int(year_text)
        if year < 100:
            year += 2000
    else:
        year = TODAY.year

    try:
        return dt.date(year, month, day)
    except ValueError:
        return None


def find_sop_col(headers: Dict[str, int], raw_headers: Optional[Dict[int, Any]] = None) -> Optional[int]:
    """选择真正的 SOP 列，而不是 Differrenz (SOP - LT) 这类计算列。

    规则：
    1. 只考虑表头以 SOP 开头的列，例如 "SOP (09.07.2026)"。
    2. 如果表头含日期，选择距离今天最近的 SOP 日期列。
    3. 如果没有日期，选择最右边的 SOP 列作为 fallback。
    """
    candidates = []

    for key, col in headers.items():
        # 必须以 SOP 开头，避免误选 "Differrenz (SOP - LT)"。
        if not key.startswith("sop"):
            continue
        raw = raw_headers.get(col, key) if raw_headers else key
        parsed = parse_date_from_header(str(raw)) or parse_date_from_header(key)
        candidates.append((col, raw, parsed))

    if not candidates:
        return None

    dated = [(col, raw, d) for col, raw, d in candidates if d is not None]
    if dated:
        # 选择距离今天最近的一列。若距离一样，选更靠右的列。
        dated.sort(key=lambda x: (abs((x[2] - TODAY).days), -x[0]))
        chosen_col, chosen_raw, chosen_date = dated[0]
        msg(
            f"SOP 列识别: 选择列 {get_column_letter(chosen_col)} = "
            f"{to_text(chosen_raw)}，日期 {chosen_date} 距今天最近"
        )
        return chosen_col

    chosen_col, chosen_raw, _ = max(candidates, key=lambda x: x[0])
    msg(
        f"SOP 列识别: 未找到日期，使用最右侧 SOP 列 "
        f"{get_column_letter(chosen_col)} = {to_text(chosen_raw)}"
    )
    return chosen_col


def short_cell(value: Any, limit: int = 80) -> str:
    text = to_text(value)
    if len(text) > limit:
        return text[:limit - 3] + "..."
    return text

# ---------------------------------------------------------------------------
# 文件定位与备份
# ---------------------------------------------------------------------------

def resolve_wf_path(value: Optional[str]) -> Path:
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
# 读取 WF
# ---------------------------------------------------------------------------

def read_wf_records(wf_path: Path) -> List[Dict[str, Any]]:
    """快速读取 WF 的 AuftragsPSP。

    关键优化：
    - openpyxl read_only 模式下避免在循环里大量使用 ws.cell(row, col)。
    - 使用 ws.iter_rows(values_only=True) 一次流式读取，速度会快很多。
    """
    msg(f"读取 WF: {wf_path}")
    msg("正在打开 WF 工作簿，若文件来自网络/OneDrive，可能需要几十秒...")
    wb = load_workbook(wf_path, data_only=True, read_only=True, keep_links=False)
    msg("WF 工作簿已打开")

    if WF_MAIN_SHEET not in wb.sheetnames:
        raise ValueError(f"找不到 Sheet: {WF_MAIN_SHEET}; 当前 Sheet: {wb.sheetnames}")
    ws = wb[WF_MAIN_SHEET]

    rows_iter = ws.iter_rows(values_only=True)
    header_values = None
    header_row_num = None
    required = ["projektdefinition", "psp"]
    for idx, row in enumerate(rows_iter, start=1):
        normalized = [norm_header(v) for v in row]
        joined = " | ".join(normalized)
        if any(req in joined for req in required):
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

    def idx_col(candidates: Iterable[str], contains: bool = False) -> Optional[int]:
        cands = [norm_header(c) for c in candidates]
        for key, idx in hm.items():
            for cand in cands:
                if (contains and cand in key) or (not contains and cand == key):
                    return idx
        return None

    col_proj = idx_col(["projektdefinition"])
    col_psp = idx_col(["psp element prod", "psp element", "psp red"])
    col_name = idx_col(["kunde", "suchbegriff"])
    col_sop = idx_col(["sop"])
    col_order = idx_col(["auftrag"])
    col_typ = idx_col(["fzg typ"])
    col_fremd = idx_col(["fremdfertigung"])

    missing = [name for name, col in [
        ("Projektdefinition", col_proj),
        ("PSP", col_psp),
        ("Kunde/Suchbegriff", col_name),
        ("SOP", col_sop),
    ] if col is None]
    if missing:
        wb.close()
        raise ValueError(f"WF 缺少列: {missing}; header row={header_row_num}; headers={list(hm.keys())[:40]}")

    records: List[Dict[str, Any]] = []

    for excel_row, row in enumerate(rows_iter, start=header_row_num + 1):
        if excel_row % 500 == 0:
            msg(f"WF 读取进度: 第 {excel_row} 行，已识别 {len(records)} 条有效记录")

        def get(idx: Optional[int]) -> Any:
            if idx is None or idx >= len(row):
                return ""
            return row[idx]

        proj = to_text(get(col_proj))
        psp = to_text(get(col_psp))
        name = to_text(get(col_name))
        sop = get(col_sop)
        order_raw = get(col_order)
        fzg_typ = to_text(get(col_typ))
        fremd = to_text(get(col_fremd))

        if not proj and not psp and not name:
            continue
        if not name or name.lower() in {"kein projekt", "nan", "none"}:
            continue
        if "kein projekt" in (proj + " " + psp + " " + name).lower():
            continue

        key = normalize_project_key(proj or psp)
        if not key:
            continue
        order = clean_order(order_raw) or clean_order(name)
        records.append({
            "project_key": key,
            "project_base10": base10_project_key(key),
            "projektdefinition": proj,
            "psp": psp,
            "suchbegriff": name,
            "auftrag": order,
            "sop": sop,
            "fzg_typ": fzg_typ,
            "fremdfertigung": fremd,
            "wf_row": excel_row,
        })

    wb.close()
    msg(f"WF 有效记录: {len(records)}")
    return records


def build_sop_maps(records: List[Dict[str, Any]]) -> Tuple[Dict[str, List[Dict[str, Any]]], Dict[str, List[Dict[str, Any]]]]:
    """建立 SOP 匹配索引。

    注意：不能简单 key -> sop，因为 München / Augsburg / Koblenz 这类批量项目，
    多行可能共享同一个 Projektdefinition，例如 00-24-0111，但每台车 SOP 不同。
    因此这里保留 key -> records list，后续按 Auftrag 或序号二次匹配。
    """
    exact: Dict[str, List[Dict[str, Any]]] = {}
    fallback: Dict[str, List[Dict[str, Any]]] = {}
    for rec in records:
        sop = rec.get("sop")
        if sop in (None, ""):
            continue
        key = rec["project_key"]
        base = rec["project_base10"]
        exact.setdefault(key, []).append(rec)
        fallback.setdefault(base, []).append(rec)
    return exact, fallback


def extract_seq_from_psp(value: Any) -> Optional[int]:
    """从 PSP 中提取车辆序号。

    例：
    - 00-24-011101-07 -> 1
    - 00-24-011214    -> 14
    - 00-25-0007-05   -> None，因为没有 12 位项目序号
    """
    text = to_text(value)
    m = re.search(r"^(\d{2}-\d{2}-\d{4})(\d{2})(?:-|$)", text)
    if not m:
        return None
    try:
        return int(m.group(2))
    except ValueError:
        return None


def extract_seq_from_name(value: Any) -> Optional[int]:
    """从 Suchbegriff 前段提取序号。

    例：
    - München 01 / 6606645 / HLF 20 -> 1
    - Augsburg 2 / 6607019 / HLF 20 -> 2
    """
    text = to_text(value)
    first_part = text.split("/")[0]
    m = re.search(r"(?:^|\s)(\d{1,3})(?:\s*$)", first_part)
    if not m:
        return None
    try:
        return int(m.group(1))
    except ValueError:
        return None


def resolve_sop_for_target_row(
    psp_value: Any,
    such_value: Any,
    auftrag_value: Any,
    exact_sop: Dict[str, List[Dict[str, Any]]],
    fallback_sop: Dict[str, List[Dict[str, Any]]],
) -> Tuple[Optional[Any], str, str, List[Dict[str, Any]]]:
    """为目标行找到正确 SOP。

    返回：new_sop, matched_key, match_method, candidates
    匹配优先级：
    1. 精确完整 key 唯一匹配。
    2. 目标 Suchbegriff 或 Auftrag 中 6 开头 Auftrag，与 WF Kunde/Auftrag 提取出的 Auftrag 匹配。
    3. PSP 的 12 位序号，例如 00-24-011101 的 01，与 WF Suchbegriff 的 München 01 / Augsburg 1 匹配。
    4. 如果候选只有唯一一个有效 SOP，则使用。
    5. 仍然多候选时返回 None，避免错误覆盖一整批项目。
    """
    keys = psp_compare_keys(psp_value)
    if not keys:
        return None, "", "NO_KEY", []

    full_keys = sorted([k for k in keys if re.match(r"^\d{2}-\d{2}-\d{6}$", k)], key=len, reverse=True)
    base_keys = sorted([base10_project_key(k) for k in keys if base10_project_key(k)], key=len, reverse=True)

    candidates: List[Dict[str, Any]] = []
    matched_key = ""

    # 先尝试完整 12 位 key。如果 WF 里存在这种 key，通常是最可靠的。
    for k in full_keys:
        lst = exact_sop.get(k, [])
        if lst:
            candidates = lst[:]
            matched_key = k
            break

    # 如果没有完整 key，使用 base key。München 多数 WF 只有 00-24-0111。
    if not candidates:
        for k in base_keys:
            lst = exact_sop.get(k, []) or fallback_sop.get(k, [])
            if lst:
                candidates = lst[:]
                matched_key = k
                break

    if not candidates:
        return None, "", "NO_CANDIDATE", []

    # 去掉空 SOP 的候选。
    candidates = [c for c in candidates if c.get("sop") not in (None, "")]
    if not candidates:
        return None, matched_key, "NO_SOP", []

    # 1) 如果候选唯一，直接用。
    if len(candidates) == 1:
        return candidates[0].get("sop"), matched_key, "UNIQUE_KEY", candidates

    # 2) Auftrag 匹配。目标列里 MAN Auftrag 可能不是 6 开头客户auftrag，所以也看 Suchbegriff。
    target_order = clean_order(such_value) or clean_order(auftrag_value)
    if target_order:
        order_matches = [c for c in candidates if c.get("auftrag") == target_order or clean_order(c.get("suchbegriff")) == target_order]
        if len(order_matches) == 1:
            return order_matches[0].get("sop"), matched_key, f"AUFTRAG={target_order}", order_matches
        if len(order_matches) > 1:
            candidates = order_matches

    # 3) 序号匹配，例如 PSP 00-24-011101-07 -> 01；Suchbegriff München 01 / ...
    target_seq = extract_seq_from_psp(psp_value) or extract_seq_from_name(such_value)
    if target_seq is not None:
        seq_matches = [c for c in candidates if extract_seq_from_name(c.get("suchbegriff")) == target_seq]
        if len(seq_matches) == 1:
            return seq_matches[0].get("sop"), matched_key, f"SEQ={target_seq:02d}", seq_matches
        if len(seq_matches) > 1:
            candidates = seq_matches

    # 4) 候选最终如果只有唯一有效 SOP，则用。
    unique_sops = []
    seen = set()
    for c in candidates:
        sop_text = to_text(c.get("sop"))
        if sop_text and sop_text not in seen:
            seen.add(sop_text)
            unique_sops.append(c)
    if len(unique_sops) == 1:
        return unique_sops[0].get("sop"), matched_key, "UNIQUE_SOP_AFTER_FILTER", candidates

    return None, matched_key, f"AMBIGUOUS_{len(candidates)}", candidates


# ---------------------------------------------------------------------------
# 总表处理
# ---------------------------------------------------------------------------

def collect_existing_keys(wb) -> Tuple[set[str], set[str]]:
    existing_psp: set[str] = set()
    existing_orders: set[str] = set()
    for sheet in TARGET_SHEETS:
        if sheet not in wb.sheetnames:
            msg(f"跳过不存在的 Sheet: {sheet}")
            continue
        ws = wb[sheet]
        hm = header_map(ws, 1)
        col_psp = find_col(hm, ["psp element", "pspelement", "projekt"], contains=True)
        col_order = find_col(hm, ["auftragsnr", "auftragsnummer", "auftrag"], contains=True)
        for r in range(2, ws.max_row + 1):
            if col_psp:
                existing_psp.update(psp_compare_keys(ws.cell(r, col_psp).value))
            if col_order:
                order = clean_order(ws.cell(r, col_order).value)
                if order:
                    existing_orders.add(order)
        msg(f"已扫描查重 Sheet: {sheet}")
    return existing_psp, existing_orders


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
    ws = ensure_fresh_sheet(wb, REVIEW_SHEET)
    ws.append([
        "Action ADD/NO", "Projektdefinition", "PSP_Element", "Auftrag", "Suchbegriff",
        "SOP", "Fzg-Typ", "Fremdfertigung", "WF_Row", "Matched?", "Hinweis"
    ])
    for idx, rec in enumerate(new_records, 1):
        ws.append([
            "", rec["projektdefinition"], rec["psp"], rec["auftrag"], rec["suchbegriff"],
            rec["sop"], rec["fzg_typ"], rec["fremdfertigung"], rec["wf_row"], "NEU", "Bitte mit Vivian prüfen"
        ])
        msg(
            f"新项目候选 {idx}: Projekt={rec['projektdefinition']} | PSP={rec['psp']} | "
            f"Auftrag={rec['auftrag']} | SOP={short_cell(rec['sop'])} | {short_cell(rec['suchbegriff'])}"
        )

    style_header_sheet(ws, [14, 18, 18, 16, 46, 14, 14, 18, 12, 12, 30])
    review_fill = PatternFill("solid", fgColor="FCE4D6")
    for row in range(2, ws.max_row + 1):
        ws.cell(row, 1).fill = review_fill


def write_sop_changes_sheet(wb, sop_changes: List[Dict[str, Any]]) -> None:
    ws = ensure_fresh_sheet(wb, SOP_CHANGES_SHEET)
    ws.append([
        "Sheet", "Excel Row", "Matched Key", "PSP/Projekt", "Suchbegriff", "Auftrag",
        "Alter SOP", "Neuer SOP", "Status"
    ])
    for ch in sop_changes:
        ws.append([
            ch["sheet"], ch["row"], ch["matched_key"], ch["psp"], ch["suchbegriff"], ch["auftrag"],
            ch["old_sop"], ch["new_sop"], ch["status"]
        ])
    style_header_sheet(ws, [22, 10, 16, 18, 46, 16, 20, 20, 14])



def find_liefertermin_col(headers: Dict[str, int]) -> Optional[int]:
    """查找 Liefertermin 列，避免误选 Fahrgestell geliefert am 等列。"""
    candidates = []
    for key, col in headers.items():
        if key.startswith("liefertermin"):
            candidates.append(col)
    return min(candidates) if candidates else None


def copy_cell_style(src, dst) -> None:
    """复制单元格样式。"""
    if src.has_style:
        dst._style = copy.copy(src._style)
    if src.number_format:
        dst.number_format = src.number_format
    if src.alignment:
        dst.alignment = copy.copy(src.alignment)
    if src.font:
        dst.font = copy.copy(src.font)
    if src.fill:
        dst.fill = copy.copy(src.fill)
    if src.border:
        dst.border = copy.copy(src.border)


def create_or_get_new_sop_columns(ws, old_sop_col: int, liefer_col: Optional[int]) -> Tuple[int, Optional[int]]:
    """在旧 SOP 列右侧创建新的 SOP 列和差值列。

    - 新 SOP 列标题：SOP (dd.mm.yyyy)
    - 差值列标题：Differenz (SOP - LT)
    - 如果今天日期的 SOP 列已存在，则复用该列，避免重复插列。
    - 新 SOP 列默认复制旧 SOP 列的值，然后匹配到 WF 的项目再写入新的 SOP。
    """
    new_sop_header = f"SOP ({TODAY.strftime('%d.%m.%Y')})"
    diff_header = "Differenz (SOP - LT)"

    existing_new_sop_col = None
    for c in range(1, ws.max_column + 1):
        header = ws.cell(1, c).value
        if norm_header(header).startswith("sop") and parse_date_from_header(str(header)) == TODAY:
            existing_new_sop_col = c
            break

    if existing_new_sop_col:
        new_sop_col = existing_new_sop_col
        # 差值列优先使用新 SOP 右侧已有 Differenz 列，否则插入一列。
        next_header = norm_header(ws.cell(1, new_sop_col + 1).value) if new_sop_col + 1 <= ws.max_column else ""
        if "differenz" in next_header or "differrenz" in next_header:
            diff_col = new_sop_col + 1
        else:
            ws.insert_cols(new_sop_col + 1, 1)
            diff_col = new_sop_col + 1
            ws.cell(1, diff_col).value = diff_header
            copy_cell_style(ws.cell(1, new_sop_col), ws.cell(1, diff_col))
        msg(f"SOP 新列已存在，复用列 {get_column_letter(new_sop_col)} = {to_text(ws.cell(1, new_sop_col).value)}")
    else:
        ws.insert_cols(old_sop_col + 1, 2)
        new_sop_col = old_sop_col + 1
        diff_col = old_sop_col + 2
        ws.cell(1, new_sop_col).value = new_sop_header
        ws.cell(1, diff_col).value = diff_header
        # 表头样式：新 SOP 复制旧 SOP；差值列复制右侧原有差值列或新 SOP 样式。
        copy_cell_style(ws.cell(1, old_sop_col), ws.cell(1, new_sop_col))
        if diff_col + 1 <= ws.max_column:
            copy_cell_style(ws.cell(1, diff_col + 1), ws.cell(1, diff_col))
        else:
            copy_cell_style(ws.cell(1, new_sop_col), ws.cell(1, diff_col))
        msg(
            f"已新增列: {get_column_letter(new_sop_col)} = {new_sop_header}, "
            f"{get_column_letter(diff_col)} = {diff_header}"
        )

    # 复制旧 SOP 到新 SOP，并写入差值公式。
    for r in range(2, ws.max_row + 1):
        copy_cell_style(ws.cell(r, old_sop_col), ws.cell(r, new_sop_col))
        copy_cell_style(ws.cell(r, new_sop_col), ws.cell(r, diff_col))
        if ws.cell(r, new_sop_col).value in (None, ""):
            ws.cell(r, new_sop_col).value = ws.cell(r, old_sop_col).value
        if liefer_col:
            sop_letter = get_column_letter(new_sop_col)
            lt_letter = get_column_letter(liefer_col)
            ws.cell(r, diff_col).value = f'=IFERROR(IF(OR({sop_letter}{r}="",{lt_letter}{r}=""),"",{sop_letter}{r}-{lt_letter}{r}),"")'
            ws.cell(r, diff_col).number_format = '0'

    ws.column_dimensions[get_column_letter(new_sop_col)].width = max(ws.column_dimensions[get_column_letter(old_sop_col)].width or 12, 14)
    ws.column_dimensions[get_column_letter(diff_col)].width = 18
    return new_sop_col, diff_col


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

        new_sop_col, diff_col = create_or_get_new_sop_columns(ws, old_sop_col, col_liefer)
        msg(
            f"本次写入新 SOP 列: {get_column_letter(new_sop_col)} = {to_text(ws.cell(1, new_sop_col).value)}；"
            f"差值列: {get_column_letter(diff_col)} = {to_text(ws.cell(1, diff_col).value)}"
        )

        inserted_count = 2 if new_sop_col == old_sop_col + 1 else 0
        if inserted_count:
            def shift(col: Optional[int]) -> Optional[int]:
                if col and col > old_sop_col:
                    return col + inserted_count
                return col
            col_psp = shift(col_psp)
            col_liefer = shift(col_liefer)
            col_such = shift(col_such)
            col_auftrag = shift(col_auftrag)

        for r in range(2, ws.max_row + 1):
            psp_value = ws.cell(r, col_psp).value
            such = ws.cell(r, col_such).value if col_such else ""
            auftrag = ws.cell(r, col_auftrag).value if col_auftrag else ""

            new_sop, matched, method, candidates = resolve_sop_for_target_row(
                psp_value, such, auftrag, exact_sop, fallback_sop
            )
            if new_sop is None:
                if method.startswith("AMBIGUOUS"):
                    msg(
                        f"SOP 跳过-多候选: {sheet} Zeile {r} | Key={matched} | Method={method} | "
                        f"PSP={short_cell(psp_value, 30)} | {short_cell(such, 60)}"
                    )
                continue

            old_sop = ws.cell(r, old_sop_col).value
            same = to_text(old_sop) == to_text(new_sop)
            status = "UNCHANGED" if same else "CHANGED"
            matched_count += 1

            # 不覆盖旧 SOP，只写入新增的 SOP 列。
            ws.cell(r, new_sop_col).value = new_sop

            if col_liefer:
                sop_letter = get_column_letter(new_sop_col)
                lt_letter = get_column_letter(col_liefer)
                ws.cell(r, diff_col).value = f'=IFERROR(IF(OR({sop_letter}{r}="",{lt_letter}{r}=""),"",{sop_letter}{r}-{lt_letter}{r}),"")'
                ws.cell(r, diff_col).number_format = '0'

            msg(
                f"SOP {status}: {sheet} Zeile {r} | Key={matched} | Method={method} | "
                f"PSP={short_cell(psp_value, 30)} | Alt={short_cell(old_sop, 25)} | "
                f"Neu={short_cell(new_sop, 25)} | 写入列={get_column_letter(new_sop_col)} | "
                f"差值列={get_column_letter(diff_col)} | {short_cell(such, 60)}"
            )

            if not same:
                changed_rows.append({
                    "sheet": sheet,
                    "row": r,
                    "matched_key": f"{matched} [{method}]",
                    "psp": psp_value,
                    "suchbegriff": such,
                    "auftrag": auftrag,
                    "old_sop": old_sop,
                    "new_sop": new_sop,
                    "status": status,
                })
        msg(f"完成 SOP Sheet: {sheet}")
    return changed_rows, matched_count


def write_log(wb, wf_path: Path, gesamt_path: Path, backups: List[Path], new_count: int, sop_changed_count: int, sop_matched_count: int, added: int) -> None:
    ws = ensure_fresh_sheet(wb, LOG_SHEET)
    rows = [
        ["Zeitpunkt", dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")],
        ["WF-Datei", str(wf_path)],
        ["Gesamt-Datei", str(gesamt_path)],
    ]
    for idx, b in enumerate(backups, 1):
        rows.append([f"Backup {idx}", str(b)])
    rows.extend([
        ["Neue Kandidaten", new_count],
        ["SOP matched/geprueft", sop_matched_count],
        ["SOP wirklich geaendert", sop_changed_count],
        ["Hinzugefuegte ADD-Projekte", added],
        ["SOP Change Sheet", SOP_CHANGES_SHEET],
    ])
    for row in rows:
        ws.append(row)
    for col in range(1, 4):
        ws.column_dimensions[get_column_letter(col)].width = 34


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
    existing_psp, existing_orders = collect_existing_keys(wb)
    msg(f"总表已有 PSP/Projekt keys: {len(existing_psp)}, Auftragsnummer: {len(existing_orders)}")

    new_records: List[Dict[str, Any]] = []
    seen: set[Tuple[str, str]] = set()
    msg("开始筛选新项目候选")
    for rec in records:
        keys = {rec["project_key"], rec["project_base10"]} | psp_compare_keys(rec["psp"])
        order = rec.get("auftrag", "")
        exists_by_psp = bool(keys & existing_psp)
        exists_by_order = bool(order and order in existing_orders)
        dupe_key = (rec["project_key"], order)
        if not exists_by_psp and not exists_by_order and dupe_key not in seen:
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

# ---------------------------------------------------------------------------
# 第二阶段：ADD 项目追加入总表
# ---------------------------------------------------------------------------

def apply_approved(gesamt_path: Path, out_path: Path, target_sheet: str = "Liefertermine Fgst.") -> Path:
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
    review_cols = {to_text(ws_review.cell(1, c).value): c for c in range(1, ws_review.max_column + 1)}
    required = ["Action ADD/NO", "Projektdefinition", "PSP_Element", "Auftrag", "Suchbegriff", "SOP"]
    missing = [x for x in required if x not in review_cols]
    if missing:
        raise ValueError(f"{REVIEW_SHEET} 缺少列: {missing}")

    hm_target = header_map(ws_target, 1)
    raw_target_headers = {c: ws_target.cell(1, c).value for c in range(1, ws_target.max_column + 1)}
    tgt_psp = find_col(hm_target, ["psp element", "pspelement", "projekt"], contains=True)
    tgt_such = find_col(hm_target, ["suchbegriff"], contains=True)
    tgt_auftrag = find_col(hm_target, ["auftragsnr", "auftragsnummer", "auftrag"], contains=True)
    tgt_sop = find_sop_col(hm_target, raw_target_headers)
    if not tgt_psp or not tgt_such:
        raise ValueError(f"目标 Sheet {target_sheet} 找不到 PSP/Projekt 或 Suchbegriff 列")

    added = 0
    skipped = 0
    msg("开始读取 Review_NewProjects 中的 ADD/NO")
    for r in range(2, ws_review.max_row + 1):
        action = to_text(ws_review.cell(r, review_cols["Action ADD/NO"]).value).upper()
        proj = ws_review.cell(r, review_cols["Projektdefinition"]).value
        psp = ws_review.cell(r, review_cols["PSP_Element"]).value
        such = ws_review.cell(r, review_cols["Suchbegriff"]).value
        auftrag = ws_review.cell(r, review_cols["Auftrag"]).value
        sop = ws_review.cell(r, review_cols["SOP"]).value

        if action != "ADD":
            if action:
                skipped += 1
                msg(f"跳过项目 Row {r}: Action={action} | Projekt={proj} | {short_cell(such, 60)}")
            continue

        try:
            next_row = ws_target.max_row + 1
            prev_row = max(2, next_row - 1)
            for c in range(1, ws_target.max_column + 1):
                src = ws_target.cell(prev_row, c)
                dst = ws_target.cell(next_row, c)
                if src.has_style:
                    dst._style = src._style.copy()
                dst.number_format = src.number_format
                dst.alignment = src.alignment.copy()

            ws_target.cell(next_row, tgt_psp).value = proj or psp
            ws_target.cell(next_row, tgt_such).value = such
            if tgt_auftrag:
                ws_target.cell(next_row, tgt_auftrag).value = auftrag
            if tgt_sop:
                ws_target.cell(next_row, tgt_sop).value = sop
            added += 1
            msg(
                f"ADD 成功: Review Row {r} -> {target_sheet} Zeile {next_row} | "
                f"Projekt={proj or psp} | Auftrag={auftrag} | SOP={short_cell(sop)} | {short_cell(such, 60)}"
            )
        except Exception as exc:
            msg(f"ADD 失败: Review Row {r} | Projekt={proj or psp} | 原因: {exc}")
            raise

    if LOG_SHEET in wb.sheetnames:
        ws_log = wb[LOG_SHEET]
    else:
        ws_log = wb.create_sheet(LOG_SHEET)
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

# ---------------------------------------------------------------------------
# 命令行入口
# ---------------------------------------------------------------------------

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
