#!/usr/bin/env python3
# -*- coding: utf-8 -*-
r"""
Automatisierung: Weekly-Forecast / AuftragsPSP -> Liefertermine Fahrgestelle gesamt

Funktionen:
1) Erstellt Sicherheitskopien der Eingabedateien.
2) Liest aus dem WF/Export die relevanten Spalten: Projektdefinition, PSP, Suchbegriff/Kunde, SOP, Auftrag.
3) Vergleicht gegen die bestehenden Fahrgestell-Tabellen per PSP und Auftragsnummer.
4) Schreibt neue Kandidaten in ein Review-Sheet, damit Vivian/Verantwortliche ADD oder NO eintragen können.
5) Aktualisiert SOP-Spalten in den relevanten Ziel-Sheets anhand Projektdefinition aus AuftragsPSP.
6) Optional: uebernimmt im Review-Sheet mit ADD markierte Projekte in ein Ziel-Sheet.

Hinweis:
- SAP/CJ20N wird nicht direkt automatisiert. Die SAP-Felder bleiben als manuelle Nachpflege leer.
- Fuer Netzlaufwerke unter Windows bitte die Pfade als raw strings angeben, z.B. r"W:\S\...".
"""

from __future__ import annotations

import argparse
import datetime as dt
import os
import re
import shutil
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Tuple

from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------------------
# Konfiguration
# ---------------------------------------------------------------------------
DEFAULT_WF_DIR = r"W:\S\S-Public-allgemein\Weekly-Forecast"
DEFAULT_GESAMT_DIR = r"W:\S\S-OED-FM\Mitarbeiter\Russo Jasmin"
DEFAULT_GESAMT_FILE = "Liefertermine Fahrgestelle gesamt.xlsx"

WF_MAIN_SHEET = "AuftragsPSP"
REVIEW_SHEET = "Review_NewProjects"
LOG_SHEET = "Automation_Log"

TARGET_SHEETS = [
    "Liefertermine Fgst.",
    "München",
    "Koblenz BAAINBw",
    "69xLF10 BaWü",
]

# ---------------------------------------------------------------------------
# Hilfsfunktionen: Text, Header, Keys
# ---------------------------------------------------------------------------

def to_text(value: Any) -> str:
    if value is None:
        return ""
    text = str(value).replace("\xa0", " ").strip()
    return re.sub(r"\s+", " ", text)


def norm_header(value: Any) -> str:
    text = to_text(value).lower()
    text = text.replace("\n", " ").replace("_", " ").replace("-", " ")
    text = re.sub(r"[^0-9a-zäöüß ]+", "", text)
    return re.sub(r"\s+", " ", text).strip()


def clean_order(value: Any) -> str:
    """Extrahiert eine 6- bis 8-stellige Auftragsnummer, falls vorhanden."""
    text = to_text(value)
    if not text:
        return ""
    m = re.search(r"(?<!\d)(6\d{5,7})(?!\d)", text)
    if m:
        return m.group(1)
    digits = re.sub(r"\D", "", text)
    return digits if 6 <= len(digits) <= 8 and digits.startswith("6") else ""


def psp_tokens(value: Any) -> List[str]:
    """Liefert moegliche PSP-Token aus einem Zellwert; behandelt auch Werte mit Zusatztext."""
    text = to_text(value)
    if not text:
        return []
    # Beispiele: 00-25-0012, 00-25-001202, 00-25-0012-05, 00-25-0012-0
    tokens = re.findall(r"\d{2}-\d{2}-\d{4,6}(?:-\d{1,2})?", text)
    if not tokens and re.match(r"^\d{2}-\d{2}-\d{4,6}$", text):
        tokens = [text]
    return tokens


def normalize_project_key(value: Any) -> str:
    """
    Projektdefinition als Matching-Key.

    Regel umgesetzt:
    - Wenn eine laengere Projektdefinition existiert, z.B. 00-25-001202, wird diese als eigener Key behalten.
    - Ein kuerzerer 10-Zeichen-Key, z.B. 00-25-0012, wird nur als Fallback verwendet.
    - PSP-Suffixe wie -05 oder -0 werden entfernt.
    """
    toks = psp_tokens(value)
    if not toks:
        return ""
    tok = toks[0]
    # Entferne Produktionssuffix, z.B. 00-25-0012-05 -> 00-25-0012
    tok = re.sub(r"-(?:0|\d{2})$", "", tok)
    return tok


def base10_project_key(value: Any) -> str:
    key = normalize_project_key(value)
    if re.match(r"^\d{2}-\d{2}-\d{6}$", key):
        # 00-25-001202 -> 00-25-0012 als Fallback
        return key[:10]
    return key


def psp_compare_keys(value: Any) -> set[str]:
    keys = set()
    for tok in psp_tokens(value):
        clean = normalize_project_key(tok)
        if clean:
            keys.add(clean)
            keys.add(base10_project_key(clean))
    return {k for k in keys if k}


def find_header_row(ws, required_any: Iterable[str], max_rows: int = 30) -> int:
    required = [x.lower() for x in required_any]
    for r in range(1, min(ws.max_row, max_rows) + 1):
        row_headers = [norm_header(ws.cell(r, c).value) for c in range(1, ws.max_column + 1)]
        joined = " | ".join(row_headers)
        if any(req in joined for req in required):
            return r
    return 1


def header_map(ws, header_row: int) -> Dict[str, int]:
    return {norm_header(ws.cell(header_row, c).value): c for c in range(1, ws.max_column + 1) if to_text(ws.cell(header_row, c).value)}


def find_col(headers: Dict[str, int], candidates: Iterable[str], contains: bool = False) -> Optional[int]:
    normalized = [(norm_header(x), x) for x in candidates]
    for key, col in headers.items():
        for cand, _raw in normalized:
            if (contains and cand in key) or (not contains and cand == key):
                return col
    return None


def find_sop_col(headers: Dict[str, int]) -> Optional[int]:
    # Preferiere die letzte SOP-Spalte, weil Gesamtdatei mehrere historische SOP-Spalten haben kann.
    sop_cols = [(key, col) for key, col in headers.items() if key.startswith("sop") or " sop " in f" {key} "]
    return max((col for _key, col in sop_cols), default=None)

# ---------------------------------------------------------------------------
# Dateioperationen
# ---------------------------------------------------------------------------

def latest_xlsx_in_dir(folder: str) -> str:
    path = Path(folder)
    files = [p for p in path.glob("*.xlsx") if not p.name.startswith("~$")]
    if not files:
        raise FileNotFoundError(f"Keine .xlsx-Datei gefunden in: {folder}")
    return str(max(files, key=lambda p: p.stat().st_mtime))


def backup_file(file_path: str, backup_dir: Optional[str] = None) -> str:
    src = Path(file_path)
    if not src.exists():
        raise FileNotFoundError(str(src))
    stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
    dst_dir = Path(backup_dir) if backup_dir else src.parent
    dst = dst_dir / f"{src.stem}_backup_{stamp}{src.suffix}"
    shutil.copy2(src, dst)
    return str(dst)

# ---------------------------------------------------------------------------
# Daten lesen
# ---------------------------------------------------------------------------

def read_wf_records(wf_path: str) -> Tuple[List[Dict[str, Any]], Dict[str, Any]]:
    wb = load_workbook(wf_path, data_only=False, read_only=True)
    if WF_MAIN_SHEET not in wb.sheetnames:
        raise ValueError(f"WF-Sheet '{WF_MAIN_SHEET}' nicht gefunden. Vorhanden: {wb.sheetnames}")
    ws = wb[WF_MAIN_SHEET]
    hr = find_header_row(ws, ["projektdefinition", "psp"])
    hm = header_map(ws, hr)

    col_proj = find_col(hm, ["projektdefinition"], contains=False)
    col_psp = find_col(hm, ["psp element prod", "psp element", "psp red"], contains=False)
    col_name = find_col(hm, ["kunde", "suchbegriff"], contains=False)
    col_sop = find_col(hm, ["sop"], contains=False)
    col_order = find_col(hm, ["auftrag"], contains=False)
    col_typ = find_col(hm, ["fzg typ"], contains=False)
    col_fremd = find_col(hm, ["fremdfertigung"], contains=False)

    missing = [n for n, c in [("Projektdefinition", col_proj), ("PSP", col_psp), ("Kunde/Suchbegriff", col_name), ("SOP", col_sop)] if c is None]
    if missing:
        raise ValueError(f"WF: Fehlende Spalten in '{WF_MAIN_SHEET}': {missing}. Header-Zeile={hr}, Header={list(hm.keys())[:30]}")

    records: List[Dict[str, Any]] = []
    for r in range(hr + 1, ws.max_row + 1):
        proj = to_text(ws.cell(r, col_proj).value)
        psp = to_text(ws.cell(r, col_psp).value)
        name = to_text(ws.cell(r, col_name).value)
        sop = ws.cell(r, col_sop).value
        order_raw = ws.cell(r, col_order).value if col_order else ""
        fzg_typ = to_text(ws.cell(r, col_typ).value) if col_typ else ""
        fremd = to_text(ws.cell(r, col_fremd).value) if col_fremd else ""

        if not proj and not psp and not name:
            continue
        if not name or name.lower() in {"kein projekt", "nan", "none"}:
            continue
        if "kein projekt" in (proj + " " + psp + " " + name).lower():
            continue

        project_key = normalize_project_key(proj or psp)
        if not project_key:
            continue

        # Kauf-/Kundenname enthaelt oft Auftrag / 6xxxxxx.
        order = clean_order(order_raw) or clean_order(name)
        records.append({
            "project_key": project_key,
            "project_base10": base10_project_key(project_key),
            "projektdefinition": proj,
            "psp": psp,
            "suchbegriff": name,
            "auftrag": order,
            "sop": sop,
            "fzg_typ": fzg_typ,
            "fremdfertigung": fremd,
            "wf_row": r,
        })
    wb.close()
    meta = {"header_row": hr, "record_count": len(records)}
    return records, meta


def build_sop_map(records: List[Dict[str, Any]]) -> Tuple[Dict[str, Any], Dict[str, Any]]:
    exact: Dict[str, Any] = {}
    fallback: Dict[str, Any] = {}
    for rec in records:
        key = rec["project_key"]
        sop = rec.get("sop")
        if not key or sop in (None, ""):
            continue
        # Letzter Eintrag gewinnt. Falls mehrere Teilprojekte, bleibt laengerer/exakter Key separat.
        exact[key] = sop
        base = rec["project_base10"]
        # Spezialregel: Wenn laengerer Key vorhanden ist, den 10er-Fallback nur setzen, wenn noch nicht gesetzt.
        fallback.setdefault(base, sop)
    return exact, fallback


def collect_existing_keys(wb) -> Tuple[set[str], set[str]]:
    existing_psp: set[str] = set()
    existing_orders: set[str] = set()
    for sheet in TARGET_SHEETS:
        if sheet not in wb.sheetnames:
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
    return existing_psp, existing_orders

# ---------------------------------------------------------------------------
# Schreiben: Review, SOP-Update, Add approved
# ---------------------------------------------------------------------------

def ensure_sheet(wb, name: str):
    if name in wb.sheetnames:
        ws = wb[name]
        ws.delete_rows(1, ws.max_row)
    else:
        ws = wb.create_sheet(name)
    return ws


def style_review_sheet(ws):
    header_fill = PatternFill("solid", fgColor="1F4E78")
    review_fill = PatternFill("solid", fgColor="FCE4D6")
    white = Font(color="FFFFFF", bold=True)
    thin_gray = Side(style="thin", color="D9E1F2")
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = white
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    # Action-Spalte optisch hervorheben
    for row in range(2, ws.max_row + 1):
        ws.cell(row, 1).fill = review_fill
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=ws.max_column):
        for cell in row:
            cell.border = Border(bottom=thin_gray)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    widths = [14, 18, 18, 16, 42, 14, 14, 18, 14, 12, 28]
    for idx, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = width
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def write_review_sheet(wb, new_records: List[Dict[str, Any]]):
    ws = ensure_sheet(wb, REVIEW_SHEET)
    headers = [
        "Action ADD/NO", "Projektdefinition", "PSP_Element", "Auftrag", "Suchbegriff",
        "SOP", "Fzg-Typ", "Fremdfertigung", "WF_Row", "Matched?", "Hinweis"
    ]
    ws.append(headers)
    for rec in new_records:
        ws.append([
            "", rec["projektdefinition"], rec["psp"], rec["auftrag"], rec["suchbegriff"],
            rec["sop"], rec["fzg_typ"], rec["fremdfertigung"], rec["wf_row"], "NEU", "Bitte mit Vivian klaeren"
        ])
    style_review_sheet(ws)


def update_sop_in_targets(wb, exact_sop: Dict[str, Any], fallback_sop: Dict[str, Any]) -> List[Tuple[str, int, str, Any, Any]]:
    changes = []
    for sheet in TARGET_SHEETS:
        if sheet not in wb.sheetnames:
            continue
        ws = wb[sheet]
        hm = header_map(ws, 1)
        col_psp = find_col(hm, ["psp element", "pspelement", "projekt"], contains=True)
        col_sop = find_sop_col(hm)
        if not col_psp or not col_sop:
            continue
        for r in range(2, ws.max_row + 1):
            value = ws.cell(r, col_psp).value
            keys = list(psp_compare_keys(value))
            if not keys:
                continue
            # Exakter/langer Key hat Vorrang, danach 10er Fallback.
            new_sop = None
            matched_key = ""
            for k in keys:
                if k in exact_sop:
                    new_sop = exact_sop[k]
                    matched_key = k
                    break
            if new_sop is None:
                for k in keys:
                    b = base10_project_key(k)
                    if b in fallback_sop:
                        new_sop = fallback_sop[b]
                        matched_key = b
                        break
            if new_sop is None:
                continue
            old_sop = ws.cell(r, col_sop).value
            if to_text(old_sop) != to_text(new_sop):
                ws.cell(r, col_sop).value = new_sop
                changes.append((sheet, r, matched_key, old_sop, new_sop))
    return changes


def append_approved_from_review(wb, target_sheet: str = "Liefertermine Fgst.") -> int:
    if REVIEW_SHEET not in wb.sheetnames:
        return 0
    if target_sheet not in wb.sheetnames:
        raise ValueError(f"Ziel-Sheet nicht gefunden: {target_sheet}")

    ws_review = wb[REVIEW_SHEET]
    ws_target = wb[target_sheet]
    hm_target = header_map(ws_target, 1)

    target_cols = {
        "psp": find_col(hm_target, ["psp element", "pspelement", "projekt"], contains=True),
        "artikel": find_col(hm_target, ["artikelnummer"], contains=True),
        "such": find_col(hm_target, ["suchbegriff"], contains=True),
        "auftrag": find_col(hm_target, ["auftragsnr", "auftragsnummer"], contains=True),
        "sop": find_sop_col(hm_target),
    }
    if not target_cols["psp"] or not target_cols["such"]:
        raise ValueError("Ziel-Sheet braucht mindestens PSP/Projekt- und Suchbegriff-Spalte.")

    header_review = {to_text(ws_review.cell(1, c).value): c for c in range(1, ws_review.max_column + 1)}
    added = 0
    for r in range(2, ws_review.max_row + 1):
        action = to_text(ws_review.cell(r, header_review["Action ADD/NO"]).value).upper()
        if action != "ADD":
            continue
        next_row = ws_target.max_row + 1
        # Grunddaten eintragen, SAP-Felder bleiben leer.
        ws_target.cell(next_row, target_cols["psp"]).value = ws_review.cell(r, header_review["Projektdefinition"]).value or ws_review.cell(r, header_review["PSP_Element"]).value
        ws_target.cell(next_row, target_cols["such"]).value = ws_review.cell(r, header_review["Suchbegriff"]).value
        if target_cols["auftrag"]:
            ws_target.cell(next_row, target_cols["auftrag"]).value = ws_review.cell(r, header_review["Auftrag"]).value
        if target_cols["sop"]:
            ws_target.cell(next_row, target_cols["sop"]).value = ws_review.cell(r, header_review["SOP"]).value
        # Formatting von Vorzeile kopieren, ohne Werte zu ueberschreiben.
        if next_row > 2:
            for c in range(1, ws_target.max_column + 1):
                src = ws_target.cell(next_row - 1, c)
                dst = ws_target.cell(next_row, c)
                if src.has_style:
                    dst._style = src._style.copy()
                dst.number_format = src.number_format
        added += 1
    return added


def write_log(wb, wf_path: str, gesamt_path: str, backups: List[str], new_count: int, sop_changes: List[Tuple[str, int, str, Any, Any]], added: int):
    ws = ensure_sheet(wb, LOG_SHEET)
    ws.append(["Zeitpunkt", dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")])
    ws.append(["WF-Datei", wf_path])
    ws.append(["Gesamt-Datei", gesamt_path])
    for idx, b in enumerate(backups, start=1):
        ws.append([f"Backup {idx}", b])
    ws.append(["Neue Kandidaten", new_count])
    ws.append(["SOP-Aenderungen", len(sop_changes)])
    ws.append(["Hinzugefuegte ADD-Projekte", added])
    ws.append([])
    ws.append(["Sheet", "Zeile", "Key", "Alter SOP", "Neuer SOP"])
    for change in sop_changes:
        ws.append(list(change))
    for col in range(1, 6):
        ws.column_dimensions[get_column_letter(col)].width = 28

# ---------------------------------------------------------------------------
# Hauptlauf
# ---------------------------------------------------------------------------

def prepare_update(wf_path: str, gesamt_path: str, out_path: Optional[str], add_approved: bool, target_sheet: str) -> str:
    wf_path = latest_xlsx_in_dir(wf_path) if os.path.isdir(wf_path) else wf_path
    if os.path.isdir(gesamt_path):
        gesamt_path = str(Path(gesamt_path) / DEFAULT_GESAMT_FILE)

    wf_backup = backup_file(wf_path)
    gesamt_backup = backup_file(gesamt_path)

    records, meta = read_wf_records(wf_path)
    exact_sop, fallback_sop = build_sop_map(records)

    wb = load_workbook(gesamt_path)
    existing_psp, existing_orders = collect_existing_keys(wb)

    new_records = []
    seen = set()
    for rec in records:
        psp_keys = {rec["project_key"], rec["project_base10"]} | psp_compare_keys(rec["psp"])
        order = rec.get("auftrag", "")
        exists_by_psp = bool(psp_keys & existing_psp)
        exists_by_order = bool(order and order in existing_orders)
        dupe_key = (rec["project_key"], order)
        if not exists_by_psp and not exists_by_order and dupe_key not in seen:
            new_records.append(rec)
            seen.add(dupe_key)

    write_review_sheet(wb, new_records)
    sop_changes = update_sop_in_targets(wb, exact_sop, fallback_sop)
    added = append_approved_from_review(wb, target_sheet=target_sheet) if add_approved else 0

    write_log(wb, wf_path, gesamt_path, [wf_backup, gesamt_backup], len(new_records), sop_changes, added)

    if out_path is None:
        src = Path(gesamt_path)
        stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
        out_path = str(src.with_name(f"{src.stem}_updated_{stamp}{src.suffix}"))
    wb.save(out_path)
    wb.close()
    return out_path


def main():
    parser = argparse.ArgumentParser(description="WF-AuftragsPSP automatisiert in Liefertermine Fahrgestelle gesamt uebernehmen.")
    parser.add_argument("--wf", default=DEFAULT_WF_DIR, help="WF-Datei oder WF-Ordner. Bei Ordner wird die neueste .xlsx genommen.")
    parser.add_argument("--gesamt", default=DEFAULT_GESAMT_DIR, help="Gesamtdatei oder Ordner mit Liefertermine Fahrgestelle gesamt.xlsx.")
    parser.add_argument("--out", default=None, help="Ausgabedatei. Wenn leer, wird *_updated_TIMESTAMP.xlsx erzeugt.")
    parser.add_argument("--add-approved", action="store_true", help="ADD-Zeilen aus Review_NewProjects in das Ziel-Sheet uebernehmen.")
    parser.add_argument("--target-sheet", default="Liefertermine Fgst.", help="Sheet fuer neue ADD-Projekte.")
    args = parser.parse_args()

    out = prepare_update(args.wf, args.gesamt, args.out, args.add_approved, args.target_sheet)
    print(f"Fertig. Ausgabedatei: {out}")


if __name__ == "__main__":
    main()
