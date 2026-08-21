# -*- coding: utf-8 -*-
"""
Patch wf_update_liefertermine_local_v9.py -> wf_update_liefertermine_local_v10.py

功能：
1. Review_NewProjects 改成接近 "Liefertermine Fgst." 的格式。
   - A 列保留 Action ADD/NO。
   - B 列开始复制 "Liefertermine Fgst." 的表头、列宽和表头样式。
   - 自动把 PSP_Element / Suchbegriff / Auftragsnr. / SOP / Bemerkung 填入对应列。
2. --apply-approved 支持新版 Review_NewProjects。
   - 从 Review_NewProjects 中读取 ADD 行。
   - 按表头名称把 Review 行内容写入目标 Sheet 对应列。
   - 不再依赖固定列名 Projektdefinition / PSP_Element / Auftrag / Suchbegriff / SOP。
"""
from pathlib import Path

base = Path(__file__).resolve().parent
src = base / "wf_update_liefertermine_local_v9.py"
if not src.exists():
    src = base / "wf_update_liefertermine_local_v8.py"
if not src.exists():
    src = base / "wf_update_liefertermine_local_v7.py"
out = base / "wf_update_liefertermine_local_v10.py"

if not src.exists():
    raise FileNotFoundError("找不到 wf_update_liefertermine_local_v9.py / v8 / v7，请把补丁放在 C:\\NewProjectSOP 并确认脚本文件存在。")

s = src.read_text(encoding="utf-8")
s = s.replace("本地版 V9", "本地版 V10").replace("本地版 V8", "本地版 V10").replace("本地版 V7", "本地版 V10")
s = s.replace("V9 修正点：", "V10 修正点：").replace("V8 修正点：", "V10 修正点：").replace("V7 修正点：", "V10 修正点：")
s = s.replace("wf_update_liefertermine_local_v9.py", "wf_update_liefertermine_local_v10.py")
s = s.replace("wf_update_liefertermine_local_v8.py", "wf_update_liefertermine_local_v10.py")
s = s.replace("wf_update_liefertermine_local_v7.py", "wf_update_liefertermine_local_v10.py")

# ---------------------------------------------------------------------------
# Replace write_review_sheet
# ---------------------------------------------------------------------------
start = s.index("def write_review_sheet")
end = s.index("\ndef write_sop_changes_sheet", start)
new_write_review = r'''def write_review_sheet(wb, new_records: List[Dict[str, Any]]) -> None:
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
            ws.cell(r, col_such).value = rec.get("suchbegriff")
        if col_auftrag:
            ws.cell(r, col_auftrag).value = rec.get("auftrag")
        if col_artikel:
            ws.cell(r, col_artikel).value = ""
        if col_sop:
            ws.cell(r, col_sop).value = rec.get("sop")
        if col_bem:
            existing = to_text(ws.cell(r, col_bem).value)
            note = "Bitte mit Vivian prüfen"
            ws.cell(r, col_bem).value = f"{existing} | {note}" if existing else note

        msg(
            f"新项目候选 {idx}: PSP={rec.get('psp') or rec.get('projektdefinition')} | "
            f"Auftrag={rec.get('auftrag')} | SOP={short_cell(rec.get('sop'))} | {short_cell(rec.get('suchbegriff'))}"
        )

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
'''
s = s[:start] + new_write_review + s[end:]

# ---------------------------------------------------------------------------
# Replace apply_approved
# ---------------------------------------------------------------------------
start = s.index("def apply_approved")
end = s.index("\ndef main", start)
new_apply = r'''def apply_approved(gesamt_path: Path, out_path: Path, target_sheet: str = "Liefertermine Fgst.") -> Path:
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
'''
s = s[:start] + new_apply + s[end:]

out.write_text(s, encoding="utf-8")
print(f"OK: 已生成 {out}")
