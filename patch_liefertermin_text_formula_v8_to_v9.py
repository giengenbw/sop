# -*- coding: utf-8 -*-
"""
Patch wf_update_liefertermine_local_v8.py -> wf_update_liefertermine_local_v9.py

目的：Differenz (SOP - LT) 计算时，Liefertermin 列允许：
- Excel 真日期
- 文本日期加备注，例如 "01.05.2026 (AZG)" / "01.06.2026 (Kutina)"
- 无日期文本，例如 "am Lager (AZG)"，这种差值留空
"""
from pathlib import Path

base = Path(__file__).resolve().parent
src = base / "wf_update_liefertermine_local_v8.py"
if not src.exists():
    # 如果你还没生成 v8，也允许从 v7 打补丁，但建议先按上一步生成 v8。
    src = base / "wf_update_liefertermine_local_v7.py"
out = base / "wf_update_liefertermine_local_v9.py"

if not src.exists():
    raise FileNotFoundError("找不到 wf_update_liefertermine_local_v8.py 或 wf_update_liefertermine_local_v7.py")

s = src.read_text(encoding="utf-8")
s = s.replace("本地版 V8", "本地版 V9").replace("本地版 V7", "本地版 V9")
s = s.replace("V8 修正点：", "V9 修正点：").replace("V7 修正点：", "V9 修正点：")
s = s.replace("wf_update_liefertermine_local_v8.py", "wf_update_liefertermine_local_v9.py")
s = s.replace("wf_update_liefertermine_local_v7.py", "wf_update_liefertermine_local_v9.py")

helper = r'''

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
'''

# 插入 helper 到 find_liefertermin_col 后面，只插一次。
if "def excel_diff_formula" not in s:
    marker = "def copy_cell_style"
    idx = s.index(marker)
    s = s[:idx] + helper + "\n" + s[idx:]

old_formula = "ws.cell(r, diff_col).value = f'=IFERROR(IF(OR({sop_l}{r}=\"\",{lt_l}{r}=\"\"),\"\",{sop_l}{r}-{lt_l}{r}),\"\")'"
new_formula = "ws.cell(r, diff_col).value = excel_diff_formula(new_sop_col, liefer_col if 'liefer_col' in locals() else col_liefer, r)"

if old_formula not in s:
    raise RuntimeError("没有找到旧的 Differenz 公式行，可能脚本版本和补丁不匹配。")

s = s.replace(old_formula, new_formula)

out.write_text(s, encoding="utf-8")
print(f"OK: 已生成 {out}")
