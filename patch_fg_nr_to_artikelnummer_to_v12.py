# -*- coding: utf-8 -*-
r"""
Patch -> wf_update_liefertermine_local_v12.py

功能：
1. 从 WF / AuftragsPSP 的 FG-Nr. 列读取值，例如 F090011-100001。
2. 写入 Review_NewProjects 中的 Artikelnummer 列。
3. 适用于当前 V11 / V10 / V9 / V8 / V7 主脚本。

用法：
    cd C:\NewProjectSOP
    python .\patch_fg_nr_to_artikelnummer_to_v12.py

输出：
    wf_update_liefertermine_local_v12.py
"""
from pathlib import Path

base = Path(__file__).resolve().parent
candidates = [
    "wf_update_liefertermine_local_v11.py",
    "wf_update_liefertermine_local_v10.py",
    "wf_update_liefertermine_local_v9.py",
    "wf_update_liefertermine_local_v8.py",
    "wf_update_liefertermine_local_v7.py",
]

src = None
for name in candidates:
    p = base / name
    if p.exists():
        src = p
        break

if src is None:
    raise FileNotFoundError(
        "找不到 wf_update_liefertermine_local_v11.py / v10 / v9 / v8 / v7。"
        "请把本 patch 文件放在 C:\\NewProjectSOP，并确认主脚本文件存在。"
    )

out = base / "wf_update_liefertermine_local_v12.py"
s = src.read_text(encoding="utf-8")

# 更新版本号文本。
for ver in ["V11", "V10", "V9", "V8", "V7"]:
    s = s.replace(f"本地版 {ver}", "本地版 V12")
    s = s.replace(f"{ver} 修正点：", "V12 修正点：")
    s = s.replace(f"wf_update_liefertermine_local_{ver.lower()}.py", "wf_update_liefertermine_local_v12.py")

# ---------------------------------------------------------------------------
# 1) read_wf_records: 增加 col_fg_nr
# ---------------------------------------------------------------------------
if "col_fg_nr" not in s:
    # 兼容当前脚本的列定义位置。
    patterns = [
        '    col_typ = idx_col(["fzg typ"])\n    col_fremd = idx_col(["fremdfertigung"])',
        '    col_typ = idx_col(["fzg typ"])\n    col_fremd = idx_col(["fremdfertigung"])\n',
    ]
    replaced = False
    for pat in patterns:
        if pat in s:
            repl = '    col_typ = idx_col(["fzg typ"])\n    col_fremd = idx_col(["fremdfertigung"])\n    col_fg_nr = idx_col(["fg-nr.", "fg nr", "fg-nr", "fg nr."])'
            if pat.endswith("\n"):
                repl += "\n"
            s = s.replace(pat, repl, 1)
            replaced = True
            break
    if not replaced:
        raise RuntimeError("没有找到 col_typ / col_fremd 定义位置，无法插入 col_fg_nr。")

# ---------------------------------------------------------------------------
# 2) records.append dict: 增加 fg_nr 字段
# ---------------------------------------------------------------------------
if '"fg_nr"' not in s:
    # 找到 fzg_typ 字段后插入 fg_nr。
    pat = '            "fzg_typ": to_text(get(col_typ)),\n            "fremdfertigung": to_text(get(col_fremd)),\n'
    if pat in s:
        repl = '            "fzg_typ": to_text(get(col_typ)),\n            "fg_nr": to_text(get(col_fg_nr)),\n            "fremdfertigung": to_text(get(col_fremd)),\n'
        s = s.replace(pat, repl, 1)
    else:
        # 老结构可能是 rec["fzg_typ"] 一类，这里做保守失败提醒。
        raise RuntimeError("没有找到 records.append 中 fzg_typ/fremdfertigung 字段位置，无法插入 fg_nr。")

# ---------------------------------------------------------------------------
# 3) write_review_sheet: Artikelnummer 填入 fg_nr，而不是空白
# ---------------------------------------------------------------------------
replacements = [
    ('ws.cell(r, col_artikel).value = ""', 'ws.cell(r, col_artikel).value = rec.get("fg_nr")'),
    ('ws.cell(r, col_artikel).value = None', 'ws.cell(r, col_artikel).value = rec.get("fg_nr")'),
]
changed_artikel = False
for old, new in replacements:
    if old in s:
        s = s.replace(old, new)
        changed_artikel = True

# 兼容简化版 Review 的 ws.append，如果出现 Artikelnummer 空位不易通用替换，至少提醒。
if not changed_artikel:
    raise RuntimeError(
        "没有找到 Review_NewProjects 中写 Artikelnummer 的代码。"
        "请确认主脚本是否为新版 V10/V11 格式。"
    )

out.write_text(s, encoding="utf-8")
print(f"OK: 已从 {src.name} 生成 {out.name}")
print("说明: Review_NewProjects 的 Artikelnummer 会使用 WF/AuftragsPSP 中的 FG-Nr. 列。")
