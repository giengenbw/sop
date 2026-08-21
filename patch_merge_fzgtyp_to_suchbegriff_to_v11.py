# -*- coding: utf-8 -*-
"""
Patch -> wf_update_liefertermine_local_v11.py

功能：
把 WF 中的 Fzg-Typ 合并到 Review_NewProjects 的 Suchbegriff 中。
例如：
    Guangzhou / 6630705 + Z6
变成：
    Guangzhou / 6630705 / Z6

适用：
- wf_update_liefertermine_local_v10.py
- 如果没有 v10，也会尝试 v9 / v8 / v7
"""
from pathlib import Path

base = Path(__file__).resolve().parent
candidates = [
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
        "找不到 wf_update_liefertermine_local_v10.py / v9 / v8 / v7。"
        "请把本 patch 文件放在 C:\\NewProjectSOP，并确认主脚本文件存在。"
    )

out = base / "wf_update_liefertermine_local_v11.py"
s = src.read_text(encoding="utf-8")

# 更新版本号文字。
for ver in ["V10", "V9", "V8", "V7"]:
    s = s.replace(f"本地版 {ver}", "本地版 V11")
    s = s.replace(f"{ver} 修正点：", "V11 修正点：")
    s = s.replace(f"wf_update_liefertermine_local_{ver.lower()}.py", "wf_update_liefertermine_local_v11.py")

# 插入辅助函数：把 Fzg-Typ 合并进 Suchbegriff。
helper = r'''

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
'''

if "def merge_suchbegriff_fzgtyp" not in s:
    marker = "def short_cell"
    if marker not in s:
        raise RuntimeError("没有找到 def short_cell，无法插入 merge_suchbegriff_fzgtyp。")
    idx = s.index(marker)
    s = s[:idx] + helper + "\n" + s[idx:]

# 替换 V10 的 Review 写入逻辑：ws.cell(r, col_such).value = rec.get("suchbegriff")
s = s.replace(
    'ws.cell(r, col_such).value = rec.get("suchbegriff")',
    'ws.cell(r, col_such).value = merge_suchbegriff_fzgtyp(rec.get("suchbegriff"), rec.get("fzg_typ"))'
)

# 替换老版本简化 Review 的 ws.append 中 suchbegriff，尽量兼容。
s = s.replace(
    'rec["suchbegriff"],\n            rec["sop"]',
    'merge_suchbegriff_fzgtyp(rec.get("suchbegriff"), rec.get("fzg_typ")),\n            rec["sop"]'
)
s = s.replace(
    'rec["suchbegriff"], rec["sop"]',
    'merge_suchbegriff_fzgtyp(rec.get("suchbegriff"), rec.get("fzg_typ")), rec["sop"]'
)

# 替换 Review terminal 输出，显示合并后的 Suchbegriff。
s = s.replace(
    "{short_cell(rec.get('suchbegriff'))}",
    "{short_cell(merge_suchbegriff_fzgtyp(rec.get('suchbegriff'), rec.get('fzg_typ')))}"
)
s = s.replace(
    "{short_cell(rec['suchbegriff'])}",
    "{short_cell(merge_suchbegriff_fzgtyp(rec.get('suchbegriff'), rec.get('fzg_typ')))}"
)

# 如果新项目查重时用 rec.get("suchbegriff")，保持不变也可以，因为 clean_order 能在合并前文本里找到 Auftrag。
# 但为了日志和后续可读性，在 records 中额外保留一个字段。
# 在 read_wf_records append dict 之后很难通用修改，所以这里不强制。

out.write_text(s, encoding="utf-8")
print(f"OK: 已从 {src.name} 生成 {out.name}")
