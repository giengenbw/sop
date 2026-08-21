# -*- coding: utf-8 -*-
"""
Patch wf_update_liefertermine_local_v7.py -> wf_update_liefertermine_local_v8.py
修正 Koblenz old PSP pattern:
- 支持 00-23-0200104 这种 PSP 末段 7 位
- build_sop_maps 同时使用 Projektdefinition 和 PSP-Element-Prod 建索引
- 同一批次多候选时，先按序号 SEQ 匹配，再按 Auftrag 匹配
"""
from pathlib import Path

base = Path(__file__).resolve().parent
src = base / "wf_update_liefertermine_local_v7.py"
out = base / "wf_update_liefertermine_local_v8.py"

if not src.exists():
    raise FileNotFoundError(f"找不到 {src}，请把本 patch 文件放在 C:\\NewProjectSOP，并确认 v7 脚本文件名正确。")

s = src.read_text(encoding="utf-8")

s = s.replace("本地版 V7", "本地版 V8")
s = s.replace("V7 修正点：", "V8 修正点：")
s = s.replace("wf_update_liefertermine_local_v7.py", "wf_update_liefertermine_local_v8.py")

# 1) PSP token 支持 7 位末段，例如 00-23-0200104
s = s.replace(
    'return re.findall(r"\\d{2}-\\d{2}-\\d{4,6}(?:-\\d{1,2})?", to_text(value))',
    'return re.findall(r"\\d{2}-\\d{2}-\\d{4,7}(?:-\\d{1,2})?", to_text(value))'
)

# 2) base10 支持 6 或 7 位末段
s = s.replace(
    'return key[:10] if re.match(r"^\\d{2}-\\d{2}-\\d{6}$", key) else key',
    'return key[:10] if re.match(r"^\\d{2}-\\d{2}-\\d{6,7}$", key) else key'
)
s = s.replace(
    're.match(r"^\\d{2}-\\d{2}-\\d{6}$", k)',
    're.match(r"^\\d{2}-\\d{2}-\\d{6,7}$", k)'
)

# 3) 替换 build_sop_maps：同时用 Projektdefinition 和 PSP 建索引
start = s.index("def build_sop_maps")
end = s.index("\ndef extract_seq_from_psp", start)
new_build = r'''def build_sop_maps(records: List[Dict[str, Any]]) -> Tuple[Dict[str, List[Dict[str, Any]]], Dict[str, List[Dict[str, Any]]]]:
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

'''
s = s[:start] + new_build + s[end:]

# 4) 替换 extract_seq_from_psp：支持 00-23-0200104 -> 10
start = s.index("def extract_seq_from_psp")
end = s.index("\ndef extract_seq_from_name", start)
new_seq = r'''def extract_seq_from_psp(value: Any) -> Optional[int]:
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

'''
s = s[:start] + new_seq + s[end:]

# 5) resolve_sop_for_target_row 中：换成先 SEQ 再 Auftrag
old = r'''    target_order = clean_order(such_value) or clean_order(auftrag_value)
    if target_order:
        matches = [c for c in candidates if c.get("auftrag") == target_order or clean_order(c.get("suchbegriff")) == target_order]
        if len(matches) == 1:
            return matches[0].get("sop"), matched_key, f"AUFTRAG={target_order}"
        if len(matches) > 1:
            candidates = matches

    target_seq = extract_seq_from_psp(psp_value) or extract_seq_from_name(such_value)
    if target_seq is not None:
        matches = [c for c in candidates if extract_seq_from_name(c.get("suchbegriff")) == target_seq]
        if len(matches) == 1:
            return matches[0].get("sop"), matched_key, f"SEQ={target_seq:02d}"
        if len(matches) > 1:
            candidates = matches
'''
new = r'''    # 批量项目先按序号匹配，再按 Auftrag 匹配。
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
'''
if old not in s:
    raise RuntimeError("没有找到需要替换的 resolve_sop_for_target_row 代码块。请确认脚本是 v7 版本。")
s = s.replace(old, new)

out.write_text(s, encoding="utf-8")
print(f"OK: 已生成 {out}")
