<p align="center">
  <img src="assets/logo.png" alt="WF SOP update for Liefertermine Fahrgestelle" width="128" />
</p>

<h1 align="center">WF SOP update for Liefertermine Fahrgestelle</h1>

<p align="center">Internal Windows-oriented tool that copies SOP dates from a WF Excel export into `Liefertermine Fahrgestelle gesamt.xlsx` without calling SAP.</p>

<p align="center">
  <a href="#readme-en"><img alt="English" src="https://img.shields.io/badge/English-EN-0F766E?style=for-the-badge" /></a>
  <a href="#readme-de"><img alt="Deutsch" src="https://img.shields.io/badge/Deutsch-DE-0F766E?style=for-the-badge" /></a>
  <a href="#readme-zh"><img alt="中文" src="https://img.shields.io/badge/%E4%B8%AD%E6%96%87-ZH-0F766E?style=for-the-badge" /></a>
</p>

<p align="center">
  <img alt="Python" src="https://img.shields.io/badge/Python-3-3776AB?style=flat-square&logo=python&logoColor=white" />
  <img alt="version" src="https://img.shields.io/badge/version-v13-0F172A?style=flat-square" />
  <img alt="status" src="https://img.shields.io/badge/status-internal-B45309?style=flat-square" />
</p>

<a id="readme-en"></a>

## English

### Overview

`wf_update_liefertermine_local_v13.py` is the current local script. It reads a Weekly Forecast / AuftragsPSP export and updates a chassis delivery workbook on disk. It does not open SAP and does not run transaction `CJ20N`. Earlier numbered scripts, patch scripts, and prompt text files are kept in the repository; they are not the daily entry point.

There is no `requirements.txt` and no `LICENSE` file.

### What it does

The script resolves files next to itself (`SCRIPT_DIR`), not by a hard-coded drive letter. The module comment still names `C:\NewProjectSOP` as the intended working folder. Put the script and the workbooks in the approved folder you actually use.

Phase 1 (default, no `--apply-approved`):

1. Finds the newest `export-Datentabelle_*.xlsx` beside the script, or the file or folder given with `--wf`. Excel lock files starting with `~$` are ignored.
2. Opens `Liefertermine Fahrgestelle gesamt.xlsx`, or the path given with `--gesamt`. A directory argument is treated as that folder plus the default file name. The WF workbook must contain a sheet named `AuftragsPSP`.
3. Copies timestamped backups of the inputs into a `backup` folder next to each input.
4. Updates SOP columns only inside the SOP area of these target sheets: `Liefertermine Fgst.`, `München`, `Koblenz BAAINBw`, `69xLF10 BaWü`. It reuses today's SOP column when one already exists, and reuses the adjacent `Differenz (SOP - LT)` column instead of creating a duplicate. The previous SOP chosen is the latest SOP date before today, or the rightmost SOP column if none is earlier.
5. Does not sort or rebuild the target sheets. Before save it snapshots non-SOP cells by PSP and aborts if those cells moved.
6. Writes candidates to `Review_NewProjects`, real SOP changes to `SOP_Changes`, and a run log to `Automation_Log`.
7. Saves through a temporary file and replaces the output only after a reopen check. The default output name is `Liefertermine Fahrgestelle gesamt_updated.xlsx`.

Ambiguous SOP matches are skipped and printed as `SOP 跳过-多候选` / `AMBIGUOUS`. They are not overwritten.

Phase 2 (`--apply-approved`):

- Reads the workbook given by `--gesamt` (use the phase-1 output).
- Appends only rows whose `Action ADD/NO` cell is exactly `ADD`.
- Default target sheet is `Liefertermine Fgst.`. Override with `--target-sheet`.
- Checks for duplicates again and writes new rows by header name.
- Default output when `--out` is omitted is still `Liefertermine Fahrgestelle gesamt_updated.xlsx`, so pass `--out` explicitly, for example `Liefertermine Fahrgestelle gesamt_final.xlsx`.

On exception the script prints that V13 blocked the output, points to the `backup` folder, and exits with code `1`. Success exits `0`.

Other Python files are historical: `wf_update_liefertermine_local.py`, `wf_update_liefertermine_local_v2.py` through `v12.py`, `wf_update_liefertermine.py`, and one-off patch scripts `patch_koblenz_v7_to_v8.py`, `patch_liefertermin_text_formula_v8_to_v9.py`, `patch_review_to_v10.py`, `patch_merge_fzgtyp_to_suchbegriff_to_v11.py`, `patch_fg_nr_to_artikelnummer_to_v12.py`. The three `.txt` files (`Copilot_WF_SOP_Direct_Execution_Prompt.txt`, `Copilot_WF_SOP_Prompt_with_Code.txt`, `WF_SOP_V14_LT_Wunsch_Prompt.txt`) are prompt notes, not runners. V14 is not implemented as a script in this tree.

### Repository layout

- `wf_update_liefertermine_local_v13.py` — current two-phase updater.
- `wf_update_liefertermine_local_v2.py` … `v12.py`, `wf_update_liefertermine_local.py`, `wf_update_liefertermine.py` — earlier updaters.
- `patch_*.py` — one-off patches between earlier versions.
- Prompt `.txt` files — not executed by the updater.

### Requirements

- Python 3 with `openpyxl` (`python -m pip install openpyxl`).
- The workbooks are Excel `.xlsx` files with the sheet names above. Close them before a run. A permission error usually means the file is open or locked.
- Intended for a company Windows workstation. The script itself uses `pathlib` and can be started with `python` or `py`.

### Quick start

```bat
cd /d C:\NewProjectSOP
python -m pip install openpyxl
python wf_update_liefertermine_local_v13.py
```

After reviewing `Review_NewProjects` and saving the updated workbook:

```bat
python wf_update_liefertermine_local_v13.py --apply-approved --gesamt "Liefertermine Fahrgestelle gesamt_updated.xlsx" --out "Liefertermine Fahrgestelle gesamt_final.xlsx"
```

Optional: `--wf`, `--gesamt`, `--out`, `--target-sheet` (default `Liefertermine Fgst.`). `python wf_update_liefertermine_local_v13.py --help` prints the argument help. Quote paths that contain spaces.

### Notes

- The original workbook is not the default output, but a wrong `--out` can still overwrite a file you name. Do not point `--out` at the input you still need.
- Only `ADD` is applied. Blank or other values are not inserted.
- Text without a recognized delivery date does not produce a numeric `Differenz (SOP - LT)`.
- Backups contain the same business data as the source files. Keep them on approved storage.
- Terminal lines can show PSP, order, and SOP values. Do not forward a full console log to people who are not allowed to see those workbooks.
- This repository has no `LICENSE` file.

<a id="readme-de"></a>

## Deutsch

### Überblick

`wf_update_liefertermine_local_v13.py` ist das aktuelle lokale Skript. Es liest einen Weekly-Forecast- / AuftragsPSP-Export und aktualisiert eine Fahrgestell-Liefertermin-Arbeitsmappe auf der Festplatte. SAP wird nicht geöffnet, Transaktion `CJ20N` wird nicht ausgeführt. Ältere nummerierte Skripte, Patch-Skripte und Prompt-Texte bleiben im Repository und sind nicht der tägliche Einstieg.

Eine `requirements.txt` und eine `LICENSE`-Datei fehlen.

### Funktionsumfang

Das Skript sucht Dateien neben sich selbst (`SCRIPT_DIR`), nicht über einen fest verdrahteten Laufwerksbuchstaben. Der Modulkommentar nennt `C:\NewProjectSOP` als vorgesehenen Arbeitsordner. Skript und Arbeitsmappen in den tatsächlich freigegebenen Ordner legen.

Phase 1 (Standard, ohne `--apply-approved`):

1. Nimmt die neueste Datei `export-Datentabelle_*.xlsx` neben dem Skript oder die mit `--wf` angegebene Datei oder den Ordner. Excel-Sperrdateien mit `~$` werden ignoriert.
2. Öffnet `Liefertermine Fahrgestelle gesamt.xlsx` oder den Pfad aus `--gesamt`. Ein Verzeichnisargument bedeutet dieser Ordner plus Standarddateiname. Die WF-Mappe muss ein Blatt `AuftragsPSP` enthalten.
3. Legt zeitgestempelte Kopien der Eingaben in einem Ordner `backup` neben der jeweiligen Eingabe ab.
4. Aktualisiert SOP-Spalten nur im SOP-Bereich der Zielblätter `Liefertermine Fgst.`, `München`, `Koblenz BAAINBw` und `69xLF10 BaWü`. Eine heutige SOP-Spalte wird wiederverwendet, die unmittelbar daneben stehende Spalte `Differenz (SOP - LT)` ebenfalls, statt eine zweite anzulegen. Als bisherige SOP gilt das jüngste SOP-Datum vor heute, sonst die am weitesten rechts stehende SOP-Spalte.
5. Sortiert und baut die Zielblätter nicht neu auf. Vor dem Speichern wird ein Schnappschuss der Nicht-SOP-Zellen je PSP gebildet; verschobene Zellen brechen den Lauf ab.
6. Schreibt Kandidaten nach `Review_NewProjects`, echte SOP-Änderungen nach `SOP_Changes` und einen Laufnachweis nach `Automation_Log`.
7. Speichert über eine temporäre Datei und ersetzt die Ausgabe erst nach erneuter Prüfung. Standardname: `Liefertermine Fahrgestelle gesamt_updated.xlsx`.

Mehrdeutige SOP-Treffer werden übersprungen und als `SOP 跳过-多候选` / `AMBIGUOUS` ausgegeben. Sie werden nicht überschrieben.

Phase 2 (`--apply-approved`):

- Liest die mit `--gesamt` genannte Mappe (die Ausgabe aus Phase 1 verwenden).
- Hängt nur Zeilen an, deren Zelle `Action ADD/NO` genau `ADD` ist.
- Standardzielblatt ist `Liefertermine Fgst.`. Abweichend `--target-sheet`.
- Prüft vor dem Anhängen erneut auf Dubletten und schreibt neue Zeilen nach Spaltennamen.
- Ohne `--out` heißt die Ausgabe weiterhin `Liefertermine Fahrgestelle gesamt_updated.xlsx`. `--out` daher ausdrücklich setzen, zum Beispiel `Liefertermine Fahrgestelle gesamt_final.xlsx`.

Bei einer Exception meldet das Skript, dass V13 die Ausgabe blockiert hat, verweist auf `backup` und beendet mit Code `1`. Erfolg ist `0`.

Weitere Python-Dateien sind historisch: `wf_update_liefertermine_local.py`, `wf_update_liefertermine_local_v2.py` bis `v12.py`, `wf_update_liefertermine.py` sowie die Einmal-Patches `patch_koblenz_v7_to_v8.py`, `patch_liefertermin_text_formula_v8_to_v9.py`, `patch_review_to_v10.py`, `patch_merge_fzgtyp_to_suchbegriff_to_v11.py`, `patch_fg_nr_to_artikelnummer_to_v12.py`. Die drei `.txt`-Dateien sind Prompt-Notizen, keine Laufprogramme. V14 ist in diesem Baum kein Skript.

### Verzeichnisstruktur

- `wf_update_liefertermine_local_v13.py` — aktueller Zwei-Phasen-Lauf.
- `wf_update_liefertermine_local_v2.py` … `v12.py`, `wf_update_liefertermine_local.py`, `wf_update_liefertermine.py` — frühere Stände.
- `patch_*.py` — einmalige Patches zwischen früheren Versionen.
- Prompt-`.txt`-Dateien — werden vom Updater nicht ausgeführt.

### Voraussetzungen

- Python 3 mit `openpyxl` (`python -m pip install openpyxl`).
- Die Mappen sind Excel-`.xlsx` mit den genannten Blattnamen. Vor dem Lauf schließen. Ein Berechtigungsfehler bedeutet meist, dass die Datei offen oder gesperrt ist.
- Vorgesehen für einen freigegebenen Windows-Firmenrechner. Das Skript selbst nutzt `pathlib` und startet mit `python` oder `py`.

### Schnellstart

```bat
cd /d C:\NewProjectSOP
python -m pip install openpyxl
python wf_update_liefertermine_local_v13.py
```

Nach Prüfung von `Review_NewProjects` und Speichern der aktualisierten Mappe:

```bat
python wf_update_liefertermine_local_v13.py --apply-approved --gesamt "Liefertermine Fahrgestelle gesamt_updated.xlsx" --out "Liefertermine Fahrgestelle gesamt_final.xlsx"
```

Optional: `--wf`, `--gesamt`, `--out`, `--target-sheet` (Standard `Liefertermine Fgst.`). `python wf_update_liefertermine_local_v13.py --help` zeigt die Hilfe. Pfade mit Leerzeichen in Anführungszeichen setzen.

### Hinweise

- Die Originalmappe ist nicht die Standardausgabe, ein falsches `--out` kann aber die genannte Datei überschreiben. `--out` nicht auf eine noch benötigte Eingabe zeigen.
- Nur `ADD` wird übernommen. Leere oder andere Werte werden nicht eingefügt.
- Text ohne erkennbares Lieferdatum ergibt keine numerische `Differenz (SOP - LT)`.
- Sicherungen enthalten dieselben Geschäftsdaten wie die Quellen. Nur auf freigegebenem Speicher ablegen.
- Die Konsole kann PSP, Auftrag und SOP zeigen. Das vollständige Protokoll nicht an Unberechtigte weitergeben.
- Eine `LICENSE`-Datei ist nicht vorhanden.

<a id="readme-zh"></a>

## 中文

### 概述

`wf_update_liefertermine_local_v13.py` 是当前的本地脚本。它读取 Weekly Forecast / AuftragsPSP 导出，并在磁盘上更新底盘交期工作簿。不打开 SAP，也不执行事务码 `CJ20N`。仓库中保留了更早的编号脚本、补丁脚本和提示词文本，它们不是日常入口。

没有 `requirements.txt`，也没有 `LICENSE` 文件。

### 功能

脚本按自身所在目录（`SCRIPT_DIR`）解析文件，没有写死盘符。模块注释仍把 `C:\NewProjectSOP` 写成预期工作文件夹。请把脚本和工作簿放在实际获准使用的目录中。

第一阶段（默认，不加 `--apply-approved`）：

1. 选取脚本旁边最新的 `export-Datentabelle_*.xlsx`，或 `--wf` 指定的文件或文件夹。以 `~$` 开头的 Excel 锁定文件会被忽略。
2. 打开 `Liefertermine Fahrgestelle gesamt.xlsx`，或 `--gesamt` 给出的路径。若参数是目录，则使用该目录加上默认文件名。WF 工作簿必须含有名为 `AuftragsPSP` 的工作表。
3. 在每个输入文件旁边的 `backup` 文件夹中写入带时间戳的副本。
4. 只在 SOP 区域内更新这些目标表：`Liefertermine Fgst.`、`München`、`Koblenz BAAINBw`、`69xLF10 BaWü`。若已有今天的 SOP 列则复用，并复用紧邻的 `Differenz (SOP - LT)` 列，而不是再插一列。作为“上一版 SOP”的列，是今天之前日期最新的 SOP；若不存在，则用最右侧 SOP 列。
5. 不排序、不重建目标表。保存前按 PSP 对非 SOP 单元格做快照，若这些单元格错位则中止。
6. 候选项目写入 `Review_NewProjects`，实际 SOP 变化写入 `SOP_Changes`，运行记录写入 `Automation_Log`。
7. 先写入临时文件，重新打开校验通过后才替换正式输出。默认输出名为 `Liefertermine Fahrgestelle gesamt_updated.xlsx`。

无法唯一确定的 SOP 会跳过，并打印 `SOP 跳过-多候选` / `AMBIGUOUS`，不会被覆盖。

第二阶段（`--apply-approved`）：

- 读取 `--gesamt` 指定的工作簿（应使用第一阶段的输出）。
- 只追加 `Action ADD/NO` 单元格恰好为 `ADD` 的行。
- 默认目标表为 `Liefertermine Fgst.`，可用 `--target-sheet` 更改。
- 追加前再次查重，并按表头名称写入新行。
- 省略 `--out` 时，输出名仍是 `Liefertermine Fahrgestelle gesamt_updated.xlsx`，因此应显式传入 `--out`，例如 `Liefertermine Fahrgestelle gesamt_final.xlsx`。

发生异常时，脚本说明 V13 已阻止输出，并指向 `backup` 文件夹，退出码为 `1`。成功为 `0`。

其他 Python 文件属于历史版本：`wf_update_liefertermine_local.py`、`wf_update_liefertermine_local_v2.py` 至 `v12.py`、`wf_update_liefertermine.py`，以及一次性补丁 `patch_koblenz_v7_to_v8.py`、`patch_liefertermin_text_formula_v8_to_v9.py`、`patch_review_to_v10.py`、`patch_merge_fzgtyp_to_suchbegriff_to_v11.py`、`patch_fg_nr_to_artikelnummer_to_v12.py`。三个 `.txt` 文件是提示词笔记，不是可运行程序。本目录中没有 V14 脚本。

### 目录结构

- `wf_update_liefertermine_local_v13.py` — 当前两阶段更新程序。
- `wf_update_liefertermine_local_v2.py` … `v12.py`、`wf_update_liefertermine_local.py`、`wf_update_liefertermine.py` — 较早版本。
- `patch_*.py` — 旧版本之间的一次性补丁。
- 提示词 `.txt` — 更新程序不会执行。

### 运行环境

- Python 3 与 `openpyxl`（`python -m pip install openpyxl`）。
- 工作簿为上述表名的 Excel `.xlsx`。运行前关闭文件。权限错误通常表示文件正被打开或锁定。
- 预期在公司批准的 Windows 电脑上使用。脚本本身使用 `pathlib`，可用 `python` 或 `py` 启动。

### 快速开始

```bat
cd /d C:\NewProjectSOP
python -m pip install openpyxl
python wf_update_liefertermine_local_v13.py
```

核对 `Review_NewProjects` 并保存更新后的工作簿，然后：

```bat
python wf_update_liefertermine_local_v13.py --apply-approved --gesamt "Liefertermine Fahrgestelle gesamt_updated.xlsx" --out "Liefertermine Fahrgestelle gesamt_final.xlsx"
```

可选参数：`--wf`、`--gesamt`、`--out`、`--target-sheet`（默认 `Liefertermine Fgst.`）。`python wf_update_liefertermine_local_v13.py --help` 显示帮助。路径含空格时使用引号。

### 说明

- 原始总表不是默认输出，但错误的 `--out` 仍会覆盖你写出的文件名。不要把 `--out` 指到仍需保留的输入文件。
- 只有 `ADD` 会被写入。空白或其他内容不会新增。
- 无法识别为日期的交期文字不会得到数值型 `Differenz (SOP - LT)`。
- 备份与源文件含有相同的业务数据，只能放在获准的存储位置。
- 终端可能显示 PSP、订单和 SOP。不要把完整控制台日志转给无权查看这些工作簿的人。
- 本仓库没有 `LICENSE` 文件。
