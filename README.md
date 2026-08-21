# WF / AuftragsPSP → Liefertermine Fahrgestelle gesamt

> **语言 / Sprache：** [中文说明](#中文说明) | [Deutsche Anleitung](#deutsche-anleitung)
>
> 本工具在 Windows 电脑上本地读取 WF 导出文件，并更新 `Liefertermine Fahrgestelle gesamt.xlsx`。  
> Dieses Tool verarbeitet den WF-Export lokal unter Windows und aktualisiert `Liefertermine Fahrgestelle gesamt.xlsx`.

---

# 中文说明

[切换到德语 / Zur deutschen Anleitung](#deutsche-anleitung)

## 1. 重要提示：保护公司隐私

> [!CAUTION]
> 本程序涉及订单号、客户名称、项目号、交付日期及其他公司内部信息。请只在公司批准的电脑和存储位置中使用。

请务必遵守以下规则：

- **不要**把 Excel 文件、运行日志、截图或程序输出上传到公开网站、在线 Python 环境、公开 GitHub 仓库、网盘或未经公司批准的 AI/翻译工具。
- **不要**通过私人邮箱、私人聊天软件、私人 U 盘或私人云存储传输文件。
- 只能使用公司批准的软件、网络、文件夹和共享盘。
- 运行程序前关闭相关 Excel 文件，避免保存失败或产生损坏。
- 程序会在输入文件旁的 `backup` 文件夹中生成备份。备份中同样包含公司信息，必须按原文件的保密级别保护。
- 终端输出可能显示 PSP、Auftrag、Suchbegriff 和 SOP。不要把完整终端内容发给无权限人员。
- 如果需要寻求技术支持，应优先只提供**脱敏后的错误信息**。删除客户名、订单号、项目号、文件路径中的用户名等信息。
- 如不确定某个存储位置或工具是否获批，请先联系公司 IT、信息安全或数据保护负责人。

## 2. 这个程序做什么

程序分为两个阶段：

### 第一阶段：检查和生成更新文件

程序会：

1. 读取最新的 `export-Datentabelle_*.xlsx`。
2. 读取 `Liefertermine Fahrgestelle gesamt.xlsx`。
3. 为四个目标工作表检查并更新 SOP：
   - `Liefertermine Fgst.`
   - `München`
   - `Koblenz BAAINBw`
   - `69xLF10 BaWü`
4. 新增或复用当天日期的 SOP 列。
5. 新增或复用 `Differenz (SOP - LT)` 列。
6. 在 `Review_NewProjects` 中列出可能的新项目。
7. 在 `SOP_Changes` 中记录实际发生变化的 SOP。
8. 在 `Automation_Log` 中记录运行信息。
9. 保存一个新的输出文件，不直接覆盖原始总表。

### 第二阶段：应用人工批准的项目

在 `Review_NewProjects` 的 `Action ADD/NO` 列中填写 `ADD` 后，程序可把这些行追加到指定目标工作表。未填写或填写其他内容的行不会被新增。

## 3. 运行前需要准备什么

需要：

- 一台公司批准的 Windows 电脑。
- Python 3，建议使用 Python 3.11 或 3.12。
- Python 包 `openpyxl`。
- 程序文件：
  `wf_update_liefertermine_local_v12.py`
- WF 导出文件：
  `export-Datentabelle_*.xlsx`
- 总表：
  `Liefertermine Fahrgestelle gesamt.xlsx`

## 4. 创建本地文件夹

打开 Windows 文件资源管理器，在 `C:` 盘创建：

```text
C:\NewProjectSOP
```

把以下三个文件放入该文件夹：

```text
C:\NewProjectSOP\
├── wf_update_liefertermine_local_v12.py
├── export-Datentabelle_日期或编号.xlsx
└── Liefertermine Fahrgestelle gesamt.xlsx
```

注意：

- WF 文件名必须以 `export-Datentabelle_` 开头，并以 `.xlsx` 结尾。
- 如果存在多个符合条件的 WF 文件，程序默认选择**最后修改时间最新**的文件。
- 不要使用以 `~$` 开头的 Excel 临时文件。
- 开始前关闭所有相关 Excel 文件。

## 5. 安装 Python

### 5.1 先检查电脑是否已有 Python

1. 按 `Windows` 键。
2. 输入 `cmd`。
3. 打开“命令提示符”。
4. 输入：

```bat
python --version
```

如果显示类似下面的内容，说明 Python 已安装：

```text
Python 3.12.4
```

如果命令无效，再试：

```bat
py --version
```

### 5.2 如果没有 Python

请优先通过公司的 **Software Center、Company Portal 或 IT 服务台**安装公司批准的 Python 版本。

> [!IMPORTANT]
> 不要为了安装 Python 而绕过公司管理员权限、安全策略或代理设置，也不要从非官方或未经批准的网站下载安装程序。

如果公司允许自行安装 Python，安装时应勾选：

```text
Add python.exe to PATH
```

安装完成后关闭并重新打开命令提示符，再运行：

```bat
python --version
```

## 6. 安装 openpyxl

在命令提示符中运行：

```bat
python -m pip install openpyxl
```

如果电脑使用 `py` 命令，则运行：

```bat
py -m pip install openpyxl
```

检查是否安装成功：

```bat
python -c "import openpyxl; print(openpyxl.__version__)"
```

如果公司网络阻止安装，请联系 IT。不要把公司文件复制到私人电脑上解决此问题。

## 7. 第一阶段：生成 Review 和 SOP 更新文件

### 方法 A：先进入文件夹再运行

打开命令提示符，依次输入：

```bat
cd /d C:\NewProjectSOP
python wf_update_liefertermine_local_v12.py
```

如果 `python` 不可用而 `py` 可用：

```bat
cd /d C:\NewProjectSOP
py wf_update_liefertermine_local_v12.py
```

### 方法 B：使用完整路径

```bat
python C:\NewProjectSOP\wf_update_liefertermine_local_v12.py
```

默认输出文件为：

```text
C:\NewProjectSOP\Liefertermine Fahrgestelle gesamt_updated.xlsx
```

程序还会创建：

```text
C:\NewProjectSOP\backup\
```

其中保存带时间戳的输入文件备份。

## 8. 第一阶段完成后必须检查什么

打开：

```text
Liefertermine Fahrgestelle gesamt_updated.xlsx
```

重点检查：

1. `Review_NewProjects`
   - 检查每个候选项目是否确实应添加。
   - 在 `Action ADD/NO` 中填写 `ADD` 或 `NO`。
   - 只有准确填写 `ADD` 的行才会在第二阶段被添加。
2. `SOP_Changes`
   - 检查旧 SOP 与新 SOP 是否合理。
   - 特别检查 München、Koblenz BAAINBw 和其他批量项目的序号匹配。
3. 四个目标工作表
   - 检查当天日期的新 SOP 列。
   - 检查 `Differenz (SOP - LT)`。
   - 没有可识别交付日期的文字，例如 `am Lager (AZG)`，差值会留空。
4. `Automation_Log`
   - 检查读取的文件路径、候选数量和 SOP 修改数量。

> [!WARNING]
> 自动匹配只是辅助。保存或分发结果前，必须由业务负责人检查关键项目、批量项目和新增项目。

## 9. 第二阶段：应用已批准的 ADD 项目

完成检查并保存 Excel 后，在命令提示符运行：

```bat
cd /d C:\NewProjectSOP
python wf_update_liefertermine_local_v12.py ^
  --apply-approved ^
  --gesamt "Liefertermine Fahrgestelle gesamt_updated.xlsx" ^
  --out "Liefertermine Fahrgestelle gesamt_final.xlsx"
```

也可以写成一行：

```bat
python wf_update_liefertermine_local_v12.py --apply-approved --gesamt "Liefertermine Fahrgestelle gesamt_updated.xlsx" --out "Liefertermine Fahrgestelle gesamt_final.xlsx"
```

最终输出：

```text
C:\NewProjectSOP\Liefertermine Fahrgestelle gesamt_final.xlsx
```

默认会把 `ADD` 行追加到 `Liefertermine Fgst.`。

如需指定其他目标工作表：

```bat
python wf_update_liefertermine_local_v12.py --apply-approved --gesamt "Liefertermine Fahrgestelle gesamt_updated.xlsx" --out "Liefertermine Fahrgestelle gesamt_final.xlsx" --target-sheet "München"
```

## 10. 可选参数

查看帮助：

```bat
python wf_update_liefertermine_local_v12.py --help
```

指定 WF 文件：

```bat
python wf_update_liefertermine_local_v12.py --wf "C:\NewProjectSOP\export-Datentabelle_2026.xlsx"
```

指定总表和输出文件：

```bat
python wf_update_liefertermine_local_v12.py --gesamt "C:\NewProjectSOP\Liefertermine Fahrgestelle gesamt.xlsx" --out "C:\NewProjectSOP\Liefertermine Fahrgestelle gesamt_updated.xlsx"
```

路径包含空格时，必须使用英文双引号。

## 11. 常见问题

### `python` 不是内部或外部命令

尝试：

```bat
py --version
```

如果 `py` 可用，把说明中的 `python` 替换为 `py`。否则通过公司软件中心或 IT 安装 Python。

### `No module named 'openpyxl'`

运行：

```bat
python -m pip install openpyxl
```

### 找不到 WF 文件

确认：

- 文件与脚本在同一文件夹，或使用了正确的 `--wf` 路径。
- 文件名以 `export-Datentabelle_` 开头。
- 文件扩展名是 `.xlsx`。
- 文件不是以 `~$` 开头的临时文件。

### 找不到 `AuftragsPSP`

WF 文件中必须存在名为 `AuftragsPSP` 的工作表。请确认选中了正确的 WF 导出文件。

### 找不到总表

默认文件名必须准确为：

```text
Liefertermine Fahrgestelle gesamt.xlsx
```

也可以使用 `--gesamt` 明确指定文件。

### `[Errno 13] Permission denied` 或无法保存

- 关闭输入和输出 Excel 文件。
- 确认输出文件夹有写入权限。
- 确认输出文件未被其他用户或同步程序锁定。
- 不要直接把 `--out` 设置为输入文件本身。

### 程序显示多候选并跳过

终端出现 `SOP 跳过-多候选` 或 `AMBIGUOUS`，表示程序无法安全确定唯一 SOP。请在输出文件中人工检查，不要盲目覆盖。

### Excel 打开后差值为空

可能原因：

- SOP 或 Liefertermin 为空。
- Liefertermin 不是 Excel 日期，也不是以 `dd.mm.yyyy` 开头的文字。
- Excel 尚未重新计算公式。可以打开文件后保存一次，并检查计算设置。

## 12. 推荐的安全操作流程

1. 从批准的公司系统导出 WF 文件。
2. 将文件放入批准的本地工作文件夹。
3. 关闭 Excel。
4. 运行第一阶段。
5. 检查 `Review_NewProjects`、`SOP_Changes` 和四个目标表。
6. 仅对确认无误的候选填写 `ADD`。
7. 保存并关闭更新文件。
8. 运行第二阶段，生成 `final.xlsx`。
9. 对最终文件做抽样检查。
10. 按公司规定保存或归档文件，并妥善处理不再需要的临时副本和备份。

---

# Deutsche Anleitung

[Zur chinesischen Anleitung / 切换到中文](#中文说明)

## 1. Wichtiger Hinweis zum Schutz von Unternehmensdaten

> [!CAUTION]
> Das Programm verarbeitet unter anderem Auftragsnummern, Kundennamen, Projektnummern und Liefertermine. Es darf nur auf freigegebenen Firmenrechnern und in freigegebenen Speicherorten verwendet werden.

Bitte unbedingt beachten:

- Excel-Dateien, Protokolle, Screenshots und Terminalausgaben **nicht** auf öffentliche Webseiten, öffentliche Python-Plattformen, öffentliche GitHub-Repositories, private Cloudspeicher oder nicht freigegebene KI- und Übersetzungsdienste hochladen.
- Firmendaten nicht über private E-Mail-Konten, private Messenger, private USB-Sticks oder private Cloudkonten übertragen.
- Nur von der Firma freigegebene Software, Netzwerke, Ordner und Laufwerke verwenden.
- Vor dem Start alle betroffenen Excel-Dateien schließen.
- Das Programm erstellt im Ordner `backup` Sicherungskopien. Diese enthalten ebenfalls vertrauliche Firmendaten und müssen entsprechend geschützt werden.
- Die Terminalausgabe kann PSP-Elemente, Aufträge, Suchbegriffe und SOP-Termine enthalten. Sie darf nicht an unberechtigte Personen weitergegeben werden.
- Für Supportanfragen möglichst nur **anonymisierte Fehlermeldungen** verwenden. Kundennamen, Auftragsnummern, Projektnummern und Benutzernamen in Dateipfaden vorher entfernen.
- Bei Unsicherheit zuerst die interne IT, Informationssicherheit oder den Datenschutz kontaktieren.

## 2. Was macht das Programm?

Das Programm arbeitet in zwei Phasen.

### Phase 1: Prüfung und Erstellung der Aktualisierungsdatei

Das Programm:

1. liest den neuesten WF-Export `export-Datentabelle_*.xlsx`,
2. liest `Liefertermine Fahrgestelle gesamt.xlsx`,
3. prüft und aktualisiert SOP-Termine in vier Zielblättern:
   - `Liefertermine Fgst.`
   - `München`
   - `Koblenz BAAINBw`
   - `69xLF10 BaWü`
4. erstellt oder verwendet eine SOP-Spalte mit dem heutigen Datum,
5. erstellt oder verwendet die Spalte `Differenz (SOP - LT)`,
6. listet mögliche neue Projekte in `Review_NewProjects`,
7. dokumentiert echte SOP-Änderungen in `SOP_Changes`,
8. schreibt Laufdaten in `Automation_Log`,
9. speichert eine neue Ausgabedatei, ohne die ursprüngliche Gesamtliste direkt zu überschreiben.

### Phase 2: Freigegebene Projekte übernehmen

Wenn in `Review_NewProjects` in der Spalte `Action ADD/NO` der Wert `ADD` eingetragen wurde, können diese Zeilen in ein Zielblatt übernommen werden. Leere Zeilen oder andere Werte werden nicht hinzugefügt.

## 3. Voraussetzungen

Benötigt werden:

- ein freigegebener Windows-Firmenrechner,
- Python 3, empfohlen Python 3.11 oder 3.12,
- das Python-Paket `openpyxl`,
- die Programmdatei `wf_update_liefertermine_local_v12.py`,
- ein WF-Export `export-Datentabelle_*.xlsx`,
- die Gesamtliste `Liefertermine Fahrgestelle gesamt.xlsx`.

## 4. Lokalen Ordner anlegen

Im Windows-Explorer folgenden Ordner anlegen:

```text
C:\NewProjectSOP
```

Diese drei Dateien dort ablegen:

```text
C:\NewProjectSOP\
├── wf_update_liefertermine_local_v12.py
├── export-Datentabelle_Datum-oder-Nummer.xlsx
└── Liefertermine Fahrgestelle gesamt.xlsx
```

Hinweise:

- Der WF-Dateiname muss mit `export-Datentabelle_` beginnen und mit `.xlsx` enden.
- Bei mehreren passenden WF-Dateien verwendet das Programm standardmäßig die zuletzt geänderte Datei.
- Temporäre Excel-Dateien, die mit `~$` beginnen, werden nicht verwendet.
- Vor dem Start alle betroffenen Excel-Dateien schließen.

## 5. Python installieren

### 5.1 Prüfen, ob Python bereits installiert ist

1. Windows-Taste drücken.
2. `cmd` eingeben.
3. Die Eingabeaufforderung öffnen.
4. Folgenden Befehl eingeben:

```bat
python --version
```

Eine Ausgabe wie diese bedeutet, dass Python installiert ist:

```text
Python 3.12.4
```

Falls der Befehl nicht funktioniert:

```bat
py --version
```

### 5.2 Wenn Python nicht installiert ist

Python bevorzugt über das firmeninterne **Software Center, Company Portal oder den IT-Service** installieren lassen.

> [!IMPORTANT]
> Keine Administratorrechte, Sicherheitsrichtlinien oder Proxy-Einstellungen umgehen. Python nicht von unbekannten oder nicht freigegebenen Webseiten herunterladen.

Falls eine selbstständige Installation erlaubt ist, während der Installation folgende Option aktivieren:

```text
Add python.exe to PATH
```

Danach die Eingabeaufforderung schließen, neu öffnen und prüfen:

```bat
python --version
```

## 6. openpyxl installieren

In der Eingabeaufforderung ausführen:

```bat
python -m pip install openpyxl
```

Falls stattdessen `py` verwendet wird:

```bat
py -m pip install openpyxl
```

Installation prüfen:

```bat
python -c "import openpyxl; print(openpyxl.__version__)"
```

Wenn das Firmennetzwerk die Installation blockiert, die IT kontaktieren. Firmendateien nicht auf einen privaten Rechner kopieren.

## 7. Phase 1: Review und SOP-Aktualisierung erzeugen

### Variante A: Zuerst in den Ordner wechseln

```bat
cd /d C:\NewProjectSOP
python wf_update_liefertermine_local_v12.py
```

Falls nur `py` funktioniert:

```bat
cd /d C:\NewProjectSOP
py wf_update_liefertermine_local_v12.py
```

### Variante B: Vollständigen Pfad verwenden

```bat
python C:\NewProjectSOP\wf_update_liefertermine_local_v12.py
```

Standard-Ausgabedatei:

```text
C:\NewProjectSOP\Liefertermine Fahrgestelle gesamt_updated.xlsx
```

Zusätzlich wird folgender Sicherungsordner erstellt:

```text
C:\NewProjectSOP\backup\
```

## 8. Was muss nach Phase 1 geprüft werden?

Folgende Datei öffnen:

```text
Liefertermine Fahrgestelle gesamt_updated.xlsx
```

Besonders prüfen:

1. `Review_NewProjects`
   - Prüfen, ob jedes Projekt wirklich neu aufgenommen werden soll.
   - In `Action ADD/NO` entweder `ADD` oder `NO` eintragen.
   - Nur exakt mit `ADD` markierte Zeilen werden in Phase 2 ergänzt.
2. `SOP_Changes`
   - Alten und neuen SOP-Termin auf Plausibilität prüfen.
   - Serienprojekte, insbesondere München und Koblenz BAAINBw, sorgfältig prüfen.
3. Die vier Zielblätter
   - Neue SOP-Spalte mit dem heutigen Datum prüfen.
   - `Differenz (SOP - LT)` prüfen.
   - Texte ohne erkennbares Datum, zum Beispiel `am Lager (AZG)`, ergeben eine leere Differenz.
4. `Automation_Log`
   - Dateipfade, Anzahl der Kandidaten und Anzahl der SOP-Änderungen kontrollieren.

> [!WARNING]
> Die automatische Zuordnung ist nur eine Unterstützung. Kritische Projekte, Serienprojekte und neue Projekte müssen vor Freigabe oder Weitergabe fachlich geprüft werden.

## 9. Phase 2: Freigegebene ADD-Projekte übernehmen

Nach der Prüfung die Excel-Datei speichern und schließen. Danach ausführen:

```bat
cd /d C:\NewProjectSOP
python wf_update_liefertermine_local_v12.py ^
  --apply-approved ^
  --gesamt "Liefertermine Fahrgestelle gesamt_updated.xlsx" ^
  --out "Liefertermine Fahrgestelle gesamt_final.xlsx"
```

Der Befehl kann auch in einer Zeile eingegeben werden:

```bat
python wf_update_liefertermine_local_v12.py --apply-approved --gesamt "Liefertermine Fahrgestelle gesamt_updated.xlsx" --out "Liefertermine Fahrgestelle gesamt_final.xlsx"
```

Ergebnis:

```text
C:\NewProjectSOP\Liefertermine Fahrgestelle gesamt_final.xlsx
```

Standardmäßig werden die `ADD`-Zeilen an `Liefertermine Fgst.` angehängt.

Anderes Zielblatt festlegen:

```bat
python wf_update_liefertermine_local_v12.py --apply-approved --gesamt "Liefertermine Fahrgestelle gesamt_updated.xlsx" --out "Liefertermine Fahrgestelle gesamt_final.xlsx" --target-sheet "München"
```

## 10. Optionale Parameter

Hilfe anzeigen:

```bat
python wf_update_liefertermine_local_v12.py --help
```

Bestimmte WF-Datei angeben:

```bat
python wf_update_liefertermine_local_v12.py --wf "C:\NewProjectSOP\export-Datentabelle_2026.xlsx"
```

Gesamtliste und Ausgabedatei angeben:

```bat
python wf_update_liefertermine_local_v12.py --gesamt "C:\NewProjectSOP\Liefertermine Fahrgestelle gesamt.xlsx" --out "C:\NewProjectSOP\Liefertermine Fahrgestelle gesamt_updated.xlsx"
```

Pfade mit Leerzeichen müssen in geraden doppelten Anführungszeichen stehen.

## 11. Häufige Probleme

### `python` wurde nicht gefunden

Prüfen:

```bat
py --version
```

Wenn `py` funktioniert, in allen Befehlen `python` durch `py` ersetzen. Andernfalls Python über die Firmen-IT installieren.

### `No module named 'openpyxl'`

Ausführen:

```bat
python -m pip install openpyxl
```

### WF-Datei wurde nicht gefunden

Prüfen:

- Datei liegt im gleichen Ordner wie das Skript oder `--wf` zeigt auf den richtigen Pfad.
- Dateiname beginnt mit `export-Datentabelle_`.
- Dateiendung ist `.xlsx`.
- Es handelt sich nicht um eine temporäre Datei mit `~$` am Anfang.

### Tabellenblatt `AuftragsPSP` wurde nicht gefunden

Der WF-Export muss ein Tabellenblatt mit dem Namen `AuftragsPSP` enthalten. Prüfen, ob die richtige Exportdatei verwendet wurde.

### Gesamtliste wurde nicht gefunden

Der Standarddateiname muss exakt lauten:

```text
Liefertermine Fahrgestelle gesamt.xlsx
```

Alternativ die Datei mit `--gesamt` angeben.

### `[Errno 13] Permission denied` oder Speichern nicht möglich

- Alle betroffenen Excel-Dateien schließen.
- Schreibberechtigung für den Ausgabeordner prüfen.
- Prüfen, ob die Datei durch eine andere Person oder Synchronisierung gesperrt ist.
- Die Ausgabedatei darf nicht identisch mit der Eingabedatei sein.

### Mehrdeutige SOP-Kandidaten werden übersprungen

`SOP 跳过-多候选` oder `AMBIGUOUS` bedeutet, dass kein eindeutiger SOP-Termin ermittelt werden konnte. Diese Fälle müssen manuell geprüft werden.

### Differenz bleibt in Excel leer

Mögliche Gründe:

- SOP oder Liefertermin ist leer.
- Liefertermin ist weder ein Excel-Datum noch ein Text, der mit `dd.mm.yyyy` beginnt.
- Excel hat die Formeln noch nicht neu berechnet. Datei öffnen, Berechnungseinstellungen prüfen und erneut speichern.

## 12. Empfohlener sicherer Arbeitsablauf

1. WF-Datei aus einem freigegebenen Firmensystem exportieren.
2. Dateien in einen freigegebenen lokalen Arbeitsordner legen.
3. Excel schließen.
4. Phase 1 ausführen.
5. `Review_NewProjects`, `SOP_Changes` und die vier Zielblätter prüfen.
6. Nur sicher bestätigte Kandidaten mit `ADD` markieren.
7. Aktualisierte Datei speichern und schließen.
8. Phase 2 ausführen und die `final.xlsx` erzeugen.
9. Enddatei stichprobenartig kontrollieren.
10. Datei gemäß internen Vorgaben speichern oder archivieren und nicht mehr benötigte Arbeitskopien sowie Backups sicher behandeln.

---

## Technischer Kurzüberblick / 技术简要信息

- Umgebung / 环境: Windows, Python 3
- Abhängigkeit / 依赖包: `openpyxl`
- Standardordner / 默认目录: `C:\NewProjectSOP`
- Phase 1 Ausgabe / 第一阶段输出: `Liefertermine Fahrgestelle gesamt_updated.xlsx`
- Phase 2 Ausgabe / 第二阶段输出: `Liefertermine Fahrgestelle gesamt_final.xlsx`
- Verarbeitung / 处理方式: lokal auf dem Rechner / 仅在本机处理
