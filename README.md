<p align="center">
  <img src="assets/logo.png" alt="BMAN chassis code check" width="128" />
</p>

<h1 align="center">BMAN chassis code check</h1>

<p align="center">Internal scripts that extract MAN order-document codes from local PDFs and compare them with an FG-Prüfung workbook.</p>

<p align="center">
  <a href="#readme-en"><img alt="English" src="https://img.shields.io/badge/English-EN-0F766E?style=for-the-badge" /></a>
  <a href="#readme-de"><img alt="Deutsch" src="https://img.shields.io/badge/Deutsch-DE-0F766E?style=for-the-badge" /></a>
  <a href="#readme-zh"><img alt="中文" src="https://img.shields.io/badge/%E4%B8%AD%E6%96%87-ZH-0F766E?style=for-the-badge" /></a>
</p>

<p align="center">
  <img alt="Python" src="https://img.shields.io/badge/Python-3-3776AB?style=flat-square&logo=python&logoColor=white" />
  <img alt="version" src="https://img.shields.io/badge/version-n%2Fa-0F172A?style=flat-square" />
  <img alt="status" src="https://img.shields.io/badge/status-internal-B45309?style=flat-square" />
</p>

<a id="readme-en"></a>

## English

### Overview

These scripts support an internal check of MAN chassis configuration codes. They read fixed file names in the current directory, write Excel files beside the scripts, and do not connect to SAP. None of them accepts command-line arguments. There is no `requirements.txt` and no `LICENSE` file. `Bestellunterlagen_专业核查提示词_含代码.txt` is a prompt note with embedded source, not an entry point.

### What it does

Recommended order for one FG check:

1. `man_to_pdf.py` opens `man.pdf` and writes `man_Bestellunterlagen.xlsx`. The code pattern is `0P…`, `DE…`, `TD` plus digits, `ZS…`, `ZLS` plus digits, `ZW` plus digits, or `ZLA` plus digits. Despite a comment that mentions page 6, the loop is `pdf.pages[0:]`, so every page is read. Extraction stops at the markers `Technische Daten` and `Preiszusammenstellung`.
2. `man_darius.py` opens `FG Prüfung.pdf` and writes `FG Prüfung_Codes.xlsx`. It keeps five-character codes and `-`, and recognizes remark words `OK`, `Entfall`, `NatZu`, and `hinzufügen`.
3. `man_check.py` finds the first `.xlsx` whose name contains `Codes` and the first whose name contains `Bestellunterlagen` (sorted name, skip `~$`). It reads columns by position, not by header: column A is the remark, column B is the code. Rules: `OK` or `hinzufügen` means the five-character code must appear in column A of the Bestellunterlagen file; `Entfall` means it must not. Other remarks, empty rows, and codes that are not five letters or digits become `SKIP` or `WARNUNG`. Results are `PASS` or `FAIL`. Output: `man_check_output_<codes-stem>_vs_<bestell-stem>.xlsx` with sheets `Summary`, `Details`, and `FAIL_only`.

Additional scripts, also with hard-coded names:

- `man_check_v2.py` looks for an `.xlsx` whose name contains `Codes`, plus an `.xlsx` and a `.pdf` whose names contain `man` (not `Bestellunterlagen`). If the code is missing from the workbook it can still pass by a text search in that PDF. Output: `man_check_output_<codes-stem>.xlsx` with `Summary`, `Details`, and `FAIL_only`. Summary counts include `PASS_CODE` and `PASS_TEXT`. Because the match is a substring sort, a name such as `man_check_output_…` also contains `man`.
- `man_2_angebot_vergleich.py` compares `man old.pdf` and `man.pdf`. Output: `MAN_PDF_Bestellunterlagen_Vergleich_<old-stem>_vs_<new-stem>.xlsx` with sheets `Summary`, `Only_in_OLD`, `Only_in_NEW`, `Matched`, `Changed_Description`, `Details`, `Extracted_OLD`, `Extracted_NEW`.
- `compare_three_man_fg.py` reads `man old.pdf`, `man.pdf`, and `FG Prüfung Goch.pdf`. Output: `Vergleich_MAN_old_MAN_new_FG_Pruefung.xlsx` with presence sheets (`Only_in_MAN_OLD`, `Only_in_MAN_NEW`, `Only_in_FG`, `In_All_Three`, and the pairwise sheets) plus `Summary`, `Unique_Codes`, `Details`, and three `Extracted_*` sheets.
- `clear_files.py` deletes every `.xlsx` and `.pdf` in the current directory. There is no prompt and no exclude list.

### Repository layout

- `man_to_pdf.py`, `man_darius.py`, `man_check.py` — extract, then compare.
- `man_check_v2.py` — workbook check with a PDF text fallback; keyword `man`.
- `man_2_angebot_vergleich.py` — two MAN PDFs.
- `compare_three_man_fg.py` — two MAN PDFs plus one FG PDF.
- `clear_files.py` — deletes local PDF and Excel files.
- `Bestellunterlagen_专业核查提示词_含代码.txt` — prompt note, not executed.

### Requirements

- Python 3 with `pdfplumber`, `pandas`, and `openpyxl`.
- Input PDFs must use the exact names above and sit in the working directory. Excel files must be closed before a script writes them.
- Install from an approved source: `python -m pip install pdfplumber pandas openpyxl`.

### Quick start

```bat
python -m pip install pdfplumber pandas openpyxl
python man_to_pdf.py
python man_darius.py
python man_check.py
```

If `python` is not on `PATH`, use `py` instead. Read `Summary`, then `FAIL_only`. Do not run `clear_files.py` unless you intend to delete every PDF and Excel file in that folder.

### Notes

- This is an internal aid. `PASS` only means the coded rule matched the extracted cells. It is not a release of the vehicle order.
- `man_check.py` uses the alphabetically first matching workbook when several names contain `Codes` or `Bestellunterlagen`. Move older workbooks out of the folder first.
- `NatZu` is stored by `man_darius.py` but is not an `OK` / `Entfall` rule in `man_check.py`; those rows are `SKIP`.
- Recognition depends on pdfplumber text positions. Scanned pages without a text layer will not populate codes.
- `clear_files.py` is destructive and immediate.
- Do not commit PDFs, workbooks, or console output that contains order, price, or customer data.
- This repository has no `LICENSE` file.

<a id="readme-de"></a>

## Deutsch

### Überblick

Diese Skripte unterstützen eine interne Prüfung von MAN-Fahrgestellcodes. Sie lesen feste Dateinamen im aktuellen Verzeichnis, schreiben Excel-Dateien neben die Skripte und verbinden sich nicht mit SAP. Keines akzeptiert Kommandozeilenargumente. Eine `requirements.txt` und eine `LICENSE`-Datei fehlen. `Bestellunterlagen_专业核查提示词_含代码.txt` ist eine Prompt-Notiz mit eingebettetem Quelltext, kein Startpunkt.

### Funktionsumfang

Empfohlene Reihenfolge für eine FG-Prüfung:

1. `man_to_pdf.py` öffnet `man.pdf` und schreibt `man_Bestellunterlagen.xlsx`. Das Codemuster ist `0P…`, `DE…`, `TD` plus Ziffern, `ZS…`, `ZLS` plus Ziffern, `ZW` plus Ziffern oder `ZLA` plus Ziffern. Ein Kommentar nennt Seite 6, die Schleife ist aber `pdf.pages[0:]` und liest jede Seite. Die Extraktion endet bei `Technische Daten` und `Preiszusammenstellung`.
2. `man_darius.py` öffnet `FG Prüfung.pdf` und schreibt `FG Prüfung_Codes.xlsx`. Es behält fünfstellige Codes und `-` und erkennt die Bemerkungen `OK`, `Entfall`, `NatZu` und `hinzufügen`.
3. `man_check.py` nimmt die erste `.xlsx`, deren Name `Codes` enthält, und die erste mit `Bestellunterlagen` (nach Name sortiert, `~$` übersprungen). Gelesen wird nach Spaltenposition, nicht nach Überschrift: Spalte A ist die Bemerkung, Spalte B der Code. Regeln: `OK` oder `hinzufügen` verlangt den fünfstelligen Code in Spalte A der Bestellunterlagen; `Entfall` verlangt, dass er dort fehlt. Andere Bemerkungen, leere Zeilen und Codes, die nicht fünf Buchstaben oder Ziffern sind, werden `SKIP` oder `WARNUNG`. Ergebnisse sind `PASS` oder `FAIL`. Ausgabe: `man_check_output_<Codes-Stamm>_vs_<Bestell-Stamm>.xlsx` mit den Blättern `Summary`, `Details` und `FAIL_only`.

Weitere Skripte, ebenfalls mit festen Namen:

- `man_check_v2.py` sucht eine `.xlsx` mit `Codes` im Namen sowie eine `.xlsx` und eine `.pdf` mit `man` im Namen (nicht `Bestellunterlagen`). Fehlt der Code in der Arbeitsmappe, kann ein Texttreffer in dieser PDF noch bestehen. Ausgabe: `man_check_output_<Codes-Stamm>.xlsx` mit `Summary`, `Details` und `FAIL_only`. Die Zusammenfassung zählt `PASS_CODE` und `PASS_TEXT`. Der Vergleich ist eine Teilzeichenfolge; ein Name wie `man_check_output_…` enthält ebenfalls `man`.
- `man_2_angebot_vergleich.py` vergleicht `man old.pdf` und `man.pdf`. Ausgabe: `MAN_PDF_Bestellunterlagen_Vergleich_<alt>_vs_<neu>.xlsx` mit `Summary`, `Only_in_OLD`, `Only_in_NEW`, `Matched`, `Changed_Description`, `Details`, `Extracted_OLD`, `Extracted_NEW`.
- `compare_three_man_fg.py` liest `man old.pdf`, `man.pdf` und `FG Prüfung Goch.pdf`. Ausgabe: `Vergleich_MAN_old_MAN_new_FG_Pruefung.xlsx` mit Anwesenheitsblättern (`Only_in_MAN_OLD`, `Only_in_MAN_NEW`, `Only_in_FG`, `In_All_Three` und die paarweisen Blätter) sowie `Summary`, `Unique_Codes`, `Details` und drei `Extracted_*`-Blättern.
- `clear_files.py` löscht jede `.xlsx` und `.pdf` im aktuellen Verzeichnis. Ohne Rückfrage und ohne Ausnahmeliste.

### Verzeichnisstruktur

- `man_to_pdf.py`, `man_darius.py`, `man_check.py` — auslesen, dann vergleichen.
- `man_check_v2.py` — Mappenprüfung mit PDF-Text als Ausweichweg; Schlüsselwort `man`.
- `man_2_angebot_vergleich.py` — zwei MAN-PDFs.
- `compare_three_man_fg.py` — zwei MAN-PDFs plus eine FG-PDF.
- `clear_files.py` — löscht lokale PDF- und Excel-Dateien.
- `Bestellunterlagen_专业核查提示词_含代码.txt` — Prompt-Notiz, wird nicht ausgeführt.

### Voraussetzungen

- Python 3 mit `pdfplumber`, `pandas` und `openpyxl`.
- Die Eingabe-PDFs müssen exakt die genannten Namen haben und im Arbeitsverzeichnis liegen. Excel-Dateien vor dem Schreiben schließen.
- Installation aus freigegebener Quelle: `python -m pip install pdfplumber pandas openpyxl`.

### Schnellstart

```bat
python -m pip install pdfplumber pandas openpyxl
python man_to_pdf.py
python man_darius.py
python man_check.py
```

Wenn `python` nicht im `PATH` liegt, `py` verwenden. Zuerst `Summary`, dann `FAIL_only` lesen. `clear_files.py` nur starten, wenn jede PDF- und Excel-Datei in diesem Ordner gelöscht werden soll.

### Hinweise

- Internes Hilfsmittel. `PASS` bedeutet nur, dass die programmierte Regel zu den extrahierten Zellen passt. Das ist keine Freigabe der Fahrzeugbestellung.
- `man_check.py` nimmt bei mehreren Treffern die alphabetisch erste Mappe mit `Codes` oder `Bestellunterlagen`. Ältere Mappen vorher aus dem Ordner nehmen.
- `NatZu` wird von `man_darius.py` übernommen, ist in `man_check.py` aber keine `OK`-/`Entfall`-Regel; diese Zeilen werden `SKIP`.
- Die Erkennung hängt von den Textpositionen in pdfplumber ab. Gescannte Seiten ohne Textebene liefern keine Codes.
- `clear_files.py` löscht sofort und ohne Rückfrage.
- PDFs, Arbeitsmappen oder Konsolenausgaben mit Bestell-, Preis- oder Kundendaten nicht committen.
- Eine `LICENSE`-Datei ist nicht vorhanden.

<a id="readme-zh"></a>

## 中文

### 概述

这些脚本用于内部核对 MAN 底盘配置码。它们读取当前目录中的固定文件名，在脚本旁写出 Excel，不连接 SAP。没有任何命令行参数。没有 `requirements.txt`，也没有 `LICENSE` 文件。`Bestellunterlagen_专业核查提示词_含代码.txt` 是内嵌源码的提示词笔记，不是入口。

### 功能

一次 FG 检查的建议顺序：

1. `man_to_pdf.py` 打开 `man.pdf`，写出 `man_Bestellunterlagen.xlsx`。码格式为 `0P…`、`DE…`、`TD` 加数字、`ZS…`、`ZLS` 加数字、`ZW` 加数字或 `ZLA` 加数字。注释提到从第 6 页开始，但循环是 `pdf.pages[0:]`，因此读取全部页面。遇到 `Technische Daten` 与 `Preiszusammenstellung` 后停止提取。
2. `man_darius.py` 打开 `FG Prüfung.pdf`，写出 `FG Prüfung_Codes.xlsx`。保留五位码和 `-`，识别备注词 `OK`、`Entfall`、`NatZu`、`hinzufügen`。
3. `man_check.py` 按文件名排序，取第一个名称含 `Codes` 的 `.xlsx` 和第一个名称含 `Bestellunterlagen` 的 `.xlsx`（跳过 `~$`）。按列位置而不是表头读取：A 列为备注，B 列为码。规则：`OK` 或 `hinzufügen` 要求该五位码出现在订购资料 A 列；`Entfall` 要求不出现。其他备注、空行以及不是五位字母或数字的码记为 `SKIP` 或 `WARNUNG`。检查结果为 `PASS` 或 `FAIL`。输出：`man_check_output_<Codes 主名>_vs_<订购资料主名>.xlsx`，工作表 `Summary`、`Details`、`FAIL_only`。

其他脚本同样使用写死的文件名：

- `man_check_v2.py` 查找名称含 `Codes` 的 `.xlsx`，以及名称含 `man`（不是 `Bestellunterlagen`）的 `.xlsx` 和 `.pdf`。码若不在工作簿中，仍可能因 PDF 文本命中而通过。输出：`man_check_output_<Codes 主名>.xlsx`，含 `Summary`、`Details`、`FAIL_only`。汇总含 `PASS_CODE` 与 `PASS_TEXT`。匹配是子串；`man_check_output_…` 这类文件名也含有 `man`。
- `man_2_angebot_vergleich.py` 比较 `man old.pdf` 与 `man.pdf`。输出：`MAN_PDF_Bestellunterlagen_Vergleich_<旧主名>_vs_<新主名>.xlsx`，工作表 `Summary`、`Only_in_OLD`、`Only_in_NEW`、`Matched`、`Changed_Description`、`Details`、`Extracted_OLD`、`Extracted_NEW`。
- `compare_three_man_fg.py` 读取 `man old.pdf`、`man.pdf` 和 `FG Prüfung Goch.pdf`。输出：`Vergleich_MAN_old_MAN_new_FG_Pruefung.xlsx`，含出现情况表（`Only_in_MAN_OLD`、`Only_in_MAN_NEW`、`Only_in_FG`、`In_All_Three` 及两两交集表）以及 `Summary`、`Unique_Codes`、`Details` 和三张 `Extracted_*` 表。
- `clear_files.py` 删除当前目录中全部 `.xlsx` 和 `.pdf`。没有确认，也没有排除列表。

### 目录结构

- `man_to_pdf.py`、`man_darius.py`、`man_check.py` — 先提取，再比较。
- `man_check_v2.py` — 工作簿检查，并以 PDF 文本作后备；关键字为 `man`。
- `man_2_angebot_vergleich.py` — 两份 MAN PDF。
- `compare_three_man_fg.py` — 两份 MAN PDF 加一份 FG PDF。
- `clear_files.py` — 删除本地 PDF 与 Excel。
- `Bestellunterlagen_专业核查提示词_含代码.txt` — 提示词笔记，不会被执行。

### 运行环境

- Python 3，以及 `pdfplumber`、`pandas`、`openpyxl`。
- 输入 PDF 必须使用上述准确文件名，并放在工作目录。写出 Excel 前请关闭这些文件。
- 从批准的来源安装：`python -m pip install pdfplumber pandas openpyxl`。

### 快速开始

```bat
python -m pip install pdfplumber pandas openpyxl
python man_to_pdf.py
python man_darius.py
python man_check.py
```

若 `python` 不在 `PATH` 中，改用 `py`。先看 `Summary`，再看 `FAIL_only`。除非打算删除该文件夹中的全部 PDF 和 Excel，否则不要运行 `clear_files.py`。

### 说明

- 这是内部辅助。`PASS` 只表示编码规则与提取到的单元格一致，不是车辆订单的放行。
- 多个文件名含 `Codes` 或 `Bestellunterlagen` 时，`man_check.py` 使用按名称排序后的第一个。运行前请把旧工作簿移出目录。
- `man_darius.py` 会保存 `NatZu`，但 `man_check.py` 不把它当作 `OK` / `Entfall` 规则，这些行是 `SKIP`。
- 识别依赖 pdfplumber 的文字位置。没有文本层的扫描页不会抽出配置码。
- `clear_files.py` 会立即删除，没有确认。
- 不要提交含订单、价格或客户数据的 PDF、工作簿或控制台输出。
- 本仓库没有 `LICENSE` 文件。
