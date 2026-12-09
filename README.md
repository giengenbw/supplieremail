<p align="center">
  <img src="assets/logo.png" alt="Supplier Email Drafts" width="128" />
</p>

<h1 align="center">Supplier Email Drafts</h1>

<p align="center">Internal procurement utility that builds one plain-text supplier email draft per company from an open-order workbook.</p>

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

`generate_supplier_emails.py` reads worksheet `Tabelle1` in an `.xlsx` file and writes consolidated email drafts for buyers. It is an internal drafting aid. It does not send mail, and it does not connect to SAP or to a mailbox.

### What it does

- Opens the workbook with the Python standard library (`zipfile` and XML). No third-party packages are required.
- Keeps rows whose `Einkäufergruppe` matches `--buyer-group`, compared case-insensitively.
- Optionally limits rows by `AB-Liefertermin` using `--delivery-date-from`, `--delivery-date-to`, and `--exclude-without-ab-date`.
- Groups the remaining rows by `Lieferant/Lieferwerk`. A leading supplier number is split from the name when the cell starts with digits.
- Writes German when the supplier name matches a legal-form pattern (`gmbh`, `ggmbh`, `ag`, `kg`, `ohg`, `ug`, `gbr`, `kgaa`, or `GmbH & Co. KG`). Every other name is written in English. This is a name check, not a country or master-data lookup.
- Each draft lists purchase order, item, material, short text, open quantity, current confirmation date, confirmation fields, plant, storage location, net price, and open value, followed by a total per currency.
- Excel date serials in `Belegdatum` and `AB-Liefertermin` are converted. Dates in the text use `DD.MM.YYYY`.

### Repository layout

- `generate_supplier_emails.py` — the only program in this repository.

### Requirements

- Python 3. The script uses only the standard library.

### Quick start

The workbook must contain a sheet named `Tabelle1`. Columns used by the draft include `Einkäufergruppe`, `Lieferant/Lieferwerk`, `Einkaufsbeleg`, `Position`, `Material`, `Kurztext`, `noch zu liefern (Menge)`, `AB-Liefertermin`, `Maßgebl. Bestätigung`, `Bestätigungen (alle)`, `AB-Hinweis`, `Werk`, `Lagerort`, `Nettopreis`, `Währung`, and `noch zu liefern (Wert)`.

```bash
python generate_supplier_emails.py ORDERS.xlsx --buyer-group F08 --new-delivery-date 31.12.2026
```

`F08` is the example buyer group shown by the program help. Replace it with the group in the sheet. `--new-delivery-date` accepts `DD.MM.YYYY`, `YYYY-MM-DD`, or `DD/MM/YYYY`.

Optional arguments:

- `--output PATH` — default `supplier_emails.txt`
- `--delivery-date-from` and `--delivery-date-to` — same date formats as the requested date
- `--exclude-without-ab-date` — drop rows that have no `AB-Liefertermin`

The program prints the number of suppliers and order items written.

### Notes

- The output is a UTF-8 text file with a BOM. Review every draft before anyone sends it.
- Prices and open values are copied from the sheet. The program does not recalculate conditions.
- Data rows with an empty column A are skipped.
- The language rule can misclassify a supplier when the legal form is missing, or when a non-German name contains one of the matched abbreviations.
- Do not store workbooks or generated drafts that contain live order, price, or supplier data in this repository.
- This repository has no `LICENSE` file.

<a id="readme-de"></a>

## Deutsch

### Überblick

`generate_supplier_emails.py` liest das Arbeitsblatt `Tabelle1` einer `.xlsx`-Datei und erzeugt je Lieferant einen zusammengefassten E-Mail-Entwurf. Das Programm ist ein internes Hilfsmittel für den Einkauf. Es versendet keine E-Mails und verbindet sich weder mit SAP noch mit einem Postfach.

### Funktionsumfang

- Die Arbeitsmappe wird mit der Python-Standardbibliothek (`zipfile` und XML) gelesen. Zusätzliche Pakete sind nicht erforderlich.
- Übernommen werden Zeilen, deren `Einkäufergruppe` mit `--buyer-group` übereinstimmt. Der Vergleich ignoriert Groß- und Kleinschreibung.
- `AB-Liefertermin` kann mit `--delivery-date-from`, `--delivery-date-to` und `--exclude-without-ab-date` eingeschränkt werden.
- Die verbleibenden Zeilen werden nach `Lieferant/Lieferwerk` gruppiert. Eine führende Lieferantennummer wird vom Namen getrennt, wenn die Zelle mit Ziffern beginnt.
- Der Text ist deutsch, wenn der Lieferantenname ein Rechtsformmuster enthält (`gmbh`, `ggmbh`, `ag`, `kg`, `ohg`, `ug`, `gbr`, `kgaa` oder `GmbH & Co. KG`). Alle übrigen Namen werden auf Englisch geschrieben. Das ist eine Namensprüfung, keine Länder- oder Stammdatenabfrage.
- Jeder Entwurf nennt Bestellung, Position, Material, Kurztext, offene Menge, aktuellen Bestätigungstermin, Bestätigungsfelder, Werk, Lagerort, Nettopreis und offenen Wert, danach eine Summe je Währung.
- Excel-Datumsserien in `Belegdatum` und `AB-Liefertermin` werden umgerechnet. Datumsangaben im Text verwenden `TT.MM.JJJJ`.

### Repository-Struktur

- `generate_supplier_emails.py` — das einzige Programm in diesem Repository.

### Voraussetzungen

- Python 3. Das Skript verwendet ausschließlich die Standardbibliothek.

### Schnellstart

Die Arbeitsmappe muss ein Blatt namens `Tabelle1` enthalten. Der Entwurf verwendet unter anderem `Einkäufergruppe`, `Lieferant/Lieferwerk`, `Einkaufsbeleg`, `Position`, `Material`, `Kurztext`, `noch zu liefern (Menge)`, `AB-Liefertermin`, `Maßgebl. Bestätigung`, `Bestätigungen (alle)`, `AB-Hinweis`, `Werk`, `Lagerort`, `Nettopreis`, `Währung` und `noch zu liefern (Wert)`.

```bash
python generate_supplier_emails.py ORDERS.xlsx --buyer-group F08 --new-delivery-date 31.12.2026
```

`F08` ist die im Hilfetext genannte Beispielgruppe. Sie ist durch die Gruppe im Blatt zu ersetzen. `--new-delivery-date` akzeptiert `TT.MM.JJJJ`, `JJJJ-MM-TT` oder `TT/MM/JJJJ`.

Optionale Argumente:

- `--output PATH` — Vorgabe `supplier_emails.txt`
- `--delivery-date-from` und `--delivery-date-to` — dieselben Datumsformate
- `--exclude-without-ab-date` — Zeilen ohne `AB-Liefertermin` entfallen

Das Programm gibt die Anzahl der geschriebenen Lieferanten und Bestellpositionen aus.

### Hinweise

- Die Ausgabe ist eine UTF-8-Textdatei mit BOM. Jeder Entwurf ist vor dem Versand zu prüfen.
- Preise und offene Werte werden aus dem Blatt übernommen. Konditionen werden nicht neu berechnet.
- Datenzeilen mit leerer Spalte A werden übersprungen.
- Die Sprachregel kann einen Lieferanten falsch einordnen, wenn die Rechtsform fehlt oder ein nicht deutscher Name eine der gesuchten Abkürzungen enthält.
- Arbeitsmappen und erzeugte Entwürfe mit echten Bestell-, Preis- oder Lieferantendaten gehören nicht in dieses Repository.
- Dieses Repository enthält keine `LICENSE`-Datei.

<a id="readme-zh"></a>

## 中文

### 概述

`generate_supplier_emails.py` 读取 `.xlsx` 文件中的工作表 `Tabelle1`，按供应商生成合并后的纯文本邮件草稿。这是内部采购辅助工具。它不发送邮件，也不连接 SAP 或邮箱。

### 功能

- 使用 Python 标准库（`zipfile` 与 XML）读取工作簿，不需要第三方包。
- 保留 `Einkäufergruppe` 与 `--buyer-group` 匹配的行，比较时不区分大小写。
- 可用 `--delivery-date-from`、`--delivery-date-to` 和 `--exclude-without-ab-date` 按 `AB-Liefertermin` 筛选。
- 按 `Lieferant/Lieferwerk` 分组。单元格以数字开头时，供应商编号会与名称分开。
- 供应商名称匹配法律形式模式（`gmbh`、`ggmbh`、`ag`、`kg`、`ohg`、`ug`、`gbr`、`kgaa` 或 `GmbH & Co. KG`）时写德文，其余名称写英文。这是名称判断，不是国家或主数据查询。
- 每封草稿列出采购订单、项目、物料、短文本、未清数量、当前确认日期、确认字段、工厂、库存地点、净价和未清金额，并按货币汇总。
- `Belegdatum` 与 `AB-Liefertermin` 中的 Excel 日期序列会被转换。正文日期格式为 `DD.MM.YYYY`。

### 仓库结构

- `generate_supplier_emails.py` — 本仓库中的唯一程序。

### 环境要求

- Python 3。脚本只使用标准库。

### 快速开始

工作簿必须包含名为 `Tabelle1` 的工作表。草稿使用的列包括 `Einkäufergruppe`、`Lieferant/Lieferwerk`、`Einkaufsbeleg`、`Position`、`Material`、`Kurztext`、`noch zu liefern (Menge)`、`AB-Liefertermin`、`Maßgebl. Bestätigung`、`Bestätigungen (alle)`、`AB-Hinweis`、`Werk`、`Lagerort`、`Nettopreis`、`Währung` 和 `noch zu liefern (Wert)`。

```bash
python generate_supplier_emails.py ORDERS.xlsx --buyer-group F08 --new-delivery-date 31.12.2026
```

`F08` 只是程序帮助中的采购组示例，应换成工作表中的实际采购组。`--new-delivery-date` 接受 `DD.MM.YYYY`、`YYYY-MM-DD` 或 `DD/MM/YYYY`。

可选参数：

- `--output PATH` — 默认 `supplier_emails.txt`
- `--delivery-date-from` 与 `--delivery-date-to` — 日期格式同上
- `--exclude-without-ab-date` — 去掉没有 `AB-Liefertermin` 的行

程序会打印写入的供应商数量和订单项目数量。

### 说明

- 输出为带 BOM 的 UTF-8 文本。发送前必须逐封审阅。
- 价格和未清金额直接来自工作表，程序不重算条件。
- A 列为空的数据行会被跳过。
- 名称中没有法律形式，或非德国名称含有上述缩写时，语言可能判断错误。
- 不要把含有真实订单、价格或供应商数据的工作簿和草稿提交到本仓库。
- 本仓库没有 `LICENSE` 文件。
