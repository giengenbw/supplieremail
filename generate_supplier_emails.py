#!/usr/bin/env python3
"""Generate one professional supplier email per company from Tabelle1 of an XLSX file.

No third-party packages are required. The program reads XLSX files directly via ZIP/XML.
"""

from __future__ import annotations

import argparse
import datetime as dt
import re
import sys
import zipfile
from collections import defaultdict
from pathlib import Path
from xml.etree import ElementTree as ET

NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
      "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
      "pr": "http://schemas.openxmlformats.org/package/2006/relationships"}
GERMAN_FORMS = re.compile(
    r"\b(gmbh|ggmbh|ag|kg|ohg|ug|gbr|kgaa)\b|gmbh\s*[&+]\s*co\.?\s*kg",
    re.IGNORECASE,
)


def col_number(ref: str) -> int:
    letters = re.match(r"[A-Z]+", ref).group(0)
    n = 0
    for ch in letters:
        n = n * 26 + ord(ch) - 64
    return n


def excel_date(value: object) -> object:
    if value in (None, ""):
        return ""
    try:
        serial = float(value)
    except (TypeError, ValueError):
        return value
    return (dt.datetime(1899, 12, 30) + dt.timedelta(days=serial)).date()


def parse_date(text: str | None) -> dt.date | None:
    if not text:
        return None
    for fmt in ("%d.%m.%Y", "%Y-%m-%d", "%d/%m/%Y"):
        try:
            return dt.datetime.strptime(text.strip(), fmt).date()
        except ValueError:
            pass
    raise ValueError(f"Invalid date '{text}'. Use DD.MM.YYYY or YYYY-MM-DD.")


def fmt_date(value: object) -> str:
    if value in (None, ""):
        return "-"
    if isinstance(value, dt.datetime):
        value = value.date()
    if isinstance(value, dt.date):
        return value.strftime("%d.%m.%Y")
    text = str(value).strip()
    try:
        return parse_date(text).strftime("%d.%m.%Y")
    except ValueError:
        return text


def fmt_num(value: object) -> str:
    if value in (None, ""):
        return "-"
    try:
        n = float(value)
        return f"{n:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".").rstrip("0").rstrip(",")
    except (TypeError, ValueError):
        return str(value)


def read_tabelle1(path: Path) -> list[dict[str, object]]:
    with zipfile.ZipFile(path) as zf:
        shared = []
        if "xl/sharedStrings.xml" in zf.namelist():
            root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            for si in root.findall("m:si", NS):
                shared.append("".join(t.text or "" for t in si.iterfind(".//m:t", NS)))

        wb = ET.fromstring(zf.read("xl/workbook.xml"))
        rels = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
        rel_map = {r.attrib["Id"]: r.attrib["Target"] for r in rels}
        target = None
        for sheet in wb.findall("m:sheets/m:sheet", NS):
            if sheet.attrib.get("name") == "Tabelle1":
                target = rel_map[sheet.attrib[f"{{{NS['r']}}}id"]]
                break
        if not target:
            raise ValueError("Worksheet 'Tabelle1' was not found.")
        sheet_path = "xl/" + target.lstrip("/") if not target.startswith("xl/") else target
        root = ET.fromstring(zf.read(sheet_path))

        rows = []
        for row in root.findall("m:sheetData/m:row", NS):
            values = {}
            for c in row.findall("m:c", NS):
                ref = c.attrib["r"]
                idx = col_number(ref)
                typ = c.attrib.get("t")
                v = c.find("m:v", NS)
                inline = c.find("m:is/m:t", NS)
                raw = inline.text if inline is not None else (v.text if v is not None else "")
                if typ == "s" and raw != "":
                    raw = shared[int(raw)]
                elif typ == "b":
                    raw = raw == "1"
                elif typ not in ("str", "inlineStr") and raw != "":
                    try:
                        raw = float(raw)
                        if raw.is_integer():
                            raw = int(raw)
                    except ValueError:
                        pass
                values[idx] = raw
            rows.append(values)

    if not rows:
        return []
    headers = {idx: str(val).strip() for idx, val in rows[0].items()}
    result = []
    for raw in rows[1:]:
        if not raw.get(1):
            continue
        record = {headers.get(idx, f"COL{idx}"): val for idx, val in raw.items()}
        for key in ("Belegdatum", "AB-Liefertermin"):
            if key in record:
                record[key] = excel_date(record[key])
        result.append(record)
    return result


def split_supplier(raw: object) -> tuple[str, str]:
    text = str(raw or "").strip()
    m = re.match(r"^(\d+)\s+(.*)$", text)
    return (m.group(1), m.group(2).strip()) if m else ("-", text)


def is_german_supplier(name: str) -> bool:
    return bool(GERMAN_FORMS.search(name))


def due_date_value(row: dict[str, object]) -> dt.date | None:
    value = row.get("AB-Liefertermin")
    if isinstance(value, dt.datetime):
        return value.date()
    if isinstance(value, dt.date):
        return value
    if value:
        try:
            return parse_date(str(value))
        except ValueError:
            return None
    return None


def order_line(row: dict[str, object], lang: str) -> str:
    fields = [
        str(row.get("Einkaufsbeleg", "-")), str(row.get("Position", "-")),
        str(row.get("Material", "-")), str(row.get("Kurztext", "-")).replace("\n", " "),
        fmt_num(row.get("noch zu liefern (Menge)")), fmt_date(row.get("AB-Liefertermin")),
        str(row.get("Maßgebl. Bestätigung", "-") or "-"),
        str(row.get("Bestätigungen (alle)", "-") or "-").replace("\n", " "),
        str(row.get("AB-Hinweis", "-") or "-"), str(row.get("Werk", "-") or "-"),
        str(row.get("Lagerort", "-") or "-"),
        f"{fmt_num(row.get('Nettopreis'))} {row.get('Währung', '')}".strip(),
        f"{fmt_num(row.get('noch zu liefern (Wert)'))} {row.get('Währung', '')}".strip(),
    ]
    return " | ".join(fields)


def compose_email(supplier: str, supplier_no: str, rows: list[dict[str, object]], target: dt.date) -> str:
    german = is_german_supplier(supplier)
    lang = "DE" if german else "EN"
    target_s = target.strftime("%d.%m.%Y")
    rows = sorted(rows, key=lambda r: (str(r.get("Einkaufsbeleg", "")), int(float(r.get("Position", 0) or 0))))
    total_value = defaultdict(float)
    for r in rows:
        try:
            total_value[str(r.get("Währung", ""))] += float(r.get("noch zu liefern (Wert)", 0) or 0)
        except (TypeError, ValueError):
            pass
    totals = ", ".join(f"{fmt_num(v)} {c}" for c, v in sorted(total_value.items()) if c) or "-"

    if german:
        subject = f"Klärung offener Bestellungen und neuer Liefertermin {target_s}"
        intro = (
            f"Guten Tag,\n\n"
            f"im Rahmen unserer aktuellen Terminverfolgung bitten wir Sie, den Status der unten aufgeführten "
            f"offenen Bestellpositionen zu prüfen. Unser gewünschter neuer Liefertermin ist der {target_s}.\n\n"
            f"Bitte bestätigen Sie je Position, ob dieser Termin eingehalten werden kann. Falls nicht, teilen Sie uns "
            f"bitte den frühestmöglichen verbindlichen Liefertermin, den aktuellen Fertigungs-/Versandstatus sowie "
            f"gegebenenfalls die Versand- oder Trackingdaten mit. Bitte weisen Sie außerdem auf Teilmengen, bereits "
            f"versandte Mengen oder Abweichungen zu unserer Bestellung hin."
        )
        header = "Bestellung | Pos. | Material | Kurztext | offene Menge | aktueller AB-Termin | Bestätigung | Bestätigungshistorie | AB-Status | Werk | Lagerort | Nettopreis | offener Wert"
        closing = (
            f"\n\nZusammenfassung: {len(rows)} offene Position(en); offener Wert: {totals}.\n\n"
            f"Bitte senden Sie uns Ihre Rückmeldung mit den bestätigten Terminen möglichst zeitnah zurück.\n\nVielen Dank!"
        )
    else:
        subject = f"Open purchase orders and requested new delivery date {target_s}"
        intro = (
            f"Dear Sir or Madam,\n\n"
            f"As part of our current delivery-date follow-up, please review the open purchase-order items listed below. "
            f"Our requested new delivery date is {target_s}.\n\n"
            f"Please confirm for each item whether this date can be met. If not, provide the earliest firm delivery date, "
            f"the current production/shipping status and, where available, shipping or tracking details. Please also identify "
            f"partial quantities, quantities already dispatched, or any deviations from our purchase order."
        )
        header = "PO | Item | Material | Short text | Open qty. | Current confirmed date | Confirmation | Confirmation history | Confirmation status | Plant | Storage loc. | Net price | Open value"
        closing = (
            f"\n\nSummary: {len(rows)} open item(s); open value: {totals}.\n\n"
            f"Please return your update with confirmed dates as soon as possible.\n\nThank you."
        )

    lines = "\n".join(order_line(r, lang) for r in rows)
    return (
        "=" * 110 + "\n"
        f"SUPPLIER: {supplier} (No. {supplier_no})\nLANGUAGE: {lang}\n"
        f"SUBJECT: {subject}\n\nBODY:\n{intro}\n\n{header}\n{'-' * 110}\n{lines}{closing}\n"
    )


def main() -> int:
    p = argparse.ArgumentParser(description="Generate one consolidated supplier email per company from Tabelle1.")
    p.add_argument("xlsx", type=Path, help="Source XLSX file")
    p.add_argument("--buyer-group", required=True, help="Einkäufergruppe, e.g. F08")
    p.add_argument("--new-delivery-date", required=True, help="Requested new delivery date, DD.MM.YYYY")
    p.add_argument("--output", type=Path, default=Path("supplier_emails.txt"), help="Output TXT file")
    p.add_argument("--delivery-date-from", help="Optional filter: current AB delivery date from")
    p.add_argument("--delivery-date-to", help="Optional filter: current AB delivery date to")
    p.add_argument("--exclude-without-ab-date", action="store_true", help="Exclude rows without AB-Liefertermin")
    args = p.parse_args()

    target = parse_date(args.new_delivery_date)
    date_from = parse_date(args.delivery_date_from)
    date_to = parse_date(args.delivery_date_to)
    rows = [r for r in read_tabelle1(args.xlsx)
            if str(r.get("Einkäufergruppe", "")).strip().upper() == args.buyer_group.strip().upper()]

    filtered = []
    for r in rows:
        d = due_date_value(r)
        if args.exclude_without_ab_date and d is None:
            continue
        if date_from and d is not None and d < date_from:
            continue
        if date_to and d is not None and d > date_to:
            continue
        filtered.append(r)

    grouped: dict[tuple[str, str], list[dict[str, object]]] = defaultdict(list)
    for r in filtered:
        no, name = split_supplier(r.get("Lieferant/Lieferwerk"))
        grouped[(no, name)].append(r)

    generated = dt.datetime.now().strftime("%d.%m.%Y %H:%M")
    content = [
        "SUPPLIER EMAIL DRAFTS",
        f"Source: {args.xlsx.name}",
        f"Einkäufergruppe: {args.buyer_group.upper()}",
        f"Requested new delivery date: {target.strftime('%d.%m.%Y')}",
        f"Generated: {generated}",
        f"Suppliers: {len(grouped)} | Order items: {len(filtered)}",
        "",
    ]
    for (no, name), supplier_rows in sorted(grouped.items(), key=lambda x: x[0][1].casefold()):
        content.append(compose_email(name, no, supplier_rows, target))

    args.output.parent.mkdir(parents=True, exist_ok=True)
    args.output.write_text("\n".join(content), encoding="utf-8-sig")
    print(f"Created {args.output} with {len(grouped)} suppliers and {len(filtered)} order items.")
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        raise
