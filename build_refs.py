#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Сборка справочников SchoolGrade / SchoolTest / SchoolLibrary.

    python build_refs.py [--version 2026.12.23] [--prev school_refs.json]

Читает source/school_refs.xlsx (лист «_списки» и по листу на каждый список),
проверяет данные и пишет school_refs.json (UTF-8). Только стандартная библиотека
Python 3.8+, без openpyxl.

Проверки: коды уникальны и имеют вид «буквы.cc.NNN»; страна — BY и/или RU;
parent ссылается на существующий код; если указан --prev, ни один код из
прежнего выпуска не пропал (элементы не удаляют, а помечают obsolete = 1).
"""
import argparse, datetime, json, re, sys, zipfile
import xml.etree.ElementTree as ET

NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
      "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}
REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
COUNTRIES = {"BY": "Беларусь", "RU": "Россия"}
CODE_RX = re.compile(r"^[a-z]+(\.[a-z]{2})?\.\d{2,4}$")
FORMAT = "schoolrefs"
SCHEMA = 1


def read_xlsx(path):
    """{имя листа: [[ячейки строки], ...]} — значения строками."""
    z = zipfile.ZipFile(path)
    shared = []
    if "xl/sharedStrings.xml" in z.namelist():
        for si in ET.fromstring(z.read("xl/sharedStrings.xml")).findall("m:si", NS):
            shared.append("".join(t.text or "" for t in si.iter("{%s}t" % NS["m"])))
    rels = {r.get("Id"): r.get("Target") for r in ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))}
    out = {}
    for sh in ET.fromstring(z.read("xl/workbook.xml")).find("m:sheets", NS):
        target = rels[sh.get(REL)].lstrip("/")
        target = target if target.startswith("xl/") else "xl/" + target
        rows = []
        for row in ET.fromstring(z.read(target)).iter("{%s}row" % NS["m"]):
            cells = {}
            for c in row.findall("m:c", NS):
                col = 0
                for ch in re.match(r"[A-Z]+", c.get("r")).group(0):
                    col = col * 26 + ord(ch) - 64
                t, v = c.get("t"), c.find("m:v", NS)
                if t == "s":
                    val = shared[int(v.text)]
                elif t == "inlineStr":
                    val = "".join(x.text or "" for x in c.iter("{%s}t" % NS["m"]))
                else:
                    val = v.text if v is not None else ""
                    if val and re.match(r"^-?\d+\.0$", val):
                        val = val[:-2]
                cells[col - 1] = (val or "").strip()
            if cells:
                rows.append([cells.get(i, "") for i in range(max(cells) + 1)])
        out[sh.get("name")] = rows
    return out


def build(src, version):
    book = read_xlsx(src)
    errors, lists, all_codes = [], {}, set()
    meta = book.get("_списки") or []
    for r in meta[1:]:
        key, title, desc = (r + ["", "", ""])[:3]
        if not key:
            continue
        rows = book.get(key)
        if not rows:
            errors.append("нет листа «%s»" % key)
            continue
        head = rows[0]
        items, seen = [], set()
        for n, row in enumerate(rows[1:], 2):
            d = dict(zip(head, row + [""] * (len(head) - len(row))))
            code, name = d.get("code", ""), d.get("name", "")
            if not code and not name:
                continue
            where = "%s, строка %d" % (key, n)
            if not CODE_RX.match(code):
                errors.append("%s: неверный код «%s»" % (where, code))
            if code in seen or code in all_codes:
                errors.append("%s: код «%s» повторяется" % (where, code))
            seen.add(code); all_codes.add(code)
            if not name:
                errors.append("%s: пустое название" % where)
            cc = [x.strip().upper() for x in d.get("country", "").split(",") if x.strip()]
            if not cc or any(x not in COUNTRIES for x in cc):
                errors.append("%s: страна должна быть BY и/или RU" % where)
            item = {"code": code, "name": name, "countries": cc}
            for k in ("short", "parent", "kind", "ext_code", "desc", "note"):
                if d.get(k):
                    item[k] = d[k]
            if d.get("grades"):
                item["grades"] = [int(x) for x in re.findall(r"\d+", d["grades"])]
            if d.get("obsolete") in ("1", "да", "true", "TRUE"):
                item["obsolete"] = True
            items.append(item)
        lists[key] = {"title": title, "description": desc, "items": items}
    for key, l in lists.items():
        for it in l["items"]:
            if it.get("parent") and it["parent"] not in all_codes:
                errors.append("%s: parent «%s» не найден у %s" % (key, it["parent"], it["code"]))
    doc = {"format": FORMAT, "schema": SCHEMA, "version": version,
           "date": datetime.date.today().isoformat(), "countries": COUNTRIES, "lists": lists}
    return doc, errors, all_codes


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--src", default="source/school_refs.xlsx")
    ap.add_argument("--out", default="school_refs.json")
    ap.add_argument("--version", default=datetime.date.today().strftime("%Y.%m.%d"),
                    help="номер выпуска = тег без «v», например 2026.12.23 или 2026.12.23.2")
    ap.add_argument("--prev", help="прежний school_refs.json: проверить, что коды не пропали")
    a = ap.parse_args()
    if not re.match(r"^\d{4}\.\d{2}\.\d{2}(\.\d+)?$", a.version):
        sys.exit("Версия должна быть вида 2026.12.23 или 2026.12.23.2")
    doc, errors, codes = build(a.src, a.version)
    if a.prev:
        with open(a.prev, encoding="utf-8") as f:
            old = json.load(f)
        gone = sorted({i["code"] for l in old["lists"].values() for i in l["items"]} - codes)
        if gone:
            errors.append("пропали коды прежнего выпуска (их нельзя удалять, ставьте obsolete = 1): " + ", ".join(gone))
    if errors:
        print("ОШИБКИ:\n  " + "\n  ".join(errors))
        sys.exit(1)
    with open(a.out, "w", encoding="utf-8", newline="\n") as f:
        json.dump(doc, f, ensure_ascii=False, indent=1)
        f.write("\n")
    n = sum(len(l["items"]) for l in doc["lists"].values())
    print("Готово: %s, версия %s, списков %d, записей %d" % (a.out, a.version, len(doc["lists"]), n))
    for k, l in doc["lists"].items():
        by = sum("BY" in i["countries"] for i in l["items"]); ru = sum("RU" in i["countries"] for i in l["items"])
        print("  %-22s %4d  (BY %d, RU %d)" % (k, len(l["items"]), by, ru))


if __name__ == "__main__":
    main()
