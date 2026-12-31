"""Local, conservative reconciliation of two kilogram stock snapshots."""
from __future__ import annotations

import argparse
import csv
import re
import sys
import unicodedata
import zipfile
from collections import defaultdict
from dataclasses import dataclass, field
from decimal import Decimal, localcontext
from pathlib import Path

HEADERS = ("sku", "name", "quantity", "unit")
REPORT = ("record_type", "key", "sku", "name", "unit", "book_kg",
          "counted_kg", "delta_kg", "shortage_kg", "surplus_kg", "status",
          "source", "row", "detail")
NUMBER = re.compile(r"\+?\d{1,24}(?:[.,]\d{1,12})?", re.ASCII)


class InputError(Exception):
    pass


def clean(value):
    return "" if value is None else str(value).strip()


def name_key(value):
    return " ".join(unicodedata.normalize("NFKC", value).casefold().split())


def quantity(value):
    # Reject formulas, NaN, infinity, separators, negatives and unbounded numbers.
    if isinstance(value, bool):
        raise ValueError("quantity must be a non-negative decimal")
    value = format(Decimal(str(value)), 'f') if isinstance(value, float) else clean(value)
    if not NUMBER.fullmatch(value):
        raise ValueError("quantity must be a non-negative decimal (max 24 integer and 12 fractional digits; no thousands separator)")
    return Decimal(value.replace(",", "."))


def excel():
    try:
        import openpyxl
        return openpyxl
    except ImportError as exc:
        raise InputError("XLSX support requires openpyxl; see requirements.txt") from exc


def file_rows(path, delimiter, sheet):
    if path.suffix.lower() == ".csv":
        if sheet:
            raise InputError("A sheet name is only valid for XLSX input")
        with path.open(encoding="utf-8-sig", newline="") as stream:
            for number, row in enumerate(csv.reader(stream, delimiter=delimiter, strict=True), 1):
                yield number, row, set()
    elif path.suffix.lower() == ".xlsx":
        ox = excel()
        try:
            workbook = ox.load_workbook(path, read_only=True, data_only=False)
        except (zipfile.BadZipFile, ox.utils.exceptions.InvalidFileException, KeyError) as exc:
            raise InputError(f"Invalid XLSX workbook: {path}") from exc
        try:
            if sheet and sheet not in workbook.sheetnames:
                raise InputError(f"Unknown sheet: {sheet}")
            ws = workbook[sheet] if sheet else workbook.active
            for number, cells in enumerate(ws.iter_rows(), 1):
                problems = {index for index, cell in enumerate(cells)
                            if getattr(cell, "data_type", None) in ("f", "e")}
                yield number, [cell.value for cell in cells], problems
        finally:
            workbook.close()
    else:
        raise InputError("Only .csv and .xlsx are supported")


@dataclass
class Entry:
    source: str
    row: int
    sku: str
    name: str
    key: str
    amount: Decimal | None
    issues: list[str] = field(default_factory=list)


def read_entries(path, source, match, delimiter, sheet):
    rows = iter(file_rows(path, delimiter, sheet))
    try:
        _, raw_header, formulas = next(rows)
    except StopIteration:
        raise InputError(f"{source}: empty input file")
    header = [clean(cell).lower() for cell in raw_header]
    if formulas or len(header) != len(set(header)) or any(h not in header for h in HEADERS):
        raise InputError(f"{source}: first row must contain unique headers sku,name,quantity,unit")
    indices = {h: header.index(h) for h in HEADERS}
    for number, row, formulas in rows:
        if not any(clean(cell) for cell in row) and not formulas:
            continue
        def value(h):
            return row[indices[h]] if indices[h] < len(row) else None
        sku, name = clean(value("sku")), clean(value("name"))
        key = sku if match == "sku" else name_key(name)
        entry = Entry(source, number, sku, name, key, None)
        if not key:
            entry.issues.append(f"missing {match}")
        if value("sku") is not None and not isinstance(value("sku"), str):
            entry.issues.append("SKU must be text (preserve leading zeros)")
        if not isinstance(value("name"), (str, type(None))):
            entry.issues.append("name must be text")
        if any(indices[h] in formulas for h in HEADERS):
            entry.issues.append("formulas or Excel error cells are not allowed")
        if len(row) > len(header) and any(clean(c) for c in row[len(header):]):
            entry.issues.append("values beyond header columns")
        if clean(value("unit")).casefold() not in ("kg", "кг"):
            entry.issues.append("unit must be kg or кг; no implicit conversion")
        try:
            entry.amount = quantity(value("quantity"))
        except ValueError as exc:
            entry.issues.append(str(exc))
        yield entry


def issue(entry, detail):
    return {"record_type": "ISSUE", "key": entry.key, "sku": entry.sku,
            "name": entry.name, "status": "REVIEW", "source": entry.source,
            "row": entry.row, "detail": detail}


def reconcile(book, counted, match):
    groups = defaultdict(list)
    output = []
    for entry in [*book, *counted]:
        for detail in entry.issues:
            output.append(issue(entry, detail))
        if entry.key:
            groups[entry.key].append(entry)
    results = []
    for key, entries in sorted(groups.items()):
        left = [e for e in entries if e.source == "book"]
        right = [e for e in entries if e.source == "counted"]
        duplicate = len(left) > 1 or len(right) > 1
        ambiguous = match == "name" and len({e.sku for e in entries if e.sku}) > 1
        first = entries[0]
        record = {"record_type": "ITEM", "key": key, "sku": first.sku,
                  "name": first.name, "unit": "kg", "status": "REVIEW"}
        for side in (left, right):
            if len(side) > 1:
                output.extend(issue(e, "duplicate key in this snapshot; not summed") for e in side)
        if ambiguous:
            output.extend(issue(e, "ambiguous name: different explicit SKUs") for e in entries)
        missing = not left or not right
        if missing:
            output.append(issue(first, "missing from counted snapshot" if not right else "missing from book snapshot"))
        if duplicate or ambiguous or missing or any(e.issues for e in entries):
            record["detail"] = "Excluded from numeric comparison; see ISSUE rows"
        else:
            a, b = left[0], right[0]
            if match == "sku" and a.name and b.name and name_key(a.name) != name_key(b.name):
                output.append(issue(b, "different names for same explicit SKU; values compared by SKU"))
            with localcontext() as ctx:
                ctx.prec = 40
                delta = b.amount - a.amount
                record.update(book_kg=a.amount, counted_kg=b.amount, delta_kg=delta,
                              shortage_kg=max(-delta, Decimal(0)), surplus_kg=max(delta, Decimal(0)),
                              status="SHORTAGE" if delta < 0 else "SURPLUS" if delta > 0 else "MATCH")
        results.append(record)
    return results, output


def serialize(value, protect=False):
    if value is None:
        return ""
    if isinstance(value, Decimal):
        return "0" if value == 0 else format(value, "f")
    if isinstance(value, str) and protect and value.lstrip().startswith(("=", "+", "-", "@")):
        return "'" + value
    return value


def save(path, headers, rows, delimiter, sheets=None):
    if path.suffix.lower() not in (".csv", ".xlsx"):
        raise InputError("Output must have a .csv or .xlsx extension")
    # Exclusive creation: never overwrite inputs, reports, or templates.
    if path.exists():
        raise InputError(f"Output already exists: {path}")
    if path.suffix.lower() == ".csv":
        with path.open("x", encoding="utf-8-sig", newline="") as stream:
            writer = csv.writer(stream, delimiter=delimiter)
            writer.writerow(headers)
            writer.writerows([serialize(row.get(h), protect=True) for h in headers] for row in rows)
    else:
        wb = excel().Workbook()
        wb.remove(wb.active)
        from openpyxl.styles import Font, PatternFill
        from openpyxl.utils import get_column_letter
        for title, records in sheets or [("Inventory", rows)]:
            ws = wb.create_sheet(title)
            ws.append(list(headers))
            for cell in ws[1]:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor="204B5C")
            for row in records:
                ws.append([serialize(row.get(h)) for h in headers])
                for cell in ws[ws.max_row]:
                    # Exact decimal strings and literal user-controlled text.
                    if isinstance(cell.value, str):
                        cell.data_type = "s"
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            for idx, header in enumerate(headers, 1):
                ws.column_dimensions[get_column_letter(idx)].width = 45 if header in ("detail", "name") else 20
            if title == "Inventory":
                ws.column_dimensions["A"].width = 24
                # Preserve text SKUs and exact decimal strings when templates are filled.
                for column in ("A", "B", "C", "D"):
                    ws.column_dimensions[column].number_format = "@"
        with path.open("xb") as stream:
            wb.save(stream)
        wb.close()


def parser():
    p = argparse.ArgumentParser(description=__doc__)
    sub = p.add_subparsers(dest="command", required=True)
    t = sub.add_parser("template", help="create a blank input template")
    t.add_argument("output", type=Path)
    r = sub.add_parser("reconcile", help="compare two independent snapshots")
    r.add_argument("book", type=Path)
    r.add_argument("counted", type=Path)
    r.add_argument("output", type=Path)
    r.add_argument("--match", choices=["sku", "name"], default="sku")
    r.add_argument("--book-sheet")
    r.add_argument("--counted-sheet")
    for command in (t,r):
        command.add_argument("--delimiter", choices=[",", ";"], default=",",
                             help="CSV delimiter for both input and output")
    return p


def main(argv=None):
    args = parser().parse_args(argv)
    try:
        if args.command == "template":
            save(args.output, HEADERS, [], args.delimiter)
            print(f"Template: {args.output}")
            return 0
        if args.book.resolve() == args.counted.resolve():
            raise InputError("Provide two different inventory snapshot files")
        book = list(read_entries(args.book, "book", args.match, args.delimiter, args.book_sheet))
        counted = list(read_entries(args.counted, "counted", args.match, args.delimiter, args.counted_sheet))
        if not book or not counted:
            raise InputError("Both input snapshots must contain at least one nonblank data row")
        items, issues = reconcile(book, counted, args.match)
        with localcontext() as ctx:
            ctx.prec = 55
            shortage = sum((r.get("shortage_kg", Decimal(0)) for r in items), Decimal(0))
            surplus = sum((r.get("surplus_kg", Decimal(0)) for r in items), Decimal(0))
        summary = {"record_type": "SUMMARY", "unit": "kg", "shortage_kg": shortage,
                   "surplus_kg": surplus, "status": "REVIEW" if issues else "OK",
                   "detail": f"{len(items)} keyed items; {len(issues)} issues; totals exclude unresolved items"}
        save(args.output, REPORT, [summary, *items, *issues], args.delimiter,
             [("Summary", [summary]), ("Items", items),
              ("Shortages", [r for r in items if r["status"] == "SHORTAGE"]),
              ("Surpluses", [r for r in items if r["status"] == "SURPLUS"]),
              ("Issues", issues)])
        print(f"Shortage: {serialize(shortage)} kg | Surplus: {serialize(surplus)} kg | Issues: {len(issues)}")
        print(f"Report: {args.output}")
        return 2 if issues else 0
    except (InputError, OSError, UnicodeError, csv.Error, ValueError, KeyError) as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
