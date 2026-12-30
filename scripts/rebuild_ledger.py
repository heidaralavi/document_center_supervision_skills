#!/usr/bin/env python3
"""Standalone F-04 -> monthly F-05 rebuild utility. Requires openpyxl."""

from __future__ import annotations

import argparse
import hashlib
import json
import re
import shutil
import unicodedata
import sys
import tempfile
import uuid
from copy import copy
from dataclasses import dataclass, field
from pathlib import Path

try:
    from openpyxl import load_workbook
    from openpyxl.styles import Alignment
except ImportError as exc:
    raise SystemExit("Missing dependency: install with `python -m pip install openpyxl`") from exc

ZWNJ = "\u200c"
RTL_MARK = "\u200f"
TICKS = "☒☑✔✓✗✘xX×"
DATE_RE = re.compile(r"(1[34]\d{2})\s*[/\-.]\s*(\d{1,2})\s*[/\-.]\s*(\d{1,2})")
BREAKS = [
    -61,
    9,
    38,
    199,
    426,
    686,
    756,
    818,
    1111,
    1181,
    1210,
    1635,
    2060,
    2097,
    2192,
    2262,
    2324,
    2394,
    2456,
    3178,
]
MONTHS = {
    1: "فروردین",
    2: "اردیبهشت",
    3: "خرداد",
    4: "تیر",
    5: "مرداد",
    6: "شهریور",
    7: "مهر",
    8: "آبان",
    9: "آذر",
    10: "دی",
    11: "بهمن",
    12: "اسفند",
}
SECTION_KEYS = ("الف", "ب", "پ", "ت")
ALLOWED_STATUS = (
    "ثبت‌شده",
    "تخصیص‌یافته",
    "در حال رفع",
    "منتظر راستی‌آزمایی",
    "بسته",
    "ابطال",
)
OVERRIDE_FIELDS = ("responsible", "deadline", "status", "verify_date", "registrar")
HEADERS = [
    "شماره مغایرت",
    "تاریخ ثبت",
    "ناحیه",
    "تجهیز",
    "شدت",
    "شرح کوتاه",
    "مسئول رفع",
    "مهلت",
    "وضعیت",
    "تاریخ راستی‌آزمایی",
    "ناظر",
    "روز تأخیر",
]
CELLS = {
    "doc": "D4",
    "kind": "D5",
    "severity": "P5",
    "area": "D6",
    "equipment": "P6",
    "work_order": "D7",
    "date": "P7",
    "description": "I10",
    "positive": "I14",
    "responsible": "I18",
    "deadline": "I19",
    "corrective": "I23",
    "verify": "I28",
    "closure": "I30",
}


class RebuildError(Exception):
    pass


def clean(v):
    if v is None:
        return ""
    return re.sub(
        r"[ \t]+",
        " ",
        str(v).replace(RTL_MARK, " ").replace("\u00a0", " ").replace("\r", " ").replace("\n", " "),
    ).strip()


def label(v):
    return clean(v).replace(ZWNJ, "")


def docno(v):
    s = clean(v).replace(ZWNJ, "")
    s = re.sub(r"(?i)[-_ ]?rev[-_ ]?[0-9A-Za-z]+$", "", s)
    return re.sub(r"-{2,}", "-", re.sub(r"\s*[-_]\s*", "-", s)).strip(" -").upper()


def dates(v):
    out = []
    for m in DATE_RE.finditer(clean(v)):
        y, mo, d = map(int, m.groups())
        try:
            jalali_to_jdn(y, mo, d)
        except ValueError:
            continue
        out.append(f"{y:04d}/{mo:02d}/{d:02d}")
    return out


def _jal_cal(jy):
    if jy < BREAKS[0] or jy >= BREAKS[-1]:
        raise ValueError(f"year out of range: {jy}")
    gy = jy + 621
    leap_j = -14
    jp = BREAKS[0]
    jump = 0
    for jm in BREAKS[1:]:
        jump = jm - jp
        if jy < jm:
            break
        leap_j += (jump // 33) * 8 + (jump % 33) // 4
        jp = jm
    n = jy - jp
    leap_j += (n // 33) * 8 + ((n % 33) + 3) // 4
    if jump % 33 == 4 and jump - n == 4:
        leap_j += 1
    leap_g = (gy // 4) - ((gy // 100 + 1) * 3) // 4 - 150
    mars = 20 + leap_j - leap_g
    if jump - n < 6:
        n = n - jump + ((jump + 4) // 33) * 33
    leap = (((n + 1) % 33) - 1) % 4
    if leap == -1:
        leap = 4
    return leap, gy, mars


def greg_jdn(y, m, d):
    a = (14 - m) // 12
    yy = y + 4800 - a
    mm = m + 12 * a - 3
    return d + (153 * mm + 2) // 5 + 365 * yy + yy // 4 - yy // 100 + yy // 400 - 32045


def jalali_to_jdn(y, m, d):
    if not 1 <= m <= 12:
        raise ValueError(f"invalid Jalali month: {m}")
    leap, gy, mars = _jal_cal(y)
    maxday = 31 if m <= 6 else 30 if m <= 11 else 30 + int(leap == 0)
    if not 1 <= d <= maxday:
        raise ValueError(f"invalid Jalali date: {y}/{m}/{d}")
    return greg_jdn(gy, 3, mars) + (m - 1) * 31 - (m // 7) * (m - 7) + d - 1


def parse_date(s):
    m = re.fullmatch(r"\s*([1-9]\d{3})\s*[/\-.]\s*(\d{1,2})\s*[/\-.]\s*(\d{1,2})\s*", s or "")
    if not m:
        raise ValueError(f"invalid Jalali date: {s!r}")
    parts = tuple(map(int, m.groups()))
    jalali_to_jdn(*parts)
    return parts


def days_between(a, b):
    return jalali_to_jdn(*b) - jalali_to_jdn(*a)


def parse_date_name(v):
    raw = clean(v)
    m = DATE_RE.search(raw)
    if not m:
        return None, raw or None
    y, mo, d = map(int, m.groups())
    date = f"{y:04d}/{mo:02d}/{d:02d}"
    name = (raw[: m.start()] + " " + raw[m.end() :]).strip(" -–—:؛،")
    return date, re.sub(r"\s+", " ", name) or None


def ticked(v, opts):
    raw = clean(v)
    found = []
    for opt in opts:
        for m in re.finditer(rf"([{re.escape(TICKS)}])?\s*({re.escape(opt)})(?![\w۰-۹])", raw):
            if m.group(1):
                found.append(opt)
                break
    return found


def parse_area(v):
    raw = clean(v)
    tail = re.split(r"[/\\\\]", raw)[-1]
    found = re.findall(r"\d{3,4}", tail) or re.findall(r"\d{3,4}", raw)
    return found[-1].zfill(4) if found else None


def parse_equipment(v, area):
    raw = clean(v).replace(ZWNJ, "").upper()
    tags = re.findall(r"(0?\d{3})\s*-?\s*([A-Z]{2,3})\s*-?\s*(\d{1,3})", raw)
    if tags:
        a, letters, n = tags[-1]
        return f"{a.zfill(4)}{letters}{n.zfill(2)}"
    parts = [p.strip() for p in re.split(r"[/\\\\]", raw) if p.strip()]
    code = re.sub(r"[^A-Z0-9]", "", parts[-1] if parts else "")
    return (area + code) if area and code.isalpha() else code or None


def parse_responsible(v):
    return re.split(r"\s*[-–—:؛]\s*", clean(v))[0].strip() or None


def infer_type(path):
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb.worksheets[0]
        title = clean(ws["A1"].value)
        if "F-04" in title or ws.title == "F-04":
            return "F-04"
        return None
    finally:
        wb.close()


@dataclass
class Record:
    path: Path
    section: str
    doc: str
    kind: str | None
    severity: str | None
    area: str | None
    equipment: str | None
    work_order: str | None
    date: str | None
    description: str | None
    positive: str | None
    responsible: str | None
    deadline_raw: str | None
    deadline: str | None
    corrective: str | None
    verify_date: str | None
    closure: str | None
    registrar: str | None = None
    warnings: list[str] = field(default_factory=list)
    sections: dict = field(default_factory=dict)


def read_sections(ws):
    """Collect labelled text of sections الف/ب/پ/ت (col A label, col I value)."""
    sections = {key: {} for key in SECTION_KEYS}
    current = None
    for row in range(1, ws.max_row + 1):
        a = label(ws.cell(row, 1).value)
        if not a:
            continue
        if a.startswith("بخش "):
            current = next((k for k in SECTION_KEYS if a.startswith(f"بخش {k}")), None)
            continue
        if current:
            val = clean(ws.cell(row, 9).value)
            if val:
                sections[current][a] = val
    return sections


def read_form(path, section):
    wb = load_workbook(path, data_only=True)
    try:
        ws = wb.worksheets[0]
        title = clean(ws["A1"].value)
        if "F-04" not in title and ws.title != "F-04":
            raise RebuildError(f"{path.name}: not F-04")
        if label(ws["A4"].value) != "شماره مدرک":
            raise RebuildError(f"{path.name}: unknown F-04 layout")

        def t(key):
            return clean(ws[CELLS[key]].value) or None

        rawdate, registrar = parse_date_name(ws[CELLS["date"]].value)
        area = parse_area(t("area"))
        equip = parse_equipment(t("equipment"), area)
        sev = ticked(ws[CELLS["severity"]].value, ["S1", "S2", "S3"])
        kindtext = clean(ws[CELLS["kind"]].value)
        checked = [
            x
            for x in ("مغایرت", "نکته مثبت")
            if re.search(rf"[{re.escape(TICKS)}]\s*{re.escape(x)}", kindtext)
        ]
        closuretext = clean(ws[CELLS["closure"]].value)
        closure = next(
            (x for x in ("بسته", "باز") if re.search(rf"[{re.escape(TICKS)}]\s*{x}", closuretext)),
            None,
        )
        deadline_raw = t("deadline")
        ds = dates(deadline_raw)
        warnings = []
        if deadline_raw and len(ds) != 1:
            warnings.append(f"{docno(t('doc'))}: non-date deadline retained: {deadline_raw!r}")
        verify, _ = parse_date_name(ws[CELLS["verify"]].value)
        return Record(
            path,
            section,
            docno(t("doc")),
            checked[0] if checked else None,
            sev[0] if len(sev) == 1 else None,
            area,
            equip,
            t("work_order"),
            rawdate,
            t("description"),
            t("positive"),
            parse_responsible(t("responsible")),
            deadline_raw,
            ds[0] if len(ds) == 1 else None,
            t("corrective"),
            verify,
            closure,
            registrar,
            warnings,
            read_sections(ws),
        )
    finally:
        wb.close()


def version_key(path):
    """Return sortable version key for a filename; higher = newer.

    Supports rev_0 < rev_A < rev_A1 < rev_B (digits before letters at each
    character position, longer suffix wins). Files without a rev suffix are
    treated as base revision 0.
    """
    stem = unicodedata.normalize("NFKD", path.stem)
    stem = "".join(ch for ch in stem if unicodedata.category(ch) != "Mn")
    m = re.search(r"(?i)(?:^|[-_ ])rev[-_ ]?([0-9A-Za-z]+)$", stem)
    rev = m.group(1).upper() if m else "0"
    def token(c):
        if c.isdigit():
            return (0, int(c))
        if c.isalpha():
            return (1, ord(c))
        return (-1, 0)
    return tuple(token(c) for c in rev)

def scan(folder, section):
    root = Path(folder)
    if not root.is_dir():
        raise RebuildError(f"input folder missing: {root}")
    records = []
    skipped = []
    for path in sorted(root.rglob("*.xlsx")):
        if path.name.startswith(("~$", ".~lock.")):
            continue
        if infer_type(path) != "F-04":
            skipped.append(str(path.relative_to(root)))
            continue
        records.append(read_form(path, section))
    return records, skipped

def select_latest(records):
    """Keep only the highest revision per canonical document number."""
    chosen = {}
    discarded = []
    collisions = []
    for r in sorted(records, key=lambda x: str(x.path)):
        if r.doc not in chosen:
            chosen[r.doc] = r
            continue
        old = chosen[r.doc]
        old_key, new_key = version_key(old.path), version_key(r.path)
        if new_key > old_key:
            discarded.append(str(old.path.name))
            chosen[r.doc] = r
        elif new_key < old_key:
            discarded.append(str(r.path.name))
        else:
            collisions.append((r.doc, old.path.name, r.path.name))
    if collisions:
        details = "; ".join(f"{doc}: {a} / {b}" for doc, a, b in collisions)
        raise RebuildError(f"duplicate revision for document numbers: {details}")
    return list(chosen.values()), sorted(discarded)


def collect(daily, responses):
    dr, skd = scan(daily, "daily")
    rr, skr = scan(responses, "response") if responses else ([], [])
    dr, daily_superseded = select_latest(dr)
    rr, response_superseded = select_latest(rr)
    keys = [r.doc for r in dr]
    if not dr:
        raise RebuildError("no daily F-04 forms")
    if any(not k for k in keys):
        raise RebuildError("daily form has empty document number")
    by = {r.doc: r for r in dr}
    orphans = []
    for r in rr:
        if r.doc not in by:
            orphans.append(r.doc)
            continue
        base = by[r.doc]
        for attr in (
            "responsible",
            "deadline_raw",
            "deadline",
            "corrective",
            "verify_date",
            "closure",
        ):
            val = getattr(r, attr)
            if val:
                setattr(base, attr, val)
        for sec, items in (r.sections or {}).items():
            for k, v in items.items():
                if not v:
                    continue
                cur = base.sections.setdefault(sec, {}).get(k)
                # A response's untouched checklist template (boxes only, no tick)
                # must not erase a filled/ticked value from the daily form.
                if cur and "☐" in v and not any(
                    ch in v for ch in "☒✔✓✗✘xX×"
                ):
                    continue
                base.sections[sec][k] = v
        if not base.registrar:
            base.registrar = r.registrar
    positives = sorted(r.doc for r in dr if not r.description and r.positive)
    eligible = sorted(
        (r for r in dr if r.description), key=lambda r: (r.date or "9999/99/99", r.doc)
    )
    if not eligible:
        raise RebuildError("no discrepancy descriptions found")
    for r in eligible:
        if not r.date or not r.area or not r.equipment or not r.severity:
            raise RebuildError(f"missing required date/area/equipment/severity: {r.doc}")
        parse_date(r.date)
    warnings = [
        f"{len(skd)} non-F-04 daily files skipped",
        f"{len(skr)} non-F-04 response files skipped",
    ]
    if daily_superseded:
        warnings.append(
            "higher revisions used; lower daily forms ignored: "
            + ", ".join(daily_superseded)
        )
    if response_superseded:
        warnings.append(
            "higher revisions used; lower response forms ignored: "
            + ", ".join(response_superseded)
        )
    warnings += [w for r in dr + rr for w in r.warnings]
    return dr, eligible, positives, sorted(orphans), warnings


def summary_payload(records, positives, orphans, warnings):
    return {
        "documents": [
            {
                "doc_no": r.doc,
                "area": r.area,
                "equipment": r.equipment,
                "severity": r.severity,
                "record_date": r.date,
                "description": r.description,
                "sections": r.sections,
            }
            for r in records
        ],
        "positive_notes_excluded": positives,
        "response_orphans": orphans,
        "warnings": warnings,
    }


def digest_tree(roots):
    result = {}
    for root in roots:
        p = Path(root)
        for f in sorted(p.rglob("*")):
            if f.is_file():
                result[str(f.resolve())] = hashlib.sha256(f.read_bytes()).hexdigest()
    return result


def locate_sheet(wb):
    for ws in wb.worksheets:
        if "F-05" in clean(ws["A1"].value) or ws.title == "F-05":
            return ws
    raise RebuildError("F-05 worksheet not found")


def locate_header(ws):
    for row in range(1, min(ws.max_row, 30) + 1):
        if label(ws.cell(row, 1).value) == "شماره مغایرت":
            for idx, h in enumerate(HEADERS, 1):
                if label(ws.cell(row, idx).value) != label(h):
                    raise RebuildError(f"unexpected F-05 column {idx}")
            return row
    raise RebuildError("F-05 headers not found")


def find_footer(ws, header):
    for row in range(header + 1, ws.max_row + 1):
        if label(ws.cell(row, 1).value).startswith("وضعیت:"):
            return row
    raise RebuildError("F-05 footer marker (وضعیت:) missing; refusing to guess capacity")


def row_values(r, summary, today, override=None):
    ov = override or {}
    if r.closure == "بسته":
        status = "بسته"
    elif r.corrective:
        status = "منتظر راستی‌آزمایی"
    elif r.responsible:
        status = "تخصیص‌یافته"
    else:
        status = "ثبت‌شده"
    if "status" in ov:
        status = ov["status"]
    responsible = ov.get("responsible", r.responsible)
    registrar = ov.get("registrar", r.registrar)
    verify_date = ov.get("verify_date", r.verify_date)
    if "deadline" in ov:
        deadline_raw = ov["deadline"]
        ds = dates(deadline_raw)
        deadline = ds[0] if len(ds) == 1 else None
    else:
        deadline_raw = r.deadline_raw
        deadline = r.deadline
    lag = None
    if deadline and status not in {"بسته", "ابطال"}:
        n = days_between(parse_date(deadline), parse_date(today))
        lag = n if n > 0 else None
    return {
        "A": r.doc,
        "B": r.date,
        "C": r.area,
        "D": r.equipment,
        "E": r.severity,
        "F": summary.strip(),
        "G": responsible,
        "H": deadline_raw or None,
        "I": status,
        "J": verify_date,
        "K": registrar,
        "L": lag,
    }


def metadata(wb, year, month):
    ws = locate_sheet(wb)
    header = locate_header(ws)
    found_month = False
    found_year = False
    found_update = False
    for row in range(1, header):
        for col in range(1, 13):
            txt = label(ws.cell(row, col).value)
            if txt == "ویرایش (ماهانه)":
                ws.cell(row, col + 1).value = f"{MONTHS[month]} ماه ({month:02d})"
                found_month = True
            elif txt == "سال":
                ws.cell(row, col + 1).value = year
                ws.cell(row, col + 1).number_format = "0"
                found_year = True
            elif txt.startswith("تاریخ آخرین"):
                found_update = True
    if not (found_month and found_year and found_update):
        raise RebuildError("required month/year/update metadata labels missing")
    return ws, header


def write_month(template, out, records, summaries, today, year, month, review=None):
    review = review or {}
    wb = load_workbook(template)
    ws, header = metadata(wb, year, month)
    footer = find_footer(ws, header)
    capacity = footer - header - 1
    if len(records) > capacity:
        wb.close()
        raise RebuildError(f"capacity insufficient: {len(records)} > {capacity}")
    update_cell = None
    for row in range(1, header):
        for col in range(1, 13):
            if label(ws.cell(row, col).value).startswith("تاریخ آخرین"):
                update_cell = ws.cell(row, col + 1)
                break
        if update_cell:
            break
    if update_cell is None:
        wb.close()
        raise RebuildError("last update cell missing")
    update_cell.value = today
    update_cell.number_format = "@"
    template_row = header + 1
    text_cols = {"A", "B", "C", "D", "E", "H", "J"}
    for row in range(header + 1, footer):
        for col in range(1, 13):
            ws.cell(row, col).value = None
        ws.row_dimensions[row].height = None
    for i, r in enumerate(records):
        row = header + 1 + i
        values = row_values(r, summaries[r.doc], today, review.get(r.doc))
        for col_idx, key in enumerate("ABCDEFGHIJKL", 1):
            cell = ws.cell(row, col_idx)
            cell.value = values.get(key)
            template_cell = ws.cell(template_row, col_idx)
            if cell.style_id == 0:
                cell._style = copy(template_cell._style)
            if key in text_cols:
                cell.number_format = "@"
            elif cell.number_format == "@":
                cell.number_format = "General"
            cell.alignment = copy(template_cell.alignment)
            if cell.alignment.horizontal is None:
                cell.alignment = Alignment(
                    horizontal="right" if key == "F" else "center",
                    vertical="center",
                    wrap_text=True,
                )
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)
    sheet_name = ws.title
    freeze = ws.freeze_panes
    wb.close()
    check = load_workbook(out, data_only=True)
    try:
        cws = check[sheet_name]
        actual = [clean(cws.cell(header + 1 + i, 1).value) for i in range(len(records))]
        expected = [r.doc for r in records]
        if actual != expected or len(set(actual)) != len(actual):
            raise RebuildError(f"post-write document validation failed for {out}")
        if cws.freeze_panes != freeze:
            raise RebuildError(f"freeze pane changed for {out}")
        if clean(cws.cell(header + 1, 6).value) != summaries[records[0].doc]:
            raise RebuildError(f"summary validation failed for {out}")
        for i, r in enumerate(records):
            ov = review.get(r.doc) or {}
            checks = {
                "responsible": (7, "G"),
                "deadline": (8, "H"),
                "status": (9, "I"),
                "verify_date": (10, "J"),
                "registrar": (11, "K"),
            }
            values = row_values(r, summaries[r.doc], today, ov)
            for field, (col, key) in checks.items():
                if field in ov and clean(cws.cell(header + 1 + i, col).value) != clean(
                    values[key]
                ):
                    raise RebuildError(f"field review validation failed for {r.doc} ({field})")
        if cws.max_row < footer - 1:
            raise RebuildError(f"footer/capacity changed for {out}")
    finally:
        check.close()


def atomic_json(path, payload):
    p = Path(path)
    p.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.NamedTemporaryFile("w", encoding="utf-8", dir=p.parent, delete=False) as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)
        f.write("\n")
        tmp = Path(f.name)
    tmp.replace(p)


def load_review(path, keys):
    if not path:
        return {}
    review = json.loads(Path(path).read_text(encoding="utf-8"))
    if not isinstance(review, dict):
        raise RebuildError("field review must be a JSON object mapping doc_no to overrides")
    unknown = sorted(set(review) - keys)
    if unknown:
        raise RebuildError(f"field review has unknown doc numbers: {unknown}")
    for doc, item in review.items():
        if not isinstance(item, dict):
            raise RebuildError(f"field review entry must be an object: {doc}")
        bad = sorted(set(item) - set(OVERRIDE_FIELDS) - {"note"})
        if bad:
            raise RebuildError(f"field review has unsupported fields for {doc}: {bad}")
        note = item.get("note")
        if not isinstance(note, str) or not note.strip():
            raise RebuildError(f"field review entry requires a non-empty reason note: {doc}")
        for field in OVERRIDE_FIELDS:
            if field not in item:
                continue
            val = item[field]
            if not isinstance(val, str) or not val.strip():
                raise RebuildError(f"invalid {field} override for {doc}")
            if field == "status" and val not in ALLOWED_STATUS:
                raise RebuildError(f"invalid status override for {doc}: {val}")
            if field == "verify_date":
                parse_date(val)
    return review


def rebuild(args):
    dr, eligible, positives, orphans, warnings = collect(args.daily, args.responses)
    input_hashes = digest_tree([args.daily, args.responses, args.template])
    if args.prepare:
        atomic_json(args.prepare, summary_payload(eligible, positives, orphans, warnings))
        print(f"Prepared {len(eligible)} discrepancy summaries: {args.prepare}")
        return 0
    if not args.summaries:
        raise RebuildError("--summaries or --prepare is required")
    summaries = json.loads(Path(args.summaries).read_text(encoding="utf-8"))
    if not isinstance(summaries, dict) or any(
        not isinstance(k, str) or not isinstance(v, str) for k, v in summaries.items()
    ):
        raise RebuildError("summaries must be a JSON object mapping doc_no to text")
    keys = {r.doc for r in eligible}
    if set(summaries) != keys:
        raise RebuildError(
            f"summary keys mismatch; missing={sorted(keys - set(summaries))}, "
            f"extra={sorted(set(summaries) - keys)}"
        )
    for key, s in summaries.items():
        if not s.strip() or len(s.strip()) > 300 or "\n" in s or "\r" in s:
            raise RebuildError(f"invalid summary for {key}")
    review = load_review(args.field_review, keys)
    for key, item in review.items():
        if "deadline" in item:
            ds = dates(item["deadline"])
            if len(ds) != 1:
                warnings.append(
                    f"{key}: field review non-date deadline: {item['deadline']!r}"
                )
    parse_date(args.today)
    groups = {}
    for r in eligible:
        y, m, _ = parse_date(r.date)
        groups.setdefault((y, m), []).append(r)
    out_root = Path(args.out_root)
    out_root_resolved = out_root.resolve()
    protected = [Path(args.daily), Path(args.responses), Path(args.template)]
    for item in protected:
        item_resolved = item.resolve()
        if (
            out_root_resolved == item_resolved
            or item_resolved in out_root_resolved.parents
            or out_root_resolved in item_resolved.parents
        ):
            raise RebuildError(f"output root overlaps an input path: {out_root}")
    for fixed in (Path.cwd().resolve(), Path.home().resolve()):
        if out_root_resolved == fixed or out_root_resolved in fixed.parents:
            raise RebuildError(f"refusing to replace unsafe output root: {out_root}")
    if out_root.exists() and not out_root.is_dir():
        raise RebuildError(f"output root exists and is not a directory: {out_root}")

    # Validate every template and all capacities before changing any output.
    plans = []
    for (y, m), records in sorted(groups.items()):
        final_out = out_root / str(y) / f"SVM-0000-DA57-XX0001_rev_{m:02d}.xlsx"
        source = final_out if final_out.exists() else Path(args.template)
        if final_out.resolve() == Path(args.template).resolve():
            raise RebuildError(f"refusing to overwrite template: {final_out}")
        wb = load_workbook(source, read_only=False)
        ws = locate_sheet(wb)
        h = locate_header(ws)
        foot = find_footer(ws, h)
        cap = foot - h - 1
        wb.close()
        if len(records) > cap:
            raise RebuildError(f"capacity insufficient for {y}/{m:02d}: {len(records)} > {cap}")
        plans.append((source, final_out, records, y, m))

    # Build in a sibling staging directory, then replace out-root atomically.
    out_root.parent.mkdir(parents=True, exist_ok=True)
    staging = out_root.parent / f".{out_root.name}.tmp-{uuid.uuid4().hex[:8]}"
    try:
        for source, final_out, records, y, m in plans:
            staged = staging / str(y) / final_out.name
            write_month(source, staged, records, summaries, args.today, y, m, review)
        if input_hashes != digest_tree([args.daily, args.responses, args.template]):
            raise RebuildError("input hash changed during run")
        if out_root.exists():
            shutil.rmtree(out_root)
        staging.replace(out_root)
    finally:
        if staging.exists():
            shutil.rmtree(staging, ignore_errors=True)
    print(f"Monthly workbooks rebuilt: {len(plans)}")
    for _, final_out, records, y, m in plans:
        print(f"{y}/{m:02d}: {len(records)} rows; {final_out}")
    print(
        f"Daily forms: {len(dr)}; discrepancies: {len(eligible)}; "
        f"positive-only excluded: {len(positives)}; orphan responses: {len(orphans)}"
    )
    print(
        f"Field review overrides applied: {len(review)} of {len(keys)} documents"
    )
    for w in warnings:
        if w:
            print(f"WARNING: {w}")
    return 0


def main():
    p = argparse.ArgumentParser(
        description="Standalone monthly Persian F-05 rebuild from F-04 forms"
    )
    p.add_argument("--daily", required=True)
    p.add_argument("--responses", required=True)
    p.add_argument("--template", required=True)
    p.add_argument("--out-root", default="out")
    p.add_argument("--today", required=True)
    p.add_argument("--summaries")
    p.add_argument("--field-review")
    p.add_argument("--prepare")
    a = p.parse_args()
    try:
        return rebuild(a)
    except (RebuildError, ValueError, OSError, json.JSONDecodeError) as e:
        print(f"ERROR: {e}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
