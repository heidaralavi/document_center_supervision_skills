#!/usr/bin/env python3
"""Standalone F-01..F-04 -> weekly F-06 report builder. Requires openpyxl, jdatetime.

Reads the daily forms under data/<year>/01_Daily (F-01, F-02, F-03, F-04),
merges F-04 responses from data/<year>/03_Responses (highest revision wins),
groups everything into Jalali weeks (Saturday..Friday, week = ceil(doy/7))
covering the date range present in the reports, and fills the official F-06
template once per week.

Output: out/<year>/SVM-0000-DA91-XX0001_rev_<week>.xlsx
"""

from __future__ import annotations

import argparse
import hashlib
import json
import re
import sys
import tempfile
import unicodedata
from copy import copy
from dataclasses import dataclass, field
from pathlib import Path

try:
    from openpyxl import load_workbook
    from openpyxl.utils import get_column_letter
except ImportError as exc:  # pragma: no cover
    raise SystemExit("Missing dependency: run `uv sync` (openpyxl, jdatetime)") from exc

try:
    import jdatetime
except ImportError as exc:  # pragma: no cover
    raise SystemExit("Missing dependency: run `uv sync` (openpyxl, jdatetime)") from exc

ZWNJ = "\u200c"
RTL_MARK = "\u200f"
TICK_CHARS = "☒☑✔✓✗✘xX×"
DATE_RE = re.compile(r"(1[34]\d{2})\s*[/\-.]\s*(\d{1,2})\s*[/\-.]\s*(\d{1,2})")

DAYS_BEFORE = [0, 31, 62, 93, 124, 155, 186, 216, 246, 276, 306, 336]
ZONES = ("Z1", "Z2", "Z3", "Z4", "Z5", "Z6", "Z7", "Z8", "Z9", "Z10")
AREA_ZONE = {
    "0110": "Z1", "0120": "Z1", "0130": "Z1", "0160": "Z1", "0210": "Z1", "0310": "Z1", "0410": "Z1",
    "0150": "Z2", "0510": "Z2", "0520": "Z2",
    "0610": "Z3", "0620": "Z3", "0910": "Z3", "0920": "Z3", "0930": "Z3", "0940": "Z3", "0950": "Z3",
    "0710": "Z4",
    "0720": "Z5",
    "0730": "Z6",
    "1370": "Z7", "1380": "Z7",
    "0740": "Z8", "0810": "Z8", "0820": "Z8", "0830": "Z8",
    "1110": "Z9", "1310": "Z9", "1320": "Z9", "1350": "Z9", "1360": "Z9",
}
STATUSES = ("ثبت‌شده", "تخصیص‌یافته", "در حال رفع", "منتظر راستی‌آزمایی", "بسته", "ابطال")
CLOSED_STATUSES = {"بسته", "ابطال"}

F06 = {
    "doc": "D4",
    "revision": "P4",
    "week_range": "D5",
    "preparer": "P5",
}
F06_ZONE_ROWS = {zone: 15 + i for i, zone in enumerate(ZONES)}
F06_ZONE_COLS = {"s1": "E", "s2": "I", "s3": "M", "closed": "P", "open": "S", "overdue": "V"}
F06_RISK_ROWS = (28, 29, 30)
F06_RISK_COLS = {"text": "B", "root": "J", "action": "Q"}
F06_VERIFIED_FIRST_ROW = 34
F06_LAST_FIXED_ROW = 36

F01 = {"doc": "D4", "date": "D5", "area": "D6", "supervisor": "P5", "positive": "A28", "unseen": "A32"}
F02 = {"doc": "D4", "work_order": "D5", "area": "D6", "tag": "P5", "performer": "D7",
       "visit_date": "D8", "final": "I25"}
F03 = {"doc": "D4", "zone": "D5", "code": "P5", "date": "D6", "supervisor": "P6"}
F04 = {"doc": "D4", "kind": "D5", "severity": "P5", "area": "D6", "equipment": "P6",
       "work_order": "D7", "date": "P7", "description": "I10", "positive": "I14",
       "responsible": "I18", "deadline": "I19", "corrective": "I23", "verify": "I28", "closure": "I30"}

EMPTY_TEXTS = {"", "ندارد", "مشاهده نشد", "مشاهده نشد.", "ندارد."}


class WeeklyError(Exception):
    pass


# ------------------------------------------------------------------ utilities
def clean(v):
    if v is None:
        return ""
    return re.sub(
        r"[ \t]+", " ",
        str(v).replace(RTL_MARK, " ").replace("\u00a0", " ").replace("\r", " ").replace("\n", " "),
    ).strip()


def label(v):
    return clean(v).replace(ZWNJ, "")


def docno(v):
    s = clean(v).replace(ZWNJ, "")
    s = re.sub(r"(?i)[-_ ]?rev[-_ ]?[0-9A-Za-z]+$", "", s)
    return re.sub(r"-{2,}", "-", re.sub(r"\s*[-_]\s*", "-", s)).strip(" -").upper()


def version_key(path):
    """rev_0 < rev_A < rev_A1 < rev_B; files without rev are base 0."""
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


def parse_date(v):
    m = DATE_RE.search(clean(v))
    if not m:
        return None
    y, mo, d = map(int, m.groups())
    try:
        jdatetime.date(y, mo, d)
    except ValueError:
        return None
    return (y, mo, d)


def fmt_date(t):
    return f"{t[0]:04d}/{t[1]:02d}/{t[2]:02d}"


def to_jdate(t):
    return jdatetime.date(*t)


def day_of_year(t):
    return DAYS_BEFORE[t[1] - 1] + t[2]


def week_of(t):
    return (day_of_year(t) - 1) // 7 + 1


def week_range(year, week):
    """Start/end tuples (Jalali) of week number `week`: Saturday..Friday."""
    start = jdatetime.date(year, 1, 1) + jdatetime.timedelta(days=(week - 1) * 7)
    if start.year != year:
        return None
    end = start + jdatetime.timedelta(days=6)
    if end.year != year:
        end = jdatetime.date(year, 12, 30 if start.isleap() else 29)
    return (start.year, start.month, start.day), (end.year, end.month, end.day)


def days_between(a, b):
    return (to_jdate(b) - to_jdate(a)).days


def parse_area_code(v):
    raw = clean(v)
    tail = re.split(r"[/\\]", raw)[-1]
    found = re.findall(r"\d{3,4}", tail) or re.findall(r"\d{3,4}", raw)
    return found[-1].zfill(4) if found else None


def zone_for_area(area):
    code = parse_area_code(area) if area else None
    return AREA_ZONE.get(code) if code else None


def parse_equipment(v, area):
    raw = clean(v).replace(ZWNJ, "").upper()
    tags = re.findall(r"(0?\d{3})\s*-?\s*([A-Z]{2,3})\s*-?\s*(\d{1,3})", raw)
    if tags:
        a, letters, n = tags[-1]
        return f"{a.zfill(4)}{letters}{n.zfill(2)}"
    parts = [p.strip() for p in re.split(r"[/\\]", raw) if p.strip()]
    code = re.sub(r"[^A-Z0-9]", "", parts[-1] if parts else "")
    return (area + code) if area and code.isalpha() else code or None


def parse_responsible(v):
    return re.split(r"\s*[-–—:؛]\s*", clean(v))[0].strip() or None


def ticked_opts(v, opts):
    raw = clean(v)
    return [o for o in opts if re.search(rf"[{re.escape(TICK_CHARS)}]\s*{re.escape(o)}", raw)]


def parse_mark(v):
    raw = clean(v)
    for mark in ("✔", "◐", "✖", "—"):
        if mark in raw:
            return mark
    return None


def collect_dates(v):
    return [t for t in (parse_date(m.group(0)) for m in DATE_RE.finditer(clean(v))) if t]


def digest_tree(roots):
    result = {}
    for root in roots:
        p = Path(root)
        files = [p] if p.is_file() else [f for f in sorted(p.rglob("*")) if f.is_file()]
        for f in files:
            result[str(f.resolve())] = hashlib.sha256(f.read_bytes()).hexdigest()
    return result


def atomic_json(path, payload):
    p = Path(path)
    p.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.NamedTemporaryFile("w", encoding="utf-8", dir=p.parent, delete=False) as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)
        f.write("\n")
        tmp = Path(f.name)
    tmp.replace(p)


# -------------------------------------------------------------------- models
@dataclass
class ItemMark:
    form_doc: str
    kind: str  # F-02 / F-03
    date: tuple
    area: str | None
    zone: str | None
    mark: str
    item: str
    note: str


@dataclass
class DailyForm:
    path: Path
    kind: str
    doc: str
    date: tuple | None
    raw: dict = field(default_factory=dict)
    warnings: list[str] = field(default_factory=list)


@dataclass
class Discrepancy:
    doc: str
    date: tuple
    kind: str | None
    severity: str | None
    area: str | None
    zone: str | None
    equipment: str | None
    description: str | None
    responsible: str | None = None
    deadline_raw: str | None = None
    deadline: tuple | None = None
    corrective: str | None = None
    verify_date: tuple | None = None
    closure_tick: str | None = None
    registrar: str | None = None
    status: str = "ثبت‌شده"
    sources: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)

    def closed_as_of(self, end):
        if self.status not in CLOSED_STATUSES:
            return False
        return self.verify_date is None or self.verify_date <= end

    def open_as_of(self, end):
        return self.date <= end and not self.closed_as_of(end)

    def overdue_as_of(self, end):
        return self.open_as_of(end) and self.deadline is not None and self.deadline < end


# ------------------------------------------------------------------ scanning
def infer_type(wb):
    ws = wb.worksheets[0]
    title = clean(ws["A1"].value)
    for name in ("F-01", "F-02", "F-03", "F-04"):
        if name in title or ws.title == name:
            return name
    return None


def read_f01(ws, path):
    doc = clean(ws[F01["doc"]].value) or docno(path.stem)
    date = parse_date(ws[F01["date"]].value)
    if not date:
        raise WeeklyError(f"{path.name}: invalid date {ws[F01['date']].value!r}")
    done = []
    for row in range(10, 14):
        tag = clean(ws[f"F{row}"].value)
        status = parse_mark(ws[f"J{row}"].value)
        wo = clean(ws[f"B{row}"].value)
        if not tag and not wo and not status:
            continue
        done.append({"work_order": wo, "tag": tag, "status": status,
                     "sensitive": clean(ws[f"L{row}"].value), "ref": clean(ws[f"N{row}"].value),
                     "note": clean(ws[f"T{row}"].value)})
    raw = {"doc": doc, "area": clean(ws[F01["area"]].value), "supervisor": clean(ws[F01["supervisor"]].value),
           "done": done, "positive": clean(ws[F01["positive"]].value), "unseen": clean(ws[F01["unseen"]].value)}
    return DailyForm(path, "F-01", doc, date, raw)


def read_f02(ws, path):
    doc = clean(ws[F02["doc"]].value) or docno(path.stem)
    date = parse_date(ws[F02["visit_date"]].value)
    if not date:
        raise WeeklyError(f"{path.name}: invalid visit date {ws[F02['visit_date']].value!r}")
    area = clean(ws[F02["area"]].value)
    marks = []
    for row in range(12, 23):
        mark = parse_mark(ws[f"M{row}"].value)
        if not mark:
            continue
        marks.append(ItemMark(doc, "F-02", date, parse_area_code(area) or area or None,
                              zone_for_area(area), mark,
                              clean(ws[f"B{row}"].value), clean(ws[f"U{row}"].value)))
    raw = {"doc": doc, "area": area, "work_order": clean(ws[F02["work_order"]].value),
           "tag": clean(ws[F02["tag"]].value), "performer": clean(ws[F02["performer"]].value),
           "final": clean(ws[F02["final"]].value), "marks": marks}
    return DailyForm(path, "F-02", doc, date, raw)


def read_f03(ws, path):
    doc = clean(ws[F03["doc"]].value) or docno(path.stem)
    date = parse_date(ws[F03["date"]].value)
    if not date:
        raise WeeklyError(f"{path.name}: invalid date {ws[F03['date']].value!r}")
    zone_text = clean(ws[F03["zone"]].value)
    zone = next((z for z in ZONES if re.search(rf"(?<![0-9A-Za-z]){z}(?![0-9A-Za-z])", zone_text)), None)
    area = parse_area_code(ws[F03["code"]].value)
    if not zone and area:
        zone = zone_for_area(area)
    marks = []
    for row in range(11, 17):
        mark = parse_mark(ws[f"N{row}"].value)
        if not mark:
            continue
        marks.append(ItemMark(doc, "F-03", date, area, zone, mark,
                              clean(ws[f"B{row}"].value), clean(ws[f"Q{row}"].value)))
    raw = {"doc": doc, "zone": zone, "area": area, "supervisor": clean(ws[F03["supervisor"]].value),
           "marks": marks}
    return DailyForm(path, "F-03", doc, date, raw)


def read_sections(ws):
    sections = {"الف": {}, "ب": {}, "پ": {}, "ت": {}}
    current = None
    for row in range(1, ws.max_row + 1):
        a = label(ws.cell(row, 1).value)
        if not a:
            continue
        if a.startswith("بخش "):
            current = next((k for k in sections if a.startswith(f"بخش {k}")), None)
            continue
        if current:
            val = clean(ws.cell(row, 9).value)
            if val:
                sections[current][a] = val
    return sections


def read_f04(ws, path):
    if label(ws["A4"].value) != "شماره مدرک":
        raise WeeklyError(f"{path.name}: unknown F-04 layout")
    get = lambda k: clean(ws[F04[k]].value) or None  # noqa: E731
    date = parse_date(ws[F04["date"]].value)
    if not date:
        raise WeeklyError(f"{path.name}: invalid record date {ws[F04['date']].value!r}")
    area = parse_area_code(get("area"))
    severity = next(iter(ticked_opts(ws[F04["severity"]].value, ["S1", "S2", "S3"])), None)
    kind = next(iter(ticked_opts(ws[F04["kind"]].value, ["مغایرت", "نکته مثبت"])), None)
    closure = next(iter(ticked_opts(ws[F04["closure"]].value, ["بسته", "باز"])), None)
    deadline_raw = get("deadline")
    ds = collect_dates(deadline_raw) if deadline_raw else []
    verify = parse_date(ws[F04["verify"]].value)
    rawdate = clean(ws[F04["date"]].value)
    m = re.search(r"\d{4}/\d{1,2}/\d{1,2}", rawdate)
    registrar = clean(rawdate.replace(m.group(0), "")) if m else ""
    warnings = []
    if deadline_raw and len(ds) != 1:
        warnings.append(f"{get('doc') or docno(path.stem)}: non-date deadline retained: {deadline_raw!r}")
    raw = {
        "doc": get("doc") or docno(path.stem), "kind": kind, "severity": severity,
        "area": area, "zone": zone_for_area(area),
        "equipment": parse_equipment(get("equipment"), area),
        "work_order": get("work_order"), "description": get("description"),
        "positive": get("positive"), "responsible": parse_responsible(ws[F04["responsible"]].value),
        "deadline_raw": deadline_raw, "deadline": fmt_date(ds[0]) if len(ds) == 1 else None,
        "corrective": get("corrective"), "verify_date": fmt_date(verify) if verify else None,
        "closure": closure, "registrar": registrar or None, "sections": read_sections(ws),
    }
    return DailyForm(path, "F-04", raw["doc"], date, raw, warnings)


READERS = {"F-01": read_f01, "F-02": read_f02, "F-03": read_f03, "F-04": read_f04}


def scan_folder(folder):
    root = Path(folder)
    if not root.is_dir():
        raise WeeklyError(f"input folder missing: {root}")
    forms, skipped = [], []
    for path in sorted(root.rglob("*.xlsx")):
        if path.name.startswith(("~$", ".~lock.")):
            continue
        wb = load_workbook(path, data_only=True)
        try:
            kind = infer_type(wb)
            if kind is None:
                skipped.append(str(path.relative_to(root)))
                continue
            forms.append(READERS[kind](wb.worksheets[0], path))
        finally:
            wb.close()
    return forms, skipped


def pick_latest(forms):
    groups = {}
    for f in sorted(forms, key=lambda x: str(x.path)):
        groups.setdefault((f.kind, f.doc), []).append(f)
    chosen, discarded, collisions = [], [], []
    for key, items in groups.items():
        if len(items) == 1:
            chosen.append(items[0])
            continue
        ranked = sorted(items, key=lambda x: version_key(x.path))
        if version_key(ranked[-2].path) == version_key(ranked[-1].path):
            collisions.append(f"{key[1]}: {[p.path.name for p in ranked]}")
            continue
        chosen.append(ranked[-1])
        discarded += [x.path.name for x in ranked[:-1]]
    if collisions:
        raise WeeklyError("duplicate revision for document numbers: " + "; ".join(collisions))
    return chosen, sorted(discarded)


MERGE_FIELDS = ("responsible", "deadline_raw", "deadline", "corrective", "verify_date", "closure")


def merge_responses(daily_forms, response_forms):
    by_doc = {f.doc: f for f in daily_forms if f.kind == "F-04"}
    orphans = []
    for r in sorted(response_forms, key=lambda x: version_key(x.path)):
        if r.doc not in by_doc:
            orphans.append(r.doc)
            continue
        base = by_doc[r.doc]
        src = r.raw
        for attr in MERGE_FIELDS:
            val = src.get(attr)
            if val:
                base.raw[attr] = val
        for attr in ("kind", "severity", "area", "equipment", "description"):
            if not base.raw.get(attr) and src.get(attr):
                base.raw[attr] = src[attr]
        if not base.raw.get("registrar"):
            base.raw["registrar"] = src.get("registrar")
        base.sources = getattr(base, "sources", []) + [r.path.name]
    return orphans


def build_discrepancies(daily_forms, response_forms, review, orphan_docs):
    result = []
    for f in daily_forms:
        if f.kind != "F-04":
            continue
        r = f.raw
        if not r.get("description"):
            continue  # positive-only note: not a discrepancy
        if f.doc in orphan_docs and f.doc not in review:
            pass
        rec = Discrepancy(
            doc=f.doc, date=f.date, kind=r.get("kind"), severity=r.get("severity"),
            area=r.get("area"), zone=r.get("zone"), equipment=r.get("equipment"),
            description=r.get("description"), responsible=r.get("responsible"),
            deadline_raw=r.get("deadline_raw"),
            deadline=parse_date(r["deadline"]) if r.get("deadline") else None,
            corrective=r.get("corrective"),
            verify_date=parse_date(r["verify_date"]) if r.get("verify_date") else None,
            closure_tick=r.get("closure"), registrar=r.get("registrar"),
            sources=[f.path.name] + list(getattr(f, "sources", [])), warnings=list(f.warnings),
        )
        if rec.closure_tick == "بسته":
            rec.status = "بسته"
        elif rec.corrective:
            rec.status = "منتظر راستی‌آزمایی"
        elif rec.responsible:
            rec.status = "تخصیص‌یافته"
        else:
            rec.status = "ثبت‌شده"
        ov = review.get(rec.doc) or {}
        if "status" in ov:
            rec.status = ov["status"]
        for attr in ("responsible", "deadline", "verify_date"):
            if attr in ov:
                setattr(rec, attr, ov[attr])
        if "deadline" in ov:
            rec.deadline_raw = ov.get("deadline_raw", ov["deadline"])
        result.append(rec)
    for rec in result:
        if not rec.date or not rec.area or not rec.equipment or not rec.severity:
            raise WeeklyError(f"missing required date/area/equipment/severity: {rec.doc}")
    return sorted(result, key=lambda x: (fmt_date(x.date), x.doc))


def load_review(path, keys):
    if not path:
        return {}
    review = json.loads(Path(path).read_text(encoding="utf-8"))
    if not isinstance(review, dict):
        raise WeeklyError("field review must be a JSON object")
    unknown = sorted(set(review) - keys)
    if unknown:
        raise WeeklyError(f"field review has unknown doc numbers: {unknown}")
    allowed = {"responsible", "deadline", "status", "verify_date", "note"}
    for doc, item in review.items():
        if not isinstance(item, dict):
            raise WeeklyError(f"field review entry must be an object: {doc}")
        bad = sorted(set(item) - allowed)
        if bad:
            raise WeeklyError(f"field review has unsupported fields for {doc}: {bad}")
        if not isinstance(item.get("note"), str) or not item["note"].strip():
            raise WeeklyError(f"field review entry requires a non-empty reason note: {doc}")
        if "status" in item and item["status"] not in STATUSES:
            raise WeeklyError(f"invalid status override for {doc}: {item['status']}")
        for field_name in ("verify_date", "deadline"):
            if field_name in item:
                t = parse_date(item[field_name])
                if not t:
                    raise WeeklyError(f"invalid {field_name} override for {doc}")
                item[field_name] = t
    return review


# --------------------------------------------------------------------- metrics
def rate(numerator, denominator):
    return numerator / denominator if denominator else None


def week_data(year, week, start, end, forms, discrepancies):
    in_week = [f for f in forms if f.kind in ("F-01", "F-02", "F-03") and start <= f.date <= end]
    marks = [m for f in in_week if f.kind in ("F-02", "F-03") for m in f.raw["marks"]]
    return {"year": year, "week": week, "start": start, "end": end, "forms": in_week,
            "marks": marks, "discrepancies": [d for d in discrepancies if start <= d.date <= end]}


def kpi(data):
    c = {"F": 0, "D": 0, "X": 0, "NA": 0}
    for m in data["marks"]:
        c[{"✔": "F", "◐": "D", "✖": "X", "—": "NA"}[m.mark]] += 1
    return {
        "counts": c,
        "field_rate": rate(c["F"], c["F"] + c["D"]),
        "discrepancy_rate": rate(c["X"], c["F"] + c["D"] + c["X"]),
    }


def trend_arrow(cur, prev, higher_is_better):
    if cur is None or prev is None:
        return "—"
    if abs(cur - prev) < 1e-9:
        return "—"
    improved = (cur > prev) if higher_is_better else (cur < prev)
    return "↑" if improved else "↓"


def zone_table(discrepancies, end):
    table = {z: {"s1": 0, "s2": 0, "s3": 0, "closed": 0, "open": 0, "overdue": 0} for z in ZONES}
    for rec in discrepancies:
        if rec.date > end or rec.zone not in table:
            continue
        row = table[rec.zone]
        sev = (rec.severity or "").lower()
        if sev in ("s1", "s2", "s3"):
            row[sev] += 1
        if rec.closed_as_of(end):
            row["closed"] += 1
        else:
            row["open"] += 1
            if rec.overdue_as_of(end):
                row["overdue"] += 1
    return table


def overdue_count(discrepancies, end):
    return sum(1 for r in discrepancies if r.overdue_as_of(end))


# ------------------------------------------------------------------- summaries
RISK_KEYS = ("text", "root", "action")
SUMMARY_KEYS = ("risks", "reinspection", "good_examples", "decisions")


def auto_summaries(data, discrepancies):
    """Deterministic fallback when the agent-authored summaries are absent."""
    week = data["week"]
    end = data["end"]
    open_docs = [r for r in discrepancies if r.open_as_of(end)]
    order = {"S1": 0, "S2": 1, "S3": 2}
    open_docs.sort(key=lambda r: (0 if r.overdue_as_of(end) else 1, order.get(r.severity, 3), fmt_date(r.date), r.doc))
    risks = []
    for r in open_docs[:3]:
        text = (r.description or "").strip()
        if len(text) > 160:
            text = text[:157].rstrip() + "…"
        risks.append({"text": f"{r.severity or ''} — {r.equipment or ''}: {text}".strip(), "root": "", "action": ""})
    positives = []
    for f in data["forms"]:
        if f.kind == "F-01":
            pos = f.raw.get("positive") or ""
            if label(pos) not in EMPTY_TEXTS:
                positives.append(f"{f.raw['area'] or ''}: {pos}")
    overdue = [r.doc for r in discrepancies if r.overdue_as_of(end)]
    decisions = (
        "مغایرت‌های عقب‌افتاده: " + "، ".join(overdue) + " — نیازمند تصمیم برای ارجاع به مدیر کارخانه."
        if overdue else "موردی برای تصمیم مدیریتی در این هفته ثبت نشده است."
    )
    return {
        "risks": risks,
        "reinspection": "بازرسی مجدد تصادفی (F-08) در این هفته ثبت نشده است.",
        "good_examples": "؛ ".join(positives[:5]) if positives else "موردی ثبت نشده است.",
        "decisions": decisions,
    }


def validate_summaries(payload, weeks):
    if not isinstance(payload, dict):
        raise WeeklyError("summaries must be a JSON object keyed by week number")
    unknown = sorted(set(payload) - {str(w) for w in weeks})
    if unknown:
        raise WeeklyError(f"summaries contain unknown weeks: {unknown}")
    for wk, item in payload.items():
        if not isinstance(item, dict):
            raise WeeklyError(f"summary for week {wk} must be an object")
        bad = sorted(set(item) - set(SUMMARY_KEYS))
        if bad:
            raise WeeklyError(f"summary for week {wk} has unsupported fields: {bad}")
        risks = item.get("risks", [])
        if not isinstance(risks, list) or len(risks) > 3:
            raise WeeklyError(f"week {wk}: risks must be a list of at most 3 entries")
        for risk in risks:
            if not isinstance(risk, dict) or not isinstance(risk.get("text"), str) or not risk["text"].strip():
                raise WeeklyError(f"week {wk}: every risk needs non-empty text")
            if set(risk) - set(RISK_KEYS):
                raise WeeklyError(f"week {wk}: risk has unsupported keys")
            for key in ("text", "root", "action"):
                if key in risk and (not isinstance(risk[key], str) or "\n" in risk[key]):
                    raise WeeklyError(f"week {wk}: risk {key} must be single-line text")
        for key in ("reinspection", "good_examples", "decisions"):
            if key in item and (not isinstance(item[key], str) or not item[key].strip()):
                raise WeeklyError(f"week {wk}: {key} must be non-empty text")
    return payload


# ---------------------------------------------------------------- sheet edits
def shift_merges(ws, at_row, amount):
    moved = []
    for rng in list(ws.merged_cells.ranges):
        ws.unmerge_cells(str(rng))
        if rng.min_row >= at_row:
            moved.append((rng.min_row + amount, rng.min_col, rng.max_row + amount, rng.max_col))
        else:
            moved.append((rng.min_row, rng.min_col, rng.max_row, rng.max_col))
    for r in sorted(moved):
        ws.merge_cells(start_row=r[0], start_column=r[1], end_row=r[2], end_column=r[3])


def insert_labeled_rows(ws, at_row, amount, style_row):
    """Insert `amount` rows before `at_row`, copying style_row (A34-like pair) into them."""
    heights = {r: ws.row_dimensions[r].height for r in range(at_row, ws.max_row + 1)}
    styles = {}
    for col in range(1, 25):
        cell = ws.cell(style_row, col)
        styles[col] = (copy(cell._style), copy(cell.font), copy(cell.fill), copy(cell.border),
                       copy(cell.alignment), cell.number_format)
    ws.insert_rows(at_row, amount=amount)
    # row heights of shifted rows are not moved by openpyxl
    for r in sorted(heights, reverse=True):
        ws.row_dimensions[r + amount].height = heights[r]
    style_height = ws.row_dimensions[style_row].height
    for i in range(amount):
        r = at_row + i
        ws.row_dimensions[r].height = style_height
        for col in range(1, 25):
            d = ws.cell(r, col)
            style, font, fill, border, alignment, number_format = styles[col]
            d._style = copy(style)
            d.font, d.fill, d.border, d.alignment = copy(font), copy(fill), copy(border), copy(alignment)
            d.number_format = number_format
            d.value = None
    shift_merges(ws, at_row, amount)
    for i in range(amount):
        r = at_row + i
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=9)
        ws.merge_cells(start_row=r, start_column=10, end_row=r, end_column=24)


def find_row(ws, text):
    for r in range(1, ws.max_row + 1):
        if label(ws.cell(r, 1).value) == label(text):
            return r
    return None


# ------------------------------------------------------------------- writing
def fill_header(ws, week, preparer):
    ws[F06["doc"]] = f"SVM-0000-DA91-XX0001_rev_{week['week']}"
    ws[F06["revision"]] = "0"
    ws[F06["week_range"]] = f"از {fmt_date(week['start'])} تا {fmt_date(week['end'])}"
    ws[F06["preparer"]] = preparer


def put_number(ws, coord, value, number_format):
    if value is None:
        ws[coord] = "—"
    else:
        ws[coord] = value
        ws[coord].number_format = number_format


def fill_indicators(ws, cur, prev, discrepancies):
    cur_kpi, prev_kpi = cur["kpi"], (prev["kpi"] if prev else None)
    for row, key, higher_better in ((9, "field_rate", True), (10, "discrepancy_rate", False)):
        cv = cur_kpi[key]
        pv = prev_kpi[key] if prev_kpi else None
        put_number(ws, f"J{row}", cv, "0.0%")
        put_number(ws, f"O{row}", pv, "0.0%")
        ws[f"T{row}"] = trend_arrow(cv, pv, higher_better)
    cur_overdue = overdue_count(discrepancies, cur["end"])
    prev_overdue = overdue_count(discrepancies, prev["end"]) if prev else None
    ws["J11"] = cur_overdue
    ws["O11"] = prev_overdue if prev_overdue is not None else "—"
    ws["T11"] = trend_arrow(cur_overdue, prev_overdue, higher_is_better=False)


def fill_zone(ws, discrepancies, end):
    table = zone_table(discrepancies, end)
    for zone, row in F06_ZONE_ROWS.items():
        ws[f"A{row}"] = zone
        for key, col in F06_ZONE_COLS.items():
            ws[f"{col}{row}"] = table[zone][key]


def verified_rows(data):
    """One row per F-02/F-03 form having ◐ items: (شماره سابقه, دلیل عدم بازدید)."""
    grouped = {}
    for m in data["marks"]:
        if m.mark != "◐":
            continue
        entry = grouped.setdefault(m.form_doc, {"doc": m.form_doc, "reasons": [], "items": []})
        if m.note.strip():
            entry["reasons"].append(m.note.strip())
        else:
            entry["items"].append(m.item)
    rows = []
    for doc, entry in grouped.items():
        reasons = list(dict.fromkeys(entry["reasons"]))
        if not reasons:
            reasons = [f"دلیل عدم بازدید در فرم ثبت نشده است (موارد ◐: {'؛ '.join(entry['items'])})."]
        rows.append({"doc": doc, "reason": "؛ ".join(reasons)})
    return rows


def write_report(template, out, week, prev, discrepancies, summaries, preparer):
    wb = load_workbook(template)
    ws = wb.worksheets[0]
    if "F-06" not in clean(ws["A1"].value) and ws.title != "F-06":
        raise WeeklyError("template is not F-06")
    if label(ws["A9"].value) != label("نرخ تأیید میدانی"):
        raise WeeklyError("unexpected F-06 template layout")
    fill_header(ws, week, preparer)
    fill_indicators(ws, week, prev, discrepancies)
    fill_zone(ws, discrepancies, week["end"])

    for i, row in enumerate(F06_RISK_ROWS):
        item = (summaries.get("risks") or [])[i] if i < len(summaries.get("risks") or []) else {}
        ws[f"{F06_RISK_COLS['text']}{row}"] = item.get("text", "") or None
        ws[f"{F06_RISK_COLS['root']}{row}"] = item.get("root", "") or None
        ws[f"{F06_RISK_COLS['action']}{row}"] = item.get("action", "") or None

    rows4 = verified_rows(week)
    extra = max(0, len(rows4) - 3)
    if extra:
        insert_labeled_rows(ws, 37, extra, 36)
    for i, item in enumerate(rows4):
        r = F06_VERIFIED_FIRST_ROW + i
        ws[f"A{r}"] = item["doc"]
        ws[f"J{r}"] = item["reason"]

    updates = [
        ("نتایج بازرسی مجدد", "reinspection"),
        ("نمونه‌های خوب دفاتر فنی", "good_examples"),
        ("تصمیم‌های لازم از مدیر کارخانه", "decisions"),
    ]
    for text, key in updates:
        r = find_row(ws, text)
        if r is None:
            raise WeeklyError(f"section row not found: {text}")
        ws[f"H{r}"] = summaries.get(key) or "—"

    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)
    wb.close()


def verify_report(out, week, discrepancies, summaries):
    wb = load_workbook(out, data_only=True)
    try:
        ws = wb.worksheets[0]
        assert clean(ws[F06["doc"]].value) == f"SVM-0000-DA91-XX0001_rev_{week['week']}", out
        assert clean(ws[F06["week_range"]].value) == f"از {fmt_date(week['start'])} تا {fmt_date(week['end'])}", out
        assert clean(ws[F06["revision"]].value) == "0", out
        k = week["kpi"]
        for row, key in ((9, "field_rate"), (10, "discrepancy_rate")):
            want = "—" if k[key] is None else k[key]
            got = ws[f"J{row}"].value
            if want == "—":
                assert got == "—", (out, f"J{row}", got)
            else:
                assert abs(float(got) - want) < 1e-9, (out, f"J{row}", got, want)
        table = zone_table(discrepancies, week["end"])
        for zone, row in F06_ZONE_ROWS.items():
            for key, col in F06_ZONE_COLS.items():
                got = ws[f"{col}{row}"].value or 0
                assert int(got) == table[zone][key], (out, zone, key, got)
        for i, item in enumerate(verified_rows(week)):
            assert clean(ws[f"A{34 + i}"].value) == item["doc"], (out, "verified row", i)
    finally:
        wb.close()


# ----------------------------------------------------------------------- main
def run(args):
    forms, skipped = scan_folder(args.daily)
    response_forms, _ = scan_folder(args.responses)
    forms, discarded = pick_latest(forms)
    response_forms, discarded_resp = pick_latest(response_forms)
    keys = {f.doc for f in forms if f.kind == "F-04"}
    review = load_review(args.field_review, keys)
    orphans = merge_responses(forms, response_forms)
    discrepancies = build_discrepancies(forms, response_forms, review, set(orphans))
    warnings = [f"{len(skipped)} non-target daily files skipped"]
    warnings += [f"lower revisions ignored: {n}" for n in discarded + discarded_resp]
    warnings += [w for f in forms + response_forms for w in f.warnings]
    warnings += [f"response orphan ignored: {d}" for d in orphans]

    dates = [f.date for f in forms + response_forms if f.date]
    if not dates:
        raise WeeklyError("no dated forms found")
    year = max(d[0] for d in dates)
    year_dates = [d for d in dates if d[0] == year]
    first_week, last_week = week_of(min(year_dates)), week_of(max(year_dates))
    weeks = []
    for w in range(first_week, last_week + 1):
        rng = week_range(year, w)
        if not rng:
            continue
        data = week_data(year, w, rng[0], rng[1], forms, discrepancies)
        data["kpi"] = kpi(data)
        weeks.append(data)

    if args.prepare:
        payload = {
            "year": year,
            "weeks": [
                {
                    "week": w["week"],
                    "start": fmt_date(w["start"]),
                    "end": fmt_date(w["end"]),
                    "kpi": w["kpi"],
                    "marks": [{"doc": m.form_doc, "kind": m.kind, "mark": m.mark, "item": m.item, "note": m.note}
                              for m in w["marks"]],
                    "f01_positives": [{"doc": f.raw["doc"], "area": f.raw["area"], "positive": f.raw["positive"]}
                                      for f in w["forms"] if f.kind == "F-01" and label(f.raw.get("positive") or "") not in EMPTY_TEXTS],
                    "f04_in_week": [{"doc": d.doc, "date": fmt_date(d.date), "severity": d.severity, "zone": d.zone,
                                     "status": d.status, "description": d.description}
                                    for d in w["discrepancies"]],
                    "open_overdue": [{"doc": d.doc, "severity": d.severity, "zone": d.zone,
                                      "deadline": fmt_date(d.deadline) if d.deadline else d.deadline_raw}
                                     for d in discrepancies if d.overdue_as_of(w["end"])],
                    "open_at_end": [d.doc for d in discrepancies if d.open_as_of(w["end"])],
                }
                for w in weeks
            ],
            "warnings": warnings,
        }
        atomic_json(args.prepare, payload)
        print(f"Prepared {len(weeks)} weeks ({first_week}..{last_week}): {args.prepare}")
        return 0

    summaries = {}
    if args.summaries:
        summaries = validate_summaries(json.loads(Path(args.summaries).read_text(encoding="utf-8")),
                                      [w["week"] for w in weeks])
    inputs_before = digest_tree([args.daily, args.responses, args.template])
    out_root = Path(args.out_root)
    out_root_resolved = out_root.resolve()
    for item in (Path(args.daily), Path(args.responses), Path(args.template)):
        item_resolved = item.resolve()
        if out_root_resolved == item_resolved or item_resolved in out_root_resolved.parents:
            raise WeeklyError(f"output root overlaps an input path: {out_root}")
    for fixed in (Path.cwd().resolve(), Path.home().resolve()):
        if out_root_resolved == fixed or out_root_resolved in fixed.parents:
            raise WeeklyError(f"refusing to write into unsafe output root: {out_root}")
    if out_root.exists() and not out_root.is_dir():
        raise WeeklyError(f"output root exists and is not a directory: {out_root}")

    plans = []
    for i, w in enumerate(weeks):
        prev = weeks[i - 1] if i > 0 else None
        # summaries are keyed by week; if absent use auto fallback
        s = summaries.get(str(w["week"]))
        if s is None:
            s = auto_summaries(w, discrepancies)
        else:
            merged = auto_summaries(w, discrepancies)
            merged.update({k: v for k, v in s.items() if v not in (None, "", [])})
            s = merged
        final_out = out_root / str(year) / f"SVM-0000-DA91-XX0001_rev_{w['week']}.xlsx"
        if final_out.resolve() == Path(args.template).resolve():
            raise WeeklyError(f"refusing to overwrite template: {final_out}")
        plans.append((final_out, w, prev, s))

    staging = out_root.parent / f".{out_root.name}.weekly-tmp-{next(tempfile._get_candidate_names())}"
    try:
        for final_out, w, prev, s in plans:
            staged = staging / str(year) / final_out.name
            write_report(args.template, staged, w, prev, discrepancies, s, args.preparer)
            verify_report(staged, w, discrepancies, s)
        if inputs_before != digest_tree([args.daily, args.responses, args.template]):
            raise WeeklyError("input hash changed during run")
        for final_out, *_ in plans:
            final_out.parent.mkdir(parents=True, exist_ok=True)
            staged = staging / str(year) / final_out.name
            staged.replace(final_out)
    finally:
        if staging.exists():
            import shutil

            shutil.rmtree(staging, ignore_errors=True)

    # supplementary KPIs that do not fit the 3-row F-06 template
    extra = {}
    for i, w in enumerate(weeks):
        prev = weeks[i - 1] if i else None
        end = w["end"]
        closed = [d for d in discrepancies if d.status in CLOSED_STATUSES and d.verify_date and d.date <= end and d.verify_date <= end]
        days = [(d.severity, days_between(d.date, d.verify_date)) for d in closed]
        extra[str(w["week"])] = {
            "week": w["week"],
            "start": fmt_date(w["start"]),
            "end": fmt_date(w["end"]),
            "counts": w["kpi"]["counts"],
            "field_rate": w["kpi"]["field_rate"],
            "discrepancy_rate": w["kpi"]["discrepancy_rate"],
            "prev_field_rate": prev["kpi"]["field_rate"] if prev else None,
            "prev_discrepancy_rate": prev["kpi"]["discrepancy_rate"] if prev else None,
            "overdue": overdue_count(discrepancies, end),
            "prev_overdue": overdue_count(discrepancies, prev["end"]) if prev else None,
            "visit_completion_rate": None,
            "visit_completion_note": "تعداد بازدید برنامه‌ریزی‌شده در فرم‌های ورودی موجود نیست؛ محاسبه نشد.",
            "mean_closure_days": (sum(d for _, d in days) / len(days)) if days else None,
            "mean_closure_by_severity": {
                sev: (sum(d for s, d in days if s == sev) / len([1 for s, _ in days if s == sev]))
                for sev in ("S1", "S2", "S3") if any(s == sev for s, _ in days)
            },
            "closed_in_week": [d.doc for d in closed if w["start"] <= (d.verify_date or d.date) <= end],
            "reinspection_compliance_rate": None,
            "reinspection_note": "فرم بازرسی مجدد (F-08) در داده‌ها نیست؛ محاسبه نشد.",
            "evidence_complete_rate": rate(
                sum(1 for d in discrepancies if d.date <= end and d.sources and
                    not any("non-date deadline" in x for x in d.warnings)),
                sum(1 for d in discrepancies if d.date <= end),
            ),
            "evidence_note": "نسبت مغایرت‌های ثبت‌شده تا پایان هفته با شرح و شواهد متنی (بخش الف) پر؛ ارزیابی کیفیت عکس انجام نمی‌شود.",
        }
    if args.extra_kpis:
        atomic_json(args.extra_kpis, {"year": year, "note": "شاخص‌های تکمیلی دستورالعمل که ردیف در قالب F-06 ندارند", "weeks": extra})

    print(f"Weekly F-06 reports written: {len(plans)}")
    for final_out, w, *_ in plans:
        print(f"  week {w['week']} ({fmt_date(w['start'])}..{fmt_date(w['end'])}): {final_out}")
        print(f"    field={w['kpi']['field_rate']} discrepancy={w['kpi']['discrepancy_rate']} counts={w['kpi']['counts']}")
    print(f"Forms: {len(forms)} daily; responses: {len(response_forms)}; discrepancies: {len(discrepancies)}; orphans: {len(orphans)}")
    print(f"Field review overrides: {len(review)}")
    for wmsg in warnings:
        print(f"WARNING: {wmsg}")
    return 0


def main():
    p = argparse.ArgumentParser(description="Standalone weekly Persian F-06 report builder")
    p.add_argument("--daily", required=True)
    p.add_argument("--responses", required=True)
    p.add_argument("--template", required=True)
    p.add_argument("--out-root", default="out")
    p.add_argument("--prepare", help="write per-week source JSON for agent summaries")
    p.add_argument("--summaries", help="agent-authored weekly summaries JSON")
    p.add_argument("--field-review", help="field review overrides JSON (F-05 compatible)")
    p.add_argument("--extra-kpis", help="optional JSON output for supplementary KPIs")
    p.add_argument("--preparer", default="سید حیدر علوی")
    a = p.parse_args()
    if not a.prepare and not a.summaries:
        p.error("--prepare or --summaries is required")
    try:
        return run(a)
    except (WeeklyError, ValueError, OSError, json.JSONDecodeError) as e:
        print(f"ERROR: {e}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
