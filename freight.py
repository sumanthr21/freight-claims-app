"""Freight claims EOD files -> rows for the 'Freight Claims' sheet of the master."""
from __future__ import annotations

import io
from collections import Counter
from dataclasses import dataclass, field
from datetime import date, datetime

from openpyxl import load_workbook

import config
from common import month_label, norm, week_of_month


@dataclass
class ClaimRow:
    date: date
    agent: str
    tracking: str
    po: str
    status: str
    source: str
    line: int
    date_fixed_from: date | None = None

    @property
    def key(self):
        return make_key(self.date, self.agent, self.tracking, self.po, self.status)

    month_label = property(lambda self: month_label(self.date))
    week_label = property(lambda self: f"Week {week_of_month(self.date)}")


def make_key(d, agent, trk, po, status):
    n = lambda v: " ".join(str(v if v is not None else "").split()).casefold()
    return (d, n(agent), n(trk), n(po), n(status))


@dataclass
class ClaimReport:
    new_rows: list = field(default_factory=list)
    duplicates: list = field(default_factory=list)
    errors: list = field(default_factory=list)
    warnings: list = field(default_factory=list)
    report_date: date | None = None
    dates_fixed: int = 0


def _to_date(v):
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, str) and not v.strip().startswith("="):
        for fmt in ("%Y-%m-%d", "%m/%d/%Y", "%m-%d-%Y", "%d-%b-%Y", "%m/%d/%y"):
            try:
                return datetime.strptime(v.strip(), fmt).date()
            except ValueError:
                pass
    return None


def _id(v) -> str:
    """Tracking / PO as text without spaces; whole numbers lose the '.0'."""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return "".join(str(v).split()) if v is not None else ""


def parse_file(file_obj, filename: str):
    """-> (rows, errors, warnings). Only the Date/Name/Tracking/PO/Status columns are read; stray cells elsewhere are ignored."""
    rows, errors, warns = [], [], []
    data = file_obj.read() if hasattr(file_obj, "read") else open(file_obj, "rb").read()
    wb = load_workbook(io.BytesIO(data), data_only=True, read_only=True)

    sheet, cols, hdr = None, {}, 0
    for sh in wb.worksheets:
        for i, r in enumerate(sh.iter_rows(min_row=1, max_row=5, values_only=True), start=1):
            m = {}
            for idx, v in enumerate(r):
                t = norm(v).casefold()
                for k, al in config.HEADERS.items():
                    if t in al and k not in m:
                        m[k] = idx
            if {"tracking", "status"} <= m.keys():
                sheet, cols, hdr = sh, m, i
                break
        if sheet:
            break
    if sheet is None:
        return [], [f"{filename}: no sheet with Tracking Number / Status headers"], []

    cur_date = cur_name = None
    for r_idx, r in enumerate(sheet.iter_rows(min_row=hdr + 1, values_only=True), start=hdr + 1):
        get = lambda k: r[cols[k]] if k in cols and cols[k] < len(r) else None
        trk, po, status = _id(get("tracking")), _id(get("po")), norm(get("status"))
        if not (trk or po or status):
            continue                                    # blank line (or stray cells outside the 5 columns)
        if _to_date(get("date")) is not None:
            cur_date = _to_date(get("date"))
        if get("name") not in (None, ""):
            cur_name = get("name")
        where = f"{filename} row {r_idx}"

        if cur_date is None:
            errors.append(f"{where}: missing date")
            continue
        raw = norm(cur_name).casefold()
        agent = next((c for c, al in config.AGENTS.items() if raw == c.casefold() or raw in al), None)
        if not agent:
            errors.append(f"{where}: unknown agent {cur_name!r} - add to AGENTS in config.py")
            continue
        if not trk:
            errors.append(f"{where}: missing tracking number")
            continue
        if not status:
            errors.append(f"{where}: missing status")
            continue
        if not po:
            warns.append(f"{where}: no PO / WT number")
        rows.append(ClaimRow(cur_date, agent, trk, po, status, filename, r_idx))

    fixes = Counter()
    for r in rows:
        s = r.status
        canon = config.STATUS_ALIASES.get(s.casefold()) or next((x for x in config.STATUSES if x.casefold() == s.casefold()), None)
        if canon:
            if canon != s:
                fixes[(r.source, s, canon)] += 1
            r.status = canon
        else:
            warns.append(f"{r.source} row {r.line}: new Status {s!r} (not in config.py) - written as typed")
    for (src, a, b), n in fixes.items():
        warns.append(f"{src}: {n} row(s) Status {a!r} normalized to {b!r}")
    return rows, errors, warns


def master_keys(master_bytes: bytes) -> Counter:
    wb = load_workbook(io.BytesIO(master_bytes), read_only=True, data_only=True)
    keys = Counter()
    for r in wb[config.DATA_SHEET].iter_rows(min_row=2, max_col=9, values_only=True):
        d = r[2].date() if isinstance(r[2], datetime) else r[2]
        if d and r[5] is not None:
            keys[make_key(d, r[5], _id(r[6]), _id(r[7]), r[8])] += 1
    return keys


def modal_date(rows):
    c = Counter(r.date for r in rows)
    return c.most_common(1)[0][0] if c else None


def build_report(files, master_bytes: bytes, report_date: date | None = None, fix_dates: bool = True,
                 keys_loader=None) -> ClaimReport:
    rep = ClaimReport()
    parsed = []
    for name, f in files:
        rows, errs, warns = parse_file(f, name)
        parsed += rows
        rep.errors += errs
        rep.warnings += warns
    rep.report_date = report_date or modal_date(parsed)
    if rep.report_date:
        odd = [r for r in parsed if r.date != rep.report_date]
        for (src, d), n in Counter((r.source, r.date) for r in odd).items():
            rep.warnings.append(f"{src}: {n} row(s) dated {d:%d-%b-%Y} but the report date is "
                                f"{rep.report_date:%d-%b-%Y}" + (" - corrected" if fix_dates else " - kept as is"))
        if fix_dates:
            for r in odd:
                r.date_fixed_from, r.date = r.date, rep.report_date
            rep.dates_fixed = len(odd)
    have = (keys_loader or master_keys)(master_bytes)
    seen = Counter()
    for r in parsed:
        seen[r.key] += 1
        (rep.duplicates if have[r.key] >= seen[r.key] else rep.new_rows).append(r)
    return rep
