"""Column layout of the 'Freight Claims' sheet.

A Year | B Month | C Date | D Week | E Task | F Agent | G Tracking Number | H PO # OR WT # | I Status | J (free note, left blank)
Tracking / PO are stored as numbers when they are whole numbers (as the master does), otherwise as text.
"""
from __future__ import annotations

import config
from xlsx_append import append_rows


def _num_or_text(v: str):
    return int(v) if v.isdigit() and not v.startswith("0") and len(v) <= 15 else v


def append_claims(master_bytes: bytes, rows) -> bytes:
    data = [{"A": r.date.year, "B": r.month_label, "C": r.date, "D": r.week_label, "E": config.TASK_NAME,
             "F": r.agent, "G": _num_or_text(r.tracking), "H": _num_or_text(r.po) if r.po else None,
             "I": r.status} for r in rows]
    return append_rows(master_bytes, config.DATA_SHEET, data, "ABCDEFGHI", typed_style_cols="GH")
