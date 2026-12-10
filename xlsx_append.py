"""Append rows to one sheet of an .xlsx by editing the sheet XML directly (bytes, low memory).

New rows are inserted right after the last row that holds data, copy that row's attributes and cell styles
(for columns that hold numbers OR text it takes the style of the most recent row of the same kind),
and the sheet dimension never shrinks. Every other part of the workbook (charts, comments, validations)
is copied untouched.
"""
from __future__ import annotations

import io
import re
import zipfile
from datetime import date, datetime
from xml.sax.saxutils import escape

EXCEL_EPOCH = date(1899, 12, 30)
_BAD_XML = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


def sheet_part(z: zipfile.ZipFile, sheet_name: str) -> str:
    wb = z.read("xl/workbook.xml").decode("utf8")
    want = escape(sheet_name, {"'": "&apos;", '"': "&quot;"})
    rid = None
    for tag in re.findall(r"<sheet [^>]*>", wb):
        nm = re.search(r'name="([^"]*)"', tag).group(1)
        if nm in (want, sheet_name, sheet_name.replace("'", "&apos;")):
            rid = re.search(r'r:id="([^"]+)"', tag).group(1)
            break
    if rid is None:
        raise ValueError(f"Sheet {sheet_name!r} not found in master")
    rels = z.read("xl/_rels/workbook.xml.rels").decode("utf8")
    for tag in re.findall(r"<Relationship [^>]*>", rels):
        if f'Id="{rid}"' in tag:
            target = re.search(r'Target="([^"]+)"', tag).group(1).lstrip("/")
            return target if target.startswith("xl/") else "xl/" + target
    raise ValueError("Sheet relationship not found")


def row_spans(xml: bytes):
    """Yield (row_no, start, end) walking BACKWARDS from the end of sheetData."""
    nxt = xml.rfind(b"</sheetData>")
    while True:
        i = xml.rfind(b'<row r="', 0, nxt)
        if i < 0:
            return
        yield int(re.match(rb'<row r="(\d+)"', xml[i:i + 24]).group(1)), i, nxt
        nxt = i


def last_data_row(xml: bytes, data_col: str = "A"):
    pat = re.compile(rb'<c r="' + data_col.encode() + rb'\d+"[^>]*>\s*(?:<f|<v|<is)')
    for no, s, e in row_spans(xml):
        if no > 1 and pat.search(xml, s, e):
            return no, s, e
    raise ValueError("No data rows found")




def _styles_by_kind(xml: bytes, start: int, cols: str, scan: int = 400):
    """{(col, 'n'|'s'): style} from the most recent rows that hold a number / text in that column."""
    found = {}
    n = 0
    for no, s, e in row_spans(xml):
        if s > start:
            continue
        for m in re.finditer(rb'<c r="([A-Z]+)\d+"([^>]*?)>\s*<v>', xml[s:e]):
            col = m.group(1).decode()
            if col in cols:
                attrs = m.group(2)
                st = re.search(rb's="(\d+)"', attrs)
                kind = "s" if (b't="s"' in attrs or b"inlineStr" in attrs) else "n"
                if st:
                    found.setdefault((col, kind), st.group(1).decode())
        n += 1
        if n >= scan:
            break
    return found


def _cell(col, n, style, value, date_style):
    ref = f"{col}{n}"
    s = f' s="{style}"' if style else ""
    if value is None or value == "":
        return f'<c r="{ref}"{s}/>' if style else None
    if isinstance(value, (datetime, date)):
        d = value.date() if isinstance(value, datetime) else value
        return f'<c r="{ref}"{s}><v>{(d - EXCEL_EPOCH).days}</v></c>'
    if isinstance(value, bool):
        value = int(value)
    if isinstance(value, (int, float)):
        return f'<c r="{ref}"{s}><v>{value}</v></c>'
    text = escape(_BAD_XML.sub("", str(value)))
    return f'<c r="{ref}"{s} t="inlineStr"><is><t xml:space="preserve">{text}</t></is></c>'


def append_rows(master_bytes: bytes, sheet_name: str, rows: list[dict], columns: str,
                typed_style_cols: str = "", data_col: str = "A") -> bytes:
    if not rows:
        return master_bytes
    zin = zipfile.ZipFile(io.BytesIO(master_bytes))
    part = sheet_part(zin, sheet_name)
    xml = zin.read(part)

    last_no, s, e = last_data_row(xml, data_col)
    last_row = xml[s:e]
    styles = {c.decode(): st.decode() for c, st in re.findall(rb'<c r="([A-Z]+)\d+" s="(\d+)"', last_row)}
    typed = _styles_by_kind(xml, s, typed_style_cols) if typed_style_cols else {}
    tag = re.match(rb"<row[^>]*>", last_row).group(0).decode()
    attrs = "".join(f" {k}=\"{v}\"" for k, v in re.findall(r'([\w:]+)="([^"]*)"', tag) if k not in ("r", "spans"))

    out = []
    for k, row in enumerate(rows, start=1):
        n = last_no + k
        cells = []
        for col in columns:
            v = row.get(col)
            if col in typed_style_cols:
                kind = "s" if isinstance(v, str) else "n"
                st = typed.get((col, kind)) or styles.get(col)
            else:
                st = styles.get(col)
            c = _cell(col, n, st, v, None)
            if c:
                cells.append(c)
        out.append(f'<row r="{n}"{attrs}>' + "".join(cells) + "</row>")
    last_new = last_no + len(rows)

    end = xml.rfind(b"</sheetData>")
    kept = b"".join(xml[rs:re_] for no, rs, re_ in reversed(list(row_spans(xml))) if rs >= e and no > last_new)
    new_xml = xml[:e] + "".join(out).encode("utf8") + kept + xml[end:]

    m = re.search(rb'<dimension ref="A1:([A-Z]+)(\d+)"/>', new_xml[:6000])
    if m and last_new > int(m.group(2)):
        new_xml = new_xml.replace(m.group(0), b'<dimension ref="A1:%s%d"/>' % (m.group(1), last_new), 1)

    wb_xml = zin.read("xl/workbook.xml").decode("utf8")
    if "fullCalcOnLoad" not in wb_xml:
        wb_xml = re.sub(r"<calcPr([^>]*)/>", r'<calcPr\1 fullCalcOnLoad="1"/>', wb_xml, count=1)

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = new_xml if item.filename == part else (wb_xml.encode("utf8") if item.filename == "xl/workbook.xml"
                                                           else zin.read(item.filename))
            zout.writestr(item, data)
    return buf.getvalue()
