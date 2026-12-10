"""Append rows to one sheet of an .xlsx by editing the sheet XML directly (bytes, low memory).

Handles sheets whose XML holds formatted-but-empty rows far below the data (e.g. row 1,047,789):
new rows are inserted right after the LAST ROW THAT HOLDS DATA and the sheet dimension never shrinks.
All other parts of the workbook (charts, threaded comments, validations) are copied untouched.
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


def row_spans(xml: bytes, upto: int | None = None):
    """Yield (row_no, start, end) walking BACKWARDS from the end of sheetData."""
    nxt = xml.rfind(b"</sheetData>") if upto is None else upto
    while True:
        i = xml.rfind(b'<row r="', 0, nxt)
        if i < 0:
            return
        yield int(re.match(rb'<row r="(\d+)"', xml[i:i + 24]).group(1)), i, nxt
        nxt = i


def last_data_row(xml: bytes, data_col: str = "A"):
    """-> (row_no, start, end) of the last row with a value in data_col."""
    pat = re.compile(rb'<c r="' + data_col.encode() + rb'\d+"[^>]*>\s*(?:<f|<v|<is)')
    for no, s, e in row_spans(xml):
        if no > 1 and pat.search(xml, s, e):
            return no, s, e
    raise ValueError("No data rows found")


def _cell(col, n, style, value, date_style):
    ref = f"{col}{n}"
    s = f' s="{style}"' if style else ""
    if value is None or value == "":
        return f'<c r="{ref}"{s}/>' if style else None
    if isinstance(value, (datetime, date)):
        d = value.date() if isinstance(value, datetime) else value
        if date_style:
            s = f' s="{date_style}"'
        return f'<c r="{ref}"{s}><v>{(d - EXCEL_EPOCH).days}</v></c>'
    if isinstance(value, bool):
        value = int(value)
    if isinstance(value, (int, float)):
        return f'<c r="{ref}"{s}><v>{value}</v></c>'
    text = escape(_BAD_XML.sub("", str(value)))
    return f'<c r="{ref}"{s} t="inlineStr"><is><t xml:space="preserve">{text}</t></is></c>'


def append_rows(master_bytes: bytes, sheet_name: str, rows: list[dict], columns: str,
                style_alias: dict | None = None, date_style_from: dict | None = None,
                data_col: str = "A") -> bytes:
    """rows: [{column_letter: value}].  style_alias: {'K': 'J'} -> K copies J's style when the last data row has none."""
    if not rows:
        return master_bytes
    style_alias = style_alias or {}
    date_style_from = date_style_from or {}

    zin = zipfile.ZipFile(io.BytesIO(master_bytes))
    part = sheet_part(zin, sheet_name)
    xml = zin.read(part)

    last_no, s, e = last_data_row(xml, data_col)
    styles = {c.decode(): st.decode() for c, st in re.findall(rb'<c r="([A-Z]+)\d+" s="(\d+)"', xml[s:e])}
    style_of = lambda col: styles.get(col) or styles.get(style_alias.get(col, ""))

    out = []
    for k, row in enumerate(rows, start=1):
        n = last_no + k
        cells = []
        for col in columns:
            ds = styles.get(date_style_from[col]) if col in date_style_from else None
            c = _cell(col, n, style_of(col), row.get(col), ds)
            if c:
                cells.append(c)
        out.append(f'<row r="{n}">' + "".join(cells) + "</row>")
    last_new = last_no + len(rows)

    end = xml.rfind(b"</sheetData>")
    # trailing formatted-but-empty rows: keep those that sit below the new rows, drop any that would collide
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
            if item.filename == part:
                data = new_xml
            elif item.filename == "xl/workbook.xml":
                data = wb_xml.encode("utf8")
            else:
                data = zin.read(item.filename)
            zout.writestr(item, data)
    return buf.getvalue()
