"""Call centre EOD files -> rows for the 'Call centre' sheet of the master."""
from __future__ import annotations

import io
import re
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from xml.sax.saxutils import unescape

from openpyxl import load_workbook

import config
from common import match, month_label, norm, week_of_month
from xlsx_append import EXCEL_EPOCH, row_spans, sheet_part

HEADERS = {
    "name": ["name", "agent"], "date": ["date"], "link": ["conversation link", "link"],
    "email": ["email type"], "query": ["query type"], "type": ["type"], "comments": ["comments", "comment"],
    "status": ["status"], "customer": ["customer name"], "so": ["sales order id", "so", "so#"],
}


@dataclass
class CallRow:
    name: str
    date: date
    link: str | None
    email_type: str
    query_type: str
    type_: str
    comments: str | None
    status: str
    flag: int | None        # 1/0 for agents whose EOD has the True/False column, else None
    customer: str | None
    so: str | None
    has_flag_col: bool
    source: str
    line: int
    date_fixed_from: date | None = None

    @property
    def key(self):
        return make_key(self.date, self.name, self.link, self.email_type, self.query_type, self.type_, self.comments)

    month_label = property(lambda self: month_label(self.date))
    week_label = property(lambda self: f"Week {week_of_month(self.date)}")


def make_key(d, name, link, em, q, t, comments):
    n = lambda v: " ".join(str(v or "").split()).casefold()
    return (d, n(name), n(link), n(em), n(q), n(t), n(comments))


@dataclass
class CallReport:
    new_rows: list = field(default_factory=list)
    duplicates: list = field(default_factory=list)
    errors: list = field(default_factory=list)
    warnings: list = field(default_factory=list)
    report_date: date | None = None
    dates_fixed: int = 0


# ------------------------------------------------------------------ parsing
def _to_date(v):
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, str):
        for fmt in ("%Y-%m-%d", "%m/%d/%Y", "%m-%d-%Y", "%d-%b-%Y", "%m/%d/%y"):
            try:
                return datetime.strptime(v.strip(), fmt).date()
            except ValueError:
                pass
    return None


def _txt(v):
    if v is None:
        return None
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    t = norm(v)
    return t or None


def _is_flag(v):
    return v is None or isinstance(v, bool) or v in (0, 1) or str(v).strip().casefold() in ("true", "false", "yes", "no", "")


def _flag(v):
    if v is None or str(v).strip() == "":
        return None
    return 1 if (v is True or v == 1 or str(v).strip().casefold() in ("true", "yes", "1")) else 0


def _layout(rows):
    """Positional layout of a header-less EOD file. Returns {field: index} and whether it has the flag column."""
    base = {"name": 0, "date": 1, "link": 2, "email": 3, "query": 4, "type": 5, "comments": 6, "status": 7}
    col_i = [r[8] if len(r) > 8 else None for r in rows]
    if all(_is_flag(v) for v in col_i):
        return {**base, "flag": 8, "customer": 9, "so": 10}, True
    return {**base, "customer": 8, "so": 9}, False       # file without the True/False column


def parse_file(file_obj, filename: str):
    """-> (rows, errors, warnings)."""
    errors, warns, rows = [], [], []
    data = file_obj.read() if hasattr(file_obj, "read") else open(file_obj, "rb").read()
    wb = load_workbook(io.BytesIO(data), data_only=True, read_only=True)
    ws = wb.worksheets[0]
    raw = [r for r in ws.iter_rows(values_only=True)]

    # header row present?
    header = None
    for i, r in enumerate(raw[:5]):
        t = [norm(v).casefold() for v in r]
        if "name" in t and ("date" in t or "date" in "".join(t)):
            header = i
            break
    if header is not None:
        cols = {}
        for idx, v in enumerate(raw[header]):
            t = norm(v).casefold()
            for k, al in HEADERS.items():
                if t in al and k not in cols:
                    cols[k] = idx
        has_flag = False
        body = raw[header + 1:]
        if not {"name", "date", "link", "status"} <= cols.keys():
            return [], [f"{filename}: header row found but Name/Date/Conversation Link/Status columns are missing"], []
        start_line = header + 2
    else:
        body = [r for r in raw]
        body_nonblank = [r for r in body if any(v is not None for v in r)]
        cols, has_flag = _layout(body_nonblank)
        start_line = 1

    cur_date = cur_name = None
    for off, r in enumerate(body):
        line = start_line + off
        get = lambda k: r[cols[k]] if k in cols and cols[k] < len(r) else None
        if all(v is None for v in r):
            continue
        if get("name") not in (None, ""):
            cur_name = get("name")
        if get("date") not in (None, ""):
            cur_date = get("date")
        where = f"{filename} row {line}"

        d = _to_date(cur_date)
        if d is None:
            errors.append(f"{where}: missing/invalid date {cur_date!r}")
            continue
        raw_name = norm(cur_name).casefold()
        name = next((c for c, al in config.AGENTS.items() if raw_name == c.casefold() or raw_name in al), None)
        if not name:
            errors.append(f"{where}: unknown agent {cur_name!r} - add to AGENTS in config.py")
            continue

        status_raw = _txt(get("status"))
        if not status_raw:
            errors.append(f"{where}: missing Status")
            continue
        link = _txt(get("link"))
        if not link:
            warns.append(f"{where}: no conversation link")
        elif not link.lower().startswith("http"):
            warns.append(f"{where}: conversation link does not look like a URL ({link[:30]!r})")

        def pick(field, allowed, label):
            v = _txt(get(field))
            if not v:
                errors.append(f"{where}: missing {label}")
                return None
            c = match(v, allowed)
            if c is None:
                warns.append(f"{where}: new {label} {v!r} (not in config.py) - written as typed")
            return c or v

        em = pick("email", config.EMAIL_TYPES, "Email Type")
        q = pick("query", config.QUERY_TYPES, "Query Type")
        t = pick("type", config.TYPES, "Type")
        if None in (em, q, t):
            continue

        rows.append(CallRow(name, d, link, em, q, t, _txt(get("comments")), status_raw,
                            _flag(get("flag")) if has_flag else None,
                            _txt(get("customer")), _txt(get("so")), has_flag, filename, line))

    # status clean-up (aggregated so the preview stays readable)
    fixes = Counter()
    for r in rows:
        s = r.status
        new = config.STATUS_ALIASES.get(s.casefold())
        if not new and s.casefold().startswith("nrn - ") and s.casefold().endswith(" nrn"):
            new = s[:-4].strip()                       # 'NRN - Already Handled NRN' -> 'NRN - Already Handled'
        new = match(new or s, config.STATUSES) or (new or s)
        if new != s:
            fixes[(r.source, s, new)] += 1
        r.status = new
        if r.status not in config.STATUSES:
            warns.append(f"{r.source} row {r.line}: new Status {r.status!r} (not in config.py) - written as typed")
    for (src, a, b), n in fixes.items():
        warns.append(f"{src}: {n} row(s) Status {a!r} normalized to {b!r}")
    return rows, errors, warns


# ------------------------------------------------------------------ master: read only the most recent rows
def recent_keys(master_bytes: bytes, lookback: int | None = None):
    """-> (Counter of duplicate keys, earliest date scanned). Reads only the last `lookback` data rows."""
    lookback = lookback or config.LOOKBACK_ROWS
    z = zipfile.ZipFile(io.BytesIO(master_bytes))
    xml = z.read(sheet_part(z, config.DATA_SHEET))

    sst = []
    for _, el in ET.iterparse(io.BytesIO(z.read("xl/sharedStrings.xml"))):
        if el.tag.endswith("}si"):
            sst.append("".join(t.text or "" for t in el.iter() if t.tag.endswith("}t")))
            el.clear()

    cell_re = re.compile(rb'<c r="([A-Z]+)\d+"([^>]*?)(?:/>|>(.*?)</c>)', re.S)
    keys, earliest, seen = Counter(), None, 0
    for no, s, e in row_spans(xml):
        if no == 1:
            break
        d = {}
        for col, attrs, inner in cell_re.findall(xml[s:e]):
            if not inner:
                continue
            col = col.decode()
            if col not in "ABCEFGHI":
                continue
            if b't="s"' in attrs:
                d[col] = sst[int(re.search(rb"<v>(\d+)</v>", inner).group(1))]
            elif b"inlineStr" in attrs:
                d[col] = unescape("".join(x.decode("utf8") for x in re.findall(rb"<t[^>]*>(.*?)</t>", inner, re.S)))
            else:
                m = re.search(rb"<v>(.*?)</v>", inner)
                d[col] = m.group(1).decode() if m else None
        if not d.get("A"):
            continue                                   # formatted-but-empty row
        seen += 1
        try:
            dt = EXCEL_EPOCH + timedelta(days=int(float(d["C"])))
        except (KeyError, TypeError, ValueError):
            continue
        keys[make_key(dt, d.get("B"), d.get("E"), d.get("F"), d.get("G"), d.get("H"), d.get("I"))] += 1
        earliest = dt if earliest is None else min(earliest, dt)
        if seen >= lookback:
            break
    return keys, earliest


def modal_date(rows):
    c = Counter(r.date for r in rows)
    return c.most_common(1)[0][0] if c else None


def build_report(files, master_bytes: bytes, report_date: date | None = None, fix_dates: bool = True,
                 keys_loader=None) -> CallReport:
    rep = CallReport()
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

    have, earliest = (keys_loader or recent_keys)(master_bytes)
    if earliest and any(r.date < earliest for r in parsed):
        rep.warnings.append(f"Some rows are older than {earliest:%d-%b-%Y}; duplicates are only checked against the "
                            f"last {config.LOOKBACK_ROWS} rows of the master.")
    seen = Counter()
    for r in parsed:
        seen[r.key] += 1
        (rep.duplicates if have[r.key] >= seen[r.key] else rep.new_rows).append(r)
    return rep
