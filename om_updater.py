"""
Core engine for the TEquipment OS - Order Maintenance report automation.

How the master report works
---------------------------
Every summary (month sheets such as Dec'26, Daily, Weekly, charts) is a COUNTIFS formula over ONE
raw-data sheet called "Data". So "updating the report" means:
  1. append the agent's EOD rows to the bottom of the "Data" sheet, and
  2. move the report date (cell B4) on the current month sheet to the EOD date.
Excel recalculates everything else when the file is opened.

Why the workbook XML is edited directly
---------------------------------------
The master holds 170+ chart parts, pivot tables and data-validation lists. A normal library
(openpyxl / pandas) silently drops those on save. Appending rows straight into the sheet XML
keeps every chart, format and formula exactly as it was.
"""
from __future__ import annotations

import datetime as dt
import difflib
import io
import re
import zipfile
from collections import Counter
from dataclasses import dataclass, field
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape, unescape

import openpyxl

import config

EPOCH = dt.datetime(1899, 12, 30)
MONTHS = {m: i + 1 for i, m in enumerate(
    ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"])}
NS_MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
NS_REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
NS_PKG = "{http://schemas.openxmlformats.org/package/2006/relationships}"


# --------------------------------------------------------------------------- helpers
def to_serial(v):
    if v is None or v == "":
        return None
    if isinstance(v, dt.datetime):
        return (v - EPOCH).days
    if isinstance(v, dt.date):
        return (dt.datetime(v.year, v.month, v.day) - EPOCH).days
    if isinstance(v, (int, float)):
        return int(v)
    s = str(v).strip()
    for fmt in ("%m/%d/%Y", "%Y-%m-%d", "%m-%d-%Y", "%d-%b-%Y", "%m/%d/%y"):
        try:
            return (dt.datetime.strptime(s, fmt) - EPOCH).days
        except ValueError:
            pass
    return None


def serial_to_date(n) -> dt.date:
    return (EPOCH + dt.timedelta(days=int(n))).date()


def week_label(d: dt.date) -> str:
    """'Week N' as the master labels it: Monday-Sunday weeks; Week 1 is the week containing the first
    weekday (Mon-Fri) of the month (same rule that reproduces every existing date/week pair in the
    sibling Hisco masters; Dec 4 2026 -> Week 1 matches this master as well)."""
    fw = d.replace(day=1)
    while fw.weekday() >= 5:
        fw += dt.timedelta(days=1)
    week1_monday = fw - dt.timedelta(days=fw.weekday())
    return f"Week {(d - week1_monday).days // 7 + 1}"


def col_letter(i: int) -> str:
    s, i = "", i + 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def _clean(v):
    if v is None:
        return None
    if isinstance(v, float) and v.is_integer():
        return int(v)
    if isinstance(v, str):
        v = v.strip()
        return v or None
    return v


def _keep(v):
    """Like _clean but keeps text exactly as typed (only an all-blank string becomes None)."""
    if isinstance(v, str):
        return v if v.strip() else None
    return _clean(v)


def _norm_key(t) -> str:
    return re.sub(r"\s+", " ", str(t).strip().lower())


def agent_from_filename(filename: str) -> str | None:
    """KC.xlsx -> Kaycelyn Ruidera (via config.AGENT_ALIASES); None if no word in the file name matches."""
    tokens = re.findall(r"[a-z]+", filename.lower().rsplit(".", 1)[0])
    for n in (2, 1):
        for i in range(len(tokens) - n + 1):
            key = " ".join(tokens[i:i + n])
            if key in config.AGENT_ALIASES:
                return config.AGENT_ALIASES[key]
    return None


# --------------------------------------------------------------------------- EOD parsing
@dataclass
class EodResult:
    filename: str
    agent: str | None = None
    rows: list[dict] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    errors: list[str] = field(default_factory=list)


def _field_for(header: str) -> str | None:
    h = _norm_key(header)
    if h == "date":
        return "Date"
    if h in ("teq po#", "teq po", "teq po #", "po#", "po number", "po"):
        return "TEQ PO#"
    if h in ("te so#", "te so", "te so #", "so#", "so number", "so"):
        return "TE SO#"
    if h.startswith("status"):
        return "STATUS"
    if h.startswith("comment"):
        return "Comments"
    if h in ("agent", "agent name", "name"):
        return "Agent"
    if h == "task":
        return "Task"
    return None


def parse_eod(data: bytes, filename: str, agent: str | None = None) -> EodResult:
    """Read an agent's EOD (first sheet with a 'Date' header). `agent` overrides the name guessed from the file name."""
    res = EodResult(filename=filename)
    try:
        wb = openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=True)
        ws = None
        for cand in wb.worksheets:
            first = next(cand.iter_rows(min_row=1, max_row=1, values_only=True), None)
            if first and str(first[0]).strip().lower() == "date":
                ws, header = cand, list(first)
                break
        if ws is None:
            res.errors.append("No sheet with a 'Date' header in row 1 was found.")
            return res
        raw = [list(r) for r in ws.iter_rows(min_row=2, values_only=True)]
    except Exception as e:  # noqa: BLE001
        res.errors.append(f"Could not open file: {e}")
        return res

    col_of = {}
    for i, h in enumerate(header):
        f = _field_for(h) if h is not None else None
        if f and f not in col_of:
            col_of[f] = i
    for need in ("TEQ PO#", "TE SO#", "STATUS"):
        if need not in col_of:
            res.errors.append(f"Column for '{need}' not found in the header row.")
    if res.errors:
        return res

    res.agent = agent or agent_from_filename(filename)
    for r in raw:
        r = r + [None] * (len(header) - len(r))
        content = {f: (_keep(r[i]) if f == "Comments" else _clean(r[i])) for f, i in col_of.items()}
        if not any(content.get(k) for k in ("TEQ PO#", "TE SO#", "STATUS")):
            continue
        row = {"Date": content.get("Date"), "TEQ PO#": content.get("TEQ PO#"), "TE SO#": content.get("TE SO#"),
               "STATUS": content.get("STATUS"), "Comments": content.get("Comments"),
               "Agent": content.get("Agent") or res.agent,
               "Task": content.get("Task") or config.DEFAULT_TASK}
        res.rows.append(row)

    if not res.rows:
        res.errors.append("No filled-in rows found.")
        return res
    if not res.agent and not all(r["Agent"] for r in res.rows):
        res.warnings.append("Could not tell who this EOD is from - choose the person.")
    nodate = sum(1 for r in res.rows if to_serial(r["Date"]) is None)
    if nodate:
        res.warnings.append(f"{nodate} row(s) have no Date - they will use the report date chosen below.")
    dates = {to_serial(r["Date"]) for r in res.rows if to_serial(r["Date"])}
    if len(dates) > 1:
        res.warnings.append("The file contains more than one date: " +
                            ", ".join(f"{serial_to_date(d):%d-%b}" for d in sorted(dates)))
    for col in ("TEQ PO#", "TE SO#", "STATUS"):
        n = sum(1 for r in res.rows if not r.get(col))
        if n:
            res.warnings.append(f"{n} row(s) have no {col}.")
    pos = [str(r["TEQ PO#"]) for r in res.rows if r.get("TEQ PO#")]
    dup = [p for p, c in Counter(pos).items() if c > 1]
    if dup:
        res.warnings.append(f"{len(dup)} TEQ PO# appear more than once in this file (e.g. {dup[0]}).")
    return res


def modal_date(results: list[EodResult]) -> dt.date | None:
    ds = [to_serial(r["Date"]) for res in results for r in res.rows if to_serial(r["Date"])]
    return serial_to_date(Counter(ds).most_common(1)[0][0]) if ds else None


# --------------------------------------------------------------------------- workbook plumbing
def _sheet_parts(zf: zipfile.ZipFile) -> dict[str, str]:
    wb = ET.fromstring(zf.read("xl/workbook.xml"))
    rels = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    target = {r.attrib["Id"]: r.attrib["Target"] for r in rels.iter(f"{NS_PKG}Relationship")}
    out = {}
    for s in wb.iter(f"{NS_MAIN}sheet"):
        t = target[s.attrib[f"{NS_REL}id"]]
        out[s.attrib["name"]] = t.lstrip("/") if t.startswith("/") else "xl/" + t
    return out


def find_month_sheet(names, d: dt.date) -> str | None:
    """Month sheets are named like Dec'26, July'26, Oct'2025 (3-letter prefix + 2 or 4 digit year)."""
    for n in names:
        m = re.match(r"^([A-Za-z]+)'(\d{2}|\d{4})\s*$", n)
        if not m or MONTHS.get(m.group(1)[:3].lower()) != d.month:
            continue
        y = int(m.group(2))
        if (y if y > 99 else 2000 + y) == d.year:
            return n
    return None


def check_master(master: bytes) -> None:
    try:
        parts = _sheet_parts(zipfile.ZipFile(io.BytesIO(master)))
    except Exception as e:  # noqa: BLE001
        raise ValueError(f"This does not look like an .xlsx workbook ({e}).") from e
    if config.DATA_SHEET not in parts:
        raise ValueError(f"No '{config.DATA_SHEET}' sheet found - this is not the Order Maintenance master report.")
    if "Quote" in parts and "Data" not in parts:
        raise ValueError("This looks like the Hisco Quote report. Use the Hisco Quotes app for it.")


def rows_already_present(master: bytes, d: dt.date) -> int:
    """How many rows of the data sheet already carry this date (guards against uploading an EOD twice)."""
    zf = zipfile.ZipFile(io.BytesIO(master))
    xml = zf.read(_sheet_parts(zf)[config.DATA_SHEET])
    return len(re.findall(rb'<c r="C\d+"(?: s="\d+")?><v>%d</v></c>' % to_serial(d), xml))


# --------------------------------------------------------------------------- status wording -> dashboard labels
def load_dashboard_statuses(master: bytes, report_date: dt.date) -> list[str]:
    """Status labels the month sheet counts (column A, from the 'Stage' header down to 'Total')."""
    zin = zipfile.ZipFile(io.BytesIO(master))
    parts = _sheet_parts(zin)
    sheet = find_month_sheet(parts, report_date)
    return _dashboard_statuses(zin, parts[sheet]) if sheet else []


def _dashboard_statuses(zin: zipfile.ZipFile, month_part: str) -> list[str]:
    mxml = zin.read(month_part)
    sis = re.findall(rb"<si>(.*?)</si>", zin.read("xl/sharedStrings.xml"), flags=re.S)
    labels, started = [], False
    for m in re.finditer(rb'<c r="A(\d+)"[^>]*t="s"[^>]*><v>(\d+)</v></c>', mxml):
        raw = b"".join(re.findall(rb"<t[^>]*>(.*?)</t>", sis[int(m.group(2))], flags=re.S)).decode("utf8")
        t = unescape(raw).strip()
        if not started:
            started = t.lower() == config.DASHBOARD_HEADER.lower()
            continue
        if t.lower() == "total":
            break
        labels.append(t)
    return labels


def normalize_statuses(rows: list[dict], canon: list[str]):
    """Rewrite each row's STATUS to the dashboard label so the dashboard counts it.

    Returns (new_rows, changes, unknown):
      changes - [(typed, dashboard_label, how, n_rows)] where the wording really changed
      unknown - [(typed, n_rows)] statuses that match nothing on the dashboard (rows are still added)
    Upper/lower-case-only differences are fixed silently.
    """
    canon_keys = {_norm_key(c): c for c in canon}
    lookup = dict(canon_keys)
    for alias, target in config.STATUS_ALIASES.items():
        if _norm_key(target) in canon_keys:
            lookup.setdefault(_norm_key(alias), canon_keys[_norm_key(target)])
    changes: Counter = Counter()
    unknown: Counter = Counter()
    out = []
    for r in rows:
        raw = r.get("STATUS")
        new = dict(r)
        if raw and canon:
            key = _norm_key(raw)
            if key in lookup:
                label = lookup[key]
                if key not in canon_keys:
                    changes[(str(raw).strip(), label, "alias")] += 1
            else:
                close = difflib.get_close_matches(key, list(canon_keys), n=1, cutoff=0.8)
                if close:
                    label = canon_keys[close[0]]
                    changes[(str(raw).strip(), label, "similar spelling")] += 1
                else:
                    label = str(raw).strip()
                    unknown[label] += 1
            new["STATUS"] = label
        out.append(new)
    return out, [(a, b, h, n) for (a, b, h), n in changes.items()], list(unknown.items())


# --------------------------------------------------------------------------- building the rows
def _inline(ref, style, text):
    s = f' s="{style}"' if style else ""
    return f'<c r="{ref}"{s} t="inlineStr"><is><t xml:space="preserve">{escape(text)}</t></is></c>'


def _num(ref, style, n):
    s = f' s="{style}"' if style else ""
    return f'<c r="{ref}"{s}><v>{n}</v></c>'


def _blank(ref, style):
    return f'<c r="{ref}" s="{style}"/>' if style else ""


def build_cells(row: dict, month: str, report_date: dt.date) -> list:
    """One (kind, value) per master column (A..K). kind: 's' text, 'd' date, 'n' number, None blank."""
    ds = to_serial(row.get("Date")) or to_serial(report_date)
    d = serial_to_date(ds)

    def val(v):
        if v is None:
            return (None, None)
        if isinstance(v, (dt.datetime, dt.date)):
            return ("d", to_serial(v))
        if isinstance(v, (int, float)) and not isinstance(v, bool):
            return ("n", int(v)) if float(v).is_integer() else ("n", v)
        return ("s", str(v))

    return [
        ("n", d.year), ("s", month), ("d", ds), ("s", week_label(d)), (None, None),     # Year, Month, Date, Week, Location
        val(row.get("Agent")), val(row.get("Task")), val(row.get("TEQ PO#")), val(row.get("TE SO#")),
        val(row.get("STATUS")), val(row.get("Comments")),
    ]


def _learn_styles(tail_rows):
    """Most common style per (column, kind) learnt from the last rows; kind 's','d','n' or 'e' (empty cell)."""
    seen: dict[tuple, Counter] = {}
    for m in tail_rows:
        for col, st, attrs, body in re.findall(
                rb'<c r="([A-Z]+)\d+"(?: s="(\d+)")?([^>]*?)(/>|>(?:<v>[^<]*</v>|<is>.*?</is>)?)', m.group(3), flags=re.S):
            style = st.decode() if st else None
            if body == b"/>":
                kind = "e"
            elif b't="s"' in attrs or b'inlineStr' in attrs or b't="str"' in attrs:
                kind = "s"
            else:
                v = re.search(rb"<v>([^<]*)</v>", body)
                try:
                    num = float(v.group(1)) if v else 0
                except ValueError:
                    num = 0
                kind = "d" if 30000 <= num <= 80000 else "n"
            seen.setdefault((col.decode(), kind), Counter())[style] += 1
    return {k: c.most_common(1)[0][0] for k, c in seen.items()}


def _style_for(styles, col, kind):
    for k in ([kind] if kind in ("s", "d", "n") else []) + ["s", "n", "d", "e"]:
        if (col, k) in styles:
            return styles[(col, k)]
    return None


@dataclass
class UpdateResult:
    data: bytes
    rows_added: int
    first_row: int
    last_row: int
    month_sheet: str
    report_date: dt.date


def append_rows(master: bytes, rows: list[dict], report_date: dt.date) -> UpdateResult:
    """Append rows to the Data sheet, move B4 on the month sheet, return the new workbook bytes."""
    if not rows:
        raise ValueError("Nothing to append.")
    if any(not r.get("Agent") for r in rows):
        raise ValueError("Some rows have no agent - choose the person for every EOD file.")
    zin = zipfile.ZipFile(io.BytesIO(master))
    parts = _sheet_parts(zin)
    if config.DATA_SHEET not in parts:
        raise ValueError(f"No '{config.DATA_SHEET}' sheet found - wrong master file?")
    data_part = parts[config.DATA_SHEET]
    xml = zin.read(data_part)

    month_sheet = find_month_sheet(parts, report_date)
    if month_sheet is None:
        raise ValueError(f"The master has no month sheet for {report_date:%B %Y}. Create it first (copy last "
                         f"month's sheet and rename it, e.g. {report_date.strftime('%b')}'{report_date:%y}), "
                         "then run again.")
    rows, _, _ = normalize_statuses(rows, _dashboard_statuses(zin, parts[month_sheet]))

    end = xml.rfind(b"</sheetData>")
    tail = xml[max(0, end - 150000):end]
    matches = list(re.finditer(rb'<row r="(\d+)"([^>]*)>(.*?)</row>', tail, flags=re.S))
    if len(matches) < 3:
        raise ValueError("Could not read the last rows of the data sheet.")
    last = matches[-1]
    last_row = int(last.group(1))
    ncols = len(config.MASTER_COLUMNS)
    row_attrs = re.sub(r'spans="[^"]*"', f'spans="1:{ncols}"', last.group(2).decode())
    styles = _learn_styles(matches[1:])

    add = []
    for n, row in enumerate(rows, start=1):
        r = last_row + n
        cells = []
        for ci, (kind, v) in enumerate(build_cells(row, month_sheet, report_date)):
            col = col_letter(ci)
            ref, st = f"{col}{r}", _style_for(styles, col, kind)
            if kind == "s" and v not in (None, ""):
                cells.append(_inline(ref, st, v))
            elif kind in ("n", "d") and v is not None:
                cells.append(_num(ref, st, v))
            else:
                cells.append(_blank(ref, _style_for(styles, col, "e")))
        add.append(f'<row r="{r}"{row_attrs}>{"".join(cells)}</row>')
    new_last = last_row + len(rows)
    new_xml = xml[:end] + "".join(add).encode("utf8") + xml[end:]
    new_xml = re.sub(rb'<dimension ref="A1:([A-Z]+)\d+"/>',
                     lambda m: b'<dimension ref="A1:' + m.group(1) + str(new_last).encode() + b'"/>', new_xml, count=1)

    mpart = parts[month_sheet]
    mxml = zin.read(mpart)
    cell = config.MONTH_SHEET_DATE_CELL.encode()
    pat = re.compile(rb'(<c r="%s"[^>]*>)<v>[\d.]+</v>(</c>)' % cell)
    if not pat.search(mxml):
        raise ValueError(f"Cell {config.MONTH_SHEET_DATE_CELL} on '{month_sheet}' is not a plain date value as expected.")
    new_m = pat.sub(lambda m: m.group(1) + b"<v>%d</v>" % to_serial(report_date) + m.group(2), mxml, count=1)

    replace = {data_part: new_xml, mpart: new_m}
    wxml = zin.read("xl/workbook.xml")
    if b"fullCalcOnLoad" not in wxml:
        if re.search(rb"<calcPr", wxml):
            wxml = re.sub(rb"<calcPr([^>]*?)/>", rb'<calcPr\1 fullCalcOnLoad="1"/>', wxml, count=1)
        else:
            wxml = wxml.replace(b"</workbook>", b'<calcPr fullCalcOnLoad="1"/></workbook>')
    replace["xl/workbook.xml"] = wxml
    for info in zin.infolist():
        if re.match(r"xl/pivotCache/pivotCacheDefinition\d+\.xml$", info.filename):
            pc = zin.read(info.filename)
            if b"refreshOnLoad" not in pc:
                replace[info.filename] = pc.replace(b"<pivotCacheDefinition ", b'<pivotCacheDefinition refreshOnLoad="1" ', 1)

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED, compresslevel=6) as zout:
        for info in zin.infolist():
            content = replace.get(info.filename)
            if content is None:
                content = zin.read(info.filename)
            zi = zipfile.ZipInfo(info.filename, date_time=info.date_time)
            zi.compress_type = zipfile.ZIP_DEFLATED
            zi.external_attr = info.external_attr
            zout.writestr(zi, content)
    return UpdateResult(buf.getvalue(), len(rows), last_row + 1, new_last, month_sheet, report_date)


def output_filename(original: str, report_date: dt.date) -> str:
    """TEquipment_-OS-_Order_Maintenance_4-Dec-2026.xlsx -> same name with the new date."""
    stamp = f"{report_date.day}-{report_date.strftime('%b')}-{report_date.year}"
    if re.search(r"\d{1,2}-[A-Za-z]{3}-\d{4}", original):
        return re.sub(r"\d{1,2}-[A-Za-z]{3}-\d{4}", stamp, original)
    return f"{original.rsplit('.', 1)[0]}_{stamp}.xlsx"
