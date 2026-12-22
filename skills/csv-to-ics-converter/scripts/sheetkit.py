"""Spreadsheet reading (CSV, TSV, XLSX) and turning rows into calendar events. Standard library only."""
import csv
import datetime as dt
import io
import os
import re
import xml.etree.ElementTree as ET
import zipfile

from icskit import UTC, CalError, decode_bytes, resolve_zone_name, get_zone, nonexistent_or_ambiguous, parse_rrule, \
    unsupported_parts, rrule_text, _WD

# --------------------------------------------------------------------------- reading tables

# XML 1.0 forbids C0 control characters other than tab, newline and carriage return.
_CONTROL_CHARS = dict.fromkeys(c for c in range(32) if c not in (9, 10, 13))


def read_csv_rows(text):
    sample = text[:20000]
    try:
        delim = csv.Sniffer().sniff(sample, delimiters=",;\t|").delimiter
    except csv.Error:
        first = sample.split("\n", 1)[0]
        counts = {d: first.count(d) for d in ",;\t"}
        delim = max(counts, key=counts.get) if max(counts.values()) else ","
    rows = list(csv.reader(io.StringIO(text), delimiter=delim))
    return rows, delim


NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
      "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
      "pr": "http://schemas.openxmlformats.org/package/2006/relationships"}


def _col_index(ref):
    letters = re.match(r"[A-Z]+", ref).group(0)
    n = 0
    for ch in letters:
        n = n * 26 + (ord(ch) - 64)
    return n - 1


class Num(str):
    """A numeric .xlsx cell kept as text; .num holds the float (dates and times are serial numbers)."""
    num = None


def read_xlsx_rows(path, sheet=None):
    try:
        z = zipfile.ZipFile(path)
    except zipfile.BadZipFile:
        raise CalError(f"{path} is not a valid .xlsx file. Old .xls files aren't supported: open it in Excel, "
                       "Numbers or Google Sheets and save as .xlsx or .csv.")
    with z:
        names = set(z.namelist())
        if "xl/workbook.xml" not in names:
            raise CalError(f"{path} is a zip but not an Excel workbook (.numbers and .ods aren't supported; "
                           "export as .xlsx or .csv).")
        shared = []
        if "xl/sharedStrings.xml" in names:
            root = ET.fromstring(z.read("xl/sharedStrings.xml"))
            for si in root.findall("m:si", NS):
                # plain text or rich-text runs; not <rPh> (Japanese reading hints, which would be glued on)
                shared.append("".join(t.text or "" for t in si.findall("m:t", NS) + si.findall("m:r/m:t", NS)))
        wb = ET.fromstring(z.read("xl/workbook.xml"))
        pr = wb.find("m:workbookPr", NS)
        date1904 = pr is not None and pr.get("date1904") in ("1", "true")
        sheets = wb.findall("m:sheets/m:sheet", NS)
        if not sheets:
            raise CalError(f"{path} has no worksheets.")
        pick = sheets[0]
        if sheet:
            for s in sheets:
                if s.get("name", "").lower() == sheet.lower():
                    pick = s
                    break
            else:
                raise CalError(f"No sheet named '{sheet}'. Sheets: " + ", ".join(s.get("name") for s in sheets))
        rid = pick.get("{%s}id" % NS["r"])
        rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        target = None
        for r in rels.findall("pr:Relationship", NS):
            if r.get("Id") == rid:
                target = r.get("Target")
        if not target:
            raise CalError(f"{path}: can't find the worksheet for '{pick.get('name')}'.")
        target = target.lstrip("/")
        if not target.startswith("xl/"):
            target = "xl/" + target
        root = ET.fromstring(z.read(target))
        rows = []
        for row in root.iter("{%s}row" % NS["m"]):
            rnum = row.get("r")
            if rnum and rnum.isdigit():
                while len(rows) < int(rnum) - 1:
                    rows.append([])
            cur = {}
            for cell in row.findall("m:c", NS):
                ref = cell.get("r")
                idx = _col_index(ref) if ref else len(cur)
                t = cell.get("t")
                v = cell.find("m:v", NS)
                if t == "s":
                    val = shared[int(v.text)] if v is not None and v.text else ""
                elif t == "inlineStr":
                    val = "".join(x.text or "" for x in cell.iter("{%s}t" % NS["m"]))
                elif t == "b":
                    val = "TRUE" if v is not None and v.text == "1" else "FALSE"
                elif t in ("str", "e", "d"):
                    val = v.text if v is not None and v.text else ""
                else:
                    raw = v.text if v is not None and v.text else ""
                    val = Num(raw)
                    try:
                        val.num = float(raw) + (1462 if date1904 else 0)
                    except ValueError:
                        val = raw
                cur[idx] = val
            if cur:
                rows.append([cur.get(i, "") for i in range(max(cur) + 1)])
            else:
                rows.append([])
        return rows, [s.get("name") for s in sheets], pick.get("name")


def read_table(path, sheet=None):
    """Return (rows, info). info has format, delimiter, sheet names."""
    with open(path, "rb") as f:
        data = f.read()
    ext = os.path.splitext(path)[1].lower()
    info = {"file": path}
    warnings = []
    if data[:2] == b"PK":
        rows, sheets, picked = read_xlsx_rows(path, sheet)
        info.update(format="xlsx", sheets=sheets, sheet=picked)
    elif ext == ".xls" or data[:8] == bytes.fromhex("d0cf11e0a1b11ae1"):
        raise CalError(f"{path}: old .xls files aren't supported. Save it as .xlsx or .csv first.")
    elif ext == ".numbers":
        raise CalError(f"{path}: Numbers files aren't supported. In Numbers, File > Export To > CSV or Excel.")
    elif b"BEGIN:VCALENDAR" in data[:4096].upper().replace(b"\x00", b""):
        raise CalError(f"{path} is already an .ics calendar. Use to_spreadsheet.py to turn it into a spreadsheet, "
                       "or check_ics.py to check it.")
    else:
        text = decode_bytes(data, warnings, os.path.basename(path))
        rows, delim = read_csv_rows(text)
        info.update(format="csv", delimiter={",": "comma", ";": "semicolon", "\t": "tab", "|": "pipe"}.get(delim, delim))
    info["warnings"] = warnings
    return rows, info


# --------------------------------------------------------------------------- columns

FIELDS = {
    "summary": ["subject", "title", "event", "event name", "event title", "summary", "name", "activity", "what",
                "meeting", "task", "class", "course", "session", "game", "opponent", "shift", "appointment",
                "event subject", "topic",
                "titel", "betreff", "termin", "veranstaltung", "título", "titulo", "asunto", "evento", "titre", "objet", "événement", "evenement", "onderwerp", "titolo", "oggetto", "assunto"],
    "start_date": ["start date", "date", "start", "event date", "from", "begin date", "starts", "day", "start day",
                   "date start", "begins", "start datetime", "start date/time", "start time (local)", "when",
                   "start date and time", "dtstart",
                "datum", "fecha", "fecha de inicio", "date de début", "data", "data inizio", "data de início", "startdatum", "anfangsdatum", "begindatum"],
    "start_time": ["start time", "time", "from time", "begin time", "time start", "starts at", "kickoff",
                   "start hour",
                "beginn", "startzeit", "uhrzeit", "zeit", "von", "hora", "hora de inicio", "heure", "heure de début", "ora", "ora inizio", "begintijd", "tijd", "hora início"],
    "end_date": ["end date", "end", "to", "finish date", "ends", "end day", "date end", "end datetime",
                 "end date/time", "finish", "end date and time", "dtend", "until date",
                "enddatum", "fecha de fin", "fecha fin", "date de fin", "data fine", "data de término", "einddatum"],
    "end_time": ["end time", "to time", "finish time", "time end", "ends at", "end hour",
                "ende", "endzeit", "bis", "hora de fin", "hora fin", "heure de fin", "ora fine", "eindtijd", "hora fim"],
    "all_day": ["all day event", "all day", "allday", "all-day", "all day?", "full day",
                "ganztägig", "ganztags", "todo el día", "toute la journée", "tutto il giorno", "hele dag", "dia inteiro"],
    "duration": ["duration", "length", "hours", "minutes", "duration (minutes)", "duration (hours)", "mins",
                 "duration mins", "duration hours"],
    "location": ["location", "place", "venue", "where", "address", "room", "field", "site", "meeting location",
                 "location name",
                "ort", "lugar", "ubicación", "ubicacion", "lieu", "luogo", "locatie", "local", "localização"],
    "description": ["description", "notes", "details", "comments", "note", "body", "info", "memo", "agenda",
                "beschreibung", "notizen", "bemerkung", "descripción", "descripcion", "notas", "remarques", "descrizione", "beschrijving", "notities", "descrição", "observações"],
    "timezone": ["time zone", "timezone", "tz", "zone", "time zone name",
                "zeitzone", "zona horaria", "fuseau horaire", "fuso orario", "tijdzone", "fuso horário"],
    "repeat": ["repeat", "repeats", "recurrence", "recurring", "rrule", "frequency", "recurrence pattern",
               "recurrence rule", "repeat rule", "repeat every", "days", "meeting days", "days of week",
               "class days", "weekdays",
                "wiederholung", "repetir", "repetición", "répétition", "ripeti", "ripetizione", "herhaling", "repetição"],
    "repeat_until": ["repeat until", "until", "end repeat", "recurrence end", "recurrence end date",
                     "repeat end", "repeat end date", "ends on"],
    "repeat_count": ["occurrences", "repeat count", "number of occurrences", "times", "count"],
    "reminder": ["reminder", "alarm", "alert", "reminder minutes", "reminder (minutes)", "notify", "notification"],
    "url": ["url", "link", "website", "meeting link", "zoom link", "web"],
    "categories": ["categories", "category", "tags", "tag", "type", "label", "labels"],
    "private": ["private", "sensitivity", "visibility"],
    "busy": ["show time as", "busy", "free/busy", "availability", "transparency"],
    "uid": ["uid", "event id", "id"],
    "calendar": ["calendar", "calendar name"],
    "status": ["status"],
}
# Columns we know and deliberately skip (Outlook export extras etc.)
IGNORED = {"reminder on/off", "reminder date", "reminder time", "meeting organizer", "required attendees",
           "optional attendees", "meeting resources", "billing information", "mileage", "priority",
           "attendees", "organizer", "resources", "created", "modified"}

FIELD_NAMES = sorted(FIELDS)


def norm_header(h):
    h = str(h or "").strip().lower().replace("_", " ")
    h = re.sub(r"\s+", " ", h)
    return h.strip(" :*#")


def detect_header_row(rows):
    """Index of the header row: the first of the first 15 rows naming 2+ known columns."""
    best, best_n = 0, -1
    for i, r in enumerate(rows[:15]):
        n = sum(1 for v in r if norm_header(v) in _LOOKUP)
        if n >= 2 and n > best_n:
            return i
        if n > best_n:
            best, best_n = i, n
    return best if best_n >= 1 else 0


_LOOKUP = {}
_RANK = {}
for _f, _names in FIELDS.items():
    for _r, _n in enumerate(_names):
        _LOOKUP.setdefault(_n, _f)
        _RANK.setdefault(_n, (_f, _r))


def _match(n):
    """(field, rank) for a normalized header, or (None, None). Lower rank = better match."""
    if n in _RANK:
        return _RANK[n]
    base = re.sub(r"\(.*?\)", "", n).strip()
    if base in _RANK:
        f, r = _RANK[base]
        return f, r + 50
    for cand, (field, r) in sorted(_RANK.items(), key=lambda x: -len(x[0])):
        if len(cand) > 3 and re.search(r"\b" + re.escape(cand) + r"\b", base):
            return field, r + 100
    return None, None


def _mostly(rows, idx, fn):
    # "OFF" and "TBD" say nothing about what a column holds
    vals = [r[idx] for r in rows if idx < len(r) and str(r[idx]).strip()
            and str(r[idx]).strip().lower().strip(".") not in NO_EVENT_WORDS | TBD_WORDS][:50]
    return bool(vals) and sum(1 for v in vals if fn(v)) >= 0.8 * len(vals)


def _share(rows, idx, fn):
    vals = [r[idx] for r in rows if idx < len(r) and str(r[idx]).strip()][:200]
    return sum(1 for v in vals if fn(v)) / len(vals) if vals else 0


def _is_time_or_range(v):
    return _is_time_only(v) or parse_time_range(v) is not None


def _is_time_only(v):
    if isinstance(v, Num) and v.num is not None:
        return 0 <= v.num < 1
    return parse_time(v) is not None


def map_columns(headers, overrides=None, data_rows=None):
    """({field: column index}, unmapped headers, headers that repeat an already-used field). overrides = {header text: field or 'skip'}.

    Each field goes to its best-named column ("Start Date" beats "Day"). With data_rows, a "Start"/"End"
    column that holds only times becomes start_time/end_time when another column has the date.
    """
    overrides = {norm_header(k): v for k, v in (overrides or {}).items()}
    norm = [norm_header(h) for h in headers]
    for k in overrides:
        if k not in norm:
            raise CalError(f"--map: no column named '{k}'. Columns: " + ", ".join(str(h) for h in headers if str(h).strip()))
    mapping, forced = {}, set()
    for i, n in enumerate(norm):
        if n in overrides:
            f = overrides[n]
            if f == "skip":
                forced.add(i)
                continue
            if f not in FIELDS:
                raise CalError(f"--map: unknown field '{f}'. Fields: {', '.join(FIELD_NAMES)}, skip")
            mapping[f] = i
            forced.add(i)
    best = {}
    for i, n in enumerate(norm):
        if not n or i in forced or n in IGNORED:
            continue
        f, r = _match(n)
        if f and f not in mapping and (f not in best or r < best[f][0]):
            best[f] = (r, i)
    for f, (r, i) in best.items():
        mapping[f] = i
    if data_rows:
        i = mapping.get("summary")
        if i is not None and i not in forced and "start_time" not in mapping and _mostly(data_rows, i, _is_time_or_range):
            # a "Shift" column holding "7a-3p" is a time, not a title: use the next-best title column
            mapping["start_time"] = i
            rest = [(r, j) for j, n in enumerate(norm) if n and j not in mapping.values() and j not in forced
                    and n not in IGNORED for f, r in [_match(n)] if f == "summary"]
            if rest:
                mapping["summary"] = min(rest)[1]
            else:
                del mapping["summary"]
        # "Date | Start | End" layout: Start/End hold times
        for date_f, time_f in (("start_date", "start_time"), ("end_date", "end_time")):
            i = mapping.get(date_f)
            if i is not None and i not in forced and time_f not in mapping and _mostly(data_rows, i, _is_time_only):
                if date_f == "start_date":
                    # find a real date column for the start
                    for j, n in enumerate(norm):
                        if j != i and j not in mapping.values() and n in ("date", "day", "event date", "when") \
                                and not _mostly(data_rows, j, _is_time_only):
                            mapping["start_time"] = i
                            mapping["start_date"] = j
                            break
                else:
                    mapping["end_time"] = i
                    del mapping["end_date"]
        if "start_date" in mapping and "start_time" not in mapping:
            for j, n in enumerate(norm):
                if j not in mapping.values() and j not in forced and n in ("start", "from", "begin", "starts") \
                        and _mostly(data_rows, j, _is_time_only):
                    mapping["start_time"] = j
        if "start_date" in mapping and "end_time" not in mapping:
            for j, n in enumerate(norm):
                if j not in mapping.values() and j not in forced and n in ("end", "to", "until", "ends", "finish") \
                        and _mostly(data_rows, j, _is_time_only):
                    mapping["end_time"] = j
        if "start_time" not in mapping:
            # a column of times or time ranges ("Shift: 10pm-6am") with an unhelpful name
            for j, n in enumerate(norm):
                if j not in mapping.values() and j not in forced and n not in IGNORED and \
                        _mostly(data_rows, j, _is_time_or_range):
                    mapping["start_time"] = j
                    break
    used = set(mapping.values()) | forced
    unmapped, duplicates = [], []
    for i, n in enumerate(norm):
        if not n or i in used or n in IGNORED:
            continue
        f, _ = _match(n)
        (duplicates if f in mapping else unmapped).append(headers[i])
    return mapping, unmapped, duplicates


# --------------------------------------------------------------------------- dates and times

MONTHS = {m: i for i, m in enumerate(["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov",
                                      "dec"], 1)}
MONTHS.update({"sept": 9, "january": 1, "february": 2, "march": 3, "april": 4, "june": 6, "july": 7,
               "august": 8, "september": 9, "october": 10, "november": 11, "december": 12})
_WEEKDAY_WORDS = r"(?:mon|tue|tues|wed|thu|thur|thurs|fri|sat|sun)[a-z]*\.?,?\s*"


BIRTHDAY_RE = re.compile(r"birth|\bdob\b|\bb-?day\b", re.I)
_NO_YEAR_RE = re.compile(r"\s*(" + _WEEKDAY_WORDS + r")?(?:([A-Za-z]{3,9})\.?\s+(\d{1,2})(?:st|nd|rd|th)?|"
                         r"(\d{1,2})(?:st|nd|rd|th)?[\s-]+([A-Za-z]{3,9})\.?|(\d{1,2})/(\d{1,2}))"
                         r"(?:,?\s+((?:at\s+)?\d{1,2}(?::\d{2}|\s*[ap]\.?m).*))?\s*", re.I)


def _no_year(v):
    """'Sat Jan 8' or '1/8' -> (weekday, month, day, text without the time, time text), or None. A slash date
    is read as month/day only to put the rows in order; the real order is settled later."""
    if isinstance(v, Num):
        return None
    m = _NO_YEAR_RE.fullmatch(str(v))
    if not m:
        return None
    if m.group(6):
        a, b = int(m.group(6)), int(m.group(7))
        mon, day = (b, a) if a > 12 else (a, b)
    else:
        mon, day = MONTHS.get((m.group(2) or m.group(5)).lower()), int(m.group(3) or m.group(4))
    if not mon or mon > 12 or not 1 <= day <= 31:
        return None
    rest = m.group(8) or ""
    text = str(v).strip()
    return m.group(1), mon, day, text[:len(text) - len(rest)].strip().rstrip(",") if rest else text, rest


def add_missing_years(rows, cols, year=None, today=None, in_order=True):
    """Write a year into dates that have none ('Jan 8', 'Sat 1/8'), in place. Returns a note, or ''.

    The year is `year`, else the one other rows in the sheet use, else the one that fits the weekdays written
    next to the dates, else the next time the first date comes round. It goes up by one after December.
    in_order=False (birthdays): the rows are not a schedule, so every date gets this year."""
    today = today or dt.date.today()
    main = cols[0]
    missing = [(r, p) for r in rows if main < len(r) for p in [_no_year(r[main])] if p]
    others = [(r, c) for r in rows for c in cols[1:] if c < len(r) and _no_year(r[c])]
    if not missing and not others:
        return ""
    cur = year if in_order else year or today.year
    if cur is None:
        last = turns = 0
        for r in rows:  # count back from the first date that has a year
            v = r[main] if main < len(r) else ""
            p = _no_year(v)
            try:
                full = None if p or not str(v).strip() else parse_date_time(v, "mdy")[0]
            except CalError:
                full = None
            mon = p[1] if p else full.month if full else last
            turns += last - mon >= 6
            last = mon
            if full:
                cur = full.year - turns
                break
    if cur is None and missing:
        def misses(y):
            n, last = 0, 0
            for _, (wd, mon, day, _, _) in missing:
                if last - mon >= 6:
                    break  # past New Year
                last = mon
                if wd:
                    try:
                        n += dt.date(y, mon, day).strftime("%a").lower() != wd[:3].lower()
                    except ValueError:
                        n += 1
            return n
        _, mon, day, _, _ = missing[0][1]
        try:
            past = dt.date(today.year, mon, day) < today - dt.timedelta(days=60)
        except ValueError:  # Feb 29
            past = False
        soon = today.year + 1 if past else today.year
        cur = min((soon, soon + 1, soon - 1), key=misses) if any(p[0] for _, p in missing) else soon
    cur = cur or today.year
    prev, used = None, set()

    def put(r, c, p, y):
        sep = "/" if "/" in p[3] else ("-" if re.search(r"\d-[A-Za-z]", p[3]) else " ")
        r[c] = f"{p[3]}{sep}{y}" + (f" {p[4]}" if p[4] else "")
        used.add(y)

    for r in rows:
        if main < len(r):
            p = _no_year(r[main])
            if p:
                if in_order and prev and prev - p[1] >= 6:
                    cur += 1
                prev = p[1]
                put(r, main, p, cur)
            else:
                m = re.search(r"\b(20\d{2})\b", str(r[main])) if not isinstance(r[main], Num) else None
                if m and year is None and in_order:
                    cur, prev = int(m.group(1)), None
        for c in cols[1:]:
            q = _no_year(r[c]) if c < len(r) else None
            if q:
                put(r, c, q, cur + 1 if prev and prev - q[1] >= 6 else cur)
    span = str(min(used)) if len(used) == 1 else f"{min(used)} to {max(used)}"
    return f"Some dates have no year; read as {span}. If that is wrong, pass --year with the first date's year."


def excel_serial(num):
    """Excel serial number -> datetime (day 60 = the fake 1900-02-29 is handled)."""
    days = int(num)
    frac = num - days
    base = dt.datetime(1899, 12, 30)
    d = base + dt.timedelta(days=days)
    secs = round(frac * 86400)
    return d + dt.timedelta(seconds=secs)


def _year(y):
    y = int(y)
    if y < 100:
        return 2000 + y if y < 70 else 1900 + y
    return y


def slash_parts(v):
    """(a, b) for an 'a/b/yyyy' style date text, else None."""
    m = re.match(r"\s*(?:" + _WEEKDAY_WORDS + r")?(\d{1,2})[/.\-](\d{1,2})[/.\-](\d{2,4})\b", v, re.I)
    if m:
        return int(m.group(1)), int(m.group(2))
    return None


def guess_date_order(values):
    """'mdy', 'dmy' or None (ambiguous / no slash dates) from a column of texts."""
    mdy = dmy = False
    seen = False
    for v in values:
        p = slash_parts(str(v))
        if not p:
            continue
        seen = True
        a, b = p
        if a > 12 and b <= 12:
            dmy = True
        elif b > 12 and a <= 12:
            mdy = True
    if mdy and not dmy:
        return "mdy"
    if dmy and not mdy:
        return "dmy"
    if mdy and dmy:
        return "mixed"
    return None if seen else "none"


TIME_RE = re.compile(r"(\d{1,2})(?::(\d{2}))?(?::(\d{2}))?(?:\.\d+)?\s*([ap])\.?\s*m?\.?\b|(\d{1,2}):(\d{2})(?::(\d{2}))?"
                     r"(?:\.\d+)?|\b(noon|midnight)\b", re.I)


def parse_time(v):
    """Text -> time or None. Accepts 9, 9am, 9:30 PM, 21:00, 0930, noon, Excel fractions."""
    if isinstance(v, Num) and v.num is not None and 0 <= v.num < 1:
        return excel_serial(v.num).time()
    s = str(v).strip().lower()
    if not s:
        return None
    if re.fullmatch(r"0?\.\d+", s):
        return excel_serial(float(s)).time()
    if s in ("noon", "12 noon"):
        return dt.time(12)
    if s == "midnight":
        return dt.time(0)
    m = re.fullmatch(r"(\d{1,2}):?(\d{2})", s)
    if m and len(s) == 4 and ":" not in s and int(m.group(1)) < 24 and int(m.group(2)) < 60:
        return dt.time(int(m.group(1)), int(m.group(2)))
    m = re.fullmatch(r"(\d{1,2})(?::(\d{2}))?(?::(\d{2}))?\s*([ap])\.?\s*m?\.?", s)
    if m:
        h = int(m.group(1)) % 12 + (12 if m.group(4) == "p" else 0)
        if int(m.group(1)) > 12:
            return None
        return dt.time(h, int(m.group(2) or 0), int(m.group(3) or 0))
    m = re.fullmatch(r"(\d{1,2})[:.h](\d{2})(?::(\d{2}))?(?:\.\d+)?(?:\s*(?:h|uhr|hrs))?", s)
    if m and int(m.group(1)) < 24 and int(m.group(2)) < 60:
        return dt.time(int(m.group(1)), int(m.group(2)), int(m.group(3) or 0))
    m = re.fullmatch(r"(\d{1,2})\s*(?:h|uhr|o'?clock)?", s)
    if m and int(m.group(1)) < 24 and s != m.group(1):
        return dt.time(int(m.group(1)))
    return None


RANGE_SPLIT = re.compile(r"\s*(?:-|–|—|to|until)\s*", re.I)


def parse_time_range(v):
    """'9:00-10:30', '9am – 11am', '1 to 3pm' -> (start time, end time) or None."""
    s = str(v).strip()
    parts = RANGE_SPLIT.split(s)
    if len(parts) != 2:
        return None
    a, b = parts
    tb = parse_time(b)
    ta = parse_time(a)
    if ta is None and tb is not None and re.fullmatch(r"\d{1,2}(?::\d{2})?", a.strip()):
        # "1-3pm": borrow the am/pm of the end
        suffix = re.search(r"([ap])\.?m?\.?$", b.strip().lower())
        ta = parse_time(a.strip() + (suffix.group(1) + "m" if suffix else ""))
        if ta is not None and suffix and ta > tb:
            ta = parse_time(a.strip() + "am")
    elif ta is not None and tb is not None and re.fullmatch(r"\d{1,2}(?::\d{2})?\s*[ap]\.?m?\.?", b.strip().lower()) \
            and re.fullmatch(r"\d{1,2}(?::\d{2})?", a.strip()) and ta.hour < 12:
        suffix = re.search(r"([ap])\.?m?\.?$", b.strip().lower())
        ta = parse_time(a.strip() + suffix.group(1) + "m")
        if ta > tb:
            ta = parse_time(a.strip() + "am")
    if ta is None or tb is None:
        return None
    return ta, tb


def parse_date_time(v, order):
    """Text or Excel number -> (date, time or None, tz text or '') or raise CalError.

    order: 'mdy' or 'dmy' for slash dates (ISO and month-name dates don't need it).
    """
    if isinstance(v, Num) and v.num is not None:
        if v.num >= 1:
            d = excel_serial(v.num)
            t = d.time() if abs(v.num - int(v.num)) > 1e-9 else None
            return d.date(), t, ""
        raise CalError(f"'{v}' is a time, not a date")
    s = str(v).strip()
    if not s:
        raise CalError("empty date")
    tzt = ""
    # ISO 8601 with T / Z / offset
    m = re.fullmatch(r"(\d{4})-(\d{1,2})-(\d{1,2})(?:[T ](\d{1,2}):(\d{2})(?::(\d{2}))?(?:\.\d+)?\s*(Z|[+-]\d{2}:?\d{2})?"
                     r"\s*([ap]\.?m\.?)?)?(?:\s+([A-Za-z_/+-]+))?", s, re.I)
    if m:
        d = _mkdate(int(m.group(1)), int(m.group(2)), int(m.group(3)), s)
        t = None
        if m.group(4):
            h = int(m.group(4))
            if m.group(8):
                h = h % 12 + (12 if m.group(8).lower().startswith("p") else 0)
            t = dt.time(h, int(m.group(5)), int(m.group(6) or 0))
        tzt = m.group(7) or m.group(9) or ""
        if tzt == "Z":
            tzt = "UTC"
        return d, t, tzt
    m = re.fullmatch(r"(\d{4})(\d{2})(\d{2})(?:T(\d{2})(\d{2})(\d{2})?(Z)?)?", s)
    if m:
        d = _mkdate(int(m.group(1)), int(m.group(2)), int(m.group(3)), s)
        t = dt.time(int(m.group(4)), int(m.group(5)), int(m.group(6) or 0)) if m.group(4) else None
        return d, t, "UTC" if m.group(7) else ""
    m = re.fullmatch(r"(\d{4})[/.](\d{1,2})[/.](\d{1,2})(.*)", s)
    if m:
        d = _mkdate(int(m.group(1)), int(m.group(2)), int(m.group(3)), s)
        return (d,) + _rest_time(m.group(4), s)
    # Excel serial typed as text
    m = re.fullmatch(r"(\d{5})(\.\d+)?", s)
    if m and 20000 < float(s) < 80000:
        x = excel_serial(float(s))
        return x.date(), (x.time() if m.group(2) and float(m.group(2)) > 0 else None), ""
    m = re.match(r"\s*(?:" + _WEEKDAY_WORDS + r")?(\d{1,2})[/.\-](\d{1,2})[/.\-](\d{2,4})(.*)$", s, re.I)
    if m:
        a, b, y = int(m.group(1)), int(m.group(2)), _year(m.group(3))
        if order == "dmy" or (a > 12 and b <= 12):
            day, mon = a, b
        elif order == "mdy" or (b > 12 and a <= 12):
            mon, day = a, b
        else:
            raise CalError(f"'{s}' could be month/day or day/month: pass --date-order mdy or dmy")
        return (_mkdate(y, mon, day, s),) + _rest_time(m.group(4), s)
    # Month-name forms: Jan 5, 2027 / 5 January 2027 / Monday, January 5 2027 / 5-Jan-27
    m = re.match(r"\s*(?:" + _WEEKDAY_WORDS + r")?([A-Za-z]{3,9})\.?\s+(\d{1,2})(?:st|nd|rd|th)?,?\s+(\d{4})(.*)$", s, re.I)
    if m and m.group(1).lower() in MONTHS:
        return (_mkdate(int(m.group(3)), MONTHS[m.group(1).lower()], int(m.group(2)), s),) + _rest_time(m.group(4), s)
    m = re.match(r"\s*(?:" + _WEEKDAY_WORDS + r")?(\d{1,2})(?:st|nd|rd|th)?[\s\-]+([A-Za-z]{3,9})\.?,?[\s\-]+(\d{2,4})(.*)$",
                 s, re.I)
    if m and m.group(2).lower() in MONTHS:
        return (_mkdate(_year(m.group(3)), MONTHS[m.group(2).lower()], int(m.group(1)), s),) + _rest_time(m.group(4), s)
    raise CalError(f"can't read '{s}' as a date")


def _mkdate(y, m, d, s):
    try:
        return dt.date(y, m, d)
    except ValueError:
        raise CalError(f"'{s}' is not a real date")


def _rest_time(rest, s):
    rest = (rest or "").strip().lstrip(",").strip()
    if rest.lower().startswith("at "):
        rest = rest[3:]
    if not rest:
        return None, ""
    # trailing zone: "9:00 AM EST", "14:00 Europe/Paris", "10:00 +02:00"
    tzt = ""
    m = re.fullmatch(r"(.*?)\s+((?:[A-Za-z]+/[A-Za-z_/+-]+)|(?:UTC|GMT)?[+-]\d{1,2}(?::?\d{2})?|[A-Z]{2,5})", rest)
    if m and parse_time(m.group(1)) is not None and m.group(2).upper() not in ("AM", "PM"):
        rest, tzt = m.group(1), m.group(2)
    t = parse_time(rest)
    if t is None:
        raise CalError(f"can't read the time in '{s}'")
    return t, tzt


# --------------------------------------------------------------------------- repeat words

ORDINALS = {"first": 1, "1st": 1, "second": 2, "2nd": 2, "third": 3, "3rd": 3, "fourth": 4, "4th": 4,
            "fifth": 5, "5th": 5, "last": -1}
DAYWORDS = {"monday": "MO", "mon": "MO", "tuesday": "TU", "tue": "TU", "tues": "TU", "wednesday": "WE",
            "wed": "WE", "thursday": "TH", "thu": "TH", "thur": "TH", "thurs": "TH", "friday": "FR", "fri": "FR",
            "saturday": "SA", "sat": "SA", "sunday": "SU", "sun": "SU",
            "m": "MO", "t": "TU", "w": "WE", "r": "TH", "f": "FR", "s": "SA", "u": "SU"}
NUMWORDS = {"one": 1, "two": 2, "three": 3, "four": 4, "five": 5, "six": 6, "other": 2}


def parse_repeat(text, start_date):
    """Spreadsheet repeat text -> RRULE dict, or None for no repeat. Raises CalError if unreadable."""
    s = str(text or "").strip()
    low = s.lower().strip(" .")
    if low in ("", "none", "no", "never", "n", "false", "0", "once", "does not repeat", "-", "n/a", "no repeat",
               "tba", "tbd", "tbc", "arranged", "arr", "online", "async", "asynchronous", "by arrangement", "?"):
        return None
    if low.startswith("rrule:") or low.startswith("freq="):
        rule = parse_rrule(s)
        bad = unsupported_parts(rule)
        if bad and not set(bad) <= {"BYHOUR", "BYMINUTE"}:
            pass  # kept as written; to_ics reports it
        return rule
    low = low.replace("-", " ").replace(",", " , ")
    low = re.sub(r"\s+", " ", low)
    simple = {"daily": ("DAILY", 1), "every day": ("DAILY", 1), "weekly": ("WEEKLY", 1),
              "every week": ("WEEKLY", 1), "biweekly": ("WEEKLY", 2), "bi weekly": ("WEEKLY", 2),
              "fortnightly": ("WEEKLY", 2), "every other week": ("WEEKLY", 2), "every two weeks": ("WEEKLY", 2),
              "monthly": ("MONTHLY", 1), "every month": ("MONTHLY", 1), "quarterly": ("MONTHLY", 3),
              "every quarter": ("MONTHLY", 3), "yearly": ("YEARLY", 1), "annually": ("YEARLY", 1),
              "annual": ("YEARLY", 1), "every year": ("YEARLY", 1), "bimonthly": ("MONTHLY", 2),
              "every other month": ("MONTHLY", 2), "semiannually": ("MONTHLY", 6), "every 6 months": ("MONTHLY", 6)}
    if low in simple:
        f, n = simple[low]
        r = {"FREQ": f}
        if n > 1:
            r["INTERVAL"] = str(n)
        return r
    if low in ("weekdays", "every weekday", "weekdays only", "mon fri", "monday friday", "monday to friday",
               "every weekday (mon fri)"):
        return {"FREQ": "WEEKLY", "BYDAY": "MO,TU,WE,TH,FR"}
    if low in ("weekends", "every weekend"):
        return {"FREQ": "WEEKLY", "BYDAY": "SA,SU"}
    # every N days/weeks/months/years
    m = re.fullmatch(r"every (\d+|one|two|three|four|five|six|other) (day|week|month|year)s?(?: on (.*))?", low)
    if m:
        n = int(m.group(1)) if m.group(1).isdigit() else NUMWORDS[m.group(1)]
        f = {"day": "DAILY", "week": "WEEKLY", "month": "MONTHLY", "year": "YEARLY"}[m.group(2)]
        r = {"FREQ": f}
        if n > 1:
            r["INTERVAL"] = str(n)
        if m.group(3):
            days = _day_list(m.group(3))
            if days:
                r["BYDAY"] = ",".join(days)
        return r
    # monthly on the 2nd tuesday / every month on the last friday / first monday of every month
    m = re.fullmatch(r"(?:monthly|every month)(?: on)?(?: the)? (first|1st|second|2nd|third|3rd|fourth|4th|fifth|5th|last) "
                     r"([a-z]+)", low) or \
        re.fullmatch(r"(?:every |each |on the |the )?(first|1st|second|2nd|third|3rd|fourth|4th|fifth|5th|last) ([a-z]+)(?: of (?:each|every|the) month)?",
                     low)
    if m and m.group(2) in DAYWORDS:
        return {"FREQ": "MONTHLY", "BYDAY": f"{ORDINALS[m.group(1)]}{DAYWORDS[m.group(2)]}"}
    m = re.fullmatch(r"(?:monthly|every month) on (?:the )?(\d{1,2})(?:st|nd|rd|th)?", low)
    if m:
        return {"FREQ": "MONTHLY", "BYMONTHDAY": m.group(1)}
    # every monday and wednesday / weekly on mon, wed / mwf / tth
    m = re.fullmatch(r"(?:every|weekly on|weekly|each|on)? ?(.*)", low)
    if m:
        days = _day_list(m.group(1)) or _day_list(s)
        if days:
            return {"FREQ": "WEEKLY", "BYDAY": ",".join(days)}
    raise CalError(f"can't read the repeat '{s}' (try daily, weekly, every 2 weeks, monthly, yearly, weekdays, "
                   "'every Monday and Wednesday', 'monthly on the 2nd Tuesday' or an RRULE like FREQ=WEEKLY;BYDAY=MO)")


_DAY2 = {"mo": "MO", "tu": "TU", "we": "WE", "th": "TH", "fr": "FR", "sa": "SA", "su": "SU"}
_DAY1 = {"m": "MO", "t": "TU", "w": "WE", "r": "TH", "f": "FR", "s": "SA", "u": "SU"}


def _compressed_days(tok):
    """'mwf', 'tr', 'tth', 'tuth', 'su', 'mtwrf' -> day codes, or None. Two-letter codes win ('su' = Sunday)."""
    out, i = [], 0
    while i < len(tok):
        two = tok[i:i + 2]
        if two in _DAY2:
            out.append(_DAY2[two])
            i += 2
        elif tok[i] in _DAY1:
            out.append(_DAY1[tok[i]])
            i += 1
        else:
            return None
    return out


def _day_list(text):
    t = re.sub(r"\band\b|&|/|-|\+|,|;|\.", " ", text.lower())
    toks = [x for x in t.split() if x]
    if not toks:
        return []
    out = []
    for tok in toks:
        word = tok[:-1] if tok.endswith("s") and tok[:-1] in DAYWORDS and len(tok) > 3 else tok
        if word in DAYWORDS and len(word) > 2:
            out.append(DAYWORDS[word])
            continue
        days = _compressed_days(word) if len(word) <= 10 else None
        if days is None:
            return []
        out += days
    seen = []
    for d in out:
        if d not in seen:
            seen.append(d)
    return sorted(seen, key=_WD.index)


def parse_reminder(text):
    """'15', '15 min', '1 hour', '2 days', '30m' -> minutes (int) or None."""
    s = str(text or "").strip().lower()
    if isinstance(text, Num) and text.num is not None and text.num >= 0:
        return int(round(text.num))
    if s in ("", "none", "no", "false", "0 none", "off"):
        return None
    m = re.fullmatch(r"(\d+(?:\.\d+)?)\s*(m|min|mins|minute|minutes|h|hr|hrs|hour|hours|d|day|days|w|week|weeks)?"
                     r"(?:\s*before)?", s)
    if not m:
        raise CalError(f"can't read the reminder '{text}' (use minutes like 15, or '1 hour', '1 day')")
    n = float(m.group(1))
    u = (m.group(2) or "m")[0]
    return int(round(n * {"m": 1, "h": 60, "d": 1440, "w": 10080}[u]))


def parse_duration_text(text, header=""):
    """'90', '1.5', '1:30', '1h 30m', '2 hours' -> timedelta. Bare numbers use the header's unit."""
    if isinstance(text, Num) and text.num is not None:
        n = text.num
        if n < 1 and "min" not in header and "hour" not in header:
            return dt.timedelta(days=n)  # Excel time-formatted duration
        return dt.timedelta(hours=n) if "hour" in header or header in ("hours", "hrs") else dt.timedelta(minutes=n)
    s = str(text or "").strip().lower()
    if not s:
        return None
    m = re.fullmatch(r"(\d{1,3}):(\d{2})", s)
    if m:
        return dt.timedelta(hours=int(m.group(1)), minutes=int(m.group(2)))
    total = dt.timedelta()
    found = False
    for num, unit in re.findall(r"(\d+(?:\.\d+)?)\s*(d|days?|h|hrs?|hours?|m|mins?|minutes?)\b", s):
        found = True
        n = float(num)
        total += {"d": dt.timedelta(days=n), "h": dt.timedelta(hours=n), "m": dt.timedelta(minutes=n)}[unit[0]]
    if found:
        return total
    m = re.fullmatch(r"\d+(?:\.\d+)?", s)
    if m:
        n = float(s)
        if "hour" in header or header in ("hours", "hrs"):
            return dt.timedelta(hours=n)
        if "min" in header:
            return dt.timedelta(minutes=n)
        return dt.timedelta(hours=n) if n <= 12 and "." in s else dt.timedelta(minutes=n)
    raise CalError(f"can't read the duration '{text}'")


TRUE = {"true", "yes", "y", "1", "x", "all day", "all-day", "allday", "✓", "✔"}
FALSE = {"false", "no", "n", "0", ""}


def truthy(v):
    return str(v).strip().lower() in TRUE


# --------------------------------------------------------------------------- rows -> events

class Event:
    def __init__(self, row):
        self.row = row  # 1-based spreadsheet row number
        self.summary = ""
        self.start = None  # date (all-day) or datetime (aware or naive floating)
        self.end = None
        self.all_day = False
        self.location = ""
        self.description = ""
        self.rrule = None
        self.reminder = None
        self.url = ""
        self.categories = ""
        self.private = False
        self.free = False
        self.uid = ""
        self.calendar = ""
        self.status = ""
        self.notes = []  # per-row changes worth reporting


def rows_to_events(rows, header_idx, mapping, opts, warnings):
    """Build Event objects. opts: tz (tzinfo or None), floating (bool), order, duration (timedelta),
    all_day_default (bool), reminder (int or None), extra_cols ([(idx, header)])."""
    headers = rows[header_idx]
    col = lambda f: mapping.get(f)
    events, skipped, ignored = [], [], []
    tz_default = opts.get("tz")
    floating = opts.get("floating")
    order = opts.get("order")
    default_dur = opts.get("duration") or dt.timedelta(hours=1)
    dur_header = norm_header(headers[col("duration")]) if col("duration") is not None else ""
    zone_notes = set()
    birthdays = bool(BIRTHDAY_RE.search(norm_header(headers[col("start_date")])))
    no_title = ""
    if "summary" not in mapping and col("start_time") is not None and _match(norm_header(headers[col("start_time")]))[0] == "summary":
        no_title = str(headers[col("start_time")]).strip()  # a "Shift" column that held the times

    def cell(r, f):
        i = col(f)
        if i is None or i >= len(r):
            return ""
        return r[i]

    for ri in range(header_idx + 1, len(rows)):
        r = rows[ri]
        rownum = ri + 1
        if not any(str(x).strip() for x in r):
            continue
        ev = Event(rownum)
        try:
            ev.summary = str(cell(r, "summary")).strip()
            if opts.get("title"):
                ev.summary = fill_title(opts["title"], headers, r) or ev.summary
            sd_raw = cell(r, "start_date")
            if not str(sd_raw).strip():
                ignored.append((rownum, " ".join(str(x).strip() for x in r if str(x).strip())[:60], "no date"))
                continue
            if str(cell(r, "start_time")).strip().lower() in NO_EVENT_WORDS or \
                    str(cell(r, "summary")).strip().lower() in NO_EVENT_WORDS:
                ignored.append((rownum, " ".join(str(x).strip() for x in r if str(x).strip())[:60], "marked as no event"))
                continue
            sd, st, tzt = parse_date_time(sd_raw, order)
            wd_note = weekday_mismatch(sd_raw, sd)
            if wd_note:
                ev.notes.append(wd_note)
                warnings.append(f"Row {rownum}: {wd_note}")
            st_raw = cell(r, "start_time")
            range_end = None
            tbd = str(st_raw).strip().lower().strip(".") in TBD_WORDS
            if tbd:
                st_raw = ""
                ev.notes.append("time TBD: made an all-day placeholder")
                ev.summary = (ev.summary or "(no title)") + " (time TBD)"
            if str(st_raw).strip():
                t = parse_time(st_raw)
                if t is None:
                    rng = parse_time_range(st_raw)
                    if rng:
                        t, range_end = rng
                if t is None:
                    # whole date-time in the time column?
                    try:
                        _, t, tzt2 = parse_date_time(st_raw, order)
                        tzt = tzt or tzt2
                    except CalError:
                        t = None
                    if t is None:
                        raise CalError(f"can't read the start time '{st_raw}'")
                st = t
            ed = et = None
            if range_end is not None:
                et = range_end
            ed_raw, et_raw = cell(r, "end_date"), cell(r, "end_time")
            etz = ""
            if str(ed_raw).strip():
                try:
                    ed, et2, etz = parse_date_time(ed_raw, order)
                    if et2 is not None:
                        et = et2
                except CalError:
                    t = parse_time(ed_raw)  # an "End" column that holds only a time
                    if t is None:
                        raise
                    ed, et = None, t
            if str(et_raw).strip():
                t = parse_time(et_raw)
                if t is None:
                    try:
                        _, t, _ = parse_date_time(et_raw, order)
                    except CalError:
                        t = None
                    if t is None:
                        raise CalError(f"can't read the end time '{et_raw}'")
                et = t
            rep = cell(r, "repeat")
            rrule = parse_repeat(rep, sd) if str(rep).strip() else {"FREQ": "YEARLY"} if birthdays else None
            if rrule is not None and ed is not None and ed > sd and not str(cell(r, "repeat_until")).strip() \
                    and "UNTIL" not in rrule and "COUNT" not in rrule:
                span = (ed - sd).days + 1
                step = {"DAILY": 1, "WEEKLY": 7, "MONTHLY": 28, "YEARLY": 365}.get(rrule["FREQ"], 1) * \
                    int(rrule.get("INTERVAL", "1") or 1)
                if rrule.get("BYDAY") and rrule["FREQ"] == "WEEKLY" and "," in rrule["BYDAY"]:
                    step = 1
                if st is not None or span > step:
                    rrule["UNTIL"] = "__END_DATE__"
                    until_from_end = ed
                    ed = None
                    ev.notes.append(f"End Date {until_from_end} read as the last day of the repeat "
                                    "(an event can't run longer than its repeat)")
            ad_raw = cell(r, "all_day")
            all_day = truthy(ad_raw) if str(ad_raw).strip() else (st is None and et is None)
            if not str(ad_raw).strip() and all_day and not tbd and col("start_time") is not None \
                    and not str(cell(r, "start_time")).strip() and not opts.get("all_day_default"):
                ev.notes.append("no time: made an all-day event")
            if opts.get("all_day_default") and st is None:
                all_day = True
            if str(ad_raw).strip() and not truthy(ad_raw) and st is None:
                raise CalError("All Day is off but there is no start time")
            # time zone for this row
            tz = tz_default
            ztxt = str(cell(r, "timezone")).strip() or tzt
            if ztxt:
                iana, fixed, note = resolve_zone_name(ztxt)
                tz = get_zone(iana) if iana else fixed
                if tz is None:
                    raise CalError(f"unknown time zone '{ztxt}'")
                if note:
                    zone_notes.add(note)
            ev.all_day = all_day
            if all_day:
                ev.start = sd
                last = ed or sd
                if ed and ed > sd and et == dt.time(0) and str(et_raw).strip():
                    # Outlook exports all-day events ending at 12:00 AM on the day after
                    last = ed - dt.timedelta(days=1)
                if last < sd:
                    raise CalError(f"end date {last} is before start date {sd}")
                ev.end = last + dt.timedelta(days=1)  # iCalendar all-day ends are exclusive
                if (last - sd).days >= 14 and rrule is None:
                    ev.notes.append(f"one all-day event spanning {(last - sd).days + 1} days")
            else:
                if st is None:
                    raise CalError("has an end time but no start time")
                if tz is None and not floating:
                    raise CalError("NEEDS_TZ")
                start = dt.datetime.combine(sd, st)
                by_duration = None
                if et is not None:
                    end = dt.datetime.combine(ed or sd, et)
                    if end <= start and ed is None:
                        end += dt.timedelta(days=1)
                        ev.notes.append("ends after midnight: end moved to the next day")
                    elif end < start:
                        raise CalError(f"ends ({end}) before it starts ({start})")
                elif ed is not None and ed > sd:
                    end = dt.datetime.combine(ed, st)
                else:
                    d_raw = cell(r, "duration")
                    dur = parse_duration_text(d_raw, dur_header) if str(d_raw).strip() else None
                    if dur is None:
                        dur = default_dur
                        ev.notes.append("no end time: used default length")
                    end = start + dur
                    by_duration = dur
                if tz is not None:
                    for label, v in (("start", start), ("end", end)):
                        k = nonexistent_or_ambiguous(v, tz)
                        if k == "gap":
                            ev.notes.append(f"{label} {v:%H:%M} doesn't exist on {v:%Y-%m-%d} (clocks jump forward); "
                                            "calendars will show it one hour later")
                        elif k == "fold":
                            ev.notes.append(f"{label} {v:%H:%M} happens twice on {v:%Y-%m-%d} (clocks go back); "
                                            "the first one is used")
                    odd = nonexistent_or_ambiguous(start, tz) or nonexistent_or_ambiguous(end, tz)
                    start, end = start.replace(tzinfo=tz), end.replace(tzinfo=tz)
                    if by_duration is not None and odd:
                        # keep the real length across a clock change: write the end as a UTC instant
                        end = start.astimezone(UTC) + by_duration
                ev.start, ev.end = start, end
            ev.location = str(cell(r, "location")).strip()
            ev.description = str(cell(r, "description")).strip()
            ev.rrule = rrule
            if ev.rrule is not None and ev.rrule.get("UNTIL") == "__END_DATE__":
                ev.rrule["UNTIL"] = until_text(until_from_end, ev.start, all_day)
            elif ev.rrule is not None:
                until_raw, count_raw = cell(r, "repeat_until"), cell(r, "repeat_count")
                if str(until_raw).strip() and "UNTIL" not in ev.rrule and "COUNT" not in ev.rrule:
                    ud, _, _ = parse_date_time(until_raw, order)
                    if ud < sd:
                        raise CalError(f"repeat until {ud} is before the start {sd}")
                    ev.rrule["UNTIL"] = until_text(ud, ev.start, all_day)
                elif str(count_raw).strip() and "UNTIL" not in ev.rrule and "COUNT" not in ev.rrule:
                    c = str(count_raw).strip()
                    c = c[:-2] if c.endswith(".0") else c
                    if not c.isdigit() or int(c) < 1:
                        raise CalError(f"repeat count '{count_raw}' is not a whole number")
                    ev.rrule["COUNT"] = c
                elif "UNTIL" in ev.rrule:
                    ev.rrule["UNTIL"] = fix_until(ev.rrule["UNTIL"], ev.start, all_day)
            if ev.rrule is not None and not unsupported_parts(ev.rrule):
                _align_start(ev)
            rem = cell(r, "reminder")
            ev.reminder = parse_reminder(rem) if str(rem).strip() else opts.get("reminder")
            ev.url = str(cell(r, "url")).strip()
            ev.categories = str(cell(r, "categories")).strip()
            pv = str(cell(r, "private")).strip().lower()
            ev.private = pv in TRUE or pv in ("private", "confidential")
            bv = str(cell(r, "busy")).strip().lower()
            ev.free = bv in ("free", "available", "transparent", "no", "false", "0")
            ev.uid = str(cell(r, "uid")).strip()
            ev.calendar = str(cell(r, "calendar")).strip()
            st_val = str(cell(r, "status")).strip().lower()
            ev.status = {"tentative": "TENTATIVE", "cancelled": "CANCELLED", "canceled": "CANCELLED",
                         "confirmed": "CONFIRMED"}.get(st_val, "")
            extras = []
            for idx, h in opts.get("extra_cols", []):
                if idx < len(r) and str(r[idx]).strip():
                    extras.append(f"{h}: {str(r[idx]).strip()}")
            if extras:
                ev.description = (ev.description + "\n\n" if ev.description else "") + "\n".join(extras)
            if birthdays and ev.summary and not opts.get("title") and not BIRTHDAY_RE.search(ev.summary):
                ev.summary += "'s birthday"
            if not ev.summary and no_title:
                ev.summary = no_title
            if not ev.summary:
                ev.summary = "(no title)"
                ev.notes.append("no title")
            events.append(ev)
        except CalError as e:
            skipped.append((rownum, ev.summary or "(no title)", str(e)))
    for n in sorted(zone_notes):
        warnings.append(n)
    return events, skipped, ignored


NO_EVENT_WORDS = {"bye", "bye week", "off", "no game", "no games", "no class", "no school", "holiday - no class"}
TBD_WORDS = {"tbd", "tba", "tbc", "?", "??", "to be determined", "to be announced", "to be confirmed", "time tbd"}
WEEKDAY_RE = re.compile(r"^\s*(mon|tue|wed|thu|fri|sat|sun)[a-z]*\.?\b", re.I)


def weekday_mismatch(raw, d):
    """'Sat 3/14/27' when 2027-03-14 is a Sunday -> a note (a typo or the wrong date order)."""
    if isinstance(raw, Num):
        return ""
    m = WEEKDAY_RE.match(str(raw))
    if not m:
        return ""
    said = ["mon", "tue", "wed", "thu", "fri", "sat", "sun"].index(m.group(1).lower())
    if said != d.weekday():
        return (f"'{str(raw).strip()}' says {m.group(0).strip()} but {d.isoformat()} is a {d:%A}: check the date "
                "(or the date order)")
    return ""


def fill_title(template, headers, row):
    """'{Away} at {Home}' -> 'Hawks at Lions' from this row's cells."""
    names = {norm_header(h): i for i, h in enumerate(headers)}

    filled = []

    def sub(m):
        i = names.get(norm_header(m.group(1)))
        v = str(row[i]).strip() if i is not None and i < len(row) else ""
        filled.append(v)
        return v
    out = re.sub(r"\{([^{}]+)\}", sub, template)
    if not any(filled):
        return ""
    return re.sub(r"\s+", " ", out).strip(" -–@")


def check_title_template(template, headers):
    names = {norm_header(h) for h in headers}
    missing = [x for x in re.findall(r"\{([^{}]+)\}", template) if norm_header(x) not in names]
    if missing:
        raise CalError("--title names columns that don't exist: " + ", ".join(missing) + ". Columns: " +
                       ", ".join(str(h) for h in headers if str(h).strip()))
    if not re.findall(r"\{([^{}]+)\}", template):
        raise CalError("--title needs column names in braces, like --title \"{Away} at {Home}\"")


def _align_start(ev):
    """Move the start to the first day the repeat rule allows ("MWF" starting on a Sunday -> Monday).

    Calendars always show the start date as an event, so an unaligned start adds a stray extra event.
    """
    from icskit import expand_naive, parse_naive
    s = ev.start if isinstance(ev.start, dt.datetime) else dt.datetime.combine(ev.start, dt.time(0))
    naive = s.replace(tzinfo=None)
    rule = dict(ev.rrule)
    rule.pop("COUNT", None)
    rule.pop("UNTIL", None)
    first = expand_naive(naive, rule, window_end=naive + dt.timedelta(days=800), limit=1, include_start=False)
    if not first or first[0] == naive:
        return
    shift = first[0] - naive
    if "UNTIL" in ev.rrule:
        u = parse_naive(ev.rrule["UNTIL"])
        if ev.rrule["UNTIL"].endswith("Z") and isinstance(ev.start, dt.datetime) and ev.start.tzinfo:
            from icskit import UTC
            u = u.replace(tzinfo=UTC).astimezone(ev.start.tzinfo).replace(tzinfo=None)
        if first[0] > (u if "T" in ev.rrule["UNTIL"] else u.replace(hour=23, minute=59)):
            return
    old = ev.start
    if isinstance(ev.start, dt.datetime):
        tz = ev.start.tzinfo
        ev.start = (naive + shift).replace(tzinfo=tz)
        ev.end = (ev.end.replace(tzinfo=None) + shift).replace(tzinfo=tz)
    else:
        ev.start = ev.start + dt.timedelta(days=shift.days)
        ev.end = ev.end + dt.timedelta(days=shift.days)
    od = old if not isinstance(old, dt.datetime) else old.date()
    nd = ev.start if not isinstance(ev.start, dt.datetime) else ev.start.date()
    ev.notes.append(f"start moved from {od:%a %Y-%m-%d} to {nd:%a %Y-%m-%d}, the first day the repeat falls on")


def until_text(ud, start, all_day):
    """UNTIL for a 'repeat until <date>' cell: inclusive of that whole day, typed like DTSTART (RFC 5545)."""
    if all_day:
        return ud.strftime("%Y%m%d")
    end_of_day = dt.datetime.combine(ud, dt.time(23, 59, 59))
    if start.tzinfo is None:
        return end_of_day.strftime("%Y%m%dT%H%M%S")
    from icskit import UTC
    return end_of_day.replace(tzinfo=start.tzinfo).astimezone(UTC).strftime("%Y%m%dT%H%M%SZ")


def fix_until(u, start, all_day):
    """Make a user-written UNTIL match DTSTART's type (date / UTC / floating); Google and Outlook require it."""
    from icskit import parse_naive, UTC
    n = parse_naive(u)
    if all_day:
        return n.strftime("%Y%m%d")
    if "T" not in u:
        n = n.replace(hour=23, minute=59, second=59)
    if start.tzinfo is None:
        return n.strftime("%Y%m%dT%H%M%S")
    if u.endswith("Z"):
        return u
    return n.replace(tzinfo=start.tzinfo).astimezone(UTC).strftime("%Y%m%dT%H%M%SZ")


def parse_map(items):
    m = {}
    for it in items or []:
        if "=" not in it:
            raise CalError(f"--map needs \"Column name=field\", got '{it}'")
        k, v = it.rsplit("=", 1)
        m[k.strip()] = v.strip().lower()
    return m


# --------------------------------------------------------------------------- one-call loading

def load_sheet(path, sheet=None, overrides=None, header_row=None, date_order="auto", year=None):
    """Read a spreadsheet and work out its layout. Returns a dict used by info.py and to_ics.py."""
    rows, info = read_table(path, sheet)
    if not any(any(str(c).strip() for c in r) for r in rows):
        raise CalError(f"{path} is empty.")
    if header_row:
        hi = int(header_row) - 1
        if not 0 <= hi < len(rows):
            raise CalError(f"--header-row {header_row} is outside the file ({len(rows)} rows).")
    else:
        hi = detect_header_row(rows)
    headers = rows[hi]
    data = rows[hi + 1:]
    mapping, unmapped, duplicates = map_columns(headers, overrides, data)
    if "start_date" not in mapping:
        for i, h in enumerate(headers):
            if BIRTHDAY_RE.search(norm_header(h)) and i not in mapping.values():
                mapping["start_date"] = i
                unmapped = [u for u in unmapped if u != h]
                break
    if "start_date" not in mapping:
        raise CalError("No date column found. Columns: " + ", ".join(str(h) for h in headers if str(h).strip()) +
                       ". Name the date column with --map \"Column name=start_date\".")
    birthdays = bool(BIRTHDAY_RE.search(norm_header(headers[mapping["start_date"]])))
    note = add_missing_years(data, [mapping[f] for f in ("start_date", "end_date", "repeat_until") if f in mapping],
                             year, in_order=not birthdays)
    if note:
        info["warnings"].append(note)
    if birthdays and "repeat" not in mapping:
        info["warnings"].append(f"'{str(headers[mapping['start_date']]).strip()}' holds birthdays: each one becomes an "
                                "all-day event that repeats every year.")
    vals = []
    for f in ("start_date", "end_date", "repeat_until"):
        i = mapping.get(f)
        if i is not None:
            vals += [r[i] for r in data if i < len(r) and not isinstance(r[i], Num)]
    guess = guess_date_order(vals)
    order = date_order if date_order in ("mdy", "dmy") else None
    order_note = ""
    if order is None:
        if guess in ("mdy", "dmy"):
            order = guess
            order_note = f"Slash dates read as {'month/day/year' if guess == 'mdy' else 'day/month/year'} " \
                         "(some dates only fit that order)."
        elif guess == "mixed":
            raise CalError("The date column mixes month/day and day/month dates (some have a first number over 12, "
                           "others a second number over 12). Fix the sheet, or pass --date-order mdy or dmy and "
                           "check the skipped rows.")
        elif guess is None:
            order = None  # ambiguous; parse_date_time raises per row; to_ics turns that into one clear error
    title_hints = []
    si = mapping.get("summary")
    if si is not None and _share(data, si, lambda v: re.fullmatch(r"\s*[#-]?\d*(\.0)?\s*", str(v)) is not None) >= 0.6:
        title_hints.append(f"The title column '{str(headers[si]).strip()}' holds only numbers. Pick another with "
                           "--map \"Column=summary\" or build titles with --title \"{Column} {Other column}\".")
    if si is not None:
        for h in duplicates:
            f, _ = _match(norm_header(h))
            if f == "summary":
                title_hints.append(f"'{str(h).strip()}' also looks like a title. To use both: --title "
                                   f"\"{{{str(h).strip()}}} {{{str(headers[si]).strip()}}}\".")
    norm = [norm_header(h) for h in headers]
    for a, b in (("away", "home"), ("visitor", "home"), ("away team", "home team"), ("team 1", "team 2")):
        if a in norm and b in norm:
            ha, hb = headers[norm.index(a)], headers[norm.index(b)]
            title_hints.append(f"Home and away columns found: build titles with --title \"{{{str(ha).strip()}}} at "
                               f"{{{str(hb).strip()}}}\" (or \"{{{str(hb).strip()}}} vs {{{str(ha).strip()}}}\").")
            break
    info.update(header_row=hi + 1, headers=headers, mapping=mapping, unmapped=unmapped, duplicates=duplicates,
                title_hints=title_hints,
                date_order=order,
                date_order_guess=guess, date_order_note=order_note)
    return rows, hi, info


# --------------------------------------------------------------------------- writing

def write_csv(path, headers, rows, bom=True):
    with open(path, "w", encoding="utf-8-sig" if bom else "utf-8", newline="") as f:
        w = csv.writer(f)
        w.writerow(headers)
        for r in rows:
            w.writerow(["" if v is None else _csv_text(v) for v in r])


def _csv_text(v):
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, dt.datetime):
        return v.strftime("%Y-%m-%d %H:%M")
    if isinstance(v, dt.date):
        return v.isoformat()
    if isinstance(v, dt.time):
        return v.strftime("%H:%M")
    if isinstance(v, float):
        return f"{v:g}"
    s = str(v)
    # keep spreadsheet apps from running text that starts like a formula
    return "'" + s if s[:1] in ("=", "+", "@") or (s[:1] == "-" and not re.fullmatch(r"-\d+(\.\d+)?", s)) else s


def _xml(s):
    s = str(s).translate(_CONTROL_CHARS)
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;")


def _col_letter(i):
    s = ""
    i += 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def _serial(v):
    base = dt.datetime(1899, 12, 30)
    if isinstance(v, dt.datetime):
        d = v.replace(tzinfo=None) - base
        return d.days + d.seconds / 86400
    if isinstance(v, dt.date):
        return (v - base.date()).days
    return (v.hour * 3600 + v.minute * 60 + v.second) / 86400


def write_xlsx(path, headers, rows, sheet_name="Events", widths=None):
    """Minimal .xlsx: bold frozen header, filter, real date/time cells (sortable in Excel)."""
    styles = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
              '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
              '<numFmts count="3"><numFmt numFmtId="164" formatCode="yyyy-mm-dd"/>'
              '<numFmt numFmtId="165" formatCode="h:mm AM/PM"/><numFmt numFmtId="166" formatCode="yyyy-mm-dd h:mm AM/PM"/></numFmts>'
              '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts>'
              '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>'
              '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
              '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
              '<cellXfs count="6"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
              '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>'
              '<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
              '<xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
              '<xf numFmtId="166" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
              '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment wrapText="0"/></xf>'
              '</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
              '</styleSheet>')
    out = []
    for ri, r in enumerate([headers] + list(rows), 1):
        cells = []
        for ci, v in enumerate(r):
            ref = f"{_col_letter(ci)}{ri}"
            if v is None or v == "":
                continue
            if ri == 1:
                cells.append(f'<c r="{ref}" t="inlineStr" s="1"><is><t>{_xml(v)}</t></is></c>')
            elif isinstance(v, bool):
                cells.append(f'<c r="{ref}" t="b"><v>{int(v)}</v></c>')
            elif isinstance(v, (int, float)):
                cells.append(f'<c r="{ref}"><v>{v}</v></c>')
            elif isinstance(v, dt.datetime):
                cells.append(f'<c r="{ref}" s="4"><v>{_serial(v)}</v></c>')
            elif isinstance(v, dt.date):
                cells.append(f'<c r="{ref}" s="2"><v>{_serial(v)}</v></c>')
            elif isinstance(v, dt.time):
                cells.append(f'<c r="{ref}" s="3"><v>{_serial(v)}</v></c>')
            else:
                s = str(v)[:32767]
                cells.append(f'<c r="{ref}" t="inlineStr"><is><t xml:space="preserve">{_xml(s)}</t></is></c>')
        out.append(f'<row r="{ri}">' + "".join(cells) + "</row>")
    ncol = max(1, len(headers))
    widths = widths or [14] * ncol
    cols = "".join(f'<col min="{i + 1}" max="{i + 1}" width="{w}" customWidth="1"/>' for i, w in enumerate(widths))
    last = f"{_col_letter(ncol - 1)}{len(rows) + 1}"
    sheet = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
             '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
             '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" '
             'state="frozen"/></sheetView></sheetViews>'
             f'<cols>{cols}</cols><sheetData>{"".join(out)}</sheetData>'
             f'<autoFilter ref="A1:{last}"/></worksheet>')
    name = _xml(re.sub(r"[\[\]:*?/\\]", "", sheet_name)[:31] or "Events")
    workbook = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
                'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
                f'<sheets><sheet name="{name}" sheetId="1" r:id="rId1"/></sheets>'
                f'<definedNames><definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">'
                f"'{name}'!$A$1:${_col_letter(ncol - 1)}${len(rows) + 1}</definedName></definedNames></workbook>")
    ct = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
          '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
          '<Default Extension="xml" ContentType="application/xml"/>'
          '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
          '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
          '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
          '</Types>')
    rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
            '</Relationships>')
    wrels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
             '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
             '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
             '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
             '</Relationships>')
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", ct)
        z.writestr("_rels/.rels", rels)
        z.writestr("xl/workbook.xml", workbook)
        z.writestr("xl/_rels/workbook.xml.rels", wrels)
        z.writestr("xl/styles.xml", styles)
        z.writestr("xl/worksheets/sheet1.xml", sheet)
