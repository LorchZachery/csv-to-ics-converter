"""iCalendar (.ics) reading, writing, time zones and repeat rules. Python 3.9+ standard library only.

Shared by the csv-to-ics-converter scripts. Nothing here touches the network.
"""
import datetime as dt
import hashlib
import json
import os
import re
import sys

try:
    import zoneinfo
except ImportError:  # Python < 3.9
    zoneinfo = None

VERSION = "1.0.0"
PRODID = f"-//Lorch Labs LLC//csv-to-ics-converter {VERSION}//EN"
UTC = dt.timezone.utc


class CalError(Exception):
    """Bad input or arguments; the message is shown to the user."""


# --------------------------------------------------------------------------- time zones

# Windows (Outlook/Exchange) zone names -> IANA. Outlook writes these as TZID.
WINDOWS_ZONES = {
    "dateline standard time": "Etc/GMT+12", "hawaiian standard time": "Pacific/Honolulu",
    "alaskan standard time": "America/Anchorage", "pacific standard time": "America/Los_Angeles",
    "pacific standard time (mexico)": "America/Tijuana", "us mountain standard time": "America/Phoenix",
    "mountain standard time": "America/Denver", "mountain standard time (mexico)": "America/Mazatlan",
    "central standard time": "America/Chicago", "central standard time (mexico)": "America/Mexico_City",
    "canada central standard time": "America/Regina", "central america standard time": "America/Guatemala",
    "eastern standard time": "America/New_York", "us eastern standard time": "America/Indiana/Indianapolis",
    "eastern standard time (mexico)": "America/Cancun", "sa pacific standard time": "America/Bogota",
    "atlantic standard time": "America/Halifax", "newfoundland standard time": "America/St_Johns",
    "venezuela standard time": "America/Caracas", "sa western standard time": "America/La_Paz",
    "pacific sa standard time": "America/Santiago", "e. south america standard time": "America/Sao_Paulo",
    "argentina standard time": "America/Buenos_Aires", "sa eastern standard time": "America/Cayenne",
    "utc": "UTC", "coordinated universal time": "UTC", "gmt standard time": "Europe/London",
    "greenwich standard time": "Atlantic/Reykjavik", "w. europe standard time": "Europe/Berlin",
    "central europe standard time": "Europe/Budapest", "romance standard time": "Europe/Paris",
    "central european standard time": "Europe/Warsaw", "w. central africa standard time": "Africa/Lagos",
    "gtb standard time": "Europe/Bucharest", "e. europe standard time": "Europe/Chisinau",
    "egypt standard time": "Africa/Cairo", "fle standard time": "Europe/Kiev",
    "israel standard time": "Asia/Jerusalem", "south africa standard time": "Africa/Johannesburg",
    "turkey standard time": "Europe/Istanbul", "arabic standard time": "Asia/Baghdad",
    "arab standard time": "Asia/Riyadh", "russian standard time": "Europe/Moscow",
    "e. africa standard time": "Africa/Nairobi", "iran standard time": "Asia/Tehran",
    "arabian standard time": "Asia/Dubai", "afghanistan standard time": "Asia/Kabul",
    "pakistan standard time": "Asia/Karachi", "india standard time": "Asia/Kolkata",
    "nepal standard time": "Asia/Kathmandu", "bangladesh standard time": "Asia/Dhaka",
    "myanmar standard time": "Asia/Yangon", "se asia standard time": "Asia/Bangkok",
    "china standard time": "Asia/Shanghai", "singapore standard time": "Asia/Singapore",
    "taipei standard time": "Asia/Taipei", "w. australia standard time": "Australia/Perth",
    "tokyo standard time": "Asia/Tokyo", "korea standard time": "Asia/Seoul",
    "cen. australia standard time": "Australia/Adelaide", "aus central standard time": "Australia/Darwin",
    "e. australia standard time": "Australia/Brisbane", "aus eastern standard time": "Australia/Sydney",
    "tasmania standard time": "Australia/Hobart", "west pacific standard time": "Pacific/Port_Moresby",
    "new zealand standard time": "Pacific/Auckland", "fiji standard time": "Pacific/Fiji",
    "tonga standard time": "Pacific/Tongatapu", "samoa standard time": "Pacific/Apia",
    "azores standard time": "Atlantic/Azores", "morocco standard time": "Africa/Casablanca",
}

# Abbreviations people type in a spreadsheet. Ambiguous ones (IST, CST in Asia) are left out on purpose.
ABBREVIATIONS = {
    "et": "America/New_York", "est": "America/New_York", "edt": "America/New_York", "eastern": "America/New_York",
    "ct": "America/Chicago", "cst": "America/Chicago", "cdt": "America/Chicago", "central": "America/Chicago",
    "mt": "America/Denver", "mst": "America/Denver", "mdt": "America/Denver", "mountain": "America/Denver",
    "pt": "America/Los_Angeles", "pst": "America/Los_Angeles", "pdt": "America/Los_Angeles",
    "pacific": "America/Los_Angeles", "akst": "America/Anchorage", "akdt": "America/Anchorage",
    "hst": "Pacific/Honolulu", "ast": "America/Halifax", "adt": "America/Halifax",
    "gmt": "Europe/London", "bst": "Europe/London", "uk": "Europe/London", "wet": "Europe/Lisbon",
    "cet": "Europe/Paris", "cest": "Europe/Paris", "eet": "Europe/Athens", "eest": "Europe/Athens",
    "jst": "Asia/Tokyo", "kst": "Asia/Seoul", "aest": "Australia/Sydney", "aedt": "Australia/Sydney",
    "acst": "Australia/Adelaide", "awst": "Australia/Perth", "nzst": "Pacific/Auckland", "nzdt": "Pacific/Auckland",
    "utc": "UTC", "z": "UTC", "zulu": "UTC",
}


def get_zone(name):
    """IANA ZoneInfo for a name, or None when unknown."""
    if not name or zoneinfo is None:
        return None
    try:
        return zoneinfo.ZoneInfo(name)
    except (zoneinfo.ZoneInfoNotFoundError, ValueError, OSError):
        return None


def zone_db_missing():
    return zoneinfo is None or get_zone("America/New_York") is None


def resolve_zone_name(text):
    """User/Outlook zone text -> (iana_name or None, fixed tzinfo or None, note).

    Accepts IANA names (any case), Windows names, common abbreviations and UTC offsets like +02:00 or UTC-5.
    """
    raw = (text or "").strip().strip('"')
    if not raw:
        return None, None, ""
    low = raw.lower()
    if low in ABBREVIATIONS and low not in ("utc", "z", "zulu") and "/" not in raw:
        # tzdata also has legacy fixed zones named EST, MST, HST: people mean the local time there
        iana = ABBREVIATIONS[low]
        return iana, None, f"'{raw}' read as {iana} (daylight saving time follows that zone's rules)"
    if get_zone(raw):
        return raw, None, ""
    # Case-insensitive IANA lookup
    if zoneinfo is not None:
        for z in _all_zones():
            if z.lower() == low:
                return z, None, ""
    if low in WINDOWS_ZONES:
        return WINDOWS_ZONES[low], None, f"Windows zone '{raw}' read as {WINDOWS_ZONES[low]}"
    # "(UTC-05:00) Eastern Time (US & Canada)" style display names
    m = re.match(r"\(utc([+-]\d{1,2}):?(\d{2})?\)\s*(.*)", low)
    if m:
        rest = m.group(3)
        for key, iana in (("eastern", "America/New_York"), ("central time", "America/Chicago"),
                          ("mountain", "America/Denver"), ("pacific", "America/Los_Angeles"),
                          ("arizona", "America/Phoenix"), ("alaska", "America/Anchorage"),
                          ("hawaii", "Pacific/Honolulu"), ("london", "Europe/London"),
                          ("amsterdam", "Europe/Berlin"), ("brussels", "Europe/Paris"),
                          ("sydney", "Australia/Sydney"), ("tokyo", "Asia/Tokyo")):
            if key in rest:
                return iana, None, f"'{raw}' read as {iana}"
    if low in ABBREVIATIONS:
        iana = ABBREVIATIONS[low]
        note = ""
        if low not in ("utc", "z", "zulu"):
            note = f"'{raw}' read as {iana} (daylight saving time follows that zone's rules)"
        return iana, None, note
    m = re.fullmatch(r"(?:utc|gmt)?\s*([+-])(\d{1,2})(?::?(\d{2}))?", low)
    if m:
        sign = 1 if m.group(1) == "+" else -1
        off = dt.timedelta(hours=int(m.group(2)), minutes=int(m.group(3) or 0)) * sign
        return None, dt.timezone(off), f"fixed offset {raw}: times will not shift for daylight saving time"
    return None, None, ""


_ZONES = None


def _all_zones():
    global _ZONES
    if _ZONES is None:
        try:
            _ZONES = sorted(zoneinfo.available_timezones())
        except Exception:
            _ZONES = []
    return _ZONES


def zone_label(tz):
    """Stable text name for a tzinfo."""
    if tz is None:
        return ""
    key = getattr(tz, "key", None) or getattr(tz, "tzid", None)
    if key:
        return key
    if tz is UTC or tz == UTC:
        return "UTC"
    off = tz.utcoffset(None)
    if off is not None:
        total = int(off.total_seconds() // 60)
        sign = "+" if total >= 0 else "-"
        total = abs(total)
        return f"UTC{sign}{total // 60:02d}:{total % 60:02d}"
    return str(tz)


def nonexistent_or_ambiguous(naive, tz):
    """'gap' if the wall time is skipped by a DST jump, 'fold' if it happens twice, else ''."""
    if tz is None or not hasattr(tz, "utcoffset"):
        return ""
    a = naive.replace(tzinfo=tz, fold=0)
    b = naive.replace(tzinfo=tz, fold=1)
    if a.utcoffset() == b.utcoffset():
        return ""
    # In a gap, round-tripping through UTC changes the wall time.
    back = a.astimezone(UTC).astimezone(tz).replace(tzinfo=None)
    return "gap" if back != naive else "fold"


# --------------------------------------------------------------------------- VTIMEZONE reading

class VTimezone(dt.tzinfo):
    """tzinfo built from a VTIMEZONE block (used when the TZID is not an IANA or Windows name)."""

    def __init__(self, tzid, comp):
        self.tzid = tzid
        self.rules = []  # (kind, dtstart naive, offset_from, offset_to, name, rrule dict or None, rdates)
        for sub in comp.children:
            if sub.name not in ("STANDARD", "DAYLIGHT"):
                continue
            start = sub.first("DTSTART")
            ofrom = sub.first("TZOFFSETFROM")
            oto = sub.first("TZOFFSETTO")
            if not (start and oto):
                continue
            try:
                s = parse_naive(start.value)
                f = parse_offset(ofrom.value if ofrom else oto.value)
                t = parse_offset(oto.value)
            except CalError:
                continue
            rr = parse_rrule(sub.first("RRULE").value) if sub.first("RRULE") else None
            rd = []
            for p in sub.all("RDATE"):
                for v in p.value.split(","):
                    try:
                        rd.append(parse_naive(v))
                    except CalError:
                        pass
            nm = sub.first("TZNAME").value if sub.first("TZNAME") else sub.name
            self.rules.append((sub.name, s, f, t, nm, rr, rd))
        self._cache = {}
        if not self.rules:
            raise CalError(f"VTIMEZONE {tzid} has no usable STANDARD/DAYLIGHT parts")

    def _transitions(self, year):
        """Sorted (utc_instant_naive, offset_to, name) for onsets in year-1..year+1."""
        if year in self._cache:
            return self._cache[year]
        out = []
        lo = dt.datetime(year - 1, 1, 1)
        hi = dt.datetime(year + 2, 1, 1)
        for kind, s, f, t, nm, rr, rd in self.rules:
            onsets = [s] + rd
            if rr:
                onsets += [o for o in expand_naive(s, rr, window_end=hi, limit=400) if o >= lo]
            for o in onsets:
                if lo <= o < hi or o == s:
                    out.append((o - f, t, nm))
        out.sort(key=lambda x: x[0])
        self._cache[year] = out
        return out

    def _offset_utc(self, utc_naive):
        tr = self._transitions(utc_naive.year)
        cur = None
        for inst, off, nm in tr:
            if inst <= utc_naive:
                cur = (off, nm)
        if cur is None:
            # before first onset: use the earliest rule's offset_from
            first = min(self.rules, key=lambda r: r[1])
            return first[2], first[4]
        return cur

    def utcoffset(self, d):
        if d is None:
            return self.rules[0][3]
        naive = d.replace(tzinfo=None)
        # try each candidate offset; pick the one consistent with the transition table
        cands = sorted({r[3] for r in self.rules} | {r[2] for r in self.rules})
        good = [off for off in cands if self._offset_utc(naive - off)[0] == off]
        if not good:
            return self._offset_utc(naive - self.rules[0][3])[0]
        good.sort(reverse=True)  # fold=0 -> earlier instant -> larger offset
        return good[0] if getattr(d, "fold", 0) == 0 or len(good) == 1 else good[-1]

    def dst(self, d):
        return dt.timedelta(0)

    def tzname(self, d):
        if d is None:
            return self.tzid
        return self._offset_utc(d.replace(tzinfo=None) - self.utcoffset(d))[1]

    def fromutc(self, d):
        naive = d.replace(tzinfo=None)
        off = self._offset_utc(naive)[0]
        return (naive + off).replace(tzinfo=self)

    def __repr__(self):
        return f"VTimezone({self.tzid!r})"


# --------------------------------------------------------------------------- VTIMEZONE writing

def _offset_text(td):
    total = int(td.total_seconds())
    sign = "+" if total >= 0 else "-"
    total = abs(total)
    h, rem = divmod(total, 3600)
    m, s = divmod(rem, 60)
    return f"{sign}{h:02d}{m:02d}" + (f"{s:02d}" if s else "")


def _zone_transitions(tz, year):
    """(local wall-clock onset naive, offset_from, offset_to, is_dst, name) for one year."""
    out = []
    t = dt.datetime(year, 1, 1, tzinfo=UTC)
    end = dt.datetime(year + 1, 1, 1, tzinfo=UTC)
    prev = t.astimezone(tz).utcoffset()
    step = dt.timedelta(days=1)
    while t < end:
        n = t + step
        off = n.astimezone(tz).utcoffset()
        if off != prev:
            lo, hi = t, n
            while hi - lo > dt.timedelta(minutes=1):
                mid = lo + (hi - lo) / 2
                if mid.astimezone(tz).utcoffset() == prev:
                    lo = mid
                else:
                    hi = mid
            hi = hi.replace(second=0, microsecond=0)
            if hi.astimezone(tz).utcoffset() == prev:
                hi += dt.timedelta(minutes=1)
            local = (hi + prev).replace(tzinfo=None)
            after = hi.astimezone(tz)
            out.append((local, prev, off, bool(after.dst()), after.tzname()))
            prev = off
        t = n
    return out


_WD = ["MO", "TU", "WE", "TH", "FR", "SA", "SU"]


def _yearly_rule(local):
    import calendar
    days = calendar.monthrange(local.year, local.month)[1]
    nth = -1 if local.day + 7 > days else (local.day - 1) // 7 + 1
    return (local.month, nth, local.weekday(), local.time())


def _nth_weekday(year, month, nth, wd, tod):
    hits = [d for d in range(1, _days_in_month(year, month) + 1) if dt.date(year, month, d).weekday() == wd]
    return dt.datetime.combine(dt.date(year, month, hits[nth - 1] if nth > 0 else hits[nth]), tod)


def vtimezone_lines(tz, years):
    """VTIMEZONE lines for an IANA zone covering the given years (Outlook needs these)."""
    key = getattr(tz, "key", None)
    if not key or not years:
        return []
    years = sorted(set(years))
    per_year = {y: _zone_transitions(tz, y) for y in range(years[0], years[-1] + 1)}
    lines = ["BEGIN:VTIMEZONE", f"TZID:{key}", f"X-LIC-LOCATION:{key}"]
    all_tr = [t for y in sorted(per_year) for t in per_year[y]]
    if not all_tr:
        probe = dt.datetime(years[0], 1, 1, 12, tzinfo=UTC).astimezone(tz)
        off = probe.utcoffset()
        lines += ["BEGIN:STANDARD", "DTSTART:19700101T000000", f"TZOFFSETFROM:{_offset_text(off)}",
                  f"TZOFFSETTO:{_offset_text(off)}", f"TZNAME:{probe.tzname()}", "END:STANDARD", "END:VTIMEZONE"]
        return lines
    rules = {}
    for local, ofrom, oto, isdst, name in all_tr:
        rules.setdefault(isdst, set()).add((_yearly_rule(local), ofrom, oto, name))
    regular = all(len(v) == 1 for v in rules.values()) and all(len(per_year[y]) == len(per_year[years[0]]) for y in per_year)
    if regular:
        for isdst in sorted(rules, reverse=True):
            (month, nth, wd, tod), ofrom, oto, name = next(iter(rules[isdst]))
            first = _nth_weekday(1970, month, nth, wd, tod)
            kind = "DAYLIGHT" if isdst else "STANDARD"
            lines += [f"BEGIN:{kind}", f"DTSTART:{first:%Y%m%dT%H%M%S}", f"TZOFFSETFROM:{_offset_text(ofrom)}",
                      f"TZOFFSETTO:{_offset_text(oto)}", f"TZNAME:{name}",
                      f"RRULE:FREQ=YEARLY;BYMONTH={month};BYDAY={nth}{_WD[wd]}", f"END:{kind}"]
    else:
        for local, ofrom, oto, isdst, name in all_tr:
            kind = "DAYLIGHT" if isdst else "STANDARD"
            lines += [f"BEGIN:{kind}", f"DTSTART:{local:%Y%m%dT%H%M%S}", f"TZOFFSETFROM:{_offset_text(ofrom)}",
                      f"TZOFFSETTO:{_offset_text(oto)}", f"TZNAME:{name}", f"END:{kind}"]
    lines.append("END:VTIMEZONE")
    return lines


# --------------------------------------------------------------------------- content lines

class Prop:
    __slots__ = ("name", "params", "value", "line")

    def __init__(self, name, params=None, value="", line=0):
        self.name = name.upper()
        self.params = params or {}
        self.value = value
        self.line = line

    def param(self, key, default=""):
        return self.params.get(key.upper(), default)

    def __repr__(self):
        return f"Prop({self.name}, {self.params}, {self.value!r})"


class Component:
    def __init__(self, name, line=0):
        self.name = name.upper()
        self.props = []
        self.children = []
        self.line = line

    def first(self, name):
        name = name.upper()
        for p in self.props:
            if p.name == name:
                return p
        return None

    def all(self, name):
        name = name.upper()
        return [p for p in self.props if p.name == name]

    def value(self, name, default=""):
        p = self.first(name)
        return p.value if p else default

    def set(self, name, value, params=None):
        p = self.first(name)
        if p:
            p.value = value
            if params is not None:
                p.params = params
        else:
            self.props.append(Prop(name, params or {}, value))

    def remove(self, name):
        name = name.upper()
        self.props = [p for p in self.props if p.name != name]

    def walk(self, name=None):
        for c in self.children:
            if name is None or c.name == name:
                yield c
            yield from c.walk(name)


def decode_bytes(data, warnings, label="file"):
    if data.startswith(b"\xef\xbb\xbf"):
        return data[3:].decode("utf-8", "replace")
    if data.startswith(b"\xff\xfe") or data.startswith(b"\xfe\xff"):
        return data.decode("utf-16", "replace")
    if data[:200].count(b"\x00") > 20:
        return data.decode("utf-16-le" if data[1:2] == b"\x00" else "utf-16-be", "replace")
    try:
        return data.decode("utf-8")
    except UnicodeDecodeError:
        warnings.append(f"{label} is not UTF-8; read it as Windows-1252. Check accented letters in the output.")
        return data.decode("cp1252", "replace")


def unfold(text):
    """Logical lines with their first physical line number. Accepts CRLF, LF and CR."""
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    out = []
    for i, raw in enumerate(text.split("\n"), 1):
        if raw[:1] in (" ", "\t") and out:
            out[-1][1] += raw[1:]
        elif raw.strip() == "":
            continue
        else:
            out.append([i, raw])
    return [(n, s) for n, s in out]


def parse_line(s, n=0):
    """NAME;P1=V;P2="a,b":VALUE -> Prop. Colons inside quoted params are handled."""
    i, q = 0, False
    while i < len(s):
        ch = s[i]
        if ch == '"':
            q = not q
        elif ch == ":" and not q:
            break
        i += 1
    if i >= len(s):
        raise CalError(f"line {n}: no ':' in '{s[:60]}'")
    head, value = s[:i], s[i + 1:]
    parts, cur, q = [], "", False
    for ch in head:
        if ch == '"':
            q = not q
            cur += ch
        elif ch == ";" and not q:
            parts.append(cur)
            cur = ""
        else:
            cur += ch
    parts.append(cur)
    name = parts[0].strip()
    if not re.fullmatch(r"[A-Za-z0-9-]+", name):
        raise CalError(f"line {n}: bad property name '{name[:40]}'")
    params = {}
    for p in parts[1:]:
        if "=" in p:
            k, v = p.split("=", 1)
            params[k.strip().upper()] = v.strip().strip('"')
        elif p.strip():
            params[p.strip().upper()] = ""  # vCalendar 1.0 style bare param
    return Prop(name, params, value, n)


TEXT_PROPS = {"DESCRIPTION", "SUMMARY", "LOCATION", "COMMENT", "X-ALT-DESC"}


def parse_ics(text, problems=None):
    """Parse calendar text. Returns a list of top-level VCALENDAR components.

    `problems` collects (line, message) for lines that could not be read; parsing continues past them.
    """
    problems = problems if problems is not None else []
    roots, stack = [], []
    for n, s in unfold(text):
        try:
            p = parse_line(s, n)
        except CalError as e:
            last = stack[-1].props[-1] if stack and stack[-1].props else None
            if last is not None and last.name in TEXT_PROPS and ":" not in s[:40].split(" ")[0]:
                # a line break the producer didn't escape: the text belongs to the property above
                last.value += "\\n" + escape(s)
                problems.append((n, f"line {n}: text with no property name was joined to the {last.name} above "
                                    "(an unescaped line break) [joined]"))
                continue
            problems.append((n, str(e)))
            continue
        if p.name == "BEGIN":
            c = Component(p.value.strip(), n)
            if stack:
                stack[-1].children.append(c)
            else:
                roots.append(c)
            stack.append(c)
        elif p.name == "END":
            name = p.value.strip().upper()
            if stack and stack[-1].name == name:
                stack.pop()
            elif any(c.name == name for c in stack):
                while stack and stack[-1].name != name:
                    problems.append((n, f"BEGIN:{stack[-1].name} was never closed"))
                    stack.pop()
                stack.pop()
            else:
                problems.append((n, f"END:{name} without a matching BEGIN"))
        elif stack:
            stack[-1].props.append(p)
        else:
            problems.append((n, f"{p.name} outside BEGIN:VCALENDAR"))
    for c in stack:
        problems.append((c.line, f"BEGIN:{c.name} was never closed (file cut off?)"))
    return roots


def unescape(v):
    out, i = [], 0
    while i < len(v):
        ch = v[i]
        if ch == "\\" and i + 1 < len(v):
            nx = v[i + 1]
            out.append("\n" if nx in "nN" else nx)
            i += 2
        else:
            out.append(ch)
            i += 1
    return "".join(out)


def escape(v):
    return (str(v).replace("\\", "\\\\").replace(";", "\\;").replace(",", "\\,")
            .replace("\r\n", "\\n").replace("\n", "\\n").replace("\r", "\\n"))


def fold(line):
    """Fold to 75 octets per line without splitting a UTF-8 character."""
    b = line.encode("utf-8")
    if len(b) <= 75:
        return line
    parts, cur, size, limit = [], "", 0, 75
    for ch in line:
        n = len(ch.encode("utf-8"))
        if size + n > limit:
            parts.append(cur)
            cur, size, limit = "", 0, 74
        cur += ch
        size += n
    parts.append(cur)
    return "\r\n ".join(parts)


def _param_text(k, v):
    if v == "":
        return k
    if re.search(r'[:;,]', v) and not v.startswith('"'):
        v = f'"{v}"'
    return f"{k}={v}"


def prop_line(p):
    head = p.name + "".join(";" + _param_text(k, v) for k, v in p.params.items())
    return fold(f"{head}:{p.value}")


def component_lines(c):
    out = [f"BEGIN:{c.name}"]
    out += [prop_line(p) for p in c.props]
    for ch in c.children:
        out += component_lines(ch)
    out.append(f"END:{c.name}")
    return out


def serialize(cal):
    return "\r\n".join(component_lines(cal)) + "\r\n"


# --------------------------------------------------------------------------- values

def parse_offset(v):
    m = re.fullmatch(r"([+-])(\d{2})(\d{2})(\d{2})?", v.strip())
    if not m:
        raise CalError(f"bad UTC offset '{v}'")
    td = dt.timedelta(hours=int(m.group(2)), minutes=int(m.group(3)), seconds=int(m.group(4) or 0))
    return td if m.group(1) == "+" else -td


def parse_naive(v):
    v = v.strip()
    m = re.fullmatch(r"(\d{4})(\d{2})(\d{2})(?:T(\d{2})(\d{2})(\d{2})?)?Z?", v)
    if not m:
        raise CalError(f"bad date-time '{v}'")
    y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
    try:
        if m.group(4) is None:
            return dt.datetime(y, mo, d)
        return dt.datetime(y, mo, d, int(m.group(4)), int(m.group(5)), int(m.group(6) or 0) % 60)
    except ValueError:
        raise CalError(f"impossible date '{v}'")


def parse_duration(v):
    m = re.fullmatch(r"([+-])?P(?:(\d+)W)?(?:(\d+)D)?(?:T(?:(\d+)H)?(?:(\d+)M)?(?:(\d+)S)?)?", v.strip().upper())
    if not m or v.strip().upper() in ("P", "PT", "+P", "-P"):
        raise CalError(f"bad duration '{v}'")
    td = dt.timedelta(weeks=int(m.group(2) or 0), days=int(m.group(3) or 0), hours=int(m.group(4) or 0),
                      minutes=int(m.group(5) or 0), seconds=int(m.group(6) or 0))
    return -td if m.group(1) == "-" else td


def format_duration(td):
    neg = td < dt.timedelta(0)
    td = abs(td)
    days, secs = td.days, td.seconds
    out = "-P" if neg else "P"
    if days and not secs and days % 7 == 0:
        return out + f"{days // 7}W"
    if days:
        out += f"{days}D"
    if secs:
        h, r = divmod(secs, 3600)
        m, s = divmod(r, 60)
        out += "T" + (f"{h}H" if h else "") + (f"{m}M" if m else "") + (f"{s}S" if s else "")
    if out in ("P", "-P"):
        out += "T0M"
    return out


class Resolver:
    """Turns DTSTART/DTEND properties into date / aware datetime / floating datetime."""

    def __init__(self, cal, warnings):
        self.cal = cal
        self.warnings = warnings
        self.vtz = {}
        self.zones = {}
        self.unknown = set()
        self.default = None
        for c in cal.children:
            if c.name == "VTIMEZONE":
                tzid = c.value("TZID").strip('"')
                if tzid:
                    self.vtz[tzid] = c
        xwr = cal.value("X-WR-TIMEZONE")
        if xwr:
            self.default = self.zone(xwr)

    def zone(self, tzid):
        tzid = tzid.strip().strip('"')
        if tzid in self.zones:
            return self.zones[tzid]
        # Some producers prefix TZIDs with a path: /mozilla.org/20050126_1/America/New_York
        name = tzid
        m = re.search(r"([A-Za-z]+/[A-Za-z_+-]+(?:/[A-Za-z_+-]+)?)$", tzid)
        tz = get_zone(tzid)
        if tz is None:
            iana, fixed, _ = resolve_zone_name(tzid)
            tz = get_zone(iana) if iana else fixed
        if tz is None and m:
            tz = get_zone(m.group(1))
        if tz is None and tzid in self.vtz:
            try:
                tz = VTimezone(tzid, self.vtz[tzid])
            except CalError as e:
                self.warnings.append(str(e))
        if tz is None:
            if name not in self.unknown:
                self.unknown.add(name)
                self.warnings.append(f"Unknown time zone '{name}' with no usable VTIMEZONE: its times are kept as "
                                     "floating (same clock time in every zone).")
        self.zones[tzid] = tz
        return tz

    def value(self, p):
        """Return (value, kind) where kind is 'date', 'utc', 'zoned' or 'floating'."""
        v = p.value.strip()
        if p.param("VALUE").upper() == "DATE" or re.fullmatch(r"\d{8}", v):
            return parse_naive(v).date(), "date"
        naive = parse_naive(v)
        if v.endswith("Z"):
            return naive.replace(tzinfo=UTC), "utc"
        tzid = p.param("TZID")
        if tzid:
            tz = self.zone(tzid)
            if tz is not None:
                return naive.replace(tzinfo=tz), "zoned"
        return naive, "floating"


# --------------------------------------------------------------------------- repeat rules

def parse_rrule(text):
    text = text.strip()
    if text.upper().startswith("RRULE:"):
        text = text[6:]
    rule = {}
    for part in text.split(";"):
        if not part.strip():
            continue
        if "=" not in part:
            raise CalError(f"bad RRULE part '{part}'")
        k, v = part.split("=", 1)
        rule[k.strip().upper()] = v.strip().upper()
    if "FREQ" not in rule:
        raise CalError(f"RRULE without FREQ: '{text}'")
    return rule


def rrule_text(rule):
    order = ["FREQ", "INTERVAL", "COUNT", "UNTIL", "BYMONTH", "BYMONTHDAY", "BYDAY", "BYSETPOS", "WKST"]
    keys = [k for k in order if k in rule] + [k for k in rule if k not in order]
    return ";".join(f"{k}={rule[k]}" for k in keys)


SUPPORTED = {"FREQ", "INTERVAL", "COUNT", "UNTIL", "BYMONTH", "BYMONTHDAY", "BYDAY", "BYSETPOS", "WKST"}


def unsupported_parts(rule):
    bad = [k for k in rule if k not in SUPPORTED]
    if rule.get("FREQ") not in ("DAILY", "WEEKLY", "MONTHLY", "YEARLY"):
        bad.append("FREQ=" + rule.get("FREQ", ""))
    return bad


def _byday(rule):
    out = []
    for tok in filter(None, rule.get("BYDAY", "").split(",")):
        m = re.fullmatch(r"([+-]?\d{1,2})?(MO|TU|WE|TH|FR|SA|SU)", tok)
        if not m:
            raise CalError(f"bad BYDAY '{tok}'")
        out.append((int(m.group(1)) if m.group(1) else None, _WD.index(m.group(2))))
    return out


def _ints(rule, key):
    return [int(x) for x in rule.get(key, "").split(",") if x.strip()]


def _days_in_month(y, m):
    import calendar
    return calendar.monthrange(y, m)[1]


def _month_candidates(y, m, bymd, byday, default_day):
    n = _days_in_month(y, m)
    days = None
    if bymd:
        days = set()
        for d in bymd:
            d = d if d > 0 else n + d + 1
            if 1 <= d <= n:
                days.add(d)
    if byday:
        wd_days = set()
        for nth, wd in byday:
            hits = [d for d in range(1, n + 1) if dt.date(y, m, d).weekday() == wd]
            if nth is None:
                wd_days.update(hits)
            elif -len(hits) <= nth <= len(hits) and nth != 0:
                wd_days.add(hits[nth - 1] if nth > 0 else hits[nth])
        days = wd_days if days is None else days & wd_days
    if days is None:
        days = {default_day} if default_day <= n else set()
    return sorted(dt.date(y, m, d) for d in days)


def _setpos(cands, setpos):
    if not setpos:
        return cands
    out = []
    for p in setpos:
        if 0 < p <= len(cands):
            out.append(cands[p - 1])
        elif 0 < -p <= len(cands):
            out.append(cands[p])
    return sorted(set(out))


def expand_naive(start, rule, until=None, window_end=None, limit=5000, include_start=True, window_start=None):
    """Occurrence start wall-times (naive datetimes) of an RRULE, in order, dtstart first.

    `until` is a naive wall-time bound (inclusive). Stops at COUNT, until, window_end or limit.
    Occurrences before `window_start` count toward COUNT but are not listed, so the limit applies inside the window.
    """
    freq = rule["FREQ"]
    interval = max(1, int(rule.get("INTERVAL", "1") or 1))
    count = int(rule["COUNT"]) if rule.get("COUNT") else None
    bymonth = _ints(rule, "BYMONTH")
    bymd = _ints(rule, "BYMONTHDAY")
    byday = _byday(rule)
    setpos = _ints(rule, "BYSETPOS")
    wkst = _WD.index(rule.get("WKST", "MO")) if rule.get("WKST", "MO") in _WD else 0
    tod = start.time()
    out = []
    produced = 0

    def emit(d):
        nonlocal produced
        o = dt.datetime.combine(d, tod)
        if o < start:
            return True
        if until is not None and o > until:
            return False
        if window_end is not None and o > window_end:
            return False
        if count is not None and produced >= count:
            return False
        produced += 1
        if window_start is not None and o < window_start:
            return True
        out.append(o)
        return len(out) < limit

    sd = start.date()
    if freq == "DAILY":
        d = sd
        guard = 0
        while guard < 200000:
            guard += 1
            ok = True
            if bymonth and d.month not in bymonth:
                ok = False
            if ok and bymd:
                n = _days_in_month(d.year, d.month)
                if not any((x if x > 0 else n + x + 1) == d.day for x in bymd):
                    ok = False
            if ok and byday and d.weekday() not in [w for _, w in byday]:
                ok = False
            if ok and not emit(d):
                break
            d += dt.timedelta(days=interval)
            if d.year > 9000:
                break
    elif freq == "WEEKLY":
        days = sorted({w for _, w in byday}) if byday else [sd.weekday()]
        week0 = sd - dt.timedelta(days=(sd.weekday() - wkst) % 7)
        k = 0
        stop = False
        while not stop and k < 100000:
            ws = week0 + dt.timedelta(weeks=k * interval)
            cands = sorted(ws + dt.timedelta(days=(w - wkst) % 7) for w in days)
            cands = [c for c in cands if not bymonth or c.month in bymonth]
            for c in _setpos(cands, setpos):
                if not emit(c):
                    stop = True
                    break
            k += 1
            if ws.year > 9000:
                break
    elif freq == "MONTHLY":
        y, m = sd.year, sd.month
        stop = False
        guard = 0
        while not stop and guard < 20000:
            guard += 1
            if not bymonth or m in bymonth:
                cands = _month_candidates(y, m, bymd, byday, sd.day)
                for c in _setpos(cands, setpos):
                    if not emit(c):
                        stop = True
                        break
            m += interval
            while m > 12:
                m -= 12
                y += 1
            if y > 9000:
                break
    elif freq == "YEARLY":
        y = sd.year
        stop = False
        while not stop and y < 9000:
            months = bymonth or ([sd.month] if (bymd or not byday) else list(range(1, 13)))
            cands = []
            if byday and not bymonth and not bymd and any(n is not None for n, _ in byday):
                # e.g. BYDAY=20MO within the year
                alld = [dt.date(y, 1, 1) + dt.timedelta(days=i) for i in range(366 if _days_in_month(y, 2) == 29 else 365)]
                for nth, wd in byday:
                    hits = [d for d in alld if d.weekday() == wd]
                    if nth is None:
                        cands += hits
                    elif -len(hits) <= nth <= len(hits) and nth:
                        cands.append(hits[nth - 1] if nth > 0 else hits[nth])
                cands = sorted(set(cands))
            else:
                default_day = sd.day
                for mo in months:
                    cands += _month_candidates(y, mo, bymd, byday, default_day)
            for c in _setpos(sorted(cands), setpos):
                if not emit(c):
                    stop = True
                    break
            y += interval
    if include_start and (window_start is None or start >= window_start) and (not out or out[0] != start):
        # RFC 5545: DTSTART is always the first instance
        if until is None or start <= until:
            out.insert(0, start)
            if count is not None and len(out) > count:
                out.pop()
    return out


# --------------------------------------------------------------------------- events

def text_value(comp, name):
    p = comp.first(name)
    return unescape(p.value) if p else ""


def event_times(ev, res, problems):
    """(start, end, all_day) for a VEVENT. Fills end from DURATION or the RFC defaults."""
    sp = ev.first("DTSTART")
    if sp is None:
        raise CalError("event has no DTSTART")
    start, kind = res.value(sp)
    if kind == "floating" and not sp.param("TZID") and res.default is not None:
        start = start.replace(tzinfo=res.default)
    all_day = kind == "date"
    ep = ev.first("DTEND")
    end = None
    if ep is not None:
        try:
            end, ekind = res.value(ep)
            if ekind == "floating" and not ep.param("TZID") and res.default is not None:
                end = end.replace(tzinfo=res.default)
            if all_day and ekind != "date":
                problems.append("DTSTART is a date but DTEND has a time")
                end = end.date() if isinstance(end, dt.datetime) else end
            if not all_day and ekind == "date":
                problems.append("DTSTART has a time but DTEND is a date")
                end = dt.datetime.combine(end, dt.time(0), tzinfo=start.tzinfo)
        except CalError as e:
            problems.append(str(e))
            end = None
    elif ev.first("DURATION") is not None:
        try:
            end = start + parse_duration(ev.value("DURATION"))
        except CalError as e:
            problems.append(str(e))
    if end is None:
        end = start + dt.timedelta(days=1) if all_day else start
    return start, end, all_day


def occurrences(start, rule, exdates=(), rdates=(), window_start=None, window_end=None, limit=5000):
    """Occurrence starts for an event (date, aware or floating datetimes), EXDATE removed, RDATE added."""
    all_day = not isinstance(start, dt.datetime)
    tz = None if all_day else start.tzinfo
    s_naive = dt.datetime.combine(start, dt.time(0)) if all_day else start.replace(tzinfo=None)
    until = None
    if rule.get("UNTIL"):
        u = parse_naive(rule["UNTIL"])
        if rule["UNTIL"].endswith("Z") and tz is not None:
            u = u.replace(tzinfo=UTC).astimezone(tz).replace(tzinfo=None)
        elif "T" not in rule["UNTIL"]:
            u = u.replace(hour=23, minute=59, second=59)  # a date UNTIL includes that whole day
        until = u
    wend = None
    if window_end is not None:
        we = window_end
        if isinstance(we, dt.datetime) and we.tzinfo and tz is not None:
            we = we.astimezone(tz)
        wend = we.replace(tzinfo=None) if isinstance(we, dt.datetime) else dt.datetime.combine(we, dt.time(23, 59, 59))
    wstart = None
    if window_start is not None:
        ws = window_start
        if isinstance(ws, dt.datetime) and ws.tzinfo and tz is not None:
            ws = ws.astimezone(tz)
        ws = ws.replace(tzinfo=None) if isinstance(ws, dt.datetime) else dt.datetime.combine(ws, dt.time(0))
        wstart = ws - dt.timedelta(days=1)  # slack for floating vs zoned comparisons; filtered exactly below
    naive = expand_naive(s_naive, rule, until=until, window_end=wend, limit=limit, window_start=wstart)
    out = [n.date() if all_day else n.replace(tzinfo=tz) for n in naive]
    out = _merge_dates(out, exdates, rdates, all_day, tz)
    if window_start is not None:
        out = [o for o in out if _cmp_key(o, tz) >= _cmp_key(window_start, tz)]
    return out


def _cmp_key(v, tz):
    """Comparable key: UTC instant for aware, naive for floating, midnight for dates."""
    if not isinstance(v, dt.datetime):
        v = dt.datetime.combine(v, dt.time(0))
        if tz is not None:
            v = v.replace(tzinfo=tz)
    if v.tzinfo is not None:
        return v.astimezone(UTC).replace(tzinfo=None)
    if tz is not None:
        return v.replace(tzinfo=tz).astimezone(UTC).replace(tzinfo=None)
    return v


def _merge_dates(out, exdates, rdates, all_day, tz):
    ex = {_cmp_key(e, tz) for e in exdates}
    ex_days = {(e if not isinstance(e, dt.datetime) else None) for e in exdates} - {None}
    res = []
    for o in out:
        if _cmp_key(o, tz) in ex:
            continue
        if not all_day and o.date() in ex_days:
            continue
        res.append(o)
    seen = {_cmp_key(o, tz) for o in res}
    for r in rdates:
        if _cmp_key(r, tz) not in seen:
            res.append(r)
    res.sort(key=lambda v: _cmp_key(v, tz))
    return res


def multi_values(ev, name, res):
    out = []
    for p in ev.all(name):
        for v in p.value.split(","):
            if not v.strip():
                continue
            if "/" in v:  # RDATE period: keep the start
                v = v.split("/")[0]
            q = Prop(name, dict(p.params), v.strip())
            try:
                val, _ = res.value(q)
                out.append(val)
            except CalError:
                pass
    return out


WD_NAMES = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"]
ORD = {1: "first", 2: "second", 3: "third", 4: "fourth", 5: "fifth", -1: "last", -2: "second to last"}


def describe_rule(rule, tz=None):
    """Plain-English summary of an RRULE ('Every 2 weeks on Monday, Wednesday until 2027-06-01')."""
    try:
        freq = rule["FREQ"]
        n = int(rule.get("INTERVAL", "1") or 1)
        unit = {"DAILY": "day", "WEEKLY": "week", "MONTHLY": "month", "YEARLY": "year"}.get(freq, freq.lower())
        s = f"Every {unit}" if n == 1 else f"Every {n} {unit}s"
        byday = _byday(rule)
        if byday:
            if sorted(w for _, w in byday) == [0, 1, 2, 3, 4] and all(x is None for x, _ in byday):
                s = "Every weekday" if n == 1 and freq in ("WEEKLY", "DAILY") else s + " on weekdays"
            else:
                s += " on " + ", ".join((ORD.get(x, f"{x}th") + " " if x else "") + WD_NAMES[w] for x, w in byday)
        if rule.get("BYMONTHDAY"):
            s += " on day " + rule["BYMONTHDAY"]
        if rule.get("BYMONTH"):
            import calendar
            s += " in " + ", ".join(calendar.month_name[int(m)] for m in rule["BYMONTH"].split(","))
        if rule.get("BYSETPOS"):
            s += f" (position {rule['BYSETPOS']})"
        if rule.get("COUNT"):
            s += f", {rule['COUNT']} times"
        if rule.get("UNTIL"):
            u = rule["UNTIL"]
            if u.endswith("Z") and tz is not None:
                u = parse_naive(u).replace(tzinfo=UTC).astimezone(tz).strftime("%Y%m%d")
            s += f" until {u[:4]}-{u[4:6]}-{u[6:8]}"
        return s
    except Exception:
        return rrule_text(rule)


# --------------------------------------------------------------------------- writing new events

def fmt_value(v, tz_by_name=True):
    """(params, text) for a DTSTART/DTEND value."""
    if not isinstance(v, dt.datetime):
        return {"VALUE": "DATE"}, v.strftime("%Y%m%d")
    if v.tzinfo is None:
        return {}, v.strftime("%Y%m%dT%H%M%S")
    key = getattr(v.tzinfo, "key", None)
    if key and key != "UTC" and tz_by_name:
        return {"TZID": key}, v.strftime("%Y%m%dT%H%M%S")
    return {}, v.astimezone(UTC).strftime("%Y%m%dT%H%M%SZ")


def make_uid(*parts):
    h = hashlib.sha1("\x1f".join(str(p) for p in parts).encode("utf-8")).hexdigest()[:24]
    return f"{h}@csv-to-ics-converter"


def free_path(path):
    """path, or 'name (2).ext' when a file is already there: a default output name never replaces a user's file."""
    root, ext = os.path.splitext(path)
    n = 2
    while os.path.exists(path):
        path = f"{root} ({n}){ext}"
        n += 1
    return path


def stamp():
    return dt.datetime.now(UTC).strftime("%Y%m%dT%H%M%SZ")


# --------------------------------------------------------------------------- output helpers

def md_table(head, rows):
    def esc(x):
        return str(x).replace("|", "\\|").replace("\n", " ")
    out = ["| " + " | ".join(head) + " |", "|" + "|".join("---" for _ in head) + "|"]
    for r in rows:
        out.append("| " + " | ".join(esc(x) for x in r) + " |")
    return "\n".join(out)


def emit(report_md, data, as_json):
    if as_json:
        print(json.dumps(data, indent=2, ensure_ascii=False, default=str))
    else:
        print(report_md)


def run(main):
    try:
        sys.exit(main() or 0)
    except CalError as e:
        print(f"Error: {e}", file=sys.stderr)
        sys.exit(1)
    except (FileNotFoundError, IsADirectoryError, PermissionError) as e:
        print(f"Error: {e}", file=sys.stderr)
        sys.exit(1)


def show(v):
    """Human text for a date/datetime value."""
    if v is None:
        return ""
    if not isinstance(v, dt.datetime):
        return v.isoformat()
    s = v.strftime("%Y-%m-%d %H:%M")
    if v.tzinfo is not None:
        s += " " + zone_label(v.tzinfo)
    return s


# --------------------------------------------------------------------------- reading whole files

def read_calendar_file(path):
    """(calendars, problems [(line, msg)], warnings) for an .ics file."""
    with open(path, "rb") as f:
        data = f.read()
    warnings = []
    text = decode_bytes(data, warnings, path)
    if "BEGIN:VCALENDAR" not in text.upper():
        if "BEGIN:VEVENT" in text.upper():
            warnings.append(f"{path} has events but no BEGIN:VCALENDAR wrapper; read it anyway.")
            text = "BEGIN:VCALENDAR\nVERSION:2.0\n" + text + "\nEND:VCALENDAR\n"
        else:
            raise CalError(f"{path} is not an .ics calendar file (no BEGIN:VCALENDAR). For a spreadsheet use to_ics.py.")
    problems = []
    cals = [c for c in parse_ics(text, problems) if c.name == "VCALENDAR"]
    if not cals:
        raise CalError(f"{path}: no VCALENDAR found.")
    return cals, problems, warnings, text


class CalEvent:
    """One VEVENT, resolved."""

    def __init__(self):
        self.comp = None
        self.source = ""
        self.calendar = ""
        self.uid = ""
        self.summary = ""
        self.location = ""
        self.description = ""
        self.start = None
        self.end = None
        self.all_day = False
        self.rule = None
        self.rule_text = ""
        self.exdates = []
        self.rdates = []
        self.recurrence_id = None
        self.status = ""
        self.organizer = ""
        self.attendees = []
        self.categories = ""
        self.url = ""
        self.private = False
        self.free = False
        self.alarms = []
        self.problems = []
        self.tz = None

    @property
    def duration(self):
        return self.end - self.start


def _cn_or_mail(p):
    cn = p.param("CN")
    mail = re.sub(r"^mailto:", "", p.value, flags=re.I)
    return f"{cn} <{mail}>" if cn and mail and cn != mail else (cn or mail)


def calendar_events(cal, source, warnings):
    """CalEvent list for one VCALENDAR."""
    res = Resolver(cal, warnings)
    name = unescape(cal.value("X-WR-CALNAME")) or source
    out = []
    for c in cal.children:
        if c.name != "VEVENT":
            continue
        e = CalEvent()
        e.comp, e.source, e.calendar = c, source, name
        e.uid = c.value("UID")
        e.summary = text_value(c, "SUMMARY")
        e.location = text_value(c, "LOCATION")
        e.description = text_value(c, "DESCRIPTION")
        e.status = c.value("STATUS").upper()
        e.url = c.value("URL")
        e.categories = ", ".join(unescape(p.value) for p in c.all("CATEGORIES"))
        e.private = c.value("CLASS").upper() in ("PRIVATE", "CONFIDENTIAL")
        e.free = c.value("TRANSP").upper() == "TRANSPARENT" or \
            c.value("X-MICROSOFT-CDO-BUSYSTATUS").upper() == "FREE"
        if c.first("ORGANIZER"):
            e.organizer = _cn_or_mail(c.first("ORGANIZER"))
        e.attendees = [_cn_or_mail(p) for p in c.all("ATTENDEE")]
        try:
            e.start, e.end, e.all_day = event_times(c, res, e.problems)
        except CalError as err:
            e.problems.append(str(err))
            out.append(e)
            continue
        e.tz = e.start.tzinfo if isinstance(e.start, dt.datetime) else None
        if c.first("RRULE"):
            e.rule_text = c.value("RRULE")
            try:
                e.rule = parse_rrule(e.rule_text)
            except CalError as err:
                e.problems.append(str(err))
        e.exdates = multi_values(c, "EXDATE", res)
        e.rdates = multi_values(c, "RDATE", res)
        if c.first("RECURRENCE-ID"):
            try:
                e.recurrence_id, _ = res.value(c.first("RECURRENCE-ID"))
            except CalError as err:
                e.problems.append(str(err))
        for a in c.children:
            if a.name == "VALARM":
                e.alarms.append(a.value("TRIGGER"))
        out.append(e)
    return out


def expand_events(events, window_start=None, window_end=None, limit=5000, warnings=None):
    """One (event, start, end) per occurrence, with RECURRENCE-ID changes applied. Sorted by start."""
    warnings = warnings if warnings is not None else []
    overrides = {}
    for e in events:
        if e.recurrence_id is not None and e.start is not None:
            overrides.setdefault(e.uid, {})[_cmp_key(e.recurrence_id, e.tz)] = e
    out = []
    capped = []
    for e in events:
        if e.start is None or e.recurrence_id is not None:
            continue
        if e.rule is None:
            if not e.rdates:
                out.append((e, e.start, e.end))
                continue
            starts = _merge_dates([e.start], e.exdates, e.rdates, e.all_day, e.tz)
        else:
            bad = unsupported_parts(e.rule)
            if bad:
                warnings.append(f"'{e.summary}': repeat rule {e.rule_text} uses {', '.join(bad)}, which this tool "
                                "can't expand; only the first occurrence is listed.")
                out.append((e, e.start, e.end))
                continue
            # start the listing at the window (less one event length, to keep overlaps), so an event that has
            # repeated daily for years still reaches it before the limit
            ws = window_start - (e.end - e.start) if window_start is not None else None
            starts = occurrences(e.start, e.rule, e.exdates, e.rdates, ws, window_end, limit)
            if len(starts) >= limit:
                capped.append(e.summary)
        dur = e.end - e.start
        ov = overrides.get(e.uid, {})
        for s in starts:
            k = _cmp_key(s, e.tz)
            if k in ov:
                o = ov.pop(k)
                if o.status != "CANCELLED":
                    out.append((o, o.start, o.end))
                continue
            out.append((e, s, s + dur))
        for o in ov.values():  # moved occurrences whose original slot is outside the list
            out.append((o, o.start, o.end))
        overrides.pop(e.uid, None)
    for uid, ov in overrides.items():  # changes with no master event
        for o in ov.values():
            out.append((o, o.start, o.end))
    if window_start is not None or window_end is not None:
        def inside(item):
            _, s, en = item
            k_end = _cmp_key(en, None)
            k_start = _cmp_key(s, None)
            if window_start is not None and k_end <= _cmp_key(window_start, None) and not (k_end == k_start == _cmp_key(window_start, None)):
                return False
            if window_end is not None and k_start > _cmp_key(window_end, None):
                return False
            return True
        out = [x for x in out if inside(x)]
    for name in capped:
        warnings.append(f"'{name}' repeats more than {limit} times; listing stopped at {limit}. Use --until to "
                        "set an end.")
    out.sort(key=lambda x: _cmp_key(x[1], None))
    return out
