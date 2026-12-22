#!/usr/bin/env python3
"""Check .ics calendar files for problems that make Google Calendar, Apple Calendar or Outlook reject them,
skip events or show them at the wrong time. With --fix, write a repaired copy. With several inputs, merge them
into one calendar (duplicates by UID removed).

Examples:
  python3 scripts/check_ics.py calendar.ics
  python3 scripts/check_ics.py calendar.ics --fix                  # -> calendar-fixed.ics
  python3 scripts/check_ics.py a.ics b.ics c.ics -o merged.ics      # merge (also fixes)
  python3 scripts/check_ics.py a.ics b.ics -o merged.ics --drop-duplicates

Exit code: 0 when the file is fine or was fixed, 2 when errors were found and not fixed, 1 for bad input.
"""
import argparse
import datetime as dt
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from icskit import (CalError, Component, free_path, PRODID, Prop, Resolver, UTC, emit, event_times, get_zone, make_uid,
                    md_table, parse_rrule, parse_naive, read_calendar_file, run, serialize, stamp, unescape,
                    unsupported_parts, vtimezone_lines, parse_line, fold)

SEV = {"error": 0, "warning": 1, "info": 2}


class Finding:
    def __init__(self, sev, code, msg, fixed=False, where=""):
        self.sev, self.code, self.msg, self.fixed, self.where = sev, code, msg, fixed, where


def _event_label(ev):
    s = unescape(ev.value("SUMMARY")) or "(no title)"
    return f"'{s[:50]}' (line {ev.line})"


def replace_tzids(cals, pairs, findings):
    """--replace-tz OLD=NEW: point events at a real zone (for unknown or wrong TZIDs)."""
    for old, new in pairs.items():
        n = 0
        for cal in cals:
            for c in cal.walk():
                for p in c.props:
                    if p.param("TZID") == old:
                        p.params["TZID"] = new
                        n += 1
            cal.children = [c for c in cal.children if not (c.name == "VTIMEZONE" and c.value("TZID") == old)]
        findings.append(Finding("info", "replaced-tz", f"Time zone '{old}' replaced by {new} in {n} places.", True))


def check(cals, text, problems, fix=False, source=""):
    """Inspect (and with fix=True repair in place) parsed calendars. Returns findings."""
    out = []
    add = lambda *a, **k: out.append(Finding(*a, **k))
    for n, m in problems:
        if m.endswith("[joined]"):
            add("warning", "unescaped-newline", m[:-9] + ("; the fixed file escapes it." if fix else "."), fix)
            continue
        msg = m if m.startswith("line ") else f"line {n}: {m}"
        if fix:
            msg += " (closed in the fixed file)" if "never closed" in m else " (left out of the fixed file)"
        add("error", "unreadable-line", msg, fix)
    if "\r\n" not in text and "\n" in text:
        add("info", "line-endings", "Lines end with LF instead of CRLF. Most apps accept it; the standard wants "
            "CRLF.", fix)
    size = len(text.encode("utf-8"))
    if size > 1_000_000:
        add("warning", "too-big-for-google", f"The file is {size / 1e6:.1f} MB; Google Calendar imports files up to 1 MB "
            "(it says 'temporarily unavailable'). Write smaller files with --split N (events per file).")
    long_lines = sum(1 for ln in text.replace("\r\n", "\n").split("\n") if len(ln.encode("utf-8")) > 75)
    if long_lines:
        add("info", "long-lines", f"{long_lines} lines are longer than 75 bytes and not folded. Outlook and some "
            "older apps can cut them.", fix)
    for cal in cals:
        ver = cal.value("VERSION")
        if ver == "1.0":
            add("error", "vcalendar-1", "This is an old vCalendar 1.0 file. Google Calendar and Outlook.com "
                "don't import it. Convert it with to_spreadsheet.py, then back with to_ics.py.")
        elif ver != "2.0":
            add("warning", "no-version", "VERSION:2.0 is missing." + (" Added." if fix else ""), fix)
            if fix:
                cal.props.insert(0, Prop("VERSION", {}, "2.0"))
        if not cal.first("PRODID"):
            add("warning", "no-prodid", "PRODID is missing; Outlook may refuse the file." + (" Added." if fix else ""),
                fix)
            if fix:
                cal.props.insert(1, Prop("PRODID", {}, PRODID))
        method = cal.value("METHOD").upper()
        if method and method != "PUBLISH":
            add("warning", "method", f"METHOD:{method} makes Outlook open the file as a meeting invitation "
                "(or a cancellation) instead of importing it, and Google may skip events."
                + (" Changed to PUBLISH." if fix else ""), fix)
            if fix:
                cal.set("METHOD", "PUBLISH")
        events = [c for c in cal.children if c.name == "VEVENT"]
        todos = [c for c in cal.children if c.name == "VTODO"]
        if not events:
            add("error" if not todos else "warning", "no-events", "No events (VEVENT) in this calendar." +
                (f" It has {len(todos)} tasks (VTODO), which Google Calendar doesn't import." if todos else ""))
        warns = []
        res = Resolver(cal, warns)
        defined = {c.value("TZID").strip('"') for c in cal.children if c.name == "VTIMEZONE"}
        used = {}
        for ev in events:
            for p in ev.props:
                if p.param("TZID"):
                    used.setdefault(p.param("TZID"), []).append(ev)
        for tzid in sorted(used):
            tz = res.zone(tzid)
            if tzid not in defined:
                iana = getattr(tz, "key", None)
                if tz is None:
                    add("error", "unknown-tz", f"Time zone '{tzid}' is not a known zone and has no VTIMEZONE: "
                        f"{len(used[tzid])} events will be placed at the wrong time. Ask which zone it is and rerun "
                        f"with --replace-tz \"{tzid}=America/Chicago\" (their zone).")
                else:
                    msg = f"Time zone '{tzid}' is used but not defined (no VTIMEZONE). Google and Apple cope; " \
                          "Outlook can shift these events."
                    if fix and iana:
                        years = set()
                        for ev in used[tzid]:
                            for p in ev.props:
                                if p.param("TZID") == tzid and re.match(r"\d{4}", p.value):
                                    years.add(int(p.value[:4]))
                        lines = vtimezone_lines(tz, sorted(years) or [dt.date.today().year])
                        lines = [x.replace(f"TZID:{iana}", f"TZID:{tzid}") for x in lines]
                        comp = _lines_to_component(lines)
                        idx = next((i for i, c in enumerate(cal.children) if c.name == "VEVENT"), len(cal.children))
                        cal.children.insert(idx, comp)
                        msg += " Added a VTIMEZONE."
                    add("warning", "missing-vtimezone", msg, fix and bool(iana))
            elif tz is None:
                add("error", "bad-vtimezone", f"VTIMEZONE '{tzid}' can't be read; its events may be placed at the "
                    "wrong time.")
        uids = {}
        for ev in events:
            label = _event_label(ev)
            if not ev.first("UID"):
                add("warning", "no-uid", f"{label} has no UID; Outlook and Apple may refuse it." +
                    (" Added one." if fix else ""), fix)
                if fix:
                    ev.props.insert(0, Prop("UID", {}, make_uid(ev.value("SUMMARY"), ev.value("DTSTART"), ev.line)))
            if not ev.first("DTSTAMP"):
                add("info", "no-dtstamp", f"{label} has no DTSTAMP (required by the standard)." +
                    (" Added." if fix else ""), fix)
                if fix:
                    ev.props.insert(1, Prop("DTSTAMP", {}, stamp()))
            for p in list(ev.props):
                if p.name not in DATE_PROPS:
                    continue
                vals = p.value.split(",") if p.name in ("EXDATE", "RDATE") else [p.value]
                bad = [v for v in vals if not _valid_dt(v.split("/")[0] if p.name == "RDATE" else v)]
                if not bad:
                    continue
                if p.name == "DTSTART":
                    add("error", "bad-date", f"{label}: start '{p.value}' is not a valid date-time." +
                        (" Removed the event." if fix else ""), fix)
                    ev._drop = True
                elif p.name == "DTEND":
                    add("error", "bad-date", f"{label}: end '{p.value}' is not a valid date-time; Outlook refuses "
                        "the file." + (" Removed the end (the event keeps its start; check its length)." if fix else ""), fix)
                    if fix:
                        ev.props.remove(p)
                else:
                    add("error", "bad-date", f"{label}: {p.name} value(s) {', '.join(bad)} are not valid dates." +
                        (" Removed them." if fix else ""), fix)
                    if fix:
                        keep = [v for v in vals if v not in bad]
                        if keep:
                            p.value = ",".join(keep)
                        else:
                            ev.props.remove(p)
            if getattr(ev, "_drop", False):
                continue
            key = (ev.value("UID"), ev.value("RECURRENCE-ID"))
            if key[0]:
                uids.setdefault(key, []).append(ev)
            if not ev.first("DTSTART"):
                add("error", "no-dtstart", f"{label} has no start (DTSTART); every app skips it." +
                    (" Removed." if fix else ""), fix)
                ev._drop = True
                continue
            p_probs = []
            try:
                s, e, all_day = event_times(ev, res, p_probs)
            except CalError as err:
                add("error", "bad-dtstart", f"{label}: {err}" + (" Removed." if fix else ""), fix)
                ev._drop = True
                continue
            for pr in p_probs:
                add("warning", "mixed-types", f"{label}: {pr}.")
            if all_day and ev.first("DTEND") and e <= s:
                add("warning", "zero-all-day", f"{label} is all-day but ends on the day it starts (the end date "
                    "should be the day after). Some apps hide it." + (" Set the end to the next day." if fix else ""),
                    fix)
                if fix:
                    ev.set("DTEND", (s + dt.timedelta(days=1)).strftime("%Y%m%d"), {"VALUE": "DATE"})
            elif _key(e) < _key(s):
                add("error", "end-before-start", f"{label} ends before it starts. Google skips it." +
                    (" Swapped start and end." if fix else ""), fix)
                if fix:
                    sp, ep = ev.first("DTSTART"), ev.first("DTEND")
                    sp.value, ep.value = ep.value, sp.value
                    sp.params, ep.params = ep.params, sp.params
            y = s.year
            if y < 1950 or y > 2150:
                add("warning", "odd-year", f"{label} is in the year {y}. A spreadsheet date may have been read "
                    "wrong.")
            if ev.first("RRULE"):
                try:
                    rule = parse_rrule(ev.value("RRULE"))
                    bad = unsupported_parts(rule)
                    if bad:
                        add("info", "rrule-parts", f"{label} repeat rule uses {', '.join(bad)}; check it in the "
                            "calendar after import.")
                    u = rule.get("UNTIL")
                    if u:
                        want = "date" if all_day else ("utc" if isinstance(s, dt.datetime) and s.tzinfo else "floating")
                        have = "date" if "T" not in u else ("utc" if u.endswith("Z") else "floating")
                        if want != have:
                            add("warning", "until-type", f"{label} repeat end (UNTIL={u}) doesn't match the start's "
                                "type; Google and Outlook may reject or misread the repeat." +
                                (" Fixed." if fix else ""), fix)
                            if fix:
                                rule["UNTIL"] = _fix_until(u, s, want)
                                from icskit import rrule_text
                                ev.set("RRULE", rrule_text(rule))
                except CalError as err:
                    add("error", "bad-rrule", f"{label}: {err}. The event will not repeat (or is skipped)." +
                        (" Removed the repeat rule." if fix else ""), fix)
                    if fix:
                        ev.remove("RRULE")
            for a in ev.children:
                if a.name == "VALARM" and (not a.first("ACTION") or not a.first("TRIGGER")):
                    add("warning", "bad-alarm", f"{label} has a reminder without ACTION or TRIGGER; Outlook refuses "
                        "the file." + (" Removed that reminder." if fix else ""), fix)
                    if fix:
                        ev.children.remove(a)
            if not ev.value("SUMMARY").strip():
                add("info", "no-title", f"{label} has no title.")
        for (uid, rid), evs in uids.items():
            if len(evs) > 1:
                add("warning", "duplicate-uid", f"{len(evs)} events share UID {uid[:60]}; Google and Apple import "
                    "only one of them." + (" Gave the others new UIDs." if fix else ""), fix)
                if fix:
                    for i, ev in enumerate(evs[1:], 2):
                        ev.set("UID", f"{uid}-{i}")
        for w in warns:
            if w.startswith("Unknown time zone") and any(f.code == "unknown-tz" for f in out):
                continue
            if not any(w in f.msg for f in out):
                add("warning", "tz", w)
        if fix:
            cal.children = [c for c in cal.children if not getattr(c, "_drop", False)]
    return out


DATE_PROPS = {"DTSTART", "DTEND", "RECURRENCE-ID", "EXDATE", "RDATE", "DUE"}


def _valid_dt(v):
    try:
        parse_naive(v)
        return True
    except CalError:
        return False


def _key(v):
    if not isinstance(v, dt.datetime):
        return dt.datetime.combine(v, dt.time(0))
    return v.astimezone(UTC).replace(tzinfo=None) if v.tzinfo else v


def _fix_until(u, s, want):
    n = parse_naive(u)
    if want == "date":
        return n.strftime("%Y%m%d")
    if "T" not in u:
        n = n.replace(hour=23, minute=59, second=59)
    if want == "floating":
        return n.strftime("%Y%m%dT%H%M%S")
    if u.endswith("Z"):
        return u
    return n.replace(tzinfo=s.tzinfo).astimezone(UTC).strftime("%Y%m%dT%H%M%SZ")


def _lines_to_component(lines):
    from icskit import parse_ics
    return parse_ics("BEGIN:VCALENDAR\n" + "\n".join(lines) + "\nEND:VCALENDAR")[0].children[0]


def merge(cals_by_file, drop_duplicates, findings):
    """One VCALENDAR from many. Same UID (+RECURRENCE-ID): keep the highest SEQUENCE / latest change."""
    out = Component("VCALENDAR")
    out.props = [Prop("VERSION", {}, "2.0"), Prop("PRODID", {}, PRODID), Prop("CALSCALE", {}, "GREGORIAN"),
                 Prop("METHOD", {}, "PUBLISH")]
    tzs, events, others = {}, {}, []
    order = []
    content = {}
    dropped_uid = dropped_content = 0
    tz_conflicts = set()
    dropped_names = []
    for path, cals in cals_by_file:
        for cal in cals:
            res = Resolver(cal, [])
            for c in cal.children:
                if c.name == "VTIMEZONE":
                    tzid = c.value("TZID")
                    if tzid in tzs and serialize(tzs[tzid]) != serialize(c):
                        tz_conflicts.add(tzid)
                    tzs.setdefault(tzid, c)
                elif c.name == "VEVENT":
                    key = (c.value("UID") or make_uid(c.value("SUMMARY"), c.value("DTSTART"), path, c.line),
                           c.value("RECURRENCE-ID"))
                    if key in events:
                        dropped_uid += 1
                        if _newer(c, events[key]):
                            events[key] = c
                        continue
                    if drop_duplicates:
                        ck = (unescape(c.value("SUMMARY")).strip().lower(), _instant(c, res, "DTSTART"),
                              _instant(c, res, "DTEND"), c.value("RRULE"), bool(c.value("RECURRENCE-ID")))
                        if ck in content:
                            dropped_content += 1
                            dropped_names.append(f"{unescape(c.value('SUMMARY'))} ({os.path.basename(path)})")
                            continue
                        content[ck] = key
                    events[key] = c
                    order.append(key)
                else:
                    others.append(c)
    out.children = [tzs[k] for k in sorted(tzs)] + [events[k] for k in order] + others
    if dropped_uid:
        findings.append(Finding("info", "merged-same-uid", f"{_n(dropped_uid, 'event')} appeared in more than one "
                                "file (same UID); kept the most recently changed copy.", True))
    if dropped_content:
        findings.append(Finding("info", "merged-duplicates", f"{_n(dropped_content, 'duplicate event')} (same title, "
                                "start and end moment, different UID) dropped: " + "; ".join(dropped_names[:15]) +
                                (" ..." if len(dropped_names) > 15 else ""), True))
    for t in sorted(tz_conflicts):
        findings.append(Finding("warning", "tz-conflict", f"Files define time zone '{t}' differently; kept the "
                                "first definition."))
    return out, len(order)


def _n(k, word):
    return f"{k} {word}" + ("" if k == 1 else "s")


def _instant(c, res, name):
    """Comparable start/end: UTC instant for zoned times, so 23:00Z and 15:00 Los Angeles match."""
    p = c.first(name)
    if p is None:
        return ""
    try:
        v, kind = res.value(p)
    except CalError:
        return p.value
    if isinstance(v, dt.datetime) and v.tzinfo is not None:
        return v.astimezone(UTC).strftime("%Y%m%dT%H%M%SZ")
    return str(v)


def _newer(a, b):
    def k(c):
        seq = c.value("SEQUENCE")
        return (int(seq) if seq.isdigit() else 0, c.value("LAST-MODIFIED") or c.value("DTSTAMP"))
    return k(a) > k(b)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("inputs", nargs="+", help=".ics files; two or more are merged into one")
    ap.add_argument("--fix", action="store_true", help="write a repaired copy (default name: <input>-fixed.ics)")
    ap.add_argument("-o", "--output", help="output .ics path (implies --fix; needed name for merges)")
    ap.add_argument("--drop-duplicates", action="store_true",
                    help="when merging, also drop events with the same title, start and end but different UIDs")
    ap.add_argument("--split", type=int, metavar="N", help="with --fix or a merge: write N events per file "
                    "(Google Calendar imports files up to 1 MB)")
    ap.add_argument("--replace-tz", action="append", metavar="OLD=NEW",
                    help="with --fix: replace a time zone the file names but apps don't know, e.g. "
                         "--replace-tz \"Custom Zone=America/Chicago\"")
    ap.add_argument("--json", action="store_true", help="JSON report instead of markdown")
    a = ap.parse_args()
    fix = a.fix or bool(a.output) or len(a.inputs) > 1 or bool(a.replace_tz) or bool(a.split)
    if a.split is not None and a.split < 1:
        raise CalError("--split needs a number of events of 1 or more.")
    pairs = {}
    for item in a.replace_tz or []:
        if "=" not in item:
            raise CalError(f"--replace-tz needs OLD=NEW, got '{item}'")
        old, new = item.rsplit("=", 1)
        if get_zone(new.strip()) is None:
            raise CalError(f"--replace-tz: '{new.strip()}' is not a known time zone (use an IANA name like America/Chicago).")
        pairs[old.strip()] = new.strip()
    findings, per_file, total_events = [], [], 0
    for path in a.inputs:
        cals, problems, warns, text = read_calendar_file(path)
        pre = []
        if pairs:
            replace_tzids(cals, pairs, pre)
        f = pre + check(cals, text, problems, fix=fix, source=path)
        for w in warns:
            f.insert(0, Finding("warning", "encoding", w, fix))
        n = sum(1 for cal in cals for c in cal.children if c.name == "VEVENT")
        total_events += n
        per_file.append((path, cals, f, n))
        for x in f:
            x.where = os.path.basename(path)
        findings += f
    out_path = None
    written = None
    if fix:
        if len(a.inputs) > 1:
            cal, written = merge([(p, c) for p, c, _, _ in per_file], a.drop_duplicates, findings)
            out_path = a.output or free_path(os.path.splitext(a.inputs[0])[0] + "-merged.ics")
        else:
            cals = per_file[0][1]
            cal = cals[0]
            for extra in cals[1:]:  # several VCALENDARs in one file -> one
                cal.children += extra.children
            written = sum(1 for c in cal.children if c.name == "VEVENT")
            out_path = a.output or free_path(os.path.splitext(a.inputs[0])[0] + "-fixed.ics")
        if os.path.abspath(out_path) in [os.path.abspath(i) for i in a.inputs]:
            raise CalError("Output would overwrite an input; pick another -o.")
        if not out_path.lower().endswith(".ics"):
            raise CalError("-o must end in .ics")
        out_paths = []
        evs = [c for c in cal.children if c.name == "VEVENT"]
        if a.split and len(evs) > a.split:
            # keep a repeating event and its changed occurrences in the same file
            groups, order = {}, []
            for c in evs:
                k = c.value("UID") or id(c)
                if k not in groups:
                    groups[k] = []
                    order.append(k)
                groups[k].append(c)
            parts, cur = [], []
            for k in order:
                if cur and len(cur) + len(groups[k]) > a.split:
                    parts.append(cur)
                    cur = []
                cur += groups[k]
            if cur:
                parts.append(cur)
            rest = [c for c in cal.children if c.name != "VEVENT"]
            root = os.path.splitext(out_path)[0]
            for k, part in enumerate(parts, 1):
                piece = Component("VCALENDAR")
                piece.props = cal.props
                piece.children = rest + part
                pth = f"{root}-part{k}.ics"
                with open(pth, "w", encoding="utf-8", newline="") as fh:
                    fh.write(serialize(piece))
                out_paths.append(pth)
        else:
            with open(out_path, "w", encoding="utf-8", newline="") as fh:
                fh.write(serialize(cal))
            out_paths.append(out_path)
        out_path = ", ".join(out_paths)
    findings.sort(key=lambda f: SEV[f.sev])
    errors = sum(1 for f in findings if f.sev == "error")
    warnings = sum(1 for f in findings if f.sev == "warning")
    verdict = ("No problems found: the file should import into Google Calendar, Apple Calendar and Outlook."
               if not errors and not warnings else
               f"{errors} errors and {warnings} warnings" + (" (fixed where marked)." if fix else
                                                            ". Run again with --fix to repair what can be repaired."))
    data = {"inputs": a.inputs, "events": total_events, "errors": errors, "warnings": warnings,
            "findings": [{"severity": f.sev, "code": f.code, "file": f.where, "message": f.msg, "fixed": f.fixed}
                         for f in findings],
            "output": out_path, "events_written": written, "verdict": verdict}
    md = [f"**{verdict}**", "", f"Events read: {total_events}" + (f" · written: {written} to `{out_path}`" if fix else "")]
    if findings:
        md += ["", md_table(["Severity", "File", "Problem", "Fixed"],
                            [[f.sev, f.where, f.msg, "yes" if f.fixed else ""] for f in findings[:200]])]
        if len(findings) > 200:
            md.append(f"...and {len(findings) - 200} more (see --json).")
    emit("\n".join(md), data, a.json)
    return 2 if errors and not fix else 0


if __name__ == "__main__":
    for _s in (sys.stdout, sys.stderr):  # Windows pipes default to cp1252, which can't print emoji
        if hasattr(_s, "reconfigure"):
            _s.reconfigure(encoding="utf-8", errors="replace")
    run(main)
