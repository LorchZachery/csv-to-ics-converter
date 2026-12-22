#!/usr/bin/env python3
"""Inspect a spreadsheet or .ics calendar before converting it.

For a spreadsheet (.csv, .tsv, .xlsx): which row holds the column names, which column became which event
field, how dates are written (month/day or day/month), whether a time zone is needed, and a preview of
the first events. For an .ics file: event count, date range, time zones, repeating and all-day events, and
any problems that would break an import.

Examples:
  python3 scripts/info.py schedule.xlsx
  python3 scripts/info.py calendar.ics
"""
import argparse
import datetime as dt
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from icskit import (CalError, calendar_events, describe_rule, emit, md_table, read_calendar_file, run, show,
                    zone_label)
from sheetkit import load_sheet, parse_map, rows_to_events, FIELD_NAMES, Num


def is_ics(path):
    with open(path, "rb") as f:
        head = f.read(4096)
    return b"BEGIN:VCALENDAR" in head.upper().replace(b"\x00", b"") or path.lower().endswith((".ics", ".ical", ".ifb"))


def sheet_info(a):
    rows, hi, info = load_sheet(a.input, a.sheet, parse_map(a.map), a.header_row, a.date_order, a.year)
    headers = rows[hi]
    mapping = info["mapping"]
    data_rows = [r for r in rows[hi + 1:] if any(str(x).strip() for x in r)]
    has_time = any(f in mapping for f in ("start_time", "end_time"))
    sd = mapping["start_date"]
    if not has_time:
        has_time = any((isinstance(r[sd], Num) and r[sd].num and r[sd].num % 1) or
                       (not isinstance(r[sd], Num) and ":" in str(r[sd]))
                       for r in data_rows if sd < len(r))
    issues, suggestions = [], []
    order = info["date_order"]
    if info["date_order_guess"] is None and order is None:
        issues.append("Dates like 03/04/2027 could be month/day or day/month and no date in the file settles it.")
        suggestions.append("Ask the user which order the dates use, then pass --date-order mdy (US) or dmy.")
    if has_time and "timezone" not in mapping:
        suggestions.append("The events have times: ask which time zone they are in and pass --tz (for example "
                           "--tz America/New_York).")
    suggestions += info["title_hints"]
    if "summary" not in mapping:
        issues.append("No title column found; events would be called '(no title)'.")
        suggestions.append("Pick the title column with --map \"Column name=summary\".")
    preview, skipped = [], []
    probe_tz = None
    try:
        from icskit import get_zone
        probe_tz = get_zone("UTC")
    except Exception:
        pass
    warns = []
    opts = dict(tz=probe_tz, floating=False, order=order or "mdy", duration=dt.timedelta(hours=1),
                all_day_default=False, reminder=None, extra_cols=[], title=a.title)
    events, skipped, ignored = rows_to_events(rows, hi, mapping, opts, warns)
    if order is None and info["date_order_guess"] is None:
        skipped = [s for s in skipped if "--date-order" not in s[2]]
    for e in events[:8]:
        st = e.start if e.all_day else e.start.replace(tzinfo=None)
        en = (e.end - dt.timedelta(days=1)) if e.all_day else e.end.replace(tzinfo=None)
        preview.append([e.row, e.summary, show(st), show(en), "yes" if e.all_day else "",
                        describe_rule(e.rrule) if e.rrule else ""])
    data = {"file": a.input, "kind": "spreadsheet", "format": info["format"], "sheet": info.get("sheet"),
            "sheets": info.get("sheets"), "delimiter": info.get("delimiter"), "header_row": info["header_row"],
            "rows": len(data_rows), "columns": {f: str(headers[i]).strip() for f, i in mapping.items()},
            "unmapped_columns": [str(u) for u in info["unmapped"]],
            "duplicate_columns": [str(u) for u in info["duplicates"]], "date_order": order,
            "date_order_note": info["date_order_note"], "has_times": bool(has_time),
            "events_readable": len(events), "all_day": sum(1 for e in events if e.all_day),
            "repeating": sum(1 for e in events if e.rrule),
            "rows_with_problems": [{"row": r, "title": t, "reason": w} for r, t, w in skipped],
            "ignored_rows": [{"row": r, "text": t, "reason": w} for r, t, w in ignored],
            "issues": issues + info["warnings"] + warns, "suggestions": suggestions, "preview": preview,
            "fields": FIELD_NAMES}
    md = [f"**{os.path.basename(a.input)}**: {info['format'].upper()} spreadsheet"
          + (f", sheet '{info['sheet']}' of {len(info['sheets'])}" if info.get("sheets") else "")
          + f", {len(data_rows)} rows, column names on row {info['header_row']}.", ""]
    md += ["**Columns:**", "", md_table(["Event field", "Column"],
                                        [[f, str(headers[i]).strip()] for f, i in sorted(mapping.items(), key=lambda x: x[1])])]
    if info["unmapped"]:
        md += ["", "Not recognized (added to the description unless --extra-columns skip): " +
               ", ".join(f"'{u}'" for u in info["unmapped"])]
    if info["duplicates"]:
        md += ["", "Left out (another column already gives that field; --map to choose differently): " +
               ", ".join(f"'{u}'" for u in info["duplicates"])]
    md += ["", f"Dates: {info['date_order_note'] or ('read with --date-order ' + order if order else 'ISO, month-name or Excel dates (no order needed)' if info['date_order_guess'] == 'none' else 'ambiguous')}",
           "Times: " + (("yes; zones from the '" + str(headers[mapping['timezone']]).strip() + "' column")
                        if has_time and "timezone" in mapping else
                        "yes, a time zone is needed" if has_time else "no times: events will be all-day"),
           f"Readable events: {len(events)} ({data['all_day']} all-day, {data['repeating']} repeating)"]
    if preview:
        md += ["", "**Preview (times shown as written):**", "",
               md_table(["Row", "Title", "Start", "End", "All day", "Repeats"], preview)]
    if skipped:
        md += ["", "**Rows that can't be read yet:**", ""] + [f"- Row {r} ({t}): {w.replace('NEEDS_TZ', 'needs a time zone')}"
                                                            for r, t, w in skipped[:30]]
    if ignored:
        md += ["", "**Rows that aren't events (left out):**", ""] + [f"- Row {r} ({t}): {w}" for r, t, w in ignored[:20]]
    if data["issues"]:
        md += ["", "**Issues:**", ""] + [f"- {x}" for x in data["issues"]]
    if suggestions:
        md += ["", "**Before converting:**", ""] + [f"- {x}" for x in suggestions]
    emit("\n".join(md), data, a.json)


def ics_info(a):
    from check_ics import check
    cals, problems, warns, text = read_calendar_file(a.input)
    events = []
    for cal in cals:
        events += calendar_events(cal, os.path.basename(a.input), warns)
    findings = check(cals, text, problems, fix=False)
    good = [e for e in events if e.start is not None]
    def day(v):
        return v if not isinstance(v, dt.datetime) else v.date()
    first = min((day(e.start) for e in good), default=None)
    last = max((day(e.start) for e in good), default=None)
    zones = {}
    for e in good:
        k = zone_label(e.tz) if e.tz else ("all-day" if e.all_day else "floating (no zone)")
        zones[k] = zones.get(k, 0) + 1
    names = sorted({e.calendar for e in good})
    rep = [e for e in good if e.rule]
    data = {"file": a.input, "kind": "ics", "calendars": names, "events": len(events),
            "readable_events": len(good), "first_date": str(first or ""), "last_date": str(last or ""),
            "all_day": sum(1 for e in good if e.all_day), "repeating": len(rep),
            "changed_occurrences": sum(1 for e in good if e.recurrence_id is not None),
            "cancelled": sum(1 for e in good if e.status == "CANCELLED"),
            "with_reminders": sum(1 for e in good if e.alarms), "time_zones": zones,
            "problems": [{"severity": f.sev, "message": f.msg} for f in findings],
            "preview": [{"title": e.summary, "start": show(e.start), "repeats": describe_rule(e.rule, e.tz) if e.rule else ""}
                        for e in sorted(good, key=lambda e: str(day(e.start)))[:8]]}
    md = [f"**{os.path.basename(a.input)}**: iCalendar file, {len(events)} events"
          + (f" in calendar '{names[0]}'" if len(names) == 1 else f" in {len(names)} calendars") + ".", "",
          md_table(["", ""], [["Dates", f"{first} to {last}"], ["All-day", data["all_day"]],
                              ["Repeating", len(rep)], ["Changed single occurrences", data["changed_occurrences"]],
                              ["Cancelled", data["cancelled"]], ["With reminders", data["with_reminders"]],
                              ["Time zones", ", ".join(f"{k} ({v})" for k, v in sorted(zones.items()))]]),
          "", "**First events:**", "",
          md_table(["Title", "Start", "Repeats"], [[p["title"], p["start"], p["repeats"]] for p in data["preview"]])]
    errs = [f for f in findings if f.sev != "info"]
    if errs:
        md += ["", "**Problems (check_ics.py --fix repairs most):**", ""] + [f"- {f.sev}: {f.msg}" for f in errs[:30]]
    else:
        md += ["", "No import problems found."]
    emit("\n".join(md), data, a.json)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("input", nargs="?", help="spreadsheet (.csv, .tsv, .xlsx) or calendar (.ics)")
    ap.add_argument("--sheet", help="worksheet name in an .xlsx")
    ap.add_argument("--header-row", type=int, help="row number of the column names")
    ap.add_argument("--map", action="append", metavar="COLUMN=FIELD", help="set a column's meaning (see to_ics.py)")
    ap.add_argument("--date-order", choices=["auto", "mdy", "dmy"], default="auto")
    ap.add_argument("--year", type=int, help="year for dates written without one, like 'Jan 8'")
    ap.add_argument("--title", metavar="TEMPLATE", help="build titles from columns (see to_ics.py)")
    ap.add_argument("--json", action="store_true", help="JSON instead of markdown")
    a = ap.parse_args()
    if not a.input:
        import find_files
        return find_files.main(["--json"] if a.json else [])
    if not os.path.exists(a.input):
        raise CalError(f"No such file: {a.input}")
    if is_ics(a.input):
        ics_info(a)
    else:
        sheet_info(a)


if __name__ == "__main__":
    for _s in (sys.stdout, sys.stderr):  # Windows pipes default to cp1252, which can't print emoji
        if hasattr(_s, "reconfigure"):
            _s.reconfigure(encoding="utf-8", errors="replace")
    run(main)
