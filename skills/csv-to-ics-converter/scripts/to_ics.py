#!/usr/bin/env python3
"""Convert a spreadsheet (CSV, TSV or Excel .xlsx) of events into an .ics calendar file.

The .ics imports into Google Calendar, Apple Calendar (iPhone, iPad, Mac), Outlook and any iCalendar app,
with correct time zones, all-day events, repeating events and reminders.

Examples:
  python3 scripts/to_ics.py schedule.xlsx --tz America/New_York
  python3 scripts/to_ics.py events.csv --tz Europe/London --date-order dmy -o events.ics
  python3 scripts/to_ics.py roster.csv --tz America/Chicago --map "Opponent=summary" --map "Field=location"
"""
import argparse
import datetime as dt
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from icskit import (CalError, PRODID, UTC, escape, fold, fmt_value, get_zone, make_uid, md_table, emit, run,
                    resolve_zone_name, rrule_text, free_path, stamp, unsupported_parts, vtimezone_lines, describe_rule, show,
                    zone_db_missing, parse_naive)
from sheetkit import load_sheet, parse_map, rows_to_events, FIELD_NAMES, norm_header


NO_END = "no end time: used default length"
COMMON_NOTES = {NO_END, "ends after midnight: end moved to the next day", "no title"}


def build_ics(events, cal_name, tz_main, floating):
    lines = ["BEGIN:VCALENDAR", "VERSION:2.0", f"PRODID:{PRODID}", "CALSCALE:GREGORIAN", "METHOD:PUBLISH"]
    if cal_name:
        lines.append(fold("X-WR-CALNAME:" + escape(cal_name)))
    if tz_main is not None and getattr(tz_main, "key", None):
        lines.append(f"X-WR-TIMEZONE:{tz_main.key}")
    zones = {}
    for ev in events:
        for v in (ev.start, ev.end):
            if isinstance(v, dt.datetime) and getattr(v.tzinfo, "key", None) and v.tzinfo.key != "UTC":
                zones.setdefault(v.tzinfo.key, (v.tzinfo, set()))[1].add(v.year)
        if ev.rrule and ev.rrule.get("UNTIL") and isinstance(ev.start, dt.datetime) and \
                getattr(ev.start.tzinfo, "key", None) in zones:
            zones[ev.start.tzinfo.key][1].add(int(ev.rrule["UNTIL"][:4]))
    for key in sorted(zones):
        tz, years = zones[key]
        lines += [fold(x) for x in vtimezone_lines(tz, sorted(years))]
    now = stamp()
    seen = {}
    for ev in events:
        uid = ev.uid or make_uid(ev.summary, ev.start, ev.location)
        if uid in seen:
            seen[uid] += 1
            uid = uid.replace("@", f"-{seen[uid]}@", 1) if "@" in uid else f"{uid}-{seen[uid]}"
        else:
            seen[uid] = 1
        ev.uid_out = uid
        lines.append("BEGIN:VEVENT")
        lines.append(fold("UID:" + uid))
        lines.append(f"DTSTAMP:{now}")
        for name, v in (("DTSTART", ev.start), ("DTEND", ev.end)):
            params, text = fmt_value(v)
            lines.append(name + "".join(f";{k}={val}" for k, val in params.items()) + ":" + text)
        lines.append(fold("SUMMARY:" + escape(ev.summary)))
        if ev.location:
            lines.append(fold("LOCATION:" + escape(ev.location)))
        if ev.description:
            lines.append(fold("DESCRIPTION:" + escape(ev.description)))
        if ev.url:
            lines.append(fold("URL:" + ev.url))
        if ev.categories:
            cats = [c.strip() for c in re.split(r"[,;]", ev.categories) if c.strip()]
            lines.append(fold("CATEGORIES:" + ",".join(escape(c) for c in cats)))
        if ev.rrule:
            lines.append(fold("RRULE:" + rrule_text(ev.rrule)))
        if ev.private:
            lines.append("CLASS:PRIVATE")
        if ev.status:
            lines.append(f"STATUS:{ev.status}")
        lines.append("TRANSP:" + ("TRANSPARENT" if ev.free else "OPAQUE"))
        if ev.reminder is not None:
            lines += ["BEGIN:VALARM", "ACTION:DISPLAY", fold("DESCRIPTION:" + escape(ev.summary)),
                      f"TRIGGER:-PT{ev.reminder}M", "END:VALARM"]
        lines.append("END:VEVENT")
    lines.append("END:VCALENDAR")
    return "\r\n".join(lines) + "\r\n", sorted(zones)


def safe_name(s):
    s = re.sub(r"[^\w\- ]+", "", s).strip().replace(" ", "-")
    return s[:60] or "calendar"


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("input", help="spreadsheet: .csv, .tsv, .txt or .xlsx")
    ap.add_argument("-o", "--output", help="output .ics path (default: next to the input)")
    ap.add_argument("--tz", help="time zone the times are in, e.g. America/New_York, Europe/London (IANA name); "
                                 "Windows names and EST/PST also work. Required for timed events unless the sheet "
                                 "has a time zone column or --floating is given")
    ap.add_argument("--floating", action="store_true",
                    help="no time zone: each calendar shows the same clock time wherever it is")
    ap.add_argument("--date-order", choices=["auto", "mdy", "dmy"], default="auto",
                    help="how to read slash dates like 03/04/2027 (default auto: only when the data decides it)")
    ap.add_argument("--year", type=int, help="year for dates written without one, like 'Jan 8' (default: worked out "
                    "from the sheet, and always reported)")
    ap.add_argument("--sheet", help="worksheet name in an .xlsx (default: first sheet)")
    ap.add_argument("--header-row", type=int, help="row number of the column names (default: found automatically)")
    ap.add_argument("--map", action="append", metavar="COLUMN=FIELD",
                    help="set a column's meaning, e.g. --map \"Opponent=summary\". Fields: " +
                         ", ".join(FIELD_NAMES) + ", or skip")
    ap.add_argument("--title", metavar="TEMPLATE", help="build each title from columns, e.g. "
                    "--title \"{Away} at {Home}\" or \"{Course}: {Section}\"")
    ap.add_argument("--duration", type=float, default=60, help="minutes for events with no end (default 60)")
    ap.add_argument("--all-day", action="store_true", help="make events with no time all-day (the default anyway)")
    ap.add_argument("--reminder", type=int, metavar="MIN", help="reminder N minutes before each event "
                    "(a Reminder column overrides it)")
    ap.add_argument("--extra-columns", choices=["description", "skip"], default="description",
                    help="unrecognized columns: add to the description (default) or leave out")
    ap.add_argument("--name", help="calendar name (default: the file name)")
    ap.add_argument("--split-by-calendar", action="store_true",
                    help="write one .ics per value of a Calendar column (import each into its own calendar)")
    ap.add_argument("--split", type=int, metavar="N", help="write N events per file (Google Calendar imports "
                    "files up to 1 MB; the report says when a file is bigger)")
    ap.add_argument("--allow-skips", action="store_true",
                    help="write the file even if some rows can't be read (they're listed); default stops")
    ap.add_argument("--json", action="store_true", help="JSON report instead of markdown")
    a = ap.parse_args()

    if a.reminder is not None and a.reminder < 0:
        raise CalError("--reminder is minutes before the event; use 0 or more.")
    if a.tz and a.floating:
        raise CalError("Use --tz or --floating, not both.")
    tz = None
    tz_note = ""
    if a.tz:
        iana, fixed, tz_note = resolve_zone_name(a.tz)
        tz = get_zone(iana) if iana else fixed
        if tz is None:
            if zone_db_missing():
                raise CalError("This Python has no time zone database (common on Windows). Run "
                               "the tzdata package from PyPI once, or use --tz with a UTC offset like -05:00.")
            raise CalError(f"Unknown time zone '{a.tz}'. Use an IANA name like America/New_York, Europe/Berlin, "
                           "Asia/Tokyo, Australia/Sydney.")
    overrides = parse_map(a.map)
    rows, hi, info = load_sheet(a.input, a.sheet, overrides, a.header_row, a.date_order, a.year)
    mapping = info["mapping"]
    headers = rows[hi]
    extra = []
    if a.extra_columns == "description":
        extra = [(i, str(h).strip()) for i, h in enumerate(headers)
                 if str(h).strip() in [str(u).strip() for u in info["unmapped"]]]
    warnings = list(info["warnings"])
    if a.title:
        from sheetkit import check_title_template
        check_title_template(a.title, headers)
    else:
        warnings += info["title_hints"]
    if tz_note:
        warnings.append(tz_note)
    opts = dict(tz=tz, floating=a.floating, order=info["date_order"], duration=dt.timedelta(minutes=a.duration),
                all_day_default=a.all_day, reminder=a.reminder, extra_cols=extra, title=a.title)
    events, skipped, ignored = rows_to_events(rows, hi, mapping, opts, warnings)
    needs_tz = [s for s in skipped if s[2] == "NEEDS_TZ"]
    if needs_tz:
        raise CalError(f"{len(needs_tz)} events have times but no time zone. Ask which zone the times are in and "
                       "pass --tz (e.g. --tz America/New_York), add a Time Zone column, or pass --floating to keep "
                       "the same clock time everywhere.")
    order_rows = [s for s in skipped if "--date-order" in s[2]]
    if order_rows:
        raise CalError(f"Dates like '{order_rows[0][2].split(chr(39))[1]}' could be month/day or day/month and no "
                       "date in the file settles it. Ask the user, then pass --date-order mdy (US) or dmy.")
    if skipped and not a.allow_skips:
        lst = "\n".join(f"  row {r}: {t}: {why}" for r, t, why in skipped[:20])
        more = f"\n  ...and {len(skipped) - 20} more" if len(skipped) > 20 else ""
        raise CalError(f"{len(skipped)} rows can't be read:\n{lst}{more}\nFix them, map the right column with "
                       "--map, or pass --allow-skips to write the other events.")
    if not events:
        raise CalError("No events found in the file.")
    for ev in events:
        if ev.rrule:
            bad = unsupported_parts(ev.rrule)
            if bad:
                warnings.append(f"Row {ev.row}: repeat rule parts {', '.join(bad)} were kept as written; "
                                "check the result in your calendar.")

    base = os.path.splitext(a.input)[0]
    name = a.name or os.path.basename(base)
    groups = {"": events}
    if a.split_by_calendar:
        if "calendar" not in mapping:
            raise CalError("--split-by-calendar needs a Calendar column (or --map \"Column=calendar\").")
        groups = {}
        for ev in events:
            groups.setdefault(ev.calendar or "Other", []).append(ev)
    outputs = []
    zones_all = set()
    if a.split is not None and a.split < 1:
        raise CalError("--split needs a number of events of 1 or more.")
    chunks = []
    for gname, evs in groups.items():
        if a.split and len(evs) > a.split:
            parts = [evs[i:i + a.split] for i in range(0, len(evs), a.split)]
            for k, part in enumerate(parts, 1):
                chunks.append((gname, part, f"-part{k}"))
        else:
            chunks.append((gname, evs, ""))
    for gname, evs, suffix in chunks:
        if gname:
            out = (os.path.splitext(a.output)[0] if a.output else base) + f"-{safe_name(gname)}{suffix}.ics"
        else:
            out = (os.path.splitext(a.output)[0] if a.output else base) + f"{suffix}.ics"
        if not a.output:
            out = free_path(out)
        if os.path.abspath(out) == os.path.abspath(a.input):
            raise CalError("Output would overwrite the input; pick another -o.")
        text, zones = build_ics(evs, gname or name, tz, a.floating)
        zones_all.update(zones)
        with open(out, "w", encoding="utf-8", newline="") as f:
            f.write(text)
        size = len(text.encode("utf-8"))
        outputs.append({"path": out, "calendar": gname or name, "events": len(evs), "bytes": size})
        if size > 1_000_000:
            per = max(1, int(len(evs) * 900_000 / size))
            warnings.append(f"{os.path.basename(out)} is {size / 1e6:.1f} MB; Google Calendar imports files up to "
                            f"1 MB. Rerun with --split {per} to write smaller files (Apple and Outlook take it as is).")

    all_day = sum(1 for e in events if e.all_day)
    repeating = [e for e in events if e.rrule]
    reminders = sum(1 for e in events if e.reminder is not None)
    notes = [(e.row, e.summary, n) for e in events for n in e.notes]
    col_rows = [(f, str(headers[i]).strip()) for f, i in sorted(mapping.items(), key=lambda x: x[1])]
    data = {
        "input": a.input, "format": info["format"], "sheet": info.get("sheet"), "header_row": info["header_row"],
        "columns": {f: str(headers[i]).strip() for f, i in mapping.items()},
        "unmapped_columns": [str(u) for u in info["unmapped"]],
        "unmapped_columns_go_to": a.extra_columns, "duplicate_columns": [str(u) for u in info["duplicates"]],
        "date_order": info["date_order"], "time_zone": (getattr(tz, "key", None) or (str(tz) if tz else None)),
        "floating": a.floating, "zones_written": sorted(zones_all),
        "events": len(events), "all_day": all_day, "timed": len(events) - all_day, "repeating": len(repeating),
        "with_reminder": reminders, "skipped": [{"row": r, "title": t, "reason": w} for r, t, w in skipped],
        "ignored_rows": [{"row": r, "text": t, "reason": w} for r, t, w in ignored],
        "notes": [{"row": r, "title": t, "note": n} for r, t, n in notes], "warnings": warnings,
        "outputs": outputs,
        "first_events": [{"row": e.row, "title": e.summary, "start": show(e.start),
                          "end": show(e.end - dt.timedelta(days=1) if e.all_day else
                                      (e.end.astimezone(e.start.tzinfo) if e.start.tzinfo else e.end)),
                          "all_day": e.all_day, "repeat": describe_rule(e.rrule, getattr(e.start, "tzinfo", None)) if e.rrule else ""}
                         for e in events[:8]],
    }
    md = [f"**Done:** {len(events)} events written to " + ", ".join(f"`{o['path']}`" for o in outputs), ""]
    md.append(md_table(["", "Count"], [["Rows read as events", len(events)], ["All-day", all_day],
                                       ["Timed", len(events) - all_day], ["Repeating", len(repeating)],
                                       ["With a reminder", reminders], ["Rows skipped", len(skipped)]]))
    md.append("")
    md.append(f"Time zone: {data['time_zone'] or ('floating (no zone)' if a.floating else 'from the sheet')}"
              + (f"; VTIMEZONE written for {', '.join(sorted(zones_all))}" if zones_all else ""))
    if info["date_order_note"]:
        md.append(info["date_order_note"])
    elif info["date_order"]:
        md.append(f"Slash dates read as {'month/day/year' if info['date_order'] == 'mdy' else 'day/month/year'} "
                  "(from --date-order).")
    md += ["", "**Columns used:**", "", md_table(["Field", "Column"], col_rows)]
    if info["unmapped"]:
        md.append("")
        md.append("Other columns (" + ", ".join(f"'{u}'" for u in info["unmapped"]) + ") " +
                  ("were added to each event's description." if a.extra_columns == "description" else "were left out."))
    if info["duplicates"]:
        md.append("Left out because another column already gives that field: " +
                  ", ".join(f"'{u}'" for u in info["duplicates"]) + " (use --map to choose differently).")
    md += ["", "**First events (check these):**", "",
           md_table(["Row", "Title", "Start", "End", "Repeats"],
                    [[e["row"], e["title"], e["start"], e["end"] + (" (all day)" if e["all_day"] else ""),
                      e["repeat"]] for e in data["first_events"]])]
    if ignored:
        md += ["", "**Rows left out (not events):**", ""] + [f"- Row {r} ({t}): {w}" for r, t, w in ignored]
    if skipped:
        md += ["", "**Skipped rows:**", ""] + [f"- Row {r} ({t}): {w}" for r, t, w in skipped]
    if notes:
        grouped = {}
        for r, t, n in notes:
            grouped.setdefault(n if n in COMMON_NOTES else (r, n), []).append((r, t, n))
        lines = []
        for key, items in grouped.items():
            if isinstance(key, str) and len(items) > 2:
                rows_txt = ", ".join(str(r) for r, _, _ in items[:12]) + (" ..." if len(items) > 12 else "")
                lines.append(f"- {len(items)} events ({'rows ' + rows_txt}): {key}"
                             + (f" ({a.duration:g} minutes; --duration to change)" if key == NO_END else ""))
            else:
                lines += [f"- Row {r} ({t}): {n}" for r, t, n in items]
        md += ["", "**Changes made:**", ""] + lines[:40]
        if len(lines) > 40:
            md.append(f"- ...and {len(lines) - 40} more (see --json)")
    if warnings:
        md += ["", "**Warnings:**", ""] + [f"- {w}" for w in warnings]
    if reminders:
        md += ["", "Note: Google Calendar ignores reminders inside imported files; Apple Calendar and Outlook keep them."]
    md += ["", "Next: import the file (see references/import-guides.md): Google Calendar > Settings > Import & export; "
               "Apple Calendar > File > Import; Outlook > Add calendar > Upload from file."]
    emit("\n".join(md), data, a.json)


if __name__ == "__main__":
    for _s in (sys.stdout, sys.stderr):  # Windows pipes default to cp1252, which can't print emoji
        if hasattr(_s, "reconfigure"):
            _s.reconfigure(encoding="utf-8", errors="replace")
    run(main)
