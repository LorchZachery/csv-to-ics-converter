#!/usr/bin/env python3
"""Convert .ics calendar files to a spreadsheet: Excel .xlsx, CSV, or the CSV formats Google Calendar and
Outlook import.

One row per event (repeats described in words), or with --expand one row per occurrence in a date range.
Times are shown in each event's own time zone, or all in one zone with --tz.

Examples:
  python3 scripts/to_spreadsheet.py calendar.ics                       # -> calendar.xlsx
  python3 scripts/to_spreadsheet.py work.ics -o work.csv --tz America/Chicago
  python3 scripts/to_spreadsheet.py team.ics --expand --from 2027-01-01 --until 2027-03-31 -o q1.xlsx
  python3 scripts/to_spreadsheet.py export.ics --to google --tz Europe/London -o google-import.csv
"""
import argparse
import datetime as dt
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from icskit import (CalError, UTC, calendar_events, free_path, describe_rule, emit, expand_events, get_zone, md_table,
                    read_calendar_file, resolve_zone_name, run, show, zone_label, zone_db_missing)
from sheetkit import write_csv, write_xlsx

PLAIN = ["Title", "Start Date", "Start Time", "End Date", "End Time", "All Day", "Hours", "Time Zone", "Location",
         "Description", "Repeats", "Show As", "Organizer", "Attendees", "Categories", "Status", "Calendar", "UID"]
GOOGLE = ["Subject", "Start Date", "Start Time", "End Date", "End Time", "All Day Event", "Description", "Location",
          "Private"]
OUTLOOK = ["Subject", "Start Date", "Start Time", "End Date", "End Time", "All day event", "Reminder on/off",
           "Reminder Date", "Reminder Time", "Meeting Organizer", "Required Attendees", "Optional Attendees",
           "Meeting Resources", "Billing Information", "Categories", "Description", "Location", "Mileage",
           "Priority", "Private", "Sensitivity", "Show time as"]


def parse_day(s, flag):
    try:
        return dt.date.fromisoformat(s)
    except ValueError:
        raise CalError(f"{flag} needs a date like 2027-01-31, got '{s}'")


def to_display(v, tz):
    if isinstance(v, dt.datetime) and v.tzinfo is not None and tz is not None:
        return v.astimezone(tz)
    return v


def us_date(d):
    return f"{d.month}/{d.day}/{d.year}"


def us_time(t):
    return t.strftime("%I:%M %p").lstrip("0")


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("inputs", nargs="+", help=".ics files (several are combined into one sheet)")
    ap.add_argument("-o", "--output", help="output path; .xlsx or .csv (default: first input name + .xlsx)")
    ap.add_argument("--to", choices=["xlsx", "csv", "google", "outlook"],
                    help="xlsx (default), csv, google (Google Calendar import CSV) or outlook (Outlook import CSV)")
    ap.add_argument("--tz", help="show every time in this zone (IANA name like America/New_York). Default: each "
                                 "event's own zone, listed in a Time Zone column")
    ap.add_argument("--expand", action="store_true", help="one row per occurrence of repeating events")
    ap.add_argument("--from", dest="date_from", help="only events on or after this date (YYYY-MM-DD)")
    ap.add_argument("--until", help="only events on or before this date (YYYY-MM-DD)")
    ap.add_argument("--skip-cancelled", action="store_true", help="leave out events marked cancelled")
    ap.add_argument("--json", action="store_true", help="JSON report instead of markdown")
    a = ap.parse_args()

    fmt = a.to or ("csv" if a.output and a.output.lower().endswith(".csv") else "xlsx")
    if fmt in ("google", "outlook") and a.output and not a.output.lower().endswith(".csv"):
        raise CalError(f"--to {fmt} writes a CSV file; give -o a .csv name.")
    if fmt == "xlsx" and a.output and a.output.lower().endswith(".csv"):
        raise CalError("-o ends in .csv but --to xlsx was asked for.")
    tz = None
    if a.tz:
        iana, fixed, _ = resolve_zone_name(a.tz)
        tz = get_zone(iana) if iana else fixed
        if tz is None:
            if zone_db_missing():
                raise CalError("This Python has no time zone database (common on Windows): install the tzdata package from PyPI.")
            raise CalError(f"Unknown time zone '{a.tz}'.")
    expand = a.expand or fmt in ("google", "outlook")
    d_from = parse_day(a.date_from, "--from") if a.date_from else None
    d_until = parse_day(a.until, "--until") if a.until else None
    if d_from and d_until and d_until < d_from:
        raise CalError("--until is before --from.")

    warnings, problems, events = [], [], []
    for path in a.inputs:
        cals, probs, warns, _ = read_calendar_file(path)
        warnings += warns
        problems += [f"{os.path.basename(path)} line {n}: {m}" for n, m in probs]
        for cal in cals:
            events += calendar_events(cal, os.path.basename(path), warnings)
    bad = [e for e in events if e.start is None]
    for e in bad:
        problems.append(f"'{e.summary or e.uid}': " + "; ".join(e.problems))
    good = [e for e in events if e.start is not None]
    if not good:
        raise CalError("No readable events in the input." + (" Problems: " + "; ".join(problems[:5]) if problems else ""))

    if expand:
        if d_until is None:
            last = max(e.start if not isinstance(e.start, dt.datetime) else e.start.date() for e in good)
            first = d_from or min(e.start if not isinstance(e.start, dt.datetime) else e.start.date() for e in good)
            d_until_eff = max(last, first) + dt.timedelta(days=365)
            if any(e.rule and not e.rule.get("UNTIL") and not e.rule.get("COUNT") for e in good):
                warnings.append(f"Some events repeat forever; occurrences listed through {d_until_eff} "
                                "(set --until to change).")
        else:
            d_until_eff = d_until
        wend = dt.datetime.combine(d_until_eff + dt.timedelta(days=2), dt.time(0), tzinfo=UTC)
        wstart = dt.datetime.combine(d_from - dt.timedelta(days=2), dt.time(0), tzinfo=UTC) if d_from else None
        items = expand_events(good, wstart, wend, warnings=warnings)
    else:
        items = [(e, e.start, e.end) for e in good]
        overrides = sum(1 for e in good if e.recurrence_id is not None)
        if overrides:
            warnings.append(f"{overrides} rows are single changed occurrences of repeating events (Repeats column "
                            "says so). Use --expand to see every occurrence in place.")

    rows, kept = [], []
    cancelled = 0
    for e, s, en in items:
        if e.status == "CANCELLED":
            cancelled += 1
            if a.skip_cancelled:
                continue
        s_d, en_d = to_display(s, tz), to_display(en, tz)
        all_day = not isinstance(s_d, dt.datetime)
        sdate = s_d if all_day else s_d.date()
        if all_day:
            last_day = en_d - dt.timedelta(days=1) if en_d > s_d else s_d
        else:
            last_day = en_d.date()
        until_day = d_until
        if d_from and (last_day if all_day else en_d.date()) < d_from:
            continue
        if until_day and sdate > until_day:
            continue
        if expand and not d_until and sdate > d_until_eff:
            continue
        kept.append((e, s_d, en_d, all_day, last_day))
    kept.sort(key=lambda x: (x[1] if x[3] else x[1].date(), dt.time(0) if x[3] else x[1].time()))

    for e, s_d, en_d, all_day, last_day in kept:
        if e.recurrence_id is not None and not expand:
            rep = "Changed occurrence of a repeating event"
        elif e.rule and not expand:
            rep = describe_rule(e.rule, e.tz)
            if e.exdates:
                ex = sorted({(x if not isinstance(x, dt.datetime) else to_display(x, tz or e.tz).date()) for x in e.exdates})
                rep += ", except " + ", ".join(d.isoformat() for d in ex[:6]) + (" ..." if len(ex) > 6 else "")
        elif e.rule or e.recurrence_id is not None:
            rep = "(occurrence)"
        else:
            rep = ""
        if fmt == "google":
            rows.append([e.summary, us_date(s_d if all_day else s_d.date()), "" if all_day else us_time(s_d.time()),
                         us_date(last_day), "" if all_day else us_time(en_d.time()), "True" if all_day else "False",
                         e.description, e.location, "True" if e.private else "False"])
        elif fmt == "outlook":
            rows.append([e.summary, us_date(s_d if all_day else s_d.date()), "" if all_day else us_time(s_d.time()),
                         us_date(en_d if all_day else en_d.date()), "" if all_day else us_time(en_d.time()),
                         "True" if all_day else "False", "True" if e.alarms else "False", "", "", e.organizer,
                         "; ".join(e.attendees), "", "", "", e.categories, e.description, e.location, "", "Normal",
                         "True" if e.private else "False", "Private" if e.private else "Normal",
                         "3" if not all_day else "0"])
        else:
            hours = None
            if not all_day:
                hours = round((en_d - s_d).total_seconds() / 3600, 2) if isinstance(en_d, dt.datetime) else None
            if fmt == "csv":
                sd = (s_d if all_day else s_d.date()).isoformat()
                st = "" if all_day else s_d.strftime("%H:%M")
                ed = last_day.isoformat()
                et = "" if all_day else en_d.strftime("%H:%M")
            else:
                sd = s_d if all_day else s_d.date()
                st = None if all_day else s_d.time()
                ed = last_day
                et = None if all_day else en_d.time()
            zl = "" if all_day else (zone_label(s_d.tzinfo) or "floating")
            rows.append([e.summary, sd, st, ed, et, all_day if fmt == "xlsx" else ("TRUE" if all_day else "FALSE"),
                         hours, zl, e.location, e.description, rep, "Free" if e.free else "Busy", e.organizer, "; ".join(e.attendees),
                         e.categories, e.status.title(), e.calendar, e.uid])

    base = os.path.splitext(a.inputs[0])[0]
    out = a.output or free_path(base + {"xlsx": ".xlsx", "csv": ".csv", "google": "-google.csv", "outlook": "-outlook.csv"}[fmt])
    if os.path.abspath(out) in [os.path.abspath(i) for i in a.inputs]:
        raise CalError("Output would overwrite an input; pick another -o.")
    headers = {"google": GOOGLE, "outlook": OUTLOOK}.get(fmt, PLAIN)
    if fmt == "xlsx":
        write_xlsx(out, headers, rows, widths=[34, 12, 11, 12, 11, 8, 7, 20, 28, 40, 34, 9, 24, 30, 16, 11, 18, 30])
    else:
        write_csv(out, headers, rows, bom=(fmt != "google"))

    timed = [(e, s, en) for e, s, en, ad, _ in kept if not ad and isinstance(en, dt.datetime)]
    hrs = lambda xs: round(sum((en - s).total_seconds() for _, s, en in xs) / 3600, 2)
    busy = [x for x in timed if x[0].status != "CANCELLED" and not x[0].free]
    totals = {"timed_hours_all": hrs(timed), "busy_hours": hrs(busy),
              "cancelled_hours": hrs([x for x in timed if x[0].status == "CANCELLED"]),
              "free_hours": hrs([x for x in timed if x[0].free and x[0].status != "CANCELLED"]),
              "all_day_rows": sum(1 for r in kept if r[3])}
    zones = sorted({zone_label(e.tz) for e in good if e.tz is not None})
    repeating = sum(1 for e in good if e.rule)
    all_day_n = sum(1 for r in kept if r[3])
    data = {"inputs": a.inputs, "output": out, "format": fmt, "rows": len(rows), "events_in_files": len(good),
            "repeating_events": repeating, "expanded": expand, "all_day_rows": all_day_n,
            "time_zones_in_files": zones, "shown_in": zone_label(tz) if tz else "each event's own zone",
            "cancelled": cancelled, "totals": totals, "from": str(d_from or ""), "until": str(d_until or (d_until_eff if expand else "")),
            "problems": problems, "warnings": warnings,
            "first_rows": [{"title": e.summary, "start": show(s), "end": show(l if ad else en)}
                           for e, s, en, ad, l in kept[:8]]}
    md = [f"**Done:** {len(rows)} rows written to `{out}`", "",
          md_table(["", "Count"], [["Events in the file(s)", len(good)], ["Repeating events", repeating],
                                   ["Rows written", len(rows)], ["All-day rows", all_day_n],
                                   ["Cancelled events" + (" (left out)" if a.skip_cancelled else ""), cancelled]]), ""]
    if expand or d_from or d_until:
        md.append(f"Hours (timed rows): **{totals['busy_hours']:g} busy**"
                  + (f", plus {totals['cancelled_hours']:g} cancelled" if totals['cancelled_hours'] else "")
                  + (f", {totals['free_hours']:g} marked Free" if totals['free_hours'] else "")
                  + (f"; {totals['all_day_rows']} all-day row{'' if totals['all_day_rows'] == 1 else 's'} not counted"
                     if totals['all_day_rows'] else "") + ".")
        if not expand and any(e.rule for e, *_ in kept):
            md.append("Repeating events count once here; add --expand to count every occurrence.")
    md.append(f"Times shown in: {data['shown_in']}" + (f" (zones in the file: {', '.join(zones)})" if zones else ""))
    if expand:
        md.append(f"Repeating events expanded to one row per occurrence"
                  + f", {d_from or 'start'} to {d_until or d_until_eff}.")
    md.append("All-day events: End Date is the last day of the event (the .ics stores the day after).")
    if fmt == "google":
        md.append("Google CSV has no time zone column: Google uses the calendar's zone, so the times above are in "
                  + (zone_label(tz) if tz else "each event's own zone (pass --tz with the calendar's zone)") +
                  ". Dates are US style (M/D/YYYY) as Google expects. Repeats, reminders and guests can't go in a "
                  "Google CSV; import the .ics instead to keep them.")
    if fmt == "outlook":
        md.append("Outlook CSV dates are M/D/YYYY (US). On a non-US Windows region, import the .ics instead.")
    md += ["", "**First rows:**", "", md_table(["Title", "Start", "End"],
                                              [[r["title"], r["start"], r["end"]] for r in data["first_rows"]])]
    if problems:
        md += ["", "**Problems in the file (those parts were skipped):**", ""] + [f"- {p}" for p in problems[:30]]
    if warnings:
        md += ["", "**Warnings:**", ""] + [f"- {w}" for w in dict.fromkeys(warnings)]
    emit("\n".join(md), data, a.json)


if __name__ == "__main__":
    for _s in (sys.stdout, sys.stderr):  # Windows pipes default to cp1252, which can't print emoji
        if hasattr(_s, "reconfigure"):
            _s.reconfigure(encoding="utf-8", errors="replace")
    run(main)
