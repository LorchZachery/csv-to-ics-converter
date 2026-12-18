# Troubleshooting calendar imports

Start with `python3 scripts/check_ics.py FILE.ics`. Then `--fix` writes `FILE-fixed.ics` with every fix it could make marked "yes".

## "It won't import" / "Processed 0 of N events"

| Cause | check_ics finding | Fix |
|---|---|---|
| Already imported (Google skips events it has) | none | Look in the calendar; import into a new calendar to start over |
| File over 1 MB (Google: "temporarily unavailable") | too-big-for-google | `--split 500` |
| A .zip from Google export | not an .ics | Unzip, import each .ics |
| Lines the app can't read, cut-off file | unreadable-line | `--fix` drops bad lines and closes open blocks |
| Events with no start, end before start | no-dtstart, end-before-start | `--fix` removes / swaps |
| Several events with the same UID | duplicate-uid | `--fix` gives each its own UID |
| Old vCalendar 1.0 (.vcs) | vcalendar-1 | `to_spreadsheet.py`, then `to_ics.py` |
| Reminder block missing ACTION/TRIGGER (Outlook) | bad-alarm | `--fix` removes it |
| Spreadsheet saved as .xls/.numbers | to_ics says so | Save as .xlsx or .csv |

## "Outlook opens it as a meeting invite"

METHOD:REQUEST (or CANCEL) in the file. `--fix` changes it to PUBLISH.

## "Events are at the wrong time"

- The spreadsheet times were converted with the wrong `--tz`. Convert again with the zone the times were written in (see time-zones.md).
- Day and month swapped (March 4 shows as April 3): convert again with the right `--date-order`.
- The .ics names a zone the app doesn't know and has no definition (unknown-tz): `--replace-tz "Name=Zone"`.
- The .ics uses a zone without a VTIMEZONE (missing-vtimezone): Outlook may shift it; `--fix` adds the definition.
- Times written as floating: Google uses the calendar's zone. Check Google Calendar > Settings > Time zone.
- Everything off by exactly the gap between two zones: the computer's or the calendar's own zone setting is wrong, not the file.

## "Repeating events show only once" / "repeat stops early"

- The source app exported each occurrence separately (Google mentions this); nothing to fix in the file.
- Repeat end (UNTIL) is the wrong type for the start (until-type): `--fix`.
- The sheet's Repeat text wasn't understood: to_ics stops and lists the row; see spreadsheet-columns.md for accepted wording.

## "All-day events are one day short / show nothing"

An all-day event in .ics ends on the day **after** its last day. `to_ics.py` handles it (the sheet's End Date is the last day). Files from other tools sometimes end on the start day (zero-all-day): `--fix` moves the end to the next day.

## "I got duplicates"

- Same file imported twice into Apple or Outlook: delete the calendar and import once.
- Merging exports from two accounts: `check_ics.py a.ics b.ics -o merged.ics --drop-duplicates` keeps one copy of events with the same title, start and end.

## "Accents or emoji look wrong"

to_ics writes UTF-8, which every current app reads. If a CSV from Excel shows "CafÃ©" before conversion, it was saved in another encoding; the scripts detect UTF-8, UTF-16 and Windows-1252 and say which they used.

## Finding codes

unreadable-line, line-endings, long-lines, vcalendar-1, no-version, no-prodid, method, no-events, unknown-tz, missing-vtimezone, bad-vtimezone, no-uid, no-dtstamp, no-dtstart, bad-dtstart, mixed-types, zero-all-day, end-before-start, odd-year, rrule-parts, until-type, bad-rrule, bad-alarm, no-title, duplicate-uid, too-big-for-google, encoding, tz, replaced-tz, merged-same-uid, merged-duplicates, tz-conflict.
