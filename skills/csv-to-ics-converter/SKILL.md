---
name: csv-to-ics-converter
description: Spreadsheet to calendar converter that runs tested scripts on real files instead of writing calendar code by hand. Converts CSV to ICS and Excel to ICS with correct time zones, all-day events, repeating events (weekly, MWF class days, 2nd Tuesday, repeat until) and reminders, so a game, class, shift or event schedule imports into Google Calendar, Apple Calendar on iPhone and Mac, and Outlook. Converts ICS to Excel or CSV, one row per event or per occurrence, with meeting hours totals, and writes Google Calendar and Outlook CSV. Checks and fixes .ics files that won't import or show the wrong time, and merges .ics files. Use when someone wants to convert CSV to ICS, Excel to ICS or ICS to Excel, import Excel into Google Calendar, put a spreadsheet schedule in their calendar, add a schedule to Outlook or iPhone, total meeting hours from a calendar, or asks why a calendar file won't import.
license: MIT
compatibility: Python 3.9+ standard library with its time zone database (macOS, Linux; on Windows install the tzdata package from PyPI once). Works offline; no account, no upload.
metadata:
  author: Lorch Labs LLC
  version: "1.1.0"
---

# CSV to ICS Converter

Turn spreadsheets into calendar files and calendar files into spreadsheets with deterministic scripts. Calendars hold dozens to thousands of events with time zones, daylight saving changes and repeat rules: **never write an .ics or a calendar CSV by hand in the chat, and never convert times in your head**. Run the scripts and report what they printed.

## Ground rules (always)

- **Inspect first.** Run `info.py` on every input. It shows which column became which event field, how dates are written, whether times need a time zone, and a preview of the first events.
- **Ask what changes the result, and only that:**
  - **Time zone** of the times in the sheet, if they have times (`--tz America/New_York`). Never guess it from the sandbox clock. If the user already said where they are, use that zone and say so.
  - **Date order** when `info.py` says dates like 03/04/2027 are ambiguous (`--date-order mdy` for US, `dmy` for most other places).
  - **Which app** the calendar is going to (Google, Apple, Outlook), only to pick the import steps or CSV flavor.
- **Never change the user's file.** Scripts write a new file next to the input (or `-o`), never replacing a file already there (they add " (2)"). Give the user the output path.
- **Report every change and warning**: rows skipped and why, overnight events moved to the next day, events with no end that got the default length, times that fall in a daylight saving gap, unrecognized columns. Never summarize a warning away.
- **Show the preview table** the script prints so the user can check a few events before importing. Catching a wrong time zone or swapped day/month there saves deleting hundreds of events later.
- **Calendars are personal data.** Work on the files locally. Show a few example rows, not the whole schedule.

## Running the scripts

Scripts are in `scripts/` next to this file and need only Python 3.9+. Paths are relative to this skill's folder, for example `python3 scripts/info.py ~/Downloads/schedule.xlsx`. Every script has `--help`, prints a markdown report by default and JSON with `--json`. Exit code 0 is success; 1 is bad input or arguments, and the message says what to do (for example which flag is missing). On Windows, use `py` (or `python`) if `python3` isn't found.

**The user didn't say where the file is?** Don't ask for a path. Run `info.py` with no file (or `find_files.py`, with a folder to look in another place): it lists the likely files in Downloads, Desktop and Documents, newest first, with the next command. Name the one you are about to use, so the user can say if it's the wrong one. It reads only file names and the names inside zips.

Inputs: `.csv`, `.tsv`, `.txt` (comma, semicolon, tab or pipe separated, any encoding), Excel `.xlsx` (first sheet or `--sheet NAME`), and `.ics` / iCalendar from Google, Apple, Outlook, Exchange, Teams and most apps. Old `.xls` and Numbers files must be saved as .xlsx or .csv first.

No code execution available? Explain what the script would do and point the user to the repository; don't hand-write an .ics.

## Which script for which request

| The user says | Run |
|---|---|
| "Convert this CSV/Excel to ICS", "import my spreadsheet into Google Calendar / Outlook / iPhone" | `info.py FILE`, then `to_ics.py FILE --tz ZONE` |
| "Make these repeat every week until June", "class schedule MWF" | put the repeat in a Repeat column (see `references/spreadsheet-columns.md`), then `to_ics.py` |
| "Convert this ICS to Excel", "export my calendar to a spreadsheet" | `to_spreadsheet.py FILE.ics` (writes .xlsx) or `-o out.csv` |
| "List every meeting in March", "how many hours did I spend in meetings" | `to_spreadsheet.py FILE.ics --expand --from 2027-03-01 --until 2027-03-31 --tz ZONE`; quote the report's **busy** hours (cancelled, Free and all-day are listed apart, not added in) |
| "I need Google Calendar's CSV format" / "Outlook CSV" | `to_spreadsheet.py FILE.ics --to google --tz ZONE -o google.csv` / `--to outlook` |
| "This .ics won't import", "events show at the wrong time", "Outlook opens it as an invite" | `check_ics.py FILE.ics`, then `check_ics.py FILE.ics --fix` |
| "Merge these calendars into one file" | `check_ics.py A.ics B.ics -o merged.ics` (add `--drop-duplicates` for copies with different IDs) |
| "Google says temporarily unavailable" / file over 1 MB | `to_ics.py ... --split 500` or `check_ics.py FILE.ics --split 500` |

## Spreadsheet to calendar (to_ics.py)

1. **Inspect**: `python3 scripts/info.py FILE`. Read "Columns", "Dates", "Times" and "Before converting".
2. **Fix the column mapping if needed.** Read every line under "Before converting": it flags a title column that holds only numbers ("Game #"), Home/Away columns, and a second title-like column, each with the exact flag to use. Columns are matched by name (Subject, Title, Event; Date, Start Date; Start Time; End; All Day; Location; Description; Time Zone; Repeat; Repeat Until; Reminder; Calendar...). A "Date | Start | End" layout where Start and End hold times is handled. If a column was missed or misread: `--map "Opponent=summary" --map "Kickoff=start_time"`, or `--map "Notes=skip"`. Field names are in `references/spreadsheet-columns.md`. Columns it doesn't recognize go into each event's description (`--extra-columns skip` to drop them).
3. **Convert**: `python3 scripts/to_ics.py FILE --tz ZONE [-o out.ics]`. Useful options: `--title "{Away} at {Home}"` (build titles from columns), `--date-order mdy|dmy`, `--duration 90` (minutes for events with no end, default 60), `--reminder 30`, `--name "Soccer 2027"` (calendar name), `--split-by-calendar` (one file per value of a Calendar column), `--split N`, `--floating` (same clock time in every zone; only when the user asks), `--header-row`, `--sheet`.
4. **Rows that can't be read stop the run** and are listed with the reason. Fix the mapping or the cell, or rerun with `--allow-skips` if the user is fine leaving them out.
5. **Report** in this shape:

```markdown
**Done:** <N> events in `<path>` (<all-day>, <repeating>, time zone <zone>)

| Row | Title | Start | End | Repeats |
|---|---|---|---|---|
<first rows from the script's preview>

- <each change and warning the script listed, in plain words>

Next: <import steps for their app from references/import-guides.md>
```

Rules the script applies (tell the user when they matter): a date with no time is an all-day event; a time of TBD/TBA makes an all-day placeholder titled "(time TBD)"; rows marked BYE, "no game" or "no class", and note rows with no date, are left out and listed; on a repeating row, an End Date column (a term or season end) is read as the last day of the repeat; a repeating event that starts on a day its repeat skips moves to the first matching day; a weekday written next to a date that disagrees with it ("Sat 3/14/27", a Sunday) is flagged; an event with no end gets the default length in real time, also across a clock change; an all-day event's last day is inclusive in the sheet (the .ics stores the day after, as the standard requires); an end time earlier than the start time means the event ends the next day; a "Repeat until" date includes that whole day; ISO, US, European, month-name and Excel serial dates are all read; dates with no year ("Jan 8", "Sat 1/8") get one from the other rows, the weekdays or the next time round, and the report says which (`--year` sets the first date's year); a Birthday column makes yearly all-day events titled "NAME's birthday"; a "Shift" column that holds times ("7a-3p", OFF) is read as the time, not the title; times like 9, 9am, 9:30 PM, 21:00, noon and ranges like "9-10:30am" in one cell are read. Each event gets an ID built from its title, start and location (or the sheet's ID column), so importing the same file twice doesn't double unchanged events in Google Calendar. An edited event gets a new ID, so to replace a whole schedule, suggest importing into a new calendar and deleting the old one.

## Calendar to spreadsheet (to_spreadsheet.py)

- Default: one row per event, repeats described in words ("Every 2 weeks on Tuesday, Thursday until 2027-06-01"), `.xlsx` with real dates and times Excel can sort and filter. `-o file.csv` writes UTF-8 CSV.
- `--expand` lists every occurrence (with moved and cancelled occurrences applied) between `--from` and `--until`. Without `--until` it stops one year after the last event and says so.
- `--tz ZONE` shows all times in one zone; otherwise each event keeps its own zone, named in the Time Zone column.
- `--to google` / `--to outlook` write those apps' import CSV (US M/D/YYYY dates, always expanded). Warn the user: those CSVs can't carry time zones, repeats or reminders, so an .ics import is better when it's available.
- Several .ics files can be combined into one sheet: `to_spreadsheet.py a.ics b.ics -o all.xlsx` (Calendar column says which file).

## Checking and fixing .ics files (check_ics.py)

Reports, by severity, what makes apps reject or misplace events: lines it can't read, files cut off, events without a start, end before start, unknown time zones, time zones without a definition (Outlook shifts those), METHOD:REQUEST (Outlook opens it as an invite), repeat end dates of the wrong type, duplicate IDs (Google keeps only one), zero-length all-day events, reminders without a trigger, old vCalendar 1.0 files, files over Google's 1 MB limit. `--fix` writes `<name>-fixed.ics` and marks each fix. Exit code 2 means errors were found and not fixed. An unknown time zone can't be guessed: ask the user which zone it is and pass `--replace-tz "Old Name=America/Chicago"`. Explanations and app-specific causes are in `references/troubleshooting.md`.

## References

- `references/spreadsheet-columns.md`: every field, the column names that map to it, date, time, repeat and reminder formats, sample layouts.
- `references/import-guides.md`: importing into Google Calendar, Apple Calendar (Mac, iPhone, iPad), Outlook (Windows, Mac, web) and others; exporting .ics from each.
- `references/time-zones.md`: picking the zone, daylight saving gaps, floating times, Windows zone names, what each app does with zones.
- `references/troubleshooting.md`: "won't import", "wrong time", "events missing", "duplicates", and what each check_ics finding means.
