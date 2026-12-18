# CSV to ICS Converter: Excel to ICS, ICS to Excel, Import a Spreadsheet into Google Calendar, Outlook or iPhone

An open-source **AI agent skill for Claude, ChatGPT and Codex** that turns spreadsheets into calendar files and calendar files into spreadsheets. Give your AI assistant a `.csv`, Excel `.xlsx` or `.ics` file and ask in plain words: put this game schedule in my calendar, import this Excel list into Google Calendar, add my class schedule to my iPhone, export my Outlook calendar to Excel, why won't this .ics import?

Getting calendar files right is fiddly: time zones, daylight saving changes, all-day events that end "the day after", repeating events, US versus European dates. A chat assistant that writes an .ics by hand gets some of it wrong, and you find out after 200 events land an hour off. This skill gives it **tested Python scripts** that read the real file, show a preview of the first events to check, and report every change they made.

[Guide and FAQ on lorchlabs.com](https://lorchlabs.com/skills/csv-to-ics-converter)

Works with **Claude Code, Claude.ai, ChatGPT, OpenAI Codex, Cursor, GitHub Copilot, Gemini CLI** and any agent that supports the open [Agent Skills](https://agentskills.io) format. The scripts are plain Python 3.9+ with no dependencies, and work offline.

## Questions it answers

### How do I convert CSV to ICS? How do I convert Excel to ICS?
`to_ics.py schedule.xlsx --tz America/New_York` (or a `.csv`). It finds the column names (Subject, Title, Event; Date, Start Date; Start Time; End; All Day; Location; Description; Repeat; Reminder and many more), even below a title row, and reads ISO, US, European, month-name and Excel dates and times like `9am`, `21:00` or `9:00-10:30` in one cell. A preview of the first events shows exactly what will land in your calendar. Columns it doesn't know go into each event's description instead of disappearing.

### How do I import Excel into Google Calendar?
Convert it to `.ics` (above), then in Google Calendar on a computer: **Settings > Import & export > Import**. The .ics keeps time zones and repeating events, which Google's own CSV import can't. Files over Google's 1 MB limit are split with `--split`.

### How do I add a spreadsheet schedule to Outlook or my iPhone?
Same `.ics`. Outlook: **Add calendar > Upload from file**. Mac Calendar: **File > Import**. iPhone: email it to yourself, tap the attachment and **Add All**. Step-by-step guides for every app are in [import-guides.md](skills/csv-to-ics-converter/references/import-guides.md).

### How do I convert a spreadsheet to a calendar?
Any spreadsheet with a date column works: a game schedule, a class schedule, a shift rota, a list of deadlines. Each row becomes an event; a date without a time becomes an all-day event, TBD times become all-day placeholders, and rows like BYE are left out and listed. Build titles from several columns with `--title "{Away} at {Home}"`. Exported Google Sheets (File > Download > .xlsx or .csv) work the same way.

### Can it make repeating events?
Yes. Write the repeat in plain words in a Repeat column: `weekly`, `every other week`, `weekdays`, `MWF`, `every Monday and Wednesday`, `monthly on the 2nd Tuesday`, `last Friday of every month`, `yearly`, with a Repeat Until date or a count. Any iCalendar RRULE works too. Class schedules with a Days column (`MWF`, `TR`) just work.

### How do I convert or import an ICS file to Excel?
`to_spreadsheet.py calendar.ics` writes a real `.xlsx` with sortable dates and times, one row per event with repeats described in words. Add `--expand --from 2027-03-01 --until 2027-03-31` for one row per occurrence (moved and cancelled occurrences applied) and an Hours column, handy for timesheets and billing. `--tz` puts every time in one zone. `-o calendar.csv` writes CSV instead.

### Why won't my .ics file import? Why are my events at the wrong time?
`check_ics.py calendar.ics` lists what Google, Apple and Outlook choke on: cut-off files, unreadable lines, unknown or undefined time zones, events that end before they start, duplicate event IDs, Outlook "meeting invite" files, repeat rules that apps misread, zero-length all-day events, files over 1 MB. `--fix` writes a repaired copy and marks each fix.

### How do I merge several .ics files into one?
`check_ics.py work.ics family.ics sports.ics -o everything.ics`. Events that appear in more than one file are kept once.

A **CSV to ICS converter**, **Excel to calendar converter** and **ICS file viewer** your AI assistant can run on your own files, with nothing uploaded to a website. Looking for an Excel to ICS converter online, free? This one is free and open source, and it runs on your computer instead of asking you to upload your schedule.

## Example output

`to_ics.py schedule.csv --tz America/Los_Angeles`:

```text
**Done:** 6 events written to `schedule.ics`

| Rows read as events | 6 |   All-day 1 · Timed 5 · Repeating 2 · With a reminder 2 · Skipped 0

Time zone: America/Los_Angeles; VTIMEZONE written for America/Los_Angeles
Slash dates read as month/day/year (some dates only fit that order).

| Row | Title           | Start                    | End                      | Repeats                         |
| 2   | Team standup    | 2027-01-05 09:00 PT      | 2027-01-05 09:15 PT      | Every weekday until 2027-03-31  |
| 3   | Company offsite | 2027-03-15               | 2027-03-17 (all day)     |                                 |
| 4   | Late shift      | 2027-01-08 22:00 PT      | 2027-01-09 02:00 PT      |                                 |
| 5   | Board meeting   | 2027-01-20 14:00 PT      | 2027-01-20 16:00 PT      | Every month on third Wednesday  |

Changes made:
- Row 4 (Late shift): ends after midnight: end moved to the next day
- Row 7 (Day light): start 02:30 doesn't exist on 2027-03-14 (clocks jump forward); calendars will show it one hour later
```

## Install

### Claude Code

```text
/plugin marketplace add LorchZachery/csv-to-ics-converter
/plugin install csv-to-ics-converter@csv-to-ics-converter
```

### Codex, Cursor, GitHub Copilot, Gemini CLI and other agents

```bash
npx skills add LorchZachery/csv-to-ics-converter
```

This uses the open-source [`skills`](https://github.com/vercel-labs/skills) installer (needs Node.js) and asks which agents to install for.

### Claude.ai and the Claude desktop app

1. Download `csv-to-ics-converter.zip` from this repo's [Releases](https://github.com/LorchZachery/csv-to-ics-converter/releases) page.
2. In Claude, open **Customize > Skills** (on some plans and versions this is under **Settings**), choose **Add**, then **Upload skill**, and select the zip.
3. Turn the skill on. Skills need code execution enabled; on Team and Enterprise plans an admin may need to allow uploads.

### ChatGPT

1. Download `csv-to-ics-converter.zip` from [Releases](https://github.com/LorchZachery/csv-to-ics-converter/releases).
2. In ChatGPT, open **Skills** (at the time of writing: **Plugins** in the sidebar, then the **Skills** tab), choose **Add**, then **Upload from your computer**.
3. Skills in ChatGPT are currently available on Business, Enterprise, Healthcare and Edu workspaces, and a workspace admin may need to enable skill uploads. Menu names change; check OpenAI's help center if yours differ.

### Remote MCP server: ChatGPT, Claude and other apps, nothing to install

The same scripts also run as a free remote MCP server. No account, no sign-in:

```text
https://calendar-mcp.lorchlabs.com/mcp
```

- **ChatGPT**: open **Plugins**, choose **+**, then **Add custom MCP server**, paste the URL and pick **No authentication**.
- **Claude**: **Customize > Connectors > Add custom connector**, paste the URL, choose **No sign-in**.
- **Claude Code**: `claude mcp add --transport http csv-to-ics-converter https://calendar-mcp.lorchlabs.com/mcp`
- **Codex**: `codex mcp add csv-to-ics-converter --url https://calendar-mcp.lorchlabs.com/mcp`

Files are processed in memory and deleted when the tool finishes. Setup for VS Code, Cursor and other clients: [lorchlabs.com/mcp](https://lorchlabs.com/mcp).

### Manual install

Copy the `skills/csv-to-ics-converter` folder into your agent's skills folder (for example `~/.claude/skills/` for Claude Code).

## How to use it

Attach or point to your file and just ask, for example:

- "Put this soccer schedule in my Google Calendar. Games are in Denver time."
- "Turn my class schedule spreadsheet into a calendar for my iPhone."
- "Convert this Excel list of shifts to an ICS file for Outlook."
- "Export my work calendar to Excel and total my meeting hours for March."
- "This .ics file won't import into Google. What's wrong with it?"
- "Merge these three calendar files into one."

## The scripts

All in `skills/csv-to-ics-converter/scripts/`, Python 3.9+ standard library only, each with `--help`, a markdown report by default and `--json`:

| Script | What it does |
|---|---|
| `info.py` | Inspect a spreadsheet (columns found, date order, time zone needed, preview) or an .ics (events, dates, zones, repeats, problems) |
| `to_ics.py` | Spreadsheet (CSV, TSV, XLSX) to .ics: time zones, all-day and multi-day events, repeats, reminders, one file per calendar, splitting big files |
| `to_spreadsheet.py` | .ics to Excel .xlsx or CSV, one row per event or per occurrence, or Google Calendar / Outlook import CSV |
| `check_ics.py` | Check .ics files for import problems, fix them, merge several files, split big ones |

Every script writes a new file and never overwrites its input.

Run the tests with `python3 -m unittest discover -s tests` (or `python3 -m pytest -q`). They cover Google, Outlook/Exchange and custom-time-zone .ics files, moved and cancelled occurrences, daylight saving gaps, ambiguous dates, Excel serial dates, class schedules, every repeat wording in the docs, broken files and merges. The repeat-rule expansion was checked against the `dateutil` and `recurring-ical-events` libraries.

## FAQ

**Does it upload my calendar anywhere?**
No. The scripts run on your computer (or in your AI tool's sandbox) and make no network requests. Online "CSV to ICS" converters ask you to upload your schedule; this doesn't.

**Which time zone should I give it?**
The zone the times in your spreadsheet are written in. A game at 6 PM in Denver is `--tz America/Denver`, and a parent in New York will see it at 8 PM. More in [time-zones.md](skills/csv-to-ics-converter/references/time-zones.md).

**Why does my all-day event's end date look one day later in the .ics?**
That's how the iCalendar standard works: an all-day event ends at the start of the next day. In the spreadsheet you write the last day; the script adds the day.

**Will reminders work?**
In Apple Calendar and Outlook, yes. Google Calendar usually ignores reminders in imported files; set notifications in Google afterwards.

**Does it send meeting invitations?**
No. The files never include attendees and are marked as a published calendar, so importing them doesn't email anyone.

**Can I use Google Calendar's CSV import instead?**
`to_spreadsheet.py --to google` writes that format, but Google's CSV can't hold time zones, repeating events or reminders. The .ics is better.

**Does it work with Numbers or old .xls files?**
Save them as .xlsx or .csv first.

## License

[MIT](LICENSE)

More free skills from Lorch Labs: [Wrapped for any app (Netflix, Strava, YouTube and more)](https://github.com/LorchZachery/wrapped-anything) · [Spotify all-time stats](https://github.com/LorchZachery/spotify-all-time-stats) · [Photo date fixer (Google Takeout dates, sort by date taken)](https://github.com/LorchZachery/photo-date-fixer) · [VCF contacts converter (CSV to VCF, merge duplicates)](https://github.com/LorchZachery/vcf-contacts-converter) · [GPX file fixer](https://github.com/LorchZachery/gpx-file-fixer) · [Printable topo map](https://github.com/LorchZachery/printable-topo-map) · [Backcountry trip planner](https://github.com/LorchZachery/backcountry-trip-planner) · [App store age verification](https://github.com/LorchZachery/app-store-age-verification) · [App business review](https://github.com/LorchZachery/app-business-review) · [Android developer verification](https://github.com/LorchZachery/android-developer-verification)

<sub>Made by Lorch Labs LLC · [lorchlabs.com](https://lorchlabs.com) · [admin@lorchlabs.com](mailto:admin@lorchlabs.com)</sub>
