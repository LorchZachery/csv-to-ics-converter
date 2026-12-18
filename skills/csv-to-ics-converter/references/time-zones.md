# Time zones

## Which zone to pass

`--tz` is the zone **the times in the spreadsheet are written in**, not where the person will be when they import. A soccer schedule in Denver uses `--tz America/Denver` even if a parent opens it in New York; calendars then show each game at the right moment in the viewer's own zone.

Use IANA names (Area/City): America/New_York, America/Chicago, America/Denver, America/Phoenix (no daylight saving), America/Los_Angeles, America/Anchorage, Pacific/Honolulu, America/Toronto, America/Halifax, America/Mexico_City, America/Sao_Paulo, Europe/London, Europe/Dublin, Europe/Paris, Europe/Berlin, Europe/Madrid, Europe/Rome, Europe/Amsterdam, Europe/Stockholm, Europe/Athens, Europe/Istanbul, Africa/Johannesburg, Africa/Lagos, Asia/Dubai, Asia/Kolkata, Asia/Singapore, Asia/Shanghai, Asia/Hong_Kong, Asia/Tokyo, Asia/Seoul, Australia/Sydney, Australia/Melbourne, Australia/Brisbane, Australia/Perth, Pacific/Auckland.

Also accepted and reported: Windows names ("Eastern Standard Time", "W. Europe Standard Time"), Outlook display names ("(UTC-05:00) Eastern Time (US & Canada)"), common abbreviations (EST, EDT, ET, CST, PST, GMT, BST, CET, AEST, JST...; ambiguous ones like IST are refused) and fixed offsets (+02:00, UTC-5). A fixed offset does **not** follow daylight saving time; the report warns.

A per-row Time Zone column overrides `--tz` (for travel itineraries, flights, conference schedules across zones). A zone written after a time in the cell ("9:00 AM PST", "2027-03-01T09:00:00Z", "...-05:00") is used for that row.

## Floating times

`--floating` writes times with no zone: every viewer sees the same clock time (9:00 stays 9:00 in Tokyo and London). Right for "take medicine at 8 am wherever I am"; wrong for meetings and games. Google puts floating times in the calendar's own zone. Use it only when the user asks for it.

## Daylight saving time

- Times are stored with their zone, so a weekly 9:00 meeting stays at 9:00 local time across the March and November changes.
- A time that doesn't exist (2:30 AM on the night clocks jump forward) is reported; calendars show it an hour later.
- A time that happens twice (1:30 AM on the night clocks go back) is reported; the first one is used.
- The .ics includes a VTIMEZONE definition for every zone used. Google and Apple read the zone name; Outlook relies on the definition.

## Reading .ics files

Times are read in the zone the file names: IANA names, Windows names (Outlook and Exchange exports), zones defined only inside the file (custom VTIMEZONE blocks with any name), UTC times ending in Z, and floating times (shown in the file's X-WR-TIMEZONE if it has one). An unknown zone with no definition is reported and its times are kept as written; `check_ics.py --replace-tz "Name=America/Chicago"` fixes the file once the user says which zone it is.

`to_spreadsheet.py --tz ZONE` converts every time to one zone, which is what you want for timesheets and "what's on my schedule" lists. Without it each row keeps its own zone, named in the Time Zone column.

## Windows without a time zone database

Python on Windows doesn't ship the zone database. If a script says so, install the `tzdata` package from PyPI once. macOS, Linux and AI sandboxes have it.
