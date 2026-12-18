# Spreadsheet columns

`to_ics.py` and `info.py` match columns by name (case, spaces, underscores and text in brackets don't matter). The column names don't need to be exact: "Event Start Date (MM/DD/YYYY)" is read as the start date. Set any column by hand with `--map "Column name=field"`, or ignore one with `--map "Column name=skip"`.

The column-name row is found automatically in the first 15 rows (title rows above it are fine). Override with `--header-row N`.

## Fields

| Field | Column names recognized | Notes |
|---|---|---|
| `summary` | Subject, Title, Event, Event Name, Summary, Name, Activity, Meeting, Task, Class, Course, Session, Game, Opponent, Shift, Appointment, Topic | Event title. Missing: "(no title)". |
| `start_date` | Start Date, Date, Start, Event Date, From, Begin Date, Day, When | Required. May hold a date and time together. |
| `start_time` | Start Time, Time, From Time, Begin Time, Starts At, Kickoff | May hold a range: "9:00-10:30", "1-3pm". |
| `end_date` | End Date, End, To, Finish Date, Ends, Until Date | For all-day events, the last day of the event. |
| `end_time` | End Time, To Time, Finish Time, Ends At | Earlier than the start time: ends the next day. |
| `all_day` | All Day Event, All Day, All-day, Full Day | TRUE/Yes/X/1. With no column, a row with no time is all-day. |
| `duration` | Duration, Length, Hours, Minutes, Duration (minutes) | Used when there is no end. "90", "1:30", "1h 30m", "2 hours". A bare number is minutes unless the column says hours. |
| `location` | Location, Place, Venue, Where, Address, Room, Field, Site | |
| `description` | Description, Notes, Details, Comments, Agenda | |
| `timezone` | Time Zone, Timezone, TZ, Zone | Per-row zone; overrides `--tz`. |
| `repeat` | Repeat, Repeats, Recurrence, Recurring, RRULE, Frequency, Days, Meeting Days | See "Repeats" below. |
| `repeat_until` | Repeat Until, Until, End Repeat, Recurrence End Date | Last date (inclusive). |
| `repeat_count` | Occurrences, Repeat Count, Number of Occurrences, Times, Count | Total number of events in the series. |
| `reminder` | Reminder, Alarm, Alert, Notification | Minutes before; "15", "1 hour", "1 day". |
| `url` | URL, Link, Website, Meeting Link, Zoom Link | |
| `categories` | Categories, Category, Tags, Type, Label | Comma-separated list. |
| `private` | Private, Sensitivity, Visibility | TRUE/Private: CLASS:PRIVATE. |
| `busy` | Show Time As, Busy, Free/Busy, Availability | "Free": doesn't block time. |
| `status` | Status | Tentative, Cancelled, Confirmed. |
| `uid` | UID, Event ID, ID | Keeps your own stable IDs. |
| `calendar` | Calendar, Calendar Name | With `--split-by-calendar`, one .ics per value. |

Ignored on purpose (Outlook export extras): Reminder on/off, Reminder Date, Reminder Time, Meeting Organizer, Required/Optional Attendees, Meeting Resources, Billing Information, Mileage, Priority. Attendees are never added: an .ics with attendees makes Outlook send invitations.

## Dates

- ISO: `2027-01-05`, `2027-01-05 14:30`, `2027-01-05T14:30:00Z` (UTC), `2027-01-05T14:30:00-05:00`.
- Slash, dot and dash dates: `1/5/2027`, `05.01.2027`, `5-1-27`. Whether 03/04 is March 4 or 3 April is decided by the file: if any date has a first number over 12 it's day/month, a second number over 12 means month/day. If no date settles it, the script stops and asks for `--date-order mdy` (US) or `--date-order dmy`.
- Month names: `Jan 5, 2027`, `January 5 2027`, `5 January 2027`, `5-Jan-27`, `Monday, January 5, 2027`.
- Excel date cells (serial numbers), including Mac 1904-based workbooks.
- Two-digit years: 00-69 are 2000s, 70-99 are 1900s.
- A zone after the time works: `1/5/2027 9:00 AM EST`, `2027-01-05 09:00 Europe/Paris`.

## Times

`9`, `9am`, `9 a.m.`, `9:30 PM`, `21:00`, `0930`, `14h30`, `noon`, `midnight`, Excel time cells. Ranges in one cell: `9:00-10:30`, `9am – 11am`, `1-3pm` (both pm), `11-1pm` (11 am to 1 pm), `9:00 AM to 10:30 AM`.

## Repeats

| Write | Means |
|---|---|
| daily, every day | every day |
| weekly, every week | same weekday every week |
| biweekly, every other week, every 2 weeks, fortnightly | every 2 weeks |
| weekdays, Mon-Fri | Monday to Friday |
| every Monday and Wednesday, Mon/Wed/Fri, Thursdays | those days every week |
| MWF, TR, TTh, TuTh, Tu/Th, M W, M/W/F, M-W-F, W, Sa, Su | class-schedule codes: M T W R F S U, or two letters Mo Tu We Th Fr Sa Su ("SU" is Sunday) |
| TBA, TBD, online, arranged | no repeat |
| every other week on Tue, Thu | every 2 weeks on those days |
| monthly, every month | same day of the month (skips months without that day, as calendars do) |
| monthly on the 15th | day 15 each month |
| monthly on the 2nd Tuesday, last Friday of every month | that weekday each month |
| quarterly, every 3 months, every 6 months | |
| yearly, annually | |
| FREQ=WEEKLY;BYDAY=MO,WE;INTERVAL=2 | any iCalendar RRULE, kept as written |
| none, no, never, (blank) | no repeat |

End a series with a Repeat Until date (inclusive) or a Repeat Count. A series with neither repeats forever.

## Titles from several columns

`--title "{Away} at {Home}"`, `--title "{Course} {Section}: {Title}"`. Column names go in braces, any text around them is kept. `info.py` suggests one when it sees Home/Away columns or a title column that holds only numbers.

## Rows that aren't events

- Time TBD/TBA/TBC: kept as an all-day placeholder titled "(time TBD)".
- Time or title BYE, off, no game, no class: left out and listed.
- No date (footnotes, "Schedule subject to change"): left out and listed.

## Sample layouts

Simple schedule:

| Date | Start | End | Event | Location |
|---|---|---|---|---|
| 1/9/2027 | 9:00 AM | 10:30 AM | Practice | Field 3 |

Google Calendar CSV export style (also read as input): `Subject, Start Date, Start Time, End Date, End Time, All Day Event, Description, Location, Private`.

Class schedule:

| Course | Days | Start Time | End Time | Start Date | Repeat Until | Room |
|---|---|---|---|---|---|---|
| BIO 101 | MWF | 9:00 | 9:50 | 2027-01-11 | 2027-05-07 | Hall 2 |

A "Days" column is read as the repeat. If the start date isn't one of the listed days (the first day of term is a Sunday), the start moves to the first matching day and the report says so; otherwise calendars would show a stray extra class on the start date.
