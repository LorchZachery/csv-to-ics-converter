# Importing and exporting calendar files

Import makes a one-time copy of the events. Changing the spreadsheet later doesn't change the calendar: convert and import again (into a fresh calendar if events changed, see the end of this page).

**Tip for every app:** import into a new, empty calendar first (for example "Soccer 2027"). If something looks wrong, delete that one calendar and import again, instead of hunting down hundreds of events in your main calendar.

## Google Calendar (computer only)

1. Open calendar.google.com on a computer (the phone app can't import).
2. Optional: left side, "Other calendars" > + > Create new calendar.
3. Settings (gear, top right) > Settings > Import & export.
4. "Select file from your computer", pick the .ics, choose the calendar, click Import.

Limits and behavior (Google's help pages "Import events to Google Calendar" and "Fix problems importing"):
- Files up to **1 MB**. Bigger files fail with "Google Calendar is temporarily unavailable": use `--split N`.
- "Processed zero events" usually means it was already imported (Google skips events it already has).
- Google's own CSV import needs English headers `Subject` and `Start Date`; dates like 05/30/2020, times like 10:00 AM. `to_spreadsheet.py --to google` writes that format. A CSV can't carry repeats, time zones or reminders: prefer the .ics.
- Reminders inside an imported file are usually not applied; set notifications in Google Calendar afterwards.
- Guests are not imported.

Export from Google: Settings > Import & export > Export (a .zip with one .ics per calendar), or a calendar's settings > "Export calendar".

## Apple Calendar on Mac

1. Open Calendar. Optional: File > New Calendar (choose iCloud so it syncs to iPhone and iPad).
2. File > Import (or drag the .ics onto the Calendar window), select the file, click Import.
3. Pick the calendar to add the events to, click OK.

Export: click the calendar in the list, File > Export > Export.

## iPhone and iPad

There is no Import menu. Either:
- Email the .ics to yourself, open the attachment in the Mail app, tap **Add All**, and choose the calendar; or
- Import on a Mac into an iCloud calendar (above), or into Google Calendar on a computer if the iPhone shows a Google account. The events sync to the phone.

## Outlook

**Outlook on the web and Outlook.com:** Calendar > Add calendar > Upload from file > Browse, pick the .ics, choose the calendar, Import.

**New Outlook for Windows:** same as the web: Calendar > Add calendar > Upload from file.

**Classic Outlook for Windows:** File > Open & Export > Import/Export > "Import an iCalendar (.ics) or vCalendar file (.vcs)" > pick the file > **Import** (puts events into your calendar) or Open as New (separate calendar). For a CSV: "Import from another program or file" > Comma Separated Values, then map fields (`to_spreadsheet.py --to outlook` writes the right headers; dates are M/D/YYYY, which classic Outlook reads correctly only with a US date setting in Windows).

**Outlook for Mac:** File > Import, or drag the .ics onto the calendar.

If Outlook opens the file as a meeting invitation with Accept/Decline instead of importing it, the file says METHOD:REQUEST. Run `check_ics.py FILE --fix` (sets METHOD:PUBLISH). Files from `to_ics.py` already use PUBLISH and never contain attendees, so no invitations go out.

## Other apps

Thunderbird (Events and Tasks > Import), Proton Calendar (Settings > Import), Fastmail, Zoho, Nextcloud and Yahoo Calendar all import standard .ics files. Notion, Teamup and TimeTree accept .ics or CSV; check their import page for limits.

## Re-importing a changed schedule

Each event's ID comes from its title, start and location (or your ID column). Importing the same file again adds nothing new in Google. An event whose time or title changed gets a new ID, so the old copy stays. To replace a schedule cleanly: delete the calendar you imported into (or create a new one) and import the new file.

For a calendar other people keep up to date, a subscription link (webcal://) is better than a file; that needs hosting and is outside this skill.
