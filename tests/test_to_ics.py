import datetime as dt
import os
import unittest

from helpers import fx, run, run_json, tmp, write, events_of, read


def conv(src, *args):
    out = tmp("out.ics")
    data = run_json("to_ics.py", src, "-o", out, *args)
    return data, out, {e.summary: e for e in events_of(out)}


class SpreadsheetToIcs(unittest.TestCase):
    def test_basic_csv_times_zones_all_day_overnight(self):
        src = write(tmp("a.csv"), "Subject,Start Date,Start Time,End Date,End Time,All Day Event,Location\n"
                    "Standup,1/5/2027,9:00 AM,,9:15 AM,,\"Room 4, 2nd floor\"\n"
                    "Offsite,3/15/2027,,3/17/2027,,TRUE,Tahoe\n"
                    "Late shift,1/8/2027,10:00 PM,,2:00 AM,,\n")
        data, out, ev = conv(src, "--tz", "America/Los_Angeles")
        self.assertEqual(data["events"], 3)
        s = ev["Standup"]
        self.assertEqual(s.start, dt.datetime(2027, 1, 5, 9, 0, tzinfo=s.start.tzinfo))
        self.assertEqual(s.start.utcoffset(), dt.timedelta(hours=-8))
        self.assertEqual(s.location, "Room 4, 2nd floor")
        off = ev["Offsite"]
        self.assertTrue(off.all_day)
        self.assertEqual((off.start, off.end), (dt.date(2027, 3, 15), dt.date(2027, 3, 18)))  # exclusive end
        late = ev["Late shift"]
        self.assertEqual(late.end.replace(tzinfo=None), dt.datetime(2027, 1, 9, 2, 0))
        self.assertTrue(any("next day" in n["note"] for n in data["notes"]))
        raw = read(out, "rb")
        self.assertIn(b"\r\n", raw)
        self.assertIn(b"BEGIN:VTIMEZONE", raw)
        self.assertIn(b"METHOD:PUBLISH", raw)
        self.assertNotIn(b"ATTENDEE", raw)

    def test_needs_time_zone(self):
        src = write(tmp("a.csv"), "Event,Date,Time\nCall,2027-01-05,9:00\n")
        p = run("to_ics.py", src, "-o", tmp("x.ics"), check=False)
        self.assertEqual(p.returncode, 1)
        self.assertIn("--tz", p.stderr)

    def test_floating(self):
        src = write(tmp("a.csv"), "Event,Date,Time\nPills,2027-01-05,8:00\n")
        _, out, ev = conv(src, "--floating")
        self.assertIsNone(ev["Pills"].start.tzinfo)
        self.assertNotIn("VTIMEZONE", read(out))

    def test_ambiguous_dates_stop_until_order_given(self):
        p = run("to_ics.py", fx("ambiguous.csv"), "--tz", "UTC", "-o", tmp("x.ics"), check=False)
        self.assertEqual(p.returncode, 1)
        self.assertIn("--date-order", p.stderr)
        _, _, ev = conv(fx("ambiguous.csv"), "--tz", "UTC", "--date-order", "dmy")
        self.assertEqual(ev["Dentist"].start.date(), dt.date(2027, 4, 3))
        _, _, ev = conv(fx("ambiguous.csv"), "--tz", "UTC", "--date-order", "mdy")
        self.assertEqual(ev["Dentist"].start.date(), dt.date(2027, 3, 4))

    def test_mixed_date_orders_refused(self):
        src = write(tmp("a.csv"), "Event,Date\nA,13/01/2027\nB,01/13/2027\n")
        p = run("to_ics.py", src, "-o", tmp("x.ics"), check=False)
        self.assertEqual(p.returncode, 1)
        self.assertIn("mixes", p.stderr)

    def test_excel_with_title_rows_and_time_cells(self):
        data, _, ev = conv(fx("soccer.xlsx"), "--tz", "America/Denver")
        self.assertEqual(data["header_row"], 3)
        self.assertEqual(data["columns"]["summary"], "Opponent")
        self.assertEqual(data["columns"]["start_time"], "Kickoff")
        self.assertIn("Day", data["duplicate_columns"])
        e = ev["Eagles"]
        self.assertEqual(e.start.replace(tzinfo=None), dt.datetime(2027, 3, 6, 9, 0))
        self.assertEqual(e.start.utcoffset(), dt.timedelta(hours=-7))  # MST before the March 14 change
        self.assertEqual(ev["Falcons"].start.utcoffset(), dt.timedelta(hours=-6))  # MDT after
        self.assertEqual(e.description, "Bring white jerseys")
        self.assertTrue(ev["Tournament (all day)"].all_day)
        self.assertTrue(any("doesn't exist" in n["note"] for n in data["notes"]))

    def test_german_semicolon_cp1252(self):
        data, _, ev = conv(fx("german-semicolon.csv"), "--tz", "Europe/Berlin")
        self.assertEqual(data["date_order"], "dmy")
        self.assertEqual(ev["Kundentermin"].location, "Café Luitpold")
        self.assertEqual(ev["Kundentermin"].start.replace(tzinfo=None), dt.datetime(2027, 2, 15, 14, 30))
        self.assertTrue(ev["Betriebsausflug"].all_day)
        self.assertTrue(any("Windows-1252" in w for w in data["warnings"]))

    def test_outlook_export_csv_all_day_end_is_exclusive(self):
        data, _, ev = conv(fx("outlook-export.csv"), "--tz", "Europe/Berlin")
        v = ev["Vacation"]
        self.assertEqual((v.start, v.end), (dt.date(2027, 2, 15), dt.date(2027, 2, 20)))
        self.assertTrue(v.private)
        self.assertNotIn("reminder", data["columns"])  # "Reminder on/off" is not minutes

    def test_google_csv_format_input(self):
        _, _, ev = conv(fx("google-format.csv"), "--tz", "America/New_York")
        self.assertEqual(ev["Spring break"].end, dt.date(2027, 3, 27))
        self.assertEqual(ev["Final exam"].description, "Bring calculator, pencils")

    def test_per_row_zones_ranges_repeat_counts_reminders(self):
        _, out, ev = conv(fx("shifts.csv"))
        n = ev["Night shift"]
        self.assertEqual(n.start.replace(tzinfo=None), dt.datetime(2027, 1, 4, 22))
        self.assertEqual(n.end.replace(tzinfo=None), dt.datetime(2027, 1, 5, 6))
        self.assertEqual(n.rule["COUNT"], "10")
        self.assertEqual(n.alarms, ["-PT60M"])
        self.assertEqual(ev["Day shift"].start.utcoffset(), dt.timedelta(0))
        self.assertEqual(ev["Overseas call"].start.utcoffset(), dt.timedelta(hours=9))
        text = read(out)
        for z in ("America/Chicago", "Europe/London", "Asia/Tokyo"):
            self.assertIn(f"TZID:{z}", text)

    def test_class_schedule_days_column_aligns_start(self):
        src = write(tmp("c.csv"), "Course,Days,Start Time,End Time,Start Date,Repeat Until,Room\n"
                    "BIO 101,MWF,9:00,9:50,2027-01-10,2027-05-07,Hall 2\n")
        data, _, ev = conv(src, "--tz", "America/Chicago")
        b = ev["BIO 101"]
        self.assertEqual(b.start.date(), dt.date(2027, 1, 11))  # Sunday -> Monday
        self.assertEqual(b.rule["BYDAY"], "MO,WE,FR")
        self.assertTrue(b.rule["UNTIL"].endswith("Z"))  # UNTIL in UTC when DTSTART has a zone (RFC 5545)
        self.assertEqual(b.location, "Hall 2")
        self.assertTrue(any("start moved" in n["note"] for n in data["notes"]))

    def test_repeat_until_includes_last_day(self):
        src = write(tmp("r.csv"), "Event,Date,Time,Repeat,Repeat Until\nGym,2027-01-04,18:00,weekly,2027-02-01\n")
        _, out, _ = conv(src, "--tz", "America/New_York")
        x = run_json("to_spreadsheet.py", out, "--expand", "-o", tmp("x.csv"))
        self.assertEqual(x["rows"], 5)  # Jan 4, 11, 18, 25, Feb 1

    def test_unreadable_rows_stop_unless_allowed(self):
        src = write(tmp("b.csv"), "Event,Date\nGood,2027-01-05\nBad,not a date\n")
        p = run("to_ics.py", src, "-o", tmp("x.ics"), check=False)
        self.assertEqual(p.returncode, 1)
        self.assertIn("row 3", p.stderr)
        data = run_json("to_ics.py", src, "-o", tmp("x.ics"), "--allow-skips")
        self.assertEqual(data["events"], 1)
        self.assertEqual(data["skipped"][0]["row"], 3)

    def test_map_and_extra_columns(self):
        src = write(tmp("m.csv"), "Match,When,Pitch,Kit\nvs Rovers,2027-04-03,North,Blue\n")
        data, _, ev = conv(src, "--map", "Match=summary", "--map", "Pitch=location")
        e = ev["vs Rovers"]
        self.assertEqual(e.location, "North")
        self.assertIn("Kit: Blue", e.description)
        p = run("to_ics.py", src, "--map", "Nope=summary", "-o", tmp("x.ics"), check=False)
        self.assertIn("no column named", p.stderr)

    def test_split_by_calendar_and_split(self):
        src = write(tmp("s.csv"), "Event,Date,Calendar\nA,2027-01-01,Work\nB,2027-01-02,Home\nC,2027-01-03,Work\n")
        data = run_json("to_ics.py", src, "--split-by-calendar", "-o", tmp("cal.ics"))
        self.assertEqual(sorted(o["events"] for o in data["outputs"]), [1, 2])
        data = run_json("to_ics.py", src, "--split", "2", "-o", tmp("cal.ics"))
        self.assertEqual([o["events"] for o in data["outputs"]], [2, 1])

    def test_stable_uids_and_escaping_and_folding(self):
        long = "A very long title with commas, semicolons; and émoji ☕ " * 3
        src = write(tmp("u.csv"), f"Event,Date,Description\n\"{long}\",2027-01-05,\"line1\nline2\"\n")
        _, out1, ev = conv(src)
        _, out2, _ = conv(src)
        uid = lambda p: [l for l in read(p).split("\r\n") if l.startswith("UID:")]
        self.assertEqual(uid(out1), uid(out2))
        e = list(ev.values())[0]
        self.assertEqual(e.description, "line1\nline2")
        self.assertEqual(e.summary, long.strip())
        for line in read(out1, "rb").split(b"\r\n"):
            self.assertLessEqual(len(line), 75)

    def test_old_xls_and_ics_inputs_refused_kindly(self):
        xls = write(tmp("a.xls"), "x")
        p = run("to_ics.py", xls, check=False)
        self.assertIn(".xlsx or .csv", p.stderr)
        p = run("to_ics.py", fx("google-export.ics"), check=False)
        self.assertIn("to_spreadsheet.py", p.stderr)

    def test_bad_zone(self):
        src = write(tmp("a.csv"), "Event,Date,Time\nCall,2027-01-05,9:00\n")
        p = run("to_ics.py", src, "--tz", "Mars/Base", check=False)
        self.assertIn("Unknown time zone", p.stderr)
        data, _, ev = conv(src, "--tz", "Eastern Standard Time")
        self.assertEqual(ev["Call"].start.utcoffset(), dt.timedelta(hours=-5))


if __name__ == "__main__":
    unittest.main()
