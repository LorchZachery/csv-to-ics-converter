import csv
import datetime as dt
import os
import sys
import unittest
import zipfile

from helpers import fx, run, run_json, tmp, write, read, events_of, SCRIPTS

sys.path.insert(0, SCRIPTS)
from icskit import expand_naive, parse_rrule, VTimezone, parse_ics  # noqa: E402
from sheetkit import read_xlsx_rows, parse_repeat, parse_time, parse_time_range, parse_date_time  # noqa: E402


def rows_of(path):
    with open(path, encoding="utf-8-sig") as f:
        return list(csv.DictReader(f))


class IcsToSpreadsheet(unittest.TestCase):
    def test_google_export_expand_applies_exdate_and_moved_occurrence(self):
        out = tmp("g.csv")
        run_json("to_spreadsheet.py", fx("google-export.ics"), "--expand", "--from", "2027-01-01",
                 "--until", "2027-01-31", "-o", out)
        rows = rows_of(out)
        soccer = [(r["Start Date"], r["Start Time"], r["Title"]) for r in rows if r["Title"].startswith("Soccer")]
        dates = [d for d, _, _ in soccer]
        self.assertNotIn("2027-01-18", dates)  # EXDATE
        self.assertNotIn("2027-01-20", dates)  # moved by RECURRENCE-ID ...
        self.assertIn(("2027-01-22", "18:00", "Soccer practice (moved to Friday)"), soccer)  # ... to here
        self.assertEqual(len(soccer), 7)  # Jan 4, 6, 11, 13, 22 (moved), 25, 27
        self.assertEqual(sorted(dates)[0], "2027-01-04")

    def test_default_one_row_per_event_with_words(self):
        out = tmp("g.xlsx")
        data = run_json("to_spreadsheet.py", fx("google-export.ics"), "-o", out)
        self.assertEqual(data["rows"], 5)
        rows, _, _ = read_xlsx_rows(out)
        head = rows[0]
        rep = {r[head.index("Title")]: r[head.index("Repeats")] for r in rows[1:]}
        self.assertEqual(rep["Soccer practice"], "Every week on Monday, Wednesday until 2027-03-02, except 2027-01-18")
        self.assertEqual(rep["Anniversary"], "Every year")
        beach = [r for r in rows[1:] if r[0] == "Beach week"][0]
        self.assertEqual(beach[head.index("End Date")].num - beach[head.index("Start Date")].num, 4)  # Jul 5-9

    def test_xlsx_is_a_valid_workbook_with_real_dates(self):
        out = tmp("o.xlsx")
        run_json("to_spreadsheet.py", fx("outlook-invite.ics"), "-o", out)
        with zipfile.ZipFile(out) as z:
            self.assertIn("xl/styles.xml", z.namelist())
        rows, _, _ = read_xlsx_rows(out)
        self.assertEqual(rows[1][0], "Quarterly planning")
        self.assertAlmostEqual(rows[1][1].num, 46392)  # 2027-01-05 as an Excel serial
        self.assertIn("Sam Lee", rows[1][rows[0].index("Attendees")])

    def test_tz_conversion_windows_and_custom_vtimezone(self):
        out = tmp("o.csv")
        run_json("to_spreadsheet.py", fx("outlook-invite.ics"), "--tz", "America/New_York", "-o", out)
        self.assertEqual(rows_of(out)[0]["Start Time"], "04:00")  # 10:00 Berlin
        run_json("to_spreadsheet.py", fx("custom-vtimezone.ics"), "--tz", "UTC", "-o", out)
        got = {r["Title"]: r["Start Time"] for r in rows_of(out)}
        self.assertEqual(got, {"Winter all-hands": "14:00", "Summer all-hands": "13:00"})
        self.assertEqual({r["Title"]: r["Hours"] for r in rows_of(out)}["Winter all-hands"], "0.75")  # DURATION

    def test_google_and_outlook_csv(self):
        out = tmp("g.csv")
        run_json("to_spreadsheet.py", fx("google-export.ics"), "--to", "google", "--tz", "America/New_York",
                 "--until", "2027-03-31", "-o", out)
        with open(out, encoding="utf-8") as f:
            head = f.readline().strip()
        self.assertEqual(head, "Subject,Start Date,Start Time,End Date,End Time,All Day Event,Description,Location,Private")
        r = rows_of(out)
        dentist = [x for x in r if x["Subject"] == "Dentist"][0]
        self.assertEqual((dentist["Start Date"], dentist["Start Time"]), ("3/10/2027", "10:00 AM"))  # 15:00Z, still EST (DST starts Mar 14)
        anniv = [x for x in r if x["Subject"] == "Anniversary"][0]
        self.assertEqual((anniv["All Day Event"], anniv["End Date"]), ("True", "2/14/2027"))
        out2 = tmp("o.csv")
        run_json("to_spreadsheet.py", fx("outlook-invite.ics"), "--to", "outlook", "-o", out2)
        self.assertEqual(rows_of(out2)[0]["Meeting Organizer"], "Office Admin <admin@example.com>")
        p = run("to_spreadsheet.py", fx("outlook-invite.ics"), "--to", "google", "-o", tmp("x.xlsx"), check=False)
        self.assertEqual(p.returncode, 1)

    def test_forever_repeats_are_capped_and_reported(self):
        data = run_json("to_spreadsheet.py", fx("google-export.ics"), "--expand", "-o", tmp("x.csv"))
        self.assertTrue(any("repeat forever" in w for w in data["warnings"]))

    def test_broken_file_still_lists_what_it_can(self):
        data = run_json("to_spreadsheet.py", fx("broken.ics"), "-o", tmp("b.csv"))
        self.assertGreaterEqual(data["rows"], 7)
        self.assertTrue(any("garbage" in p for p in data["problems"]))

    def test_round_trip_sheet_to_ics_to_sheet(self):
        ics = tmp("rt.ics")
        run_json("to_ics.py", fx("shifts.csv"), "-o", ics)
        out = tmp("rt.csv")
        data = run_json("to_spreadsheet.py", ics, "--expand", "--tz", "UTC", "-o", out)
        self.assertEqual(data["rows"], 15)
        night = [r for r in rows_of(out) if r["Title"] == "Night shift"]
        self.assertEqual((night[0]["Start Date"], night[0]["Start Time"], night[0]["Hours"]), ("2027-01-05", "04:00", "8"))


class CheckAndFix(unittest.TestCase):
    def test_finds_every_planted_problem(self):
        p = run("check_ics.py", fx("broken.ics"), "--json", check=False)
        self.assertEqual(p.returncode, 2)
        data = __import__("json").loads(p.stdout)
        codes = {f["code"] for f in data["findings"]}
        for c in ("unreadable-line", "no-version", "no-prodid", "unknown-tz", "missing-vtimezone", "no-uid",
                  "zero-all-day", "until-type", "duplicate-uid", "end-before-start", "no-dtstart", "line-endings",
                  "long-lines"):
            self.assertIn(c, codes)
        self.assertEqual(run_json("check_ics.py", fx("google-export.ics"))["errors"], 0)

    def test_fix_then_clean(self):
        out = tmp("f.ics")
        run_json("check_ics.py", fx("broken.ics"), "--replace-tz", "Mars/Olympus=America/Denver", "-o", out)
        again = run_json("check_ics.py", out)
        self.assertEqual((again["errors"], again["warnings"]), (0, 0), again["findings"])
        ev = {e.summary: e for e in events_of(out)}
        self.assertEqual(ev["Zero all day"].end, dt.date(2027, 3, 5))
        self.assertLess(ev["Backwards"].start, ev["Backwards"].end)
        self.assertEqual(ev["Until wrong type"].rule["UNTIL"], "20270311T055959Z")
        self.assertEqual(str(ev["Mars time"].start.tzinfo), "America/Denver")
        self.assertNotEqual(ev["First dup"].uid, ev["Second dup"].uid)
        self.assertIn("Cut off", ev)
        self.assertNotIn("No start", ev)

    def test_method_request_becomes_publish(self):
        out = tmp("o.ics")
        run_json("check_ics.py", fx("outlook-invite.ics"), "--fix", "-o", out)
        self.assertIn("METHOD:PUBLISH", read(out))

    def test_merge_dedupes_by_uid_keeps_newest(self):
        newer = write(tmp("newer.ics"), read(fx("google-export.ics")).replace(
            "SUMMARY:Dentist", "SUMMARY:Dentist (moved)").replace(
            "UID:dentist-9@google.com", "UID:dentist-9@google.com\r\nSEQUENCE:2"))
        out = tmp("m.ics")
        data = run_json("check_ics.py", fx("google-export.ics"), newer, fx("outlook-invite.ics"), "-o", out)
        self.assertEqual(data["events_written"], 6)
        names = [e.summary for e in events_of(out)]
        self.assertIn("Dentist (moved)", names)
        self.assertNotIn("Dentist", names)

    def test_split_keeps_series_together(self):
        out = tmp("s.ics")
        data = run_json("check_ics.py", fx("google-export.ics"), "--split", "2", "-o", out)
        parts = data["output"].split(", ")
        self.assertEqual(len(parts), 3)
        first = events_of(parts[0])
        self.assertEqual({e.uid for e in first}, {"soccer-practice-123@google.com"})

    def test_info_on_both_kinds(self):
        d = run_json("info.py", fx("google-export.ics"))
        self.assertEqual((d["events"], d["repeating"], d["changed_occurrences"]), (5, 2, 1))
        d = run_json("info.py", fx("soccer.xlsx"))
        self.assertEqual(d["header_row"], 3)
        self.assertTrue(d["has_times"])
        d = run_json("info.py", fx("ambiguous.csv"))
        self.assertIsNone(d["date_order"])
        self.assertTrue(any("--date-order" in s for s in d["suggestions"]))


class Parsing(unittest.TestCase):
    def test_rrule_expansion_cases(self):
        s = dt.datetime(2027, 1, 31, 9)
        got = expand_naive(s, parse_rrule("FREQ=MONTHLY;COUNT=4"))
        self.assertEqual([d.date() for d in got], [dt.date(2027, 1, 31), dt.date(2027, 3, 31),
                                                   dt.date(2027, 5, 31), dt.date(2027, 7, 31)])
        got = expand_naive(dt.datetime(2027, 1, 5, 9), parse_rrule("FREQ=MONTHLY;BYDAY=-1FR;COUNT=3"))
        self.assertEqual([d.day for d in got], [5, 29, 26])  # dtstart first, then last Fridays
        got = expand_naive(dt.datetime(2027, 1, 1), parse_rrule("FREQ=MONTHLY;BYDAY=MO,TU,WE,TH,FR;BYSETPOS=-1;COUNT=3"))
        self.assertEqual([d.date() for d in got], [dt.date(2027, 1, 1), dt.date(2027, 1, 29), dt.date(2027, 2, 26)])
        got = expand_naive(dt.datetime(2027, 1, 3), parse_rrule("FREQ=WEEKLY;INTERVAL=2;BYDAY=SU,MO;WKST=SU;COUNT=4"))
        self.assertEqual([d.day for d in got], [3, 4, 17, 18])

    def test_vtimezone_reader(self):
        cal = parse_ics(read(fx("custom-vtimezone.ics")))[0]
        tz = VTimezone("Company HQ Time", cal.children[0])
        self.assertEqual(dt.datetime(2027, 1, 15, 9, tzinfo=tz).utcoffset(), dt.timedelta(hours=-5))
        self.assertEqual(dt.datetime(2027, 7, 1, 9, tzinfo=tz).utcoffset(), dt.timedelta(hours=-4))

    def test_repeat_words(self):
        cases = {"weekly": {"FREQ": "WEEKLY"}, "every other week": {"FREQ": "WEEKLY", "INTERVAL": "2"},
                 "biweekly": {"FREQ": "WEEKLY", "INTERVAL": "2"},
                 "weekdays": {"FREQ": "WEEKLY", "BYDAY": "MO,TU,WE,TH,FR"},
                 "MWF": {"FREQ": "WEEKLY", "BYDAY": "MO,WE,FR"}, "TR": {"FREQ": "WEEKLY", "BYDAY": "TU,TH"},
                 "every Monday and Wednesday": {"FREQ": "WEEKLY", "BYDAY": "MO,WE"},
                 "Mon/Wed/Fri": {"FREQ": "WEEKLY", "BYDAY": "MO,WE,FR"},
                 "every other week on Tue, Thu": {"FREQ": "WEEKLY", "INTERVAL": "2", "BYDAY": "TU,TH"},
                 "monthly on the 2nd Tuesday": {"FREQ": "MONTHLY", "BYDAY": "2TU"},
                 "last Friday of every month": {"FREQ": "MONTHLY", "BYDAY": "-1FR"},
                 "monthly on the 15th": {"FREQ": "MONTHLY", "BYMONTHDAY": "15"},
                 "quarterly": {"FREQ": "MONTHLY", "INTERVAL": "3"}, "annually": {"FREQ": "YEARLY"},
                 "every 3 days": {"FREQ": "DAILY", "INTERVAL": "3"},
                 "FREQ=WEEKLY;BYDAY=MO": {"FREQ": "WEEKLY", "BYDAY": "MO"}, "none": None, "": None}
        for text, want in cases.items():
            self.assertEqual(parse_repeat(text, None), want, text)
        with self.assertRaises(Exception):
            parse_repeat("whenever I feel like it", None)

    def test_times_and_dates(self):
        T = dt.time
        for text, want in {"9": None, "9am": T(9), "9:30 PM": T(21, 30), "21:00": T(21), "0930": T(9, 30),
                           "noon": T(12), "14h30": T(14, 30), "12:00 AM": T(0), "12 pm": T(12)}.items():
            self.assertEqual(parse_time(text), want, text)
        self.assertEqual(parse_time_range("1-3pm"), (T(13), T(15)))
        self.assertEqual(parse_time_range("11-1pm"), (T(11), T(13)))
        self.assertEqual(parse_date_time("Monday, January 5, 2027 at 3pm EST", None),
                         (dt.date(2027, 1, 5), T(15), "EST"))
        self.assertEqual(parse_date_time("5-Jan-27", None)[0], dt.date(2027, 1, 5))
        self.assertEqual(parse_date_time("2027-01-05T09:00:00Z", None), (dt.date(2027, 1, 5), T(9), "UTC"))
        self.assertEqual(parse_date_time("46392", None)[0], dt.date(2027, 1, 5))  # Excel serial as text


if __name__ == "__main__":
    unittest.main()
