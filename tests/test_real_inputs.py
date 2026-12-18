"""Regression tests from the fresh-agent test on messy, realistic files (league site CSV, registrar .xlsx,
European rota, Outlook export, broken booking-system .ics)."""
import datetime as dt
import sys
import unittest

from helpers import fx, run, run_json, tmp, events_of, SCRIPTS

sys.path.insert(0, SCRIPTS)
from sheetkit import parse_repeat  # noqa: E402

UTC = dt.timezone.utc


def conv(src, *args):
    out = tmp("out.ics")
    data = run_json("to_ics.py", src, "-o", out, *args)
    return data, {e.summary: e for e in events_of(out)}


class LeagueSchedule(unittest.TestCase):
    def test_title_template_tbd_bye_and_footnote(self):
        info = run_json("info.py", fx("league-schedule.csv"))
        self.assertTrue(any("--title" in s for s in info["suggestions"]))
        data, ev = conv(fx("league-schedule.csv"), "--tz", "America/Phoenix", "--title", "{Away} at {Home}")
        self.assertIn("Mesa Strikers at Desert Hawks", ev)
        tbd = ev["Desert Hawks at Scottsdale Blackhawks (time TBD)"]
        self.assertTrue(tbd.all_day)
        self.assertEqual([i["reason"] for i in data["ignored_rows"]], ["marked as no event", "no date"])
        sun = ev["Tempe Thunder at Desert Hawks"]  # 2027-03-14, after the US change: Arizona stays -7
        self.assertEqual(sun.start.utcoffset(), dt.timedelta(hours=-7))

    def test_bad_title_column_name(self):
        p = run("to_ics.py", fx("league-schedule.csv"), "--tz", "America/Phoenix", "--title", "{Visitors} at {Home}",
                check=False)
        self.assertIn("Visitors", p.stderr)


class ClassSchedule(unittest.TestCase):
    def test_term_end_date_becomes_repeat_end_and_ranges_keep_end_time(self):
        data, ev = conv(fx("class-schedule.xlsx"), "--tz", "America/Chicago")
        bio = ev["Intro to Biology"]
        self.assertEqual(bio.start.replace(tzinfo=None), dt.datetime(2027, 1, 20, 9, 0))  # Tue -> first Wed
        self.assertEqual(bio.end.replace(tzinfo=None), dt.datetime(2027, 1, 20, 9, 50))
        self.assertEqual(bio.rule["BYDAY"], "MO,WE,FR")
        self.assertEqual(bio.rule["UNTIL"], "20270508T045959Z")  # end of May 7, Chicago (CDT)
        self.assertEqual(ev["US History"].rule["BYDAY"], "TU,TH")  # "Tu/Th"
        self.assertEqual(ev["Gen Chem Lab"].rule["BYDAY"], "MO,WE")  # "M W"
        self.assertEqual(ev["Physics Night Section"].rule["BYDAY"], "WE")  # "W"
        self.assertTrue(any("one all-day event spanning" in n["note"] for n in data["notes"]))
        x = run_json("to_spreadsheet.py", self._ics(), "--expand", "-o", tmp("x.csv"))
        self.assertGreater(x["rows"], 100)

    def _ics(self):
        out = tmp("c.ics")
        run_json("to_ics.py", fx("class-schedule.xlsx"), "--tz", "America/Chicago", "-o", out)
        return out

    def test_day_codes(self):
        for text, want in {"SU": "SU", "Su": "SU", "Sa": "SA", "W": "WE", "R": "TH", "M W": "MO,WE",
                           "Tu/Th": "TU,TH", "TuTh": "TU,TH", "T/Th": "TU,TH", "TTh": "TU,TH", "M/W/F": "MO,WE,FR",
                           "M-W-F": "MO,WE,FR", "MTWRF": "MO,TU,WE,TH,FR", "Sundays": "SU"}.items():
            self.assertEqual(parse_repeat(text, None), {"FREQ": "WEEKLY", "BYDAY": want}, text)
        for text in ("TBA", "online", "arranged"):
            self.assertIsNone(parse_repeat(text, None), text)


class Rota(unittest.TestCase):
    def test_semicolons_cp1252_dmy_overnight_across_clock_change(self):
        data, ev = conv(fx("rota-semicolon.csv"), "--allow-skips")
        self.assertEqual(data["date_order"], "dmy")
        events = events_of(self._out(data))
        london = [e for e in events if "Docklands" in e.location and e.start.date() == dt.date(2027, 3, 27)][0]
        self.assertEqual(london.end.astimezone(UTC) - london.start.astimezone(UTC), dt.timedelta(hours=7))  # 22:00 GMT -> 06:00 BST

    def _out(self, data):
        return data["outputs"][0]["path"]


class OutlookExport(unittest.TestCase):
    def test_march_meeting_hours_exclude_cancelled_and_free(self):
        d = run_json("to_spreadsheet.py", fx("outlook-export.ics"), "--expand", "--from", "2027-03-01",
                     "--until", "2027-03-31", "--tz", "America/Los_Angeles", "-o", tmp("m.xlsx"))
        self.assertEqual(d["rows"], 33)
        self.assertEqual(d["totals"]["busy_hours"], 13.75)  # checked independently with recurring-ical-events
        self.assertEqual(d["totals"]["cancelled_hours"], 1)
        self.assertEqual(d["totals"]["free_hours"], 2)

    def test_repeats_text_lists_exceptions(self):
        out = tmp("e.csv")
        run_json("to_spreadsheet.py", fx("outlook-export.ics"), "-o", out)
        with open(out, encoding="utf-8-sig") as f:
            text = f.read()
        self.assertIn("except 2027-03-10, 2027-03-11, 2027-03-12", text)

    def test_merge_drop_duplicates_compares_instants(self):
        d = run_json("check_ics.py", fx("outlook-export.ics"), fx("google-work-copy.ics"), "-o", tmp("m.ics"),
                     "--drop-duplicates")
        msg = [f["message"] for f in d["findings"] if f["code"] == "merged-duplicates"]
        self.assertTrue(msg and "Customer call - APAC" in msg[0])


class BrokenClinic(unittest.TestCase):
    def test_fix_leaves_nothing_invalid(self):
        out = tmp("f.ics")
        d = run_json("check_ics.py", fx("broken-clinic.ics"), "--fix", "-o", out)
        codes = {f["code"] for f in d["findings"]}
        self.assertTrue({"bad-date", "unescaped-newline", "method", "missing-vtimezone", "duplicate-uid"} <= codes)
        again = run_json("check_ics.py", out)
        self.assertEqual((again["errors"], again["warnings"]), (0, 0), again["findings"])
        text = open(out, encoding="utf-8").read()
        self.assertNotIn("2027040\r\n", text)
        self.assertIn("Bring your insurance card.", text.replace("\r\n ", ""))

    def test_exit_code_2_when_errors_not_fixed(self):
        p = run("check_ics.py", fx("broken-clinic.ics"), check=False)
        self.assertEqual(p.returncode, 2)


class ClockChanges(unittest.TestCase):
    def test_default_length_is_real_time_and_abbreviations_follow_dst(self):
        from helpers import write
        src = write(tmp("z.csv"), "Date,Time,Event,Time Zone\n2027-07-01,9:00,Summer EST,EST\n"
                    "2027-03-14,2:30,Gap NY,America/New_York\n2027-11-07,1:30,Fold NY,America/New_York\n"
                    "Sat 3/14/27,9:00,Wrong weekday,America/New_York\n")
        data, ev = conv(src)
        self.assertEqual(ev["Summer EST"].start.astimezone(UTC).hour, 13)  # EDT in July, not fixed -5
        for name in ("Gap NY", "Fold NY"):
            e = ev[name]
            self.assertEqual(e.end.astimezone(UTC) - e.start.astimezone(UTC), dt.timedelta(hours=1), name)
        self.assertTrue(any("is a Sunday" in w for w in data["warnings"]))


if __name__ == "__main__":
    unittest.main()
