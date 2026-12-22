import datetime as dt
import os
import sys
import tempfile
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(os.path.dirname(HERE), "skills", "csv-to-ics-converter", "scripts"))
from sheetkit import add_missing_years, load_sheet, rows_to_events  # noqa: E402
from icskit import get_zone  # noqa: E402

TODAY = dt.date(2026, 12, 22)


def events(text, **kw):
    with tempfile.TemporaryDirectory() as d:
        p = os.path.join(d, "s.csv")
        with open(p, "w", encoding="utf-8") as f:
            f.write(text)
        rows, hi, info = load_sheet(p, **kw)
    opts = dict(tz=get_zone("America/Denver"), order=info["date_order"] or "mdy")
    evs, skipped, ignored = rows_to_events(rows, hi, info["mapping"], opts, info["warnings"])
    return evs, skipped, ignored, info


class ShiftColumn(unittest.TestCase):
    def test_shift_times_are_times_not_titles(self):
        evs, skipped, ignored, info = events(
            "Date,Shift\n2027-01-04,7a-3p\n2027-01-05,OFF\n2027-01-06,3p-11p\n2027-01-07,OFF\n")
        self.assertEqual([], skipped)
        self.assertEqual(2, len(ignored))
        self.assertEqual([(7, 15), (15, 23)], [(e.start.hour, e.end.hour) for e in evs])
        self.assertEqual({"Shift"}, {e.summary for e in evs})

    def test_shift_names_stay_titles(self):
        evs, *_ = events("Date,Shift\n2027-01-04,Morning\n2027-01-05,Night\n")
        self.assertEqual(["Morning", "Night"], [e.summary for e in evs])


class MissingYear(unittest.TestCase):
    def years(self, *dates, **kw):
        rows = [[d] for d in dates]
        note = add_missing_years(rows, [0], today=TODAY, **kw)
        return [r[0] for r in rows], note

    def test_next_time_round_and_new_year(self):
        out, note = self.years("Dec 29", "1/2", "Feb 3")
        self.assertEqual(["Dec 29 2026", "1/2/2027", "Feb 3 2027"], out)
        self.assertIn("2026 to 2027", note)

    def test_weekday_picks_the_year(self):
        self.assertEqual("Sat Jan 8 2028", self.years("Sat Jan 8", "Sun Jan 9")[0][0])

    def test_counts_back_from_a_dated_row(self):
        self.assertEqual(["Dec 20 2026", "Jan 3 2027 7pm", "Jan 8, 2027"],
                         self.years("Dec 20", "Jan 3 7pm", "Jan 8, 2027")[0])

    def test_year_option_and_full_dates_untouched(self):
        self.assertEqual(["Mar 1 2030"], self.years("Mar 1", year=2030)[0])
        self.assertEqual((["2027-01-08", "TBD", "3/4/27"], ""), self.years("2027-01-08", "TBD", "3/4/27"))


class Birthdays(unittest.TestCase):
    def test_birthday_column_repeats_every_year(self):
        evs, skipped, _, info = events("Name,Birthday\nAna,5/17/1980\nMia,2/29/2012\n")
        self.assertEqual([], skipped)
        self.assertEqual(["Ana's birthday", "Mia's birthday"], [e.summary for e in evs])
        self.assertTrue(all(e.all_day and e.rrule["FREQ"] == "YEARLY" for e in evs))


if __name__ == "__main__":
    unittest.main()
