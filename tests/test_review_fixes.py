"""Regressions for the ponytail review (2026-12)."""
import json
import os
import unittest

from helpers import run, tmp, write
from sheetkit import parse_repeat


class ReviewFixes(unittest.TestCase):
    def test_default_output_never_replaces_an_existing_file(self):
        # round trip: calendar.ics -> calendar.xlsx, edit, -> to_ics must not overwrite the original calendar.ics
        csv = write(tmp("calendar.csv"), "Subject,Date\nGame,2027-05-01\n")
        original = write(os.path.splitext(csv)[0] + ".ics", "ORIGINAL")
        out = run("to_ics.py", csv, "--json").stdout
        self.assertEqual(open(original).read(), "ORIGINAL")
        self.assertIn("calendar (2).ics", out)
        sheet = write(os.path.splitext(csv)[0] + " (2).csv", "KEEP")
        run("to_spreadsheet.py", os.path.splitext(csv)[0] + " (2).ics", "-o", tmp("x.csv"))  # explicit -o still writes
        run("to_spreadsheet.py", os.path.splitext(csv)[0] + " (2).ics", "--to", "csv")
        self.assertEqual(open(sheet).read(), "KEEP")

    def test_nth_weekday_repeat_as_the_description_promises(self):
        for text in ("2nd Tuesday", "every 2nd Tuesday", "the last Friday", "first Monday of the month"):
            self.assertEqual(parse_repeat(text, None)["FREQ"], "MONTHLY", text)
        self.assertEqual(parse_repeat("2nd Tuesday", None)["BYDAY"], "2TU")
        self.assertEqual(parse_repeat("tuesday", None), {"FREQ": "WEEKLY", "BYDAY": "TU"})

    def test_negative_reminder_is_refused_not_written_as_invalid_trigger(self):
        csv = write(tmp("r.csv"), "Subject,Date,Reminder\nGame,2027-05-01,-15\n")
        p = run("to_ics.py", csv, "--reminder", "-5", check=False)
        self.assertEqual(p.returncode, 1)
        self.assertIn("--reminder", p.stderr)


    def test_old_daily_meeting_still_lists_in_a_recent_window(self):
        # a standup that has repeated daily since 2010 passes the 5000-occurrence limit before 2027
        ics = ("BEGIN:VCALENDAR\r\nVERSION:2.0\r\nPRODID:x\r\nBEGIN:VEVENT\r\nUID:a\r\nDTSTAMP:20100101T000000Z\r\n"
               "DTSTART:20100104T150000Z\r\nDTEND:20100104T153000Z\r\nRRULE:FREQ=DAILY\r\nSUMMARY:Standup\r\nEND:VEVENT\r\n"
               "BEGIN:VEVENT\r\nUID:b\r\nDTSTAMP:20100101T000000Z\r\nDTSTART:20270225T090000Z\r\nDTEND:20270225T100000Z\r\n"
               "RRULE:FREQ=DAILY;COUNT=10\r\nSUMMARY:Ten\r\nEND:VEVENT\r\nEND:VCALENDAR\r\n")
        path = write(tmp("s.ics"), ics)
        r = json.loads(run("to_spreadsheet.py", path, "--expand", "--from", "2027-03-01", "--until", "2027-03-31",
                           "-o", tmp("o.csv"), "--json").stdout)
        self.assertEqual(r["rows"], 31 + 6)  # COUNT=10 from Feb 25 still ends Mar 6


    def test_xlsx_japanese_reading_hints_are_not_glued_to_titles(self):
        import zipfile
        from sheetkit import read_xlsx_rows
        m = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
        path = tmp("jp.xlsx")
        with zipfile.ZipFile(path, "w") as z:
            z.writestr("xl/workbook.xml", f'<workbook {m} xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/'
                       'relationships"><sheets><sheet name="S" r:id="rId1"/></sheets></workbook>')
            z.writestr("xl/_rels/workbook.xml.rels", '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/'
                       'relationships"><Relationship Id="rId1" Target="worksheets/sheet1.xml"/></Relationships>')
            z.writestr("xl/sharedStrings.xml", f'<sst {m}><si><t>東京</t><rPh sb="0" eb="2"><t>トウキョウ</t></rPh></si>'
                       '<si><r><t>Bold</t></r><r><t> run</t></r></si></sst>')
            z.writestr("xl/worksheets/sheet1.xml", f'<worksheet {m}><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c>'
                       '<c r="B1" t="s"><v>1</v></c></row></sheetData></worksheet>')
        self.assertEqual(read_xlsx_rows(path)[0][0], ["東京", "Bold run"])


if __name__ == "__main__":
    unittest.main()
