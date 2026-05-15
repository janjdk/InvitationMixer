from pathlib import Path
import tempfile
import unittest

from openpyxl import Workbook

from invitation_mixer.excel import load_workbook_preview, resolve_guest_records


class ExcelTests(unittest.TestCase):
    def test_load_workbook_preview_returns_headers_and_rows(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            workbook_path = Path(temp_dir) / "guests.xlsx"
            workbook = Workbook()
            worksheet = workbook.active
            worksheet.title = "Guests"
            worksheet.append(["Guest Name", "Filename"])
            worksheet.append(["Ada Lovelace", "Ada-Lovelace"])
            worksheet.append(["Grace Hopper", ""])
            workbook.save(workbook_path)

            preview = load_workbook_preview(workbook_path)

            self.assertEqual(preview.selected_sheet, "Guests")
            self.assertEqual(preview.headers, ["Guest Name", "Filename"])
            self.assertEqual(preview.rows[0]["Guest Name"], "Ada Lovelace")
            self.assertEqual(preview.rows[1]["Filename"], "")

    def test_resolve_guest_records_skips_blank_names(self) -> None:
        rows = [
            {"Guest Name": "Ada Lovelace", "Filename": "Ada"},
            {"Guest Name": "", "Filename": "Missing"},
            {"Guest Name": "Grace Hopper", "Filename": ""},
        ]

        records, warnings = resolve_guest_records(rows, "Guest Name", "Filename")

        self.assertEqual([record.guest_name for record in records], ["Ada Lovelace", "Grace Hopper"])
        self.assertEqual(records[0].filename_stem, "Ada")
        self.assertEqual(records[1].filename_stem, "Grace Hopper")
        self.assertEqual(warnings, ["Row 3: guest name is blank and will be skipped."])


if __name__ == "__main__":
    unittest.main()
