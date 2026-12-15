import io
import unittest

from docx import Document

from bot import extract_docx_schedule


class ScheduleParsingTests(unittest.TestCase):
    def test_pair_numbers_are_preserved_when_schedule_starts_at_three(self):
        doc = Document()
        doc.add_paragraph("Расписание занятий на 11.12.2026г")
        table = doc.add_table(rows=4, cols=4)
        for cell, value in zip(table.rows[0].cells, ["#", "179с", "180Им", "190н"]):
            cell.text = value
        for cell, value in zip(table.rows[1].cells, ["", "Дисциплина", "Дисциплина", "Ауд."]):
            cell.text = value
        table.rows[2].cells[0].text = "3"
        table.rows[2].cells[2].text = "Физика"
        table.rows[2].cells[3].text = "47"
        table.rows[3].cells[0].text = "4"
        table.rows[3].cells[2].text = "Математика"
        table.rows[3].cells[3].text = "32"

        data = io.BytesIO()
        doc.save(data)
        date, lessons = extract_docx_schedule(data.getvalue())

        self.assertEqual(date, "11.12.2026")
        self.assertEqual([lesson[0] for lesson in lessons], ["3", "4"])
        self.assertEqual([lesson[2] for lesson in lessons], ["47", "32"])


if __name__ == "__main__":
    unittest.main()
