import io
import os
import shutil
import subprocess
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest.mock import patch

from docx import Document
from PIL import Image, ImageChops, ImageDraw

from bot import (
    convert_doc_to_docx,
    document_format,
    dates_in_text,
    extract_post_schedule,
    extract_docx_schedule,
    extract_docx_schedules,
    lesson_entries,
    process_post,
    render_png,
    render_schedules,
    resolve_schedule_date,
    safe_lo_diagnostic,
    send_latest_schedule_test,
)


class ScheduleParsingTests(unittest.TestCase):
    def assert_december_schedule(self, schedules):
        self.assertEqual([date for date, _ in schedules], ["17.12.2026", "18.12.2026"])
        graphics = [
            ("Инженерная графика", "1 подгр. · Сергунова Н. Н.", "14"),
            ("Инженерная графика", "2 подгр. · Татаров В. С.", "11"),
        ]
        russian = [("Русский язык", "Лизунова А. В.", "37")]
        self.assertEqual([
            [(n, lesson_entries(subject, room)) for n, subject, room in rows]
            for _, rows in schedules
        ], [
            [("3", graphics), ("4", russian), ("5", [
                ("Иностранный язык", "1 подгр. · Коннова Л. И.", "22а"),
                ("Иностранный язык", "2 подгр. · Джамалова С. Г.", "41"),
            ])],
            [("1", russian), ("2", [("Математика", "Щербакова М. А.", "47")]),
             ("3", [
                 ("Информатика", "1 подгр. · Жупикова Н. В.", "42"),
                 ("Информатика", "2 подгр. · Степанищева С. А.", "43а"),
             ]), ("4", graphics)],
        ])

    @unittest.skipUnless(os.getenv("SCHEDULE_1718_DOC"), "Set SCHEDULE_1718_DOC to the original DOC")
    def test_original_december_doc(self):
        source = Path(os.environ["SCHEDULE_1718_DOC"]).read_bytes()
        self.assertEqual(document_format(source), "doc")
        # A read-only Word export can be supplied on machines without LibreOffice.
        export = os.getenv("SCHEDULE_1718_WORD_EXPORT")
        content = Path(export).read_bytes() if export else convert_doc_to_docx(source)
        self.assert_december_schedule(extract_docx_schedules(content))

    def test_two_days_merged_weekdays_and_subgroups(self):
        doc = Document()
        doc.add_paragraph("Расписание занятий на 17-18.12.2026г")
        graphics = ("Инженерная графика\nТатаров В. С.\nСергунова Н. Н.", "11\n14")
        russian = ("Русский язык\nЛизунова А. В.", "37")
        rows = [
            ("День", "#", "180Им", "180Им"),
            ("", "", "Дисциплина", "Ауд."),
            ("Чт", "2", "", ""),
            ("", "3", *graphics),
            ("", "4", *russian),
            ("", "5", "Иностранный язык\nКоннова Л. И.\nДжамалова С. Г.", "22а\n41"),
            ("Пт", "1", *russian),
            ("", "2", "Математика\nЩербакова М. А.", "47"),
            ("", "3", "Информатика\nЖупикова Н. В.\nСтепанищева С. А.", "42\n43а"),
            ("", "4", *graphics),
        ]
        table = doc.add_table(rows=0, cols=4)
        for values in rows:
            for cell, value in zip(table.add_row().cells, values):
                cell.text = value
        table.cell(2, 0).merge(table.cell(5, 0))
        table.cell(6, 0).merge(table.cell(9, 0))
        data = io.BytesIO()
        doc.save(data)
        post = {"id": 1, "text": "Расписание 17–18.12.2026",
                "attachments": [{"doc": {"title": "Raspisanie_na_17-18_12_2026g.doc"}}]}
        with (
            patch("bot.attachment_docx", return_value=data.getvalue()) as download,
            patch("bot.render_schedules") as render,
            patch("bot.send_telegram") as send,
            patch("bot.save_last") as save,
        ):
            process_post(post, persist=False)
        download.assert_called_once_with(post)
        render.assert_called_once()
        schedules = render.call_args.args[0]
        self.assert_december_schedule(schedules)
        send.assert_called_once_with(render.return_value, post)
        save.assert_not_called()
        path = render_schedules(schedules[::-1], "two-days-test")
        self.addCleanup(path.unlink, missing_ok=True)
        with Image.open(path) as image:
            self.assertEqual(image.width, 2172)
            for x, (date, rows) in zip((0, 1092), schedules):
                single = render_png(rows, "one-day-test", date)
                self.addCleanup(single.unlink, missing_ok=True)
                with Image.open(single) as card:
                    panel = image.crop((x, 0, x + card.width, card.height))
                    self.assertIsNone(ImageChops.difference(panel, card).getbbox())

    def make_schedule(self, heading, rows, footer=""):
        doc = Document()
        doc.add_paragraph(heading)
        if footer:
            doc.sections[0].footer.paragraphs[0].text = footer
        table = doc.add_table(rows=0, cols=4)
        for values in [("День", "#", "180Им", "180Им"), *rows]:
            for cell, value in zip(table.add_row().cells, values):
                cell.text = value
        data = io.BytesIO()
        doc.save(data)
        return data.getvalue()

    def december_2124_fixture(self):
        russian = ("Русский язык Лизунова А. В.", "37")
        design = ("Проектирование многоэтажных зданий Вострикова Н. К.", "4")
        informatics = ("Информатика Жупикова Н. В. Степанищева С. А.", "42 43а")
        first = ("1.Иностранный язык Коннова Л. И.", "22а")
        second = ("2.Иностранный язык Джамалова С.Г.", "41")
        return self.make_schedule("Расписание занятий 21-24.12.2026г", [
            ("Пн", "1", *russian), ("", "2", *design),
            ("", "3", *informatics), ("", "4", *design),
            ("", "5", "", ""),
            ("Вт", "1", *russian), ("", "2", *russian),
            ("", "3", *first), ("", "4", *first),
            ("Ср", "1", "", ""), ("", "2", *second), ("", "3", *second),
            ("", "4", *russian), ("", "5", *russian),
            ("Чт", "1", "", ""), ("", "2", "", ""),
        ])

    def assert_december_2124(self, schedules):
        self.assertEqual([date for date, _ in schedules],
                         ["21.12.2026", "22.12.2026", "23.12.2026", "24.12.2026"])
        self.assertEqual([[n for n, _, _ in rows] for _, rows in schedules],
                         [["1", "2", "3", "4"], ["1", "2", "3", "4"],
                          ["2", "3", "4", "5"], []])
        russian = [("Русский язык", "Лизунова А. В.", "37")]
        design = [("Проектирование многоэтажных зданий", "Вострикова Н. К.", "4")]
        informatics = [("Информатика", "1 подгр. · Жупикова Н. В.", "42"),
                       ("Информатика", "2 подгр. · Степанищева С. А.", "43а")]
        first = [("Иностранный язык", "1 подгр. · Коннова Л. И.", "22а")]
        second = [("Иностранный язык", "2 подгр. · Джамалова С. Г.", "41")]
        self.assertEqual([[lesson_entries(subject, room) for _, subject, room in rows]
                          for _, rows in schedules],
                         [[russian, design, informatics, design],
                          [russian, russian, first, first],
                          [second, second, russian, russian], []])

    def test_four_day_doc_and_empty_day_in_normal_dispatch(self):
        content = self.december_2124_fixture()
        self.assert_december_2124(extract_docx_schedules(content))
        post = {"id": 2124, "text": "21-24.12.2026г", "attachments": [
            {"doc": {"title": "Raspisanie_na_21-24_12_2026g.docx"}}]}
        with (patch("bot.attachment_docx", return_value=content),
              patch("bot.render_schedules") as render,
              patch("bot.send_telegram") as send,
              patch("bot.save_last") as save):
            process_post(post, persist=False)
        self.assert_december_2124(render.call_args.args[0])
        send.assert_called_once_with(render.return_value, post)
        save.assert_not_called()

    @unittest.skipUnless(os.getenv("SCHEDULE_2124_DOCX"), "Set SCHEDULE_2124_DOCX to the original DOCX")
    def test_original_four_day_docx(self):
        content = Path(os.environ["SCHEDULE_2124_DOCX"]).read_bytes()
        post = {"id": 2124, "text": "21-24.12.2026г", "attachments": [
            {"doc": {"title": "Raspisanie_na_21-24_12_2026g.docx"}}]}
        with patch("bot.attachment_docx", return_value=content):
            self.assert_december_2124(extract_post_schedule(post))

    def test_inclusive_ranges_and_cross_month_year(self):
        for text, expected in [
            ("21-24.12.2026", ["21.12.2026", "22.12.2026", "23.12.2026", "24.12.2026"]),
            ("21–24_12_2026г", ["21.12.2026", "22.12.2026", "23.12.2026", "24.12.2026"]),
            ("30.11-02.12.2026", ["30.11.2026", "01.12.2026", "02.12.2026"]),
            ("31.12.2026—02.01.2027", ["31.12.2026", "01.01.2027", "02.01.2027"]),
            ("31.12-02.01.2027", ["31.12.2026", "01.01.2027", "02.01.2027"]),
            ("28.02-01.03.2028", ["28.02.2028", "29.02.2028", "01.03.2028"]),
            ("21.12.2026", ["21.12.2026"]),
        ]:
            with self.subTest(text=text):
                self.assertEqual(dates_in_text(text), expected)
        for text in ("24-21.12.2026", "30-31.02.2026", "21-24.12.2052"):
            with self.subTest(text=text), self.assertRaises(RuntimeError):
                dates_in_text(text)

    def test_multiple_weeks_with_repeated_weekdays(self):
        weekdays = ["Понедельник", "Вт", "Ср", "Чт", "Пт", "Сб", "Вс", "Пн", "Вт"]
        content = self.make_schedule("Расписание 21-29.12.2026", [
            (day, "1", f"Физика {i}", "47") for i, day in enumerate(weekdays)
        ])
        schedules = extract_docx_schedules(content)
        self.assertEqual([date for date, _ in schedules], dates_in_text("21-29.12.2026"))
        self.assertEqual([rows[0][1] for _, rows in schedules],
                         [f"Физика {i}" for i in range(9)])

    def test_multiple_weeks_with_explicit_date_cells(self):
        content = self.make_schedule("Расписание 21-29.12.2026", [
            ("28.12.2026", "1", "Физика", "47"),
            ("29.12.2026", "3", "Математика", "47"),
        ])
        schedules = dict(extract_docx_schedules(content))
        self.assertEqual(schedules["21.12.2026"], [])
        self.assertEqual(schedules["28.12.2026"], [["1", "Физика", "47"]])
        self.assertEqual(schedules["29.12.2026"], [["3", "Математика", "47"]])

    def test_ambiguous_weekday_and_conflicting_weekday_are_not_guessed(self):
        for heading, day, error in [
            ("Расписание 21-29.12.2026", "Пн", "ambiguous"),
            ("Расписание 21-24.12.2026", "Пт", "conflicting"),
        ]:
            with self.subTest(heading=heading), self.assertRaisesRegex(RuntimeError, error):
                extract_docx_schedules(self.make_schedule(heading, [(day, "1", "Физика", "47")]))

    def test_heading_precedes_incidental_footer_date(self):
        content = self.make_schedule("Расписание 21-24.12.2026", [
            ("Пн", "1", "Физика", "47"), ("Чт", "3", "Математика", "47")
        ], footer="Утверждено 18.12.2026")
        self.assertEqual([date for date, _ in extract_docx_schedules(content)],
                         dates_in_text("21-24.12.2026"))

    def test_conflicting_range_in_filename_or_post_is_rejected(self):
        content = self.december_2124_fixture()
        for title, text in [("Расписание 21-23.12.2026.docx", ""),
                            ("Расписание 21-24.12.2026.docx", "21-25.12.2026г")]:
            post = {"id": 1, "text": text, "attachments": [{"doc": {"title": title}}]}
            with self.subTest(title=title, text=text), patch("bot.attachment_docx", return_value=content):
                with self.assertRaisesRegex(RuntimeError, "conflicting schedule dates"):
                    extract_post_schedule(post)

    def test_four_day_grid_preserves_original_card_pixels_and_empty_label(self):
        schedules = extract_docx_schedules(self.december_2124_fixture())
        path = render_schedules(schedules[::-1], "four-day-grid-test")
        self.addCleanup(path.unlink, missing_ok=True)
        from bot import render_day
        cards = [render_day(rows, date) for date, rows in schedules]
        with Image.open(path) as image:
            self.assertEqual(image.size, (2172, max(c.height for c in cards[:2]) +
                                          12 + max(c.height for c in cards[2:])))
            for card, (x, y) in zip(cards, [(0, 0), (1092, 0),
                                          (0, max(c.height for c in cards[:2]) + 12),
                                          (1092, max(c.height for c in cards[:2]) + 12)]):
                self.assertIsNone(ImageChops.difference(
                    image.crop((x, y, x + card.width, y + card.height)), card).getbbox())
        with patch.object(ImageDraw.ImageDraw, "text") as draw:
            # Date, pair times and subgroup labels are verified by the pre-existing rendering test.
            # Mock only text drawing, not geometry or parser.
            render_day([], "24.12.2026")
        self.assertIn("В документе пары не указаны", [call.args[1] for call in draw.call_args_list])

    def test_six_day_and_large_grid_photo_dimensions(self):
        schedules = [(date, []) for date in dates_in_text("21-26.12.2026")]
        path = render_schedules(schedules, "six-day-grid-test")
        self.addCleanup(path.unlink, missing_ok=True)
        with Image.open(path) as image:
            self.assertEqual(image.size, (2172, 3 * 878 + 24))
        # Test layout beyond the normal two-column photo limit without big font/asset work.
        tile = Image.new("RGB", (1080, 3000), "white")
        with patch("bot.render_day", return_value=tile):
            path = render_schedules([(date, []) for date in dates_in_text("21-31.12.2026")],
                                    "long-grid-test")
        self.addCleanup(path.unlink, missing_ok=True)
        with Image.open(path) as image:
            self.assertLessEqual(image.width + image.height, 10000)

    def test_teacher_order_is_independent_of_doc_order(self):
        for title, first, second, rooms in [
            ("Информатика", "Жупикова Н. В.", "Степанищева С. А.", "42 43а"),
            ("Иностранный язык", "Коннова Л. И.", "Джамалова С. Г.", "22а 41"),
            ("Инженерная графика", "Сергунова Н. Н.", "Татаров В. С.", "14 11"),
        ]:
            with self.subTest(title=title):
                self.assertEqual(
                    lesson_entries(f"{title} {second} {first}", " ".join(rooms.split()[::-1])),
                    lesson_entries(f"{title} {first} {second}", rooms),
                )

    def test_unknown_subgroup_teachers_are_not_assigned_numbers(self):
        self.assertEqual(lesson_entries("Физика Иванов И. И. Петров П. П.", "12 13"), [
            ("Физика", "Подгр. не указана · Иванов И. И.", "12"),
            ("Физика", "Подгр. не указана · Петров П. П.", "13"),
        ])

    def test_subgroups_keep_their_rooms_and_ambiguous_text(self):
        subject = "1.Физика ЛПЗ Жупиков А. В. 2.Информатика ПЗ Степанищева С. А."
        self.assertEqual(lesson_entries(subject, "36 43а"), [
            ("Физика ЛПЗ", "1 подгр. · Жупиков А. В.", "36"),
            ("Информатика ПЗ", "2 подгр. · Степанищева С. А.", "43а"),
        ])
        self.assertEqual(lesson_entries(subject, "спортзал 2"), [(subject, "", "спортзал 2")])

    def test_render_shows_pair_times_and_breaks_for_four_consecutive_lessons(self):
        rows = [
            ["3", "Проектирование многоэтажных зданий Вострикова Н. К.", "4"],
            ["4", "Русский язык Лизунова А. В.", "37"],
            ["5", "1.Физика ЛПЗ Жупиков А. В. 2.Информатика ПЗ Степанищева С. А.", "36 43а"],
            ["6", "1.Информатика Жупикова Н. В. 2.Физика ЛПЗ Щербаков М. А.", "42 47"],
        ]
        labels = []
        original = ImageDraw.ImageDraw.text

        def record(draw, xy, text, *args, **kwargs):
            labels.append(text)
            return original(draw, xy, text, *args, **kwargs)

        with patch.object(ImageDraw.ImageDraw, "text", record):
            image_path = render_png(rows, "render-test-times", "15.12.2026")
        try:
            with Image.open(image_path) as image:
                self.assertEqual(image.width, 1080)
                image.verify()
            self.assertIn("Вторник · 11:10 → 15:40", labels)
            self.assertEqual(labels.count("Перемена 10 мин"), 3)
            self.assertIn("6 пара", labels)
            self.assertIn("43а", labels)
        finally:
            image_path.unlink(missing_ok=True)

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

    def test_selects_newer_schedule_without_touching_state(self):
        first_page = [
            {"id": 500, "date": 200, "text": "Расписание 180Им",
             "attachments": [{"doc": {"title": "11.12.2026.docx", "ext": "docx"}}]},
            {"id": 400, "date": 100, "text": "Расписание 180Им",
             "attachments": [{"doc": {"title": "16.12.2026.docx", "ext": "docx"}}]},
        ]
        newer = ("16.12.2026", [["3", "Физика", "47"]])
        older = ("11.12.2026", [["1", "Математика", "32"]])
        def parsed(post):
            if post["id"] == 500:
                return [older]
            if post["id"] == 400:
                return [older, newer]

        with (
            patch("bot.vk_wall", return_value=first_page) as wall,
            patch("bot.extract_post_schedule", side_effect=parsed),
            patch("bot.render_schedules", return_value=Path("preview.png")) as render,
            patch("bot.send_telegram") as send,
            patch("bot.load_last", side_effect=AssertionError("state must not be read")),
            patch("bot.save_last", side_effect=AssertionError("state must not be written")),
        ):
            send_latest_schedule_test()

        render.assert_called_once_with([older, newer], 400)
        send.assert_called_once_with(Path("preview.png"), first_page[1])
        wall.assert_called_once_with(count=40)

    def test_latest_search_stops_on_newer_candidate_error(self):
        posts = [
            {"id": 400, "date": 200, "text": "Расписание 180Им",
             "attachments": [{"doc": {"title": "16.12.2026.doc", "ext": "doc"}}]},
            {"id": 300, "date": 100, "text": "Расписание 180Им",
             "attachments": [{"doc": {"title": "11.12.2026.docx", "ext": "docx"}}]},
        ]
        with (
            patch("bot.vk_wall", return_value=posts),
            patch("bot.extract_post_schedule", side_effect=RuntimeError("download failed")),
            patch("bot.send_telegram") as send,
        ):
            with self.assertRaisesRegex(RuntimeError, "post 400"):
                send_latest_schedule_test()
        send.assert_not_called()

    def test_ordinary_check_pages_until_state_boundary_and_processes_in_order(self):
        newer = [{"id": post_id} for post_id in range(30, 10, -1)]
        boundary = [{"id": post_id} for post_id in range(10, 0, -1)]
        processed = []
        with (
            patch("bot.load_last", return_value=10),
            patch("bot.vk_wall", side_effect=[newer, boundary]) as wall,
            patch("bot.process_post", side_effect=lambda post: processed.append(post["id"])),
        ):
            from bot import check_once
            check_once()
        self.assertEqual(processed, list(range(11, 31)))
        self.assertEqual(wall.call_args_list[0].kwargs, {"count": 20, "offset": 0})
        self.assertEqual(wall.call_args_list[1].kwargs, {"count": 20, "offset": 20})

    def test_date_2052_is_rejected(self):
        with self.assertRaisesRegex(RuntimeError, "implausible schedule year"):
            resolve_schedule_date("Расписание.docx", "26.02.2052", "", 123)

    def test_conflicting_schedule_dates_are_rejected(self):
        with self.assertRaisesRegex(RuntimeError, "conflicting schedule dates"):
            resolve_schedule_date("Расписание 16.12.2026.docx", "11.12.2026", "", 123)

    def test_filename_date_precedes_document_and_post_when_equal(self):
        self.assertEqual(
            resolve_schedule_date("Расписание 16.12.2026.docx", "16.12.2026",
                                 "Расписание группы 180Им на 16.12.2026", 123),
            "16.12.2026",
        )

    def test_docx_is_validated_as_ooxml_zip(self):
        data = io.BytesIO()
        doc = Document()
        doc.add_paragraph("Расписание 16.12.2026")
        doc.save(data)
        self.assertEqual(document_format(data.getvalue()), "docx")
        with self.assertRaisesRegex(RuntimeError, "not DOC"):
            extract_docx_schedule(b"not-a-docx")

    def test_ole_doc_with_embedded_zip_is_not_mistaken_for_docx(self):
        embedded = io.BytesIO()
        with zipfile.ZipFile(embedded, "w") as archive:
            archive.writestr("[Content_Types].xml", "<Types/>")
            archive.writestr("embedded.xml", "<data/>")
        content = bytes.fromhex("D0CF11E0A1B11AE1") + b"\0" * 512 + embedded.getvalue()
        self.assertTrue(zipfile.is_zipfile(io.BytesIO(content)))
        self.assertEqual(document_format(content), "doc")

    def test_html_content_with_doc_extension_is_recognized_from_content(self):
        html = b"<!DOCTYPE HTML PUBLIC '-//W3C//DTD HTML 4.0//EN'><html><body><p>Schedule</p></body></html>"
        self.assertEqual(document_format(html), "html")
        with self.assertRaisesRegex(RuntimeError, "error or login"):
            document_format(b"<html><head><title>Login</title></head><body>Please sign in</body></html>")

    def test_legacy_doc_conversion_uses_libreoffice_headless(self):
        def create_converted_docx(command, **_kwargs):
            Path(command[-1]).with_suffix(".docx").write_bytes(b"converted-docx")
            return type("Result", (), {"returncode": 0})()

        with (
            patch("bot.shutil.which", return_value="/usr/bin/soffice"),
            patch("bot.subprocess.run", side_effect=create_converted_docx) as run,
        ):
            result = convert_doc_to_docx(b"legacy-doc")

        self.assertEqual(result, b"converted-docx")
        self.assertIn("--convert-to", run.call_args.args[0])
        self.assertTrue(any("docx" in arg.lower() for arg in run.call_args.args[0]))

    def test_converter_diagnostics_redact_urls_and_all_credentials(self):
        private_dir = Path("/tmp/private-schedule")
        diagnostic = (
            f"failed {private_dir}/schedule.doc https://vk.example/secret "
            "VK_TOKEN=vk-secret TG_TOKEN=tg-secret CHAT_ID=-100123"
        ).encode()
        result = type("Result", (), {"stderr": diagnostic, "stdout": b""})()
        with patch.dict(
            "os.environ",
            {"VK_TOKEN": "vk-secret", "TG_TOKEN": "tg-secret", "CHAT_ID": "-100123"},
        ):
            safe = safe_lo_diagnostic(result, private_dir)

        self.assertNotIn(str(private_dir), safe)
        self.assertNotIn("https://", safe)
        self.assertNotIn("vk-secret", safe)
        self.assertNotIn("tg-secret", safe)
        self.assertNotIn("-100123", safe)
        self.assertNotIn("VK_TOKEN", safe)
        self.assertNotIn("TG_TOKEN", safe)
        self.assertNotIn("CHAT_ID", safe)
        self.assertIn("[URL]", safe)
        self.assertIn("[ENV REDACTED]", safe)

    def test_doc_conversion_failure_is_safe(self):
        failed = type("Result", (), {
            "returncode": 1,
            "stdout": b"",
            "stderr": b"failed /tmp/private https://example.invalid/a?token=hidden",
        })()
        with (
            patch("bot.shutil.which", return_value="/usr/bin/soffice"),
            patch("bot.subprocess.run", return_value=failed),
        ):
            with self.assertRaisesRegex(RuntimeError, "LibreOffice conversion failed") as caught:
                convert_doc_to_docx(b"legacy-doc")
        self.assertNotIn("example.invalid", str(caught.exception))
        self.assertNotIn("hidden", str(caught.exception))

    @unittest.skipUnless(shutil.which("soffice") or shutil.which("libreoffice"),
                         "LibreOffice is installed in GitHub Actions, not required for local DOCX-only development")
    def test_libreoffice_converts_real_legacy_doc_round_trip(self):
        soffice = shutil.which("soffice") or shutil.which("libreoffice")
        with tempfile.TemporaryDirectory(prefix="lo-roundtrip-") as temp_dir:
            folder = Path(temp_dir)
            source_docx = folder / "source.docx"
            original = Document()
            original.add_paragraph("Расписание 16.12.2026")
            original.save(source_docx)
            profile = folder / "profile"
            profile.mkdir()
            result = subprocess.run(
                [
                    soffice,
                    f"-env:UserInstallation={profile.as_uri()}",
                    "--headless",
                    "--convert-to",
                    "doc",
                    "--outdir",
                    str(folder),
                    str(source_docx),
                ],
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                timeout=90,
                check=False,
            )
            legacy_doc = folder / "source.doc"
            self.assertEqual(result.returncode, 0)
            self.assertTrue(legacy_doc.is_file())

            converted = convert_doc_to_docx(legacy_doc.read_bytes())
            restored = Document(io.BytesIO(converted))
            self.assertIn("Расписание 16.12.2026", restored.paragraphs[0].text)

    @unittest.skipUnless(shutil.which("soffice") or shutil.which("libreoffice"),
                         "LibreOffice is installed in GitHub Actions")
    def test_libreoffice_imports_word_html_saved_with_doc_extension(self):
        html_schedule = """<!DOCTYPE html>
        <html><head><meta charset="utf-8"></head><body>
        <p>Расписание занятий на 16.12.2026</p>
        <table border="1">
          <tr><td>#</td><td>179с</td><td>180Им</td><td>190н</td></tr>
          <tr><td></td><td>Дисциплина</td><td>Дисциплина</td><td>Ауд.</td></tr>
          <tr><td>3</td><td></td><td>Физика</td><td>47</td></tr>
        </table></body></html>""".encode("utf-8")

        converted = convert_doc_to_docx(html_schedule)
        date, lessons = extract_docx_schedule(converted)

        self.assertEqual(date, "16.12.2026")
        self.assertEqual([lesson[0] for lesson in lessons], ["3"])
        self.assertEqual(lessons[0][2], "47")



class TelegramCommandTests(unittest.TestCase):
    def test_command_is_group_only_and_recipients_are_not_taken_from_updates(self):
        import bot
        now = 1700000100
        msg = {"date": now, "chat": {"id": -55, "type": "supergroup"},
               "from": {"is_bot": False}, "text": "/start@bsk_raspisanie180_bot"}
        self.assertTrue(bot.is_schedule_command(msg, "-55", now))
        for overrides in (
            {"text": "/start"}, {"text": "/start@other_bot"},
            {"text": "/start@bsk_raspisanie180_bot extra"},
            {"chat": {"id": -56, "type": "supergroup"}},
            {"chat": {"id": -55, "type": "private"}},
            {"from": {"is_bot": True}},
            {"date": now - bot.TELEGRAM_COMMAND_MAX_AGE - 1},
        ):
            self.assertFalse(bot.is_schedule_command({**msg, **overrides}, "-55", now))

    def test_batch_replies_once_and_persists_offset_without_overwriting_vk(self):
        import bot
        from tempfile import TemporaryDirectory
        now = 1700000100
        msg = {"date": now, "chat": {"id": -55, "type": "group"},
               "text": "/start@BSK_RASPISANIE180_BOT"}
        updates = [{"update_id": 100, "message": msg},
                   {"update_id": 101, "message": msg},
                   {"update_id": 102, "message": {"text": "ignore"}}]
        with TemporaryDirectory() as tmp:
            state = Path(tmp) / "state.json"
            state.write_text('{"last_post_id":1191}')
            with (patch.object(bot, "STATE", state),
                  patch.dict(os.environ, {"CHAT_ID": "-55"}),
                  patch("bot.time.time", return_value=now),
                  patch("bot.telegram_updates", return_value=updates) as poll,
                  patch("bot.send_latest_schedule_test") as reply):
                bot.check_telegram_commands()
                bot.check_telegram_commands()  # stale repeated update must not reply
                self.assertEqual(poll.call_args_list[0].args, (0,))
                self.assertEqual(poll.call_args_list[1].args, (103,))
                reply.assert_called_once_with(max_downloads=1)
                bot.save_last(1192)
                self.assertEqual(bot.load_state()["telegram_update_offset"], 103)
                self.assertEqual(bot.load_last(), 1192)

    def test_send_failure_can_retry_and_vk_checks_keep_running(self):
        import bot
        now = 1700000100
        update = {"update_id": 100, "message": {
            "date": now, "chat": {"id": -55, "type": "group"},
            "text": bot.TELEGRAM_START}}
        with (patch.dict(os.environ, {"CHAT_ID": "-55"}),
              patch("bot.load_state", return_value={"last_post_id": 1191}),
              patch("bot.time.time", return_value=now),
              patch("bot.telegram_updates", return_value=[update]),
              patch("bot.send_latest_schedule_test", side_effect=RuntimeError("Telegram busy")),
              patch("bot.save_state_fields") as save,
              patch("bot.check_once") as vk):
            with self.assertRaisesRegex(RuntimeError, "Telegram commands: Telegram busy"):
                bot.run_scheduled_checks()
            vk.assert_called_once()
            save.assert_not_called()

    def test_get_updates_requests_only_messages_and_does_not_leak_secret(self):
        import bot
        with (patch.dict(os.environ, {"TG_TOKEN": "fake-secret"}),
              patch("bot.requests.post") as request):
            request.return_value.json.return_value = {"ok": True, "result": []}
            self.assertEqual(bot.telegram_updates(42), [])
            self.assertEqual(request.call_args.kwargs["json"], {
                "offset": 42, "limit": 100, "timeout": 0, "allowed_updates": ["message"]})
            request.side_effect = bot.requests.ConnectionError("url with fake-secret")
            with self.assertRaisesRegex(RuntimeError, "^Telegram getUpdates network request failed$"):
                bot.telegram_updates(42)


if __name__ == "__main__":
    unittest.main()
