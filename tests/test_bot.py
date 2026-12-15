import io
import shutil
import subprocess
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from docx import Document

from bot import convert_doc_to_docx, extract_docx_schedule, safe_lo_diagnostic, send_latest_schedule_test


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

    def test_selects_newer_schedule_from_second_page_without_touching_state(self):
        first_page = [{"id": post_id} for post_id in range(500, 400, -1)]
        second_page = [{"id": 400}]
        newer = ("16.12.2026", [["3", "Физика", "47"]])
        older = ("11.12.2026", [["1", "Математика", "32"]])
        def parsed(post):
            if post["id"] == 500:
                return older
            if post["id"] == 400:
                return newer
            return "", []

        with (
            patch("bot.vk_wall", side_effect=[first_page, second_page]) as wall,
            patch("bot.extract_post_schedule", side_effect=parsed),
            patch("bot.render_png", return_value=Path("preview.png")) as render,
            patch("bot.send_telegram") as send,
            patch("bot.load_last", side_effect=AssertionError("state must not be read")),
            patch("bot.save_last", side_effect=AssertionError("state must not be written")),
        ):
            send_latest_schedule_test()

        render.assert_called_once_with(newer[1], 400, "16.12.2026")
        send.assert_called_once_with(Path("preview.png"), second_page[0])
        self.assertEqual(wall.call_count, 2)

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


if __name__ == "__main__":
    unittest.main()
