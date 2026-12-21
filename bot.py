"""Poll a public VK wall, extract 180Им schedule data and post a PNG to Telegram."""
import io
import json
import logging
import os
import re
import argparse
from datetime import datetime, timedelta
import shutil
import subprocess
import tempfile
import time
import zipfile
from pathlib import Path
from urllib.parse import urlparse

import requests
from docx import Document
from PIL import Image, ImageDraw, ImageFont

logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")
LOG = logging.getLogger("schedule-bot")
API = "https://api.vk.com/method"
STATE = Path(os.getenv("STATE_FILE", "state.json"))
TELEGRAM_START = "/start@bsk_raspisanie180_bot"
TELEGRAM_COMMAND_MAX_AGE = 3600


def env(name):
    value = os.getenv(name)
    if not value:
        raise RuntimeError(f"Required environment variable is missing: {name}")
    return value


def vk_wall(count=100, offset=0):
    group = os.getenv("VK_GROUP", "bsk_raspisanie").strip().removeprefix("@")
    params = {"domain": group, "count": count, "offset": offset, "filter": "owner", "access_token": env("VK_TOKEN"), "v": "5.199"}
    for attempt in range(3):
        try:
            response = requests.get(f"{API}/wall.get", params=params, timeout=30)
            if not response.ok:
                raise RuntimeError(f"VK HTTP {response.status_code}")
            data = response.json()
            if "error" in data:
                raise RuntimeError(f"VK API error {data['error'].get('error_code', 'unknown')}")
            return data["response"]["items"]
        except (requests.RequestException, ValueError, RuntimeError) as exc:
            if attempt == 2:
                if isinstance(exc, RuntimeError) and str(exc).startswith(("VK HTTP ", "VK API error ")):
                    raise RuntimeError(str(exc)) from None
                raise RuntimeError("VK request failed after retries") from None
            pause = 2 ** attempt
            LOG.warning("VK request failed; retrying in %s seconds", pause)
            time.sleep(pause)


def convert_doc_to_docx(content):
    """Convert legacy DOC or Word-compatible HTML to DOCX with an isolated LO profile."""
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        raise RuntimeError("Legacy .doc schedule requires LibreOffice (soffice)")
    input_format = "html" if is_html_document(content) else "doc"
    with tempfile.TemporaryDirectory(prefix="schedule-doc-") as temp_dir:
        work_dir = Path(temp_dir)
        source = work_dir / f"schedule.{input_format}"
        profile = work_dir / "lo-profile"
        source.write_bytes(content)
        profile.mkdir()
        profile_uri = profile.as_uri()
        try:
            result = subprocess.run(
                [
                    soffice,
                    f"-env:UserInstallation={profile_uri}",
                    "--headless",
                    "--nologo",
                    "--nodefault",
                    "--nolockcheck",
                    "--nofirststartwizard",
                    "--convert-to",
                    "docx:Office Open XML Text",
                    "--outdir",
                    str(work_dir),
                    str(source),
                ],
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                timeout=45,
                check=False,
            )
        except subprocess.TimeoutExpired:
            raise RuntimeError("LibreOffice conversion timed out after 45 seconds") from None
        except OSError:
            raise RuntimeError("LibreOffice could not be started") from None
        converted = source.with_suffix(".docx")
        if result.returncode != 0 or not converted.is_file() or converted.stat().st_size == 0:
            diagnostic = safe_lo_diagnostic(result, work_dir)
            details = f"; detail: {diagnostic}" if diagnostic else ""
            raise RuntimeError(
                f"LibreOffice conversion failed (exit={result.returncode}, "
                f"output_valid={converted.is_file() and converted.stat().st_size > 0}, "
                f"input_bytes={len(content)}{details})"
            )
        return converted.read_bytes()


def is_html_document(content):
    prefix = content[:512].decode("utf-8-sig", errors="ignore").lstrip().lower()
    return bool(re.match(r"(?:<!doctype\s+html\b|<html\b)", prefix))


def safe_lo_diagnostic(result, temp_dir):
    """Keep useful converter diagnostics while removing paths, URLs and secrets."""
    raw = result.stderr or result.stdout or b""
    if isinstance(raw, bytes):
        raw = raw.decode("utf-8", errors="replace")
    raw = raw.replace(str(temp_dir), "[TEMP]")
    raw = re.sub(r"https?://\S+", "[URL]", raw)
    raw = re.sub(r"(?i)\b(?:VK_TOKEN|TG_TOKEN|CHAT_ID)\s*[=:]\s*\S+", "[ENV REDACTED]", raw)
    raw = redact_secrets(" ".join(raw.split()))
    return raw[:400]


def attachment_docx(post):
    """Download a DOCX attachment or convert a legacy DOC attachment to DOCX."""
    for attachment in post.get("attachments", []):
        doc = attachment.get("doc", {})
        url = doc.get("url", "")
        extension = attachment_extension(doc)
        if url and extension in ("doc", "docx"):
            try:
                r = requests.get(url, timeout=20)
                if not r.ok:
                    raise RuntimeError(f"VK document HTTP {r.status_code}")
            except requests.RequestException:
                raise RuntimeError("VK document download failed") from None
            content = r.content
            if not content:
                raise RuntimeError(f"VK {extension} document download returned an empty file")
            content_type = r.headers.get("Content-Type", "unknown").split(";", 1)[0].strip().lower()
            safe_type = content_type if re.fullmatch(r"[a-z0-9.+/-]{1,80}", content_type) else "unrecognized"
            actual_format = document_format(content)
            input_format = "html-word" if actual_format == "html" else actual_format
            LOG.info("VK attachment downloaded: type=%s format=%s content_type=%s bytes=%s",
                     extension, input_format, safe_type, len(content))
            if actual_format == "doc":
                return convert_doc_to_docx(content)
            if actual_format == "docx":
                return content
            if actual_format == "html":
                return convert_doc_to_docx(content)
            raise RuntimeError("unsupported attachment content")
    return None


def attachment_extension(doc):
    extension = str(doc.get("ext", "")).lower().lstrip(".")
    if extension not in ("doc", "docx"):
        extension = Path(urlparse(doc.get("url", "")).path).suffix.lower().lstrip(".")
    return extension


def document_format(content):
    """Identify supported document content independently of VK extension and MIME."""
    # OLE documents may contain an embedded ZIP that zipfile.is_zipfile sees.
    # The outer file signature, not an embedded archive, determines the format.
    if content.startswith(bytes.fromhex("D0CF11E0A1B11AE1")):
        return "doc"
    if zipfile.is_zipfile(io.BytesIO(content)):
        try:
            with zipfile.ZipFile(io.BytesIO(content)) as archive:
                names = set(archive.namelist())
            if "[Content_Types].xml" in names and "word/document.xml" in names:
                return "docx"
        except (OSError, zipfile.BadZipFile):
            pass
        raise RuntimeError("invalid DOCX package")
    if is_html_document(content):
        lowered = content[:8192].decode("utf-8-sig", errors="ignore").lower()
        if re.search(r"<title>\s*(error|access denied|sign in|login)|captcha|file not found|document not found", lowered):
            raise RuntimeError("download returned an HTML error or login page")
        if "<body" in lowered and ("<table" in lowered or "<p" in lowered):
            return "html"
        raise RuntimeError("download returned an HTML page, not a document")
    raise RuntimeError("attachment content is not DOC, DOCX, or Word HTML")


def docx_rows(content):
    """Return all table rows as normalized cell strings; also includes paragraphs."""
    document = Document(io.BytesIO(content))
    rows = []
    for table in document.tables:
        for row in table.rows:
            cells = [re.sub(r"\s+", " ", cell.text).strip() for cell in row.cells]
            if any(cells):
                rows.append(cells)
    return rows


WEEKDAYS = ("пн", "вт", "ср", "чт", "пт", "сб", "вс")
WEEKDAY_NAMES = ("понедельник", "вторник", "среда", "четверг", "пятница", "суббота", "воскресенье")


def schedule_day_candidates(label, dates):
    """Match an explicit date or a Russian weekday; never invent a date."""
    label = label.casefold().strip().rstrip(".")
    explicit = dates_in_text(label)
    if explicit:
        return [date for date in dates if date in explicit]
    if label in WEEKDAY_NAMES:
        label = WEEKDAYS[WEEKDAY_NAMES.index(label)]
    if not label and len(dates) == 1:
        return dates
    return [date for date in dates if date and
            WEEKDAYS[datetime.strptime(date, "%d.%m.%Y").weekday()] == label]


def match_day_blocks(blocks, dates):
    """Find the unique chronological assignment, even across several weeks."""
    candidates = [schedule_day_candidates(label, dates) for label, _ in blocks]

    def assign(reverse=False):
        result = []
        previous = len(dates) if reverse else -1
        for options in (reversed(candidates) if reverse else candidates):
            indexes = [dates.index(date) for date in options]
            valid = [index for index in indexes if
                     (index < previous if reverse else index > previous)]
            if not valid:
                raise RuntimeError("conflicting schedule dates in document")
            previous = max(valid) if reverse else min(valid)
            result.append(previous)
        return result[::-1] if reverse else result

    first, last = assign(), assign(reverse=True)
    if first != last:
        raise RuntimeError("ambiguous schedule dates in document")
    return [dates[index] for index in first]


def extract_docx_schedules(content, group="180Им", fallback_dates=()):
    """Read any number of days without confusing weekdays and pair numbers."""
    if document_format(content) != "docx":
        raise RuntimeError("invalid DOCX package")
    document = Document(io.BytesIO(content))
    date_sources = [paragraph.text for paragraph in document.paragraphs]
    date_sources.extend(
        paragraph.text
        for section in document.sections
        for paragraph in section.header.paragraphs + section.footer.paragraphs
    )
    # Prefer the schedule heading over incidental dates (e.g. approval dates).
    headings = [text for text in date_sources if re.search(r"расписан", text, re.I)]
    document_dates = []
    for sources in (headings, date_sources):
        if document_dates:
            break
        for text in sources:
            try:
                document_dates.extend(dates_in_text(text))
            except RuntimeError as exc:
                raise RuntimeError(f"document date: {exc}") from None
    dates = sorted(set(document_dates or fallback_dates),
                   key=lambda date: datetime.strptime(date, "%d.%m.%Y")) or [""]
    schedules = {date: [] for date in dates}
    target = re.sub(r"\s+", "", group).casefold()
    for table in document.tables:
        if not table.rows:
            continue
        headers = [re.sub(r"\s+", "", cell.text).casefold() for cell in table.rows[0].cells]
        if target not in headers:
            continue
        group_col = headers.index(target)
        number_col = headers.index("#")
        day_col = headers.index("день") if "день" in headers else None
        blocks = []
        previous_number = None
        for row in table.rows[1:]:
            cells = [re.sub(r"\s+", " ", cell.text).strip() for cell in row.cells]
            if number_col >= len(cells) or not cells[number_col].isdigit():
                continue
            number = cells[number_col]
            raw_day = cells[day_col].casefold().rstrip(".") if day_col is not None else ""
            day = raw_day or (blocks[-1][0] if blocks else "")
            if (not blocks or day != blocks[-1][0] or
                    (previous_number is not None and int(number) < previous_number)):
                blocks.append((day, []))
            previous_number = int(number)
            subject = cells[group_col] if group_col < len(cells) else ""
            room = cells[group_col + 1] if group_col + 1 < len(cells) else ""
            if subject and subject not in ("-", "—", "–"):
                blocks[-1][1].append([number, subject, room])
        # Include blocks without lessons: they are needed to disambiguate weeks.
        for date, (_, rows) in zip(match_day_blocks(blocks, dates), blocks):
            schedules[date].extend(rows)
    return list(schedules.items())


def extract_docx_schedule(content, group="180Им"):
    schedules = extract_docx_schedules(content, group)
    if len(schedules) != 1:
        raise RuntimeError("multiple schedule dates: use extract_docx_schedules")
    return schedules[0]


def extract_group(post):
    """Extract candidate schedule rows from a post or its attached DOCX."""
    content = attachment_docx(post)
    if content:
        return extract_docx_schedule(content)[1]
    text = post.get("text", "")
    lines = [line.strip() for line in text.splitlines() if line.strip()]
    matching = [line for line in lines if re.search(r"180\s*Им", line, re.IGNORECASE)]
    return [[line] for line in matching]


def extract_post_schedule(post):
    """Return one (date, rows) per day from a single download."""
    content = attachment_docx(post)
    title = next(
        (str(a.get("doc", {}).get("title", "")) for a in post.get("attachments", [])
         if a.get("doc")),
        "",
    )
    if content:
        text = post.get("text", "")
        filename_dates = dates_in_text(title)
        post_dates = []
        if (re.search(r"расписан|180\s*Им", text, re.I) or
                re.fullmatch(r"[\d.\-–—_\s]+(?:г\.?)?", text.strip(), re.I)):
            post_dates = dates_in_text(text)
        if filename_dates and post_dates and set(filename_dates) != set(post_dates):
            raise RuntimeError(f"post {post['id']} date: conflicting schedule dates")
        external = filename_dates or post_dates
        schedules = extract_docx_schedules(content, fallback_dates=external)
        if len(schedules) > 1:
            if external and set(external) != set(dict(schedules)):
                raise RuntimeError(f"post {post['id']} date: conflicting schedule dates")
            return schedules
        document_date, rows = schedules[0]
        if external and document_date and set(external) != {document_date}:
            raise RuntimeError(f"post {post['id']} date: conflicting schedule dates")
        return [(resolve_schedule_date(title, document_date, text, post["id"]), rows)]
    rows = extract_group(post)
    return [(resolve_schedule_date(title, "", post.get("text", ""), post["id"]), rows)]


def dates_in_text(text):
    """Expand inclusive ranges as well as standalone dates, with year checks."""
    text = text.replace("_", ".")
    pattern = re.compile(
        r"(?<!\d)(?:(?P<sd>\d{1,2})(?:\.(?P<sm>\d{1,2})(?:\.(?P<sy>\d{4}))?)?"
        r"\s*[-–—]\s*)?(?P<ed>\d{1,2})\.(?P<em>\d{1,2})\.(?P<ey>\d{4})(?!\d)"
    )

    def parse(day, month, year):
        year = int(year)
        if not 2020 <= year <= 2035:
            raise RuntimeError("implausible schedule year")
        try:
            return datetime(year, int(month), int(day))
        except ValueError:
            raise RuntimeError("invalid schedule date") from None

    values = []
    for match in pattern.finditer(text):
        end = parse(match["ed"], match["em"], match["ey"])
        if match["sd"] is None:
            start = end
        else:
            month = int(match["sm"] or match["em"])
            year = int(match["sy"] or match["ey"])
            if match["sm"] and not match["sy"] and month > end.month:
                year -= 1
            start = parse(match["sd"], month, year)
            if start > end:
                raise RuntimeError("reversed schedule date range")
        values.extend((start + timedelta(days=offset)).strftime("%d.%m.%Y")
                      for offset in range((end - start).days + 1))
    return list(dict.fromkeys(values))


def resolve_schedule_date(filename, document_date, post_text, post_id):
    sources = []
    try:
        text_sources = [("filename", filename), ("document", document_date)]
        if re.search(r"расписан|180\s*Им", post_text, re.I):
            text_sources.append(("post", post_text))
        for label, text in text_sources:
            found = dates_in_text(str(text))
            if label == "post" and len(set(found)) > 1:
                raise RuntimeError("ambiguous post date")
            if label != "post" and len(set(found)) > 1:
                raise RuntimeError(f"multiple dates in {label}")
            if found:
                sources.extend((label, value) for value in set(found))
        distinct = {value for _, value in sources}
        if len(distinct) > 1:
            raise RuntimeError("conflicting schedule dates")
        return next((value for label, value in sources if label == "filename"), None) or (
            next((value for label, value in sources if label == "document"), None)
            or next((value for label, value in sources if label == "post"), "")
        )
    except RuntimeError as exc:
        raise RuntimeError(f"post {post_id} date: {exc}") from None


def is_schedule_candidate(post):
    text = post.get("text", "")
    docs = [a.get("doc", {}) for a in post.get("attachments", []) if a.get("doc")]
    if docs:
        return bool(re.search(r"расписан|raspisanie|180\s*Им", text + " " + " ".join(str(d.get("title", "")) for d in docs), re.I))
    return bool(re.search(r"расписан.{0,80}180\s*Им|180\s*Им.{0,80}расписан", text, re.I))


SUBGROUP_TEACHERS = {
    "информатика": ("Жупикова", "Степанищева"),
    "иностранный язык": ("Коннова", "Джамалова"),
    "инженерная графика": ("Сергунова", "Татаров"),
}


def lesson_entries(subject, room):
    """Pair numbered subgroups with rooms only when the mapping is unambiguous."""
    subject = " ".join(subject.split())
    name = r"[А-ЯЁ][а-яё-]+\s+[А-ЯЁ]\.\s*[А-ЯЁ]\."
    split = re.fullmatch(r"1\.\s*(.+?)\s+2\.\s*(.+)", subject)
    single = re.fullmatch(r"([12])\.\s*(.+)", subject) if not split else None
    shared = re.fullmatch(rf"(.+?)\s+({name})\s+({name})", subject)
    rooms = room.split()
    known_order = False
    if split or shared:
        if len(rooms) != 2 or not all(re.fullmatch(r"\d+[а-яА-Яa-zA-Z]?", r) for r in rooms):
            return [(subject, "", room)]
        if split:
            parts = zip(split.groups(), rooms)
        else:
            title, first, second = shared.groups()
            pairs = [(first, rooms[0]), (second, rooms[1])]
            order = SUBGROUP_TEACHERS.get(title.casefold())
            teacher_order = (first.split()[0], second.split()[0])
            known_order = bool(order and teacher_order in (order, order[::-1]))
            if known_order and teacher_order != order:
                pairs.reverse()
            parts = [(f"{title} {teacher}", location) for teacher, location in pairs]
    else:
        parts = [(single.group(2) if single else subject, room)]
    entries = []
    for index, (text, location) in enumerate(parts, 1):
        teacher = re.fullmatch(rf"(.+?)\s+({name})", text)
        title, detail = teacher.groups() if teacher else (text, "")
        if detail:
            detail = re.sub(r"([А-ЯЁ]\.)\s*([А-ЯЁ]\.)", r"\1 \2", detail)
        if split or single or known_order:
            subgroup = single.group(1) if single else index
            detail = f"{subgroup} подгр." + (f" · {detail}" if detail else "")
        elif shared:
            detail = "Подгр. не указана" + (f" · {detail}" if detail else "")
        entries.append((title, detail, location))
    return entries


def render_png(rows, post_id, date=""):
    return render_schedules([(date, rows)], post_id)


def render_schedules(schedules, post_id):
    if len(schedules) > 1:
        schedules = sorted(schedules, key=lambda item: datetime.strptime(item[0], "%d.%m.%Y"))
    cards = [render_day(rows, date) for date, rows in schedules]
    image = cards[0]
    if len(cards) > 1:
        gap = 12
        # Two columns retain the old layout for two days and keep mobile previews readable.
        columns = 2
        # For long ranges, balance rows/columns before scaling to the photo size limit.
        def grid(cols):
            return [cards[i:i + cols] for i in range(0, len(cards), cols)]

        def dimensions(cols):
            return (cols * cards[0].width + (cols - 1) * gap,
                    sum(max(card.height for card in row) for row in grid(cols)) +
                    (len(grid(cols)) - 1) * gap)

        if sum(dimensions(columns)) > 10000:
            columns = min(range(2, len(cards) + 1), key=lambda cols: sum(dimensions(cols)))
        width, height = dimensions(columns)
        scale = min(1.0, 10000 / (width + height))
        image = Image.new("RGB", (max(1, int(width * scale)), max(1, int(height * scale))), "#f4f0e8")
        y = 0
        for row in grid(columns):
            row_height = max(card.height for card in row)
            if y:
                image.paste("#121316", (0, int((y-gap)*scale), image.width, int(y*scale)))
            x = 0
            for card in row:
                if x:
                    image.paste("#121316", (int((x-gap)*scale), int(y*scale), int(x*scale), int((y+row_height)*scale)))
                left, top = int(x*scale), int(y*scale)
                size = (max(1, int((x+card.width)*scale)-left),
                        max(1, int((y+card.height)*scale)-top))
                image.paste(card if scale == 1 else card.resize(size, Image.Resampling.LANCZOS), (left, top))
                x += card.width + gap
            y += row_height + gap
    output = Path(__file__).parent / "output"
    output.mkdir(exist_ok=True)
    path = output / ("180im-preview.png" if post_id == "preview" else f"180im-{post_id}.png")
    image.save(path)
    return path


def render_day(rows, date):
    font_dir = Path(__file__).parent / "fonts"
    display_path = font_dir / "Unbounded-SemiBold.ttf"
    body_path = font_dir / "GolosText-Regular.ttf"
    for required_font in (display_path, body_path):
        if not required_font.is_file():
            raise FileNotFoundError(f"Required project font is missing: {required_font}")
    def display(size):
        return ImageFont.truetype(str(display_path), size)

    def body(size):
        return ImageFont.truetype(str(body_path), size)

    time_font, subject_font, detail_font = display(42), body(49), body(38)
    ink, paper, orange, muted = "#121316", "#f4f0e8", "#ff5a1f", "#625c51"
    lesson_times = {
        "1": "08:30–09:30",
        "2": "09:40–10:40",
        "3": "11:10–12:10",
        "4": "12:20–13:20",
        "5": "13:30–14:30",
        "6": "14:40–15:40",
        "7": "15:50–16:50",
        "8": "17:00–18:00",
    }
    def wrap(text, font, max_width):
        lines, current = [], ""
        for word in text.split():
            candidate = f"{current} {word}".strip()
            if current and font.getlength(candidate) > max_width:
                lines.append(current)
                current = word
            else:
                current = candidate
            while font.getlength(current) > max_width:
                cut = next(i for i in range(1, len(current)+1) if font.getlength(current[:i]) > max_width)
                lines.append(current[:cut-1])
                current = current[cut-1:]
        if current:
            lines.append(current)
        return lines

    layout = []
    height = 664 if rows else 826
    for row in rows:
        number = str(row[0]).strip().lstrip("0") if len(row) > 1 else ""
        subject = row[1] if len(row) > 1 else row[0]
        room = row[2].strip() if len(row) > 2 else ""
        if room in ("", "-", "—"):
            room = "—"
        gap = None
        if layout and number in lesson_times and layout[-1][0] in lesson_times:
            previous = layout[-1][0]
            if int(number) == int(previous) + 1:
                gap = 30 if previous == "2" else 10
        entries = []
        for title, detail, location in lesson_entries(subject, room):
            badge_font = time_font if time_font.getlength(location) <= 180 else body(34)
            badge_w = max(133, min(245, int(badge_font.getlength(location)) + 24))
            lines = wrap(title, subject_font, 768 - badge_w)
            notes = wrap(detail, detail_font, 768 - badge_w)
            rooms = wrap(location, badge_font, badge_w - 12)
            text_h = len(lines)*56 + (12 + len(notes)*46 if notes else 0)
            entry_h = max(text_h, 82 + 39*(len(rooms)-1))
            entries.append((lines, notes, rooms, badge_font, badge_w, entry_h))
        content_h = sum(entry[-1] for entry in entries) + 34*(len(entries)-1)
        block_h = max(162, content_h)
        layout.append((number, gap, entries, content_h, block_h))
        height += (117 if gap else 45) + block_h

    image = Image.new("RGB", (1080, height + 52), paper)
    draw = ImageDraw.Draw(image)
    assets = Path(__file__).parent / "assets"
    with Image.open(assets / "bsk-header.png") as header:
        image.paste(header, (0, 0))
    draw.rectangle((0, 122, 1080, 576), fill=ink)
    for x in range(0, 1080, 88):
        draw.line((x, 122, x, 575), "#202125", 2)
    for y in range(122, 576, 88):
        draw.line((0, y, 1080, y), "#202125", 2)
    with Image.open(assets / "bsk-floor.png") as floor:
        count = len(layout)
        step = min(64, 212 // max(count-1, 1))
        for i in reversed(range(count)):
            image.paste(floor, (703, 254 + i*step - (count-1)*step//2), floor)
    draw.text((49, 249), "180Им", paper, display(128), anchor="lm")
    label, day = "Расписание", ""
    if date:
        dt = datetime.strptime(date, "%d.%m.%Y")
        months = "января февраля марта апреля мая июня июля августа сентября октября ноября декабря".split()
        label = f"{dt.day} {months[dt.month-1]}"
        day = "Понедельник Вторник Среда Четверг Пятница Суббота Воскресенье".split()[dt.weekday()]
    date_font = display(55)
    draw.text((54, 383), label, orange, date_font, anchor="lm")
    draw.line((54, 431, 54+date_font.getlength(label), 431), orange, 7)
    if layout and layout[0][0] in lesson_times and layout[-1][0] in lesson_times:
        start = lesson_times[layout[0][0]].split("–")[0]
        end = lesson_times[layout[-1][0]].split("–")[1]
        day = (day + " · " if day else "") + f"{start} → {end}"
    draw.text((54, 497), day, paper, body(39), anchor="lm")
    draw.rectangle((0, 576, 1080, 663), fill=orange, outline=ink, width=3)
    for x, text in [(51, "ВРЕМЯ"), (242, "ДИСЦИПЛИНА"), (930, "АУД.")]:
        draw.text((x, 620), text, ink, body(34), anchor="lm", stroke_width=1)

    if not layout:
        draw.text((51, 748), "В документе пары не указаны", muted, body(42), anchor="lm")
    y = 664
    for number, gap, entries, content_h, block_h in layout:
        if gap:
            for x in (51, 60, 69):
                draw.line((x, y+70, x+10, y+45), "#be4013", 4)
            draw.text((98, y+57), f"Перемена {gap} мин", muted, body(34), anchor="lm")
            draw.line((440, y+57, 1029, y+57), "#aaa69e", 2)
        y += 117 if gap else 45
        if number in lesson_times:
            start, end = lesson_times[number].split("–")
            draw.text((51, y+26), start, ink, time_font, anchor="lm")
            draw.text((51, y+83), end, muted, body(42), anchor="lm")
        if number:
            draw.text((51, y+140), f"{number} пара", "#b5370d", body(37), anchor="lm")
        top = y + (block_h-content_h)//2
        for lines, notes, rooms, badge_font, badge_w, entry_h in entries:
            center = top + entry_h//2
            half = 41 + 39*(len(rooms)-1)//2
            draw.rectangle((1029-badge_w, center-half, 1029, center+half), fill="#3b5bdb")
            for i, location in enumerate(rooms):
                draw.text((1029-badge_w//2, center-half+41+i*39), location, "white", badge_font, anchor="mm")
            text_y = top
            for line in lines:
                draw.text((242, text_y+27), line, ink, subject_font, anchor="lm", stroke_width=1)
                text_y += 56
            for note in notes:
                draw.text((242, text_y+35), note, muted, detail_font, anchor="lm")
                text_y += 46
            top += entry_h + 34
        y += block_h
    return image


def send_telegram(path, post):
    token, chat = env("TG_TOKEN"), env("CHAT_ID")
    endpoint = f"https://api.telegram.org/bot{token}/sendPhoto"
    try:
        with path.open("rb") as image:
            response = requests.post(endpoint, data={"chat_id": chat, "caption": f"Расписание группы 180Им · VK post {post['id']}"[:1024]},
                                     files={"photo": (path.name, image, "image/png")}, timeout=60)
    except requests.RequestException:
        raise RuntimeError("Telegram network request failed") from None
    if not response.ok:
        detail = redact_secrets(" ".join(response.text.split()))
        raise RuntimeError(f"Telegram HTTP {response.status_code}: {detail}")
    try:
        result = response.json()
    except ValueError:
        raise RuntimeError(f"Telegram HTTP {response.status_code}: invalid JSON response") from None
    if not result.get("ok"):
        detail = " ".join(str(result.get("description", "Telegram API error")).split())
        detail = redact_secrets(detail)
        raise RuntimeError(f"Telegram HTTP {response.status_code}: {detail}")
    return result.get("result") if isinstance(result.get("result"), dict) else None


# Fixed to this bot's dedicated Worker so credentials cannot be redirected by a workflow input.
SCHEDULE_WORKER = "https://bsk-180im-schedule.pro2341dfgh.workers.dev"


def telegram_webhook_call(method, parameters=None):
    if method not in ("getWebhookInfo", "setWebhook", "deleteWebhook"):
        raise ValueError("Invalid webhook operation")
    endpoint = f"https://api.telegram.org/bot{env('TG_TOKEN')}/{method}"
    try:
        response = requests.post(endpoint, json=parameters or {}, timeout=15)
        result = response.json()
    except (requests.RequestException, ValueError):
        raise RuntimeError(f"Telegram {method} unavailable") from None
    if not response.ok or not isinstance(result, dict) or not result.get("ok"):
        raise RuntimeError(f"Telegram {method} failed (HTTP {response.status_code})")
    return result.get("result")


def sync_schedule_reference(message, post_id):
    secret = os.getenv("SCHEDULE_SYNC_SECRET")
    if not secret or not isinstance(message, dict):
        return
    photo = message.get("photo") or []
    file_id = photo[-1].get("file_id") if photo else None
    message_id = message.get("message_id")
    if not file_id and not message_id:
        LOG.warning("No media reference returned by Telegram for VK post %s", post_id)
        return
    for attempt in range(3):
        try:
            response = requests.post(SCHEDULE_WORKER + "/schedule",
                json={"post_id": post_id, "file_id": file_id, "message_id": message_id},
                headers={"Authorization": f"Bearer {secret}"}, timeout=8, allow_redirects=False)
            if response.status_code == 204:
                LOG.info("Updated instant schedule reference for VK post %s", post_id)
                return
            if response.status_code < 500 and response.status_code != 429:
                break
        except requests.RequestException:
            pass
        if attempt < 2:
            time.sleep(attempt + 1)
    # A cache outage must not cause another publication to the Telegram group.
    LOG.warning("Instant schedule cache update failed for VK post %s", post_id)


def configure_schedule_webhook(operation):
    current = telegram_webhook_call("getWebhookInfo")
    if not isinstance(current, dict) or not isinstance(current.get("url"), str):
        raise RuntimeError("Missing webhook state from Telegram")
    url = SCHEDULE_WORKER + "/telegram"
    if current["url"] and current["url"] != url:
        raise RuntimeError("A different Telegram webhook is active; current configuration not changed")
    if operation == "status":
        LOG.info("Instant schedule webhook is %s; pending updates=%s",
                 "enabled" if current["url"] == url else "disabled", current.get("pending_update_count"))
        return
    if operation == "disable":
        if current["url"] and not telegram_webhook_call("deleteWebhook", {"drop_pending_updates": False}):
            raise RuntimeError("Telegram did not confirm disabling the webhook")
        if telegram_webhook_call("getWebhookInfo").get("url"):
            raise RuntimeError("Telegram webhook remains configured")
        LOG.info("Instant webhook disabled; the standard polling mode can resume")
        return
    if operation != "enable":
        raise RuntimeError("Unknown Telegram webhook operation")
    sync_secret, hook_secret = env("SCHEDULE_SYNC_SECRET"), env("SCHEDULE_WEBHOOK_SECRET")
    if not re.fullmatch(r"[A-Za-z0-9_-]{24,256}", hook_secret):
        raise RuntimeError("Invalid webhook secret configuration")
    try:
        response = requests.get(SCHEDULE_WORKER + "/schedule",
            headers={"Authorization": f"Bearer {sync_secret}"}, timeout=10, allow_redirects=False)
        ready = response.status_code == 200 and response.json().get("ready") is True
    except (requests.RequestException, ValueError):
        raise RuntimeError("Could not verify the instant schedule Worker") from None
    if not ready:
        raise RuntimeError("Instant schedule Worker has no confirmed latest schedule; polling was left on")
    if not telegram_webhook_call("setWebhook", {"url": url, "secret_token": hook_secret,
            "allowed_updates": ["message"], "max_connections": 1, "drop_pending_updates": False}):
        raise RuntimeError("Telegram did not confirm enabling the webhook")
    if telegram_webhook_call("getWebhookInfo").get("url") != url:
        raise RuntimeError("Telegram did not report the expected webhook")
    LOG.info("Instant schedule webhook enabled; no Telegram message sent by setup")


def load_state():
    try:
        data = json.loads(STATE.read_text())
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError):
        return {}


def save_state_fields(**fields):
    data = load_state()
    data.update(fields)
    # Atomic replacement preserves the two independent progress markers.
    tmp = None
    try:
        with tempfile.NamedTemporaryFile(mode="w", encoding="utf-8", dir=STATE.parent,
                                         prefix=".state-", delete=False) as output:
            tmp = Path(output.name)
            json.dump(data, output)
        tmp.replace(STATE)
    finally:
        if tmp is not None:
            tmp.unlink(missing_ok=True)


def load_last():
    try:
        return int(load_state().get("last_post_id", 0))
    except (ValueError, TypeError):
        return 0


def save_last(post_id):
    save_state_fields(last_post_id=post_id)


def telegram_updates(offset):
    endpoint = f"https://api.telegram.org/bot{env('TG_TOKEN')}/getUpdates"
    try:
        response = requests.post(endpoint, json={
            "offset": offset, "limit": 100, "timeout": 0, "allowed_updates": ["message"],
        }, timeout=15)
    except requests.RequestException:
        raise RuntimeError("Telegram getUpdates network request failed") from None
    if response.status_code == 409 and os.getenv("SCHEDULE_SYNC_SECRET"):
        info = telegram_webhook_call("getWebhookInfo")
        if isinstance(info, dict) and info.get("url") == SCHEDULE_WORKER + "/telegram":
            LOG.info("Telegram commands handled by the instant webhook")
            return []
    if not response.ok:
        raise RuntimeError(f"Telegram getUpdates HTTP {response.status_code}")
    try:
        data = response.json()
    except ValueError:
        raise RuntimeError("Telegram getUpdates returned invalid JSON") from None
    if not isinstance(data, dict) or not data.get("ok") or not isinstance(data.get("result"), list):
        raise RuntimeError("Telegram getUpdates returned an invalid response")
    return data["result"]


def is_schedule_command(message, chat_id, now):
    chat = message.get("chat", {})
    sender = message.get("from", {})
    stamp = message.get("date")
    return (
        chat.get("type") in ("group", "supergroup")
        and str(chat.get("id")) == str(chat_id)
        and not sender.get("is_bot")
        and isinstance(stamp, int) and -60 <= now - stamp <= TELEGRAM_COMMAND_MAX_AGE
        and (message.get("text") or "").strip().casefold() == TELEGRAM_START
    )


def check_telegram_commands():
    """Reply once per batch to fresh requests from only the configured group."""
    chat = env("CHAT_ID")
    now = time.time()
    state = load_state()
    try:
        last_update = float(state.get("telegram_update_seen_at", 0))
        offset = max(0, int(state.get("telegram_update_offset", 0)))
        # After a week without updates Telegram may choose a new random ID.
        if now - last_update >= 6 * 86400:
            offset = 0
    except (ValueError, TypeError):
        offset = 0
    updates = [u for u in telegram_updates(offset)
               if isinstance(u, dict) and isinstance(u.get("update_id"), int)
               and u["update_id"] >= offset]
    if not updates:
        return
    if any(is_schedule_command(u.get("message") or {}, chat, now) for u in updates):
        # Latest posted attachment, fail closed if it cannot be parsed.
        send_latest_schedule_test(max_downloads=1)
        LOG.info("Answered schedule command in configured group")
    # Confirm only after the send succeeds; GitHub Actions persists state.json.
    save_state_fields(telegram_update_offset=max(u["update_id"] for u in updates) + 1,
                      telegram_update_seen_at=int(now))


def run_scheduled_checks():
    """Keep automatic announcements independent of incoming command polling."""
    errors = []
    for label, check in (("VK", check_once), ("Telegram commands", check_telegram_commands)):
        try:
            check()
        except Exception as exc:
            errors.append(f"{label}: {safe_error(exc)}")
    if errors:
        raise RuntimeError("; ".join(errors))


def process_post(post, persist=True):
    """Process a single wall post. Persist its ID only after processing/send succeeds."""
    if not is_schedule_candidate(post):
        if persist:
            save_last(post["id"])
        return
    schedules = extract_post_schedule(post)
    if any(rows for _, rows in schedules):
        if any(not date for date, _ in schedules):
            raise RuntimeError(f"post {post['id']} date: schedule date not found")
        image = render_schedules(schedules, post["id"])
        sent = send_telegram(image, post)
        LOG.info("Sent schedule from VK post %s", post["id"])
        if persist:
            sync_schedule_reference(sent, post["id"])
    else:
        LOG.info("No 180Им schedule in VK post %s", post["id"])
    if persist:
        save_last(post["id"])


def check_once():
    """One bounded VK check; suitable for scheduled CI jobs."""
    last_id = load_last()
    if last_id == 0:
        posts = vk_wall(count=100)
        if posts:
            save_last(max(item["id"] for item in posts))
            LOG.info("Initial wall baseline saved; existing posts skipped")
        else:
            LOG.info("Wall is empty; nothing to process")
        return
    offset = 0
    pending = {}
    while True:
        posts = vk_wall(count=20, offset=offset)
        if not posts:
            break
        for post in posts:
            if post["id"] > last_id:
                pending[post["id"]] = post
        if any(item["id"] <= last_id and not item.get("is_pinned") for item in posts) or len(posts) < 20:
            break
        offset += len(posts)
    processed = 0
    for post_id in sorted(pending):
        process_post(pending[post_id])
        last_id = post_id
        processed += 1
    LOG.info("Ordinary check complete: processed=%s last_post_id=%s", processed, last_id)


def send_latest_schedule_test(max_posts=40, max_downloads=2, time_limit=150):
    """Inspect recent post metadata first and download only the newest candidates."""
    started = time.monotonic()
    posts = vk_wall(count=max_posts)
    all_candidates = [post for post in posts if is_schedule_candidate(post)]
    all_candidates.sort(key=lambda item: (item.get("date", 0), item["id"]), reverse=True)
    candidates = all_candidates[:max_downloads]
    if not candidates:
        LOG.info("Latest schedule search: posts=%s candidates=0 downloads=0 elapsed=%.1fs",
                 len(posts), time.monotonic() - started)
        raise RuntimeError(f"no schedule candidate in latest {len(posts)} posts")
    latest = None
    downloads = 0
    for post in candidates:
        if time.monotonic() - started >= time_limit:
            LOG.error("Latest candidate failed: posts=%s candidates=%s downloads=%s post=%s stage=timeout",
                      len(posts), len(all_candidates), downloads, post["id"])
            raise RuntimeError(f"post {post['id']} search: time limit reached")
        downloads += int(any(
            a.get("doc", {}).get("url") and attachment_extension(a["doc"]) in ("doc", "docx")
            for a in post.get("attachments", [])
        ))
        try:
            schedules = extract_post_schedule(post)
        except Exception as exc:
            stage = "date" if "date:" in str(exc) or "schedule date" in str(exc) else "download-or-parse"
            LOG.error("Latest candidate failed: posts=%s candidates=%s downloads=%s post=%s stage=%s",
                      len(posts), len(all_candidates), downloads, post["id"], stage)
            raise RuntimeError(f"post {post['id']} {stage}: {safe_error(exc)}") from None
        if not any(rows for _, rows in schedules) or any(not date for date, _ in schedules):
            LOG.error("Latest candidate failed: posts=%s candidates=%s downloads=%s post=%s stage=parse",
                      len(posts), len(all_candidates), downloads, post["id"])
            raise RuntimeError(f"post {post['id']} parse: group, date, or lessons not found")
        candidate_date = max(datetime.strptime(date, "%d.%m.%Y") for date, _ in schedules)
        if latest is None or (candidate_date, post.get("date", 0), post["id"]) > (
            latest["parsed_date"], latest["post"].get("date", 0), latest["post"]["id"]
        ):
            latest = {"date": candidate_date.strftime("%d.%m.%Y"), "parsed_date": candidate_date,
                      "schedules": schedules, "post": post}
    if latest is None:
        raise RuntimeError(f"no valid schedule among {len(candidates)} candidates")
    image = render_schedules(latest["schedules"], latest["post"]["id"])
    send_telegram(image, latest["post"])
    elapsed = time.monotonic() - started
    LOG.info("Latest schedule sent: posts=%s candidates=%s downloads=%s post=%s date=%s elapsed=%.1fs",
             len(posts), len(all_candidates), downloads, latest["post"]["id"], latest["date"], elapsed)


def main():
    interval = max(1, int(os.getenv("POLL_INTERVAL_SECONDS", "10")))
    last_id = load_last()
    if last_id == 0:
        # Establish a baseline on first start; do not send the existing wall backlog.
        latest = vk_wall()
        if latest:
            last_id = max(item["id"] for item in latest)
            save_last(last_id)
        LOG.info("Initial wall baseline saved at post id=%s", last_id)
    LOG.info("Starting VK wall.get polling; latest processed post id=%s", last_id)
    while True:
        try:
            posts = sorted(vk_wall(), key=lambda item: item["id"])
            for post in posts:
                if post["id"] <= last_id:
                    continue
                process_post(post)
                last_id = post["id"]
        except Exception as exc:
            # Never include tracebacks: requests exceptions may contain credential URLs.
            LOG.error("Polling failed: %s", safe_error(exc))
        try:
            check_telegram_commands()
        except Exception as exc:
            LOG.error("Telegram commands failed: %s", safe_error(exc))
        time.sleep(interval)


def safe_error(exc):
    """Only return sanitized message text for top-level logs."""
    return redact_secrets(str(exc))


def redact_secrets(message):
    for name in ("VK_TOKEN", "TG_TOKEN", "CHAT_ID"):
        secret = os.getenv(name)
        if secret:
            message = message.replace(secret, "[REDACTED]")
    return message


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--test-send", metavar="DOCX", help="Send schedule from this DOCX once; do not poll VK or access state.json")
    parser.add_argument("--check-once", action="store_true", help="Check VK once, process new posts, and exit")
    parser.add_argument("--send-latest-test", action="store_true", help="Send latest schedule found on VK once; do not read or modify state.json")
    parser.add_argument("--webhook", choices=("status", "enable", "disable"))
    args = parser.parse_args()
    try:
        if args.webhook:
            configure_schedule_webhook(args.webhook)
        elif args.test_send:
            schedule_date, lessons = extract_docx_schedule(Path(args.test_send).read_bytes())
            if not lessons:
                raise RuntimeError("No schedule rows for group 180Им were found in the DOCX.")
            image = render_png(lessons, "test", schedule_date)
            send_telegram(image, {"id": "test"})
            LOG.info("Test image sent for 180Им, date=%s", schedule_date or "unknown")
        elif args.check_once:
            run_scheduled_checks()
        elif args.send_latest_test:
            send_latest_schedule_test()
        else:
            main()
    except Exception as exc:
        LOG.error("%s", safe_error(exc))
        raise SystemExit(1) from None
