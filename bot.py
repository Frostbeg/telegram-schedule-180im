"""Poll a public VK wall, extract 180Им schedule data and post a PNG to Telegram."""
import io
import json
import logging
import os
import re
import argparse
from datetime import datetime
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


def extract_docx_schedule(content, group="180Им"):
    """Read this timetable's repeating group-column layout (number, subject, room)."""
    if document_format(content) != "docx":
        raise RuntimeError("invalid DOCX package")
    document = Document(io.BytesIO(content))
    date_sources = [paragraph.text for paragraph in document.paragraphs]
    date_sources.extend(
        paragraph.text
        for section in document.sections
        for paragraph in section.header.paragraphs + section.footer.paragraphs
    )
    document_dates = []
    for text in date_sources:
        try:
            document_dates.extend(dates_in_text(text))
        except RuntimeError as exc:
            raise RuntimeError(f"document date: {exc}") from None
    if len(set(document_dates)) > 1:
        raise RuntimeError("conflicting schedule dates in document")
    date = document_dates[0] if document_dates else ""
    target = re.sub(r"\s+", "", group).casefold()
    for table in document.tables:
        if not table.rows:
            continue
        headers = [re.sub(r"\s+", "", cell.text).casefold() for cell in table.rows[0].cells]
        try:
            group_col = headers.index(target)
        except ValueError:
            continue
        lessons = []
        for row in table.rows[2:]:
            cells = [re.sub(r"\s+", " ", cell.text).strip() for cell in row.cells]
            number = cells[0] if cells else ""
            subject = cells[group_col] if group_col < len(cells) else ""
            room = cells[group_col + 1] if group_col + 1 < len(cells) else ""
            if subject and subject not in (" ", "-") and subject.strip():
                lessons.append([number, subject, room])
        return date, lessons
    return date, []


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
    """Return date and group rows, downloading a DOCX attachment at most once."""
    content = attachment_docx(post)
    title = next(
        (str(a.get("doc", {}).get("title", "")) for a in post.get("attachments", [])
         if a.get("doc")),
        "",
    )
    if content:
        document_date, rows = extract_docx_schedule(content)
        return resolve_schedule_date(title, document_date, post.get("text", ""), post["id"]), rows
    rows = extract_group(post)
    return resolve_schedule_date(title, "", post.get("text", ""), post["id"]), rows


def dates_in_text(text):
    values = []
    for match in re.finditer(r"(?<!\d)\d{1,2}\.\d{1,2}\.\d{4}(?!\d)", text):
        raw = match.group()
        try:
            parsed = datetime.strptime(raw, "%d.%m.%Y")
        except ValueError:
            raise RuntimeError("invalid schedule date")
        if not 2020 <= parsed.year <= 2035:
            raise RuntimeError("implausible schedule year")
        values.append(parsed.strftime("%d.%m.%Y"))
    return values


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
        return bool(re.search(r"расписан|180\s*Им", text + " " + " ".join(str(d.get("title", "")) for d in docs), re.I))
    return bool(re.search(r"расписан.{0,80}180\s*Им|180\s*Им.{0,80}расписан", text, re.I))


def render_png(rows, post_id, date=""):
    output = Path(__file__).parent / "output"
    output.mkdir(exist_ok=True)
    font_dir = Path(__file__).parent / "fonts"
    display_path = font_dir / "Unbounded-SemiBold.ttf"
    body_path = font_dir / "GolosText-Regular.ttf"
    for required_font in (display_path, body_path):
        if not required_font.is_file():
            raise FileNotFoundError(f"Required project font is missing: {required_font}")
    title_font = ImageFont.truetype(str(display_path), 43)
    eyebrow_font = ImageFont.truetype(str(body_path), 18)
    pair_font = ImageFont.truetype(str(display_path), 31)
    body_font = ImageFont.truetype(str(body_path), 27)
    small_font = ImageFont.truetype(str(body_path), 19)
    time_font = ImageFont.truetype(str(body_path), 16)
    width, pad, break_height = 720, 30, 34
    content_width = width - 2 * pad
    probe = ImageDraw.Draw(Image.new("RGB", (1, 1)))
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
    break_minutes = {"1": 10, "2": 30, "3": 10, "4": 10, "5": 10, "6": 10, "7": 10, "8": 10}

    def wrap(text, font, max_width):
        words = text.split()
        lines, current = [], ""
        for word in words:
            candidate = f"{current} {word}".strip()
            if current and probe.textbbox((0, 0), candidate, font=font)[2] > max_width:
                lines.append(current)
                current = word
            else:
                current = candidate
        if current:
            lines.append(current)
        return lines or [""]

    lesson_layout = []
    for row in rows:
        number = row[0] if len(row) > 0 else ""
        subject = row[1] if len(row) > 1 else "Пара"
        room = row[2] if len(row) > 2 and row[2].strip() not in ("", "-", "—") else "ауд. не указана"
        wrapped = wrap(subject, body_font, content_width - 148)
        lesson_layout.append((number, room, wrapped, lesson_times.get(str(number).strip(), "")))

    header_height = 240
    ticker_height = 52
    height = header_height + ticker_height
    for number, _, lines, _ in lesson_layout:
        height += 112 + len(lines) * 38
        if str(number).strip() in break_minutes:
            height += break_height
    height += 28
    image = Image.new("RGB", (width, height), "#f4f0e8")
    draw = ImageDraw.Draw(image)
    # Editorial blueprint header in the reference site's ink / paper / orange palette.
    for yy in range(header_height):
        draw.line((0, yy, width, yy), fill="#121316")
    for xx in range(0, width, 72):
        draw.line((xx, 0, xx, header_height), fill="#292a2d", width=1)
    draw.text((pad, 24), "БСК  /  РАСПИСАНИЕ ЗАНЯТИЙ", font=eyebrow_font, fill="#a9a49a")
    draw.line((pad, 59, width - pad, 59), fill="#414144", width=1)
    draw.text((pad - 3, 79), "180Им", font=title_font, fill="#f4f0e8")
    # Orange rule and date block echo the site's high-contrast accent system.
    draw.rectangle((pad, 157, pad + 76, 165), fill="#ff5a1f")
    date_label = date or "Новая публикация VK"
    draw.text((pad, 178), date_label, font=small_font, fill="#f4f0e8")
    count_text = f"{len(lesson_layout):02d} ПАРЫ"
    count_width = draw.textbbox((0, 0), count_text, font=eyebrow_font)[2]
    draw.text((width - pad - count_width, 181), count_text, font=eyebrow_font, fill="#a9a49a")
    draw.text((pad, 216), "ГРУППА · УЧЕБНОЕ РАСПИСАНИЕ", font=eyebrow_font, fill="#a9a49a")

    ticker_y = header_height
    draw.rectangle((0, ticker_y, width, ticker_y + ticker_height), fill="#ff5a1f")
    draw.text((pad, ticker_y + 13), "ПАРЫ  /  АУДИТОРИИ  /  ДИСЦИПЛИНЫ", font=eyebrow_font, fill="#121316")
    star_x, star_y = width - 48, ticker_y + 26
    for dx, dy in ((0, 15), (15, 0), (11, 11), (11, -11)):
        draw.line((star_x - dx, star_y - dy, star_x + dx, star_y + dy), fill="#121316", width=3)

    y = header_height + ticker_height
    for number, room, lines, lesson_time in lesson_layout:
        card_height = 112 + len(lines) * 38
        draw.rectangle((0, y, width, y + card_height), fill="#faf8f3" if int(number) % 2 else "#e8e1d4")
        draw.line((0, y, width, y), fill="#121316", width=2)
        pair_number = f"{int(number):02d}" if str(number).isdigit() else str(number)
        draw.text((pad, y + 22), pair_number, font=pair_font, fill="#ff5a1f", stroke_width=1, stroke_fill="#121316")
        draw.text((pad, y + 67), "ПАРА", font=eyebrow_font, fill="#625c51")
        text_x = pad + 105
        text_y = y + 18
        for line in lines:
            draw.text((text_x, text_y), line, font=body_font, fill="#121316")
            text_y += 38
        if lesson_time:
            time_width = draw.textbbox((0, 0), lesson_time, font=time_font)[2]
            time_x, time_y = text_x, y + card_height - 42
            draw.rounded_rectangle(
                (time_x, time_y - 2, time_x + time_width + 18, time_y + 27),
                radius=5,
                fill="#ff5a1f",
            )
            draw.text((time_x + 9, time_y + 2), lesson_time, font=time_font, fill="#121316")
        room_width = draw.textbbox((0, 0), room, font=small_font)[2]
        room_x = width - pad - room_width - 20
        room_y = y + card_height - 42
        draw.rectangle((room_x - 10, room_y - 4, width - pad, room_y + 28), fill="#3b5bdb")
        draw.text((room_x, room_y), room, font=small_font, fill="#f4f0e8")
        draw.line((pad, y + card_height, width - pad, y + card_height), fill="#121316", width=1)
        y += card_height
        minutes = break_minutes.get(str(number).strip())
        if minutes:
            label = f"ПЕРЕМЕНА · {minutes} МИН"
            label_width = draw.textbbox((0, 0), label, font=time_font)[2]
            label_y = y + (break_height - 16) // 2
            draw.line((pad, y + break_height // 2, (width - label_width) // 2 - 14,
                       y + break_height // 2), fill="#d2c8b8", width=1)
            draw.line(((width + label_width) // 2 + 14, y + break_height // 2, width - pad,
                       y + break_height // 2), fill="#d2c8b8", width=1)
            draw.text(((width - label_width) // 2, label_y), label, font=time_font, fill="#625c51")
            y += break_height
    path = output / ("180im-preview.png" if post_id == "preview" else f"180im-{post_id}.png")
    image.save(path)
    return path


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


def load_last():
    try:
        return int(json.loads(STATE.read_text()).get("last_post_id", 0))
    except (OSError, ValueError, TypeError):
        return 0


def save_last(post_id):
    STATE.write_text(json.dumps({"last_post_id": post_id}))


def process_post(post, persist=True):
    """Process a single wall post. Persist its ID only after processing/send succeeds."""
    if not is_schedule_candidate(post):
        if persist:
            save_last(post["id"])
        return
    date, rows = extract_post_schedule(post)
    if rows:
        if not date:
            raise RuntimeError(f"post {post['id']} date: schedule date not found")
        image = render_png(rows, post["id"], date)
        send_telegram(image, post)
        LOG.info("Sent schedule from VK post %s", post["id"])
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
            date, rows = extract_post_schedule(post)
        except Exception as exc:
            stage = "date" if "date:" in str(exc) or "schedule date" in str(exc) else "download-or-parse"
            LOG.error("Latest candidate failed: posts=%s candidates=%s downloads=%s post=%s stage=%s",
                      len(posts), len(all_candidates), downloads, post["id"], stage)
            raise RuntimeError(f"post {post['id']} {stage}: {safe_error(exc)}") from None
        if not rows or not date:
            LOG.error("Latest candidate failed: posts=%s candidates=%s downloads=%s post=%s stage=parse",
                      len(posts), len(all_candidates), downloads, post["id"])
            raise RuntimeError(f"post {post['id']} parse: group, date, or lessons not found")
        candidate_date = datetime.strptime(date, "%d.%m.%Y")
        if latest is None or (candidate_date, post.get("date", 0), post["id"]) > (
            latest["parsed_date"], latest["post"].get("date", 0), latest["post"]["id"]
        ):
            latest = {"date": date, "parsed_date": candidate_date, "rows": rows, "post": post}
    if latest is None:
        raise RuntimeError(f"no valid schedule among {len(candidates)} candidates")
    image = render_png(latest["rows"], latest["post"]["id"], latest["date"])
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
    args = parser.parse_args()
    try:
        if args.test_send:
            schedule_date, lessons = extract_docx_schedule(Path(args.test_send).read_bytes())
            if not lessons:
                raise RuntimeError("No schedule rows for group 180Им were found in the DOCX.")
            image = render_png(lessons, "test", schedule_date)
            send_telegram(image, {"id": "test"})
            LOG.info("Test image sent for 180Им, date=%s", schedule_date or "unknown")
        elif args.check_once:
            check_once()
        elif args.send_latest_test:
            send_latest_schedule_test()
        else:
            main()
    except Exception as exc:
        LOG.error("%s", safe_error(exc))
        raise SystemExit(1) from None
