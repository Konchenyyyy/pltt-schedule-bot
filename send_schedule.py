import html
import os
import re
import io
import zipfile
import xml.etree.ElementTree as ET
import subprocess
import tempfile
import time
from collections import defaultdict
from datetime import date, datetime, timedelta
from pathlib import Path
from urllib.parse import urljoin
from zoneinfo import ZoneInfo

import httpx
from bs4 import BeautifulSoup
from docx import Document
from docx.table import Table

BASE_URL = "https://pltt.ru"
SCHEDULE_INDEX = f"{BASE_URL}/ru/students/schedule/"
DAILY_FILES_URL = f"{BASE_URL}/ru/studentsPtz/schedule/"

BOT_TOKEN = os.environ["BOT_TOKEN"]
OWNER_CHAT_ID = os.environ["OWNER_CHAT_ID"].strip()
SUPABASE_URL = os.environ["SUPABASE_URL"].rstrip("/")
SUPABASE_KEY = os.environ["SUPABASE_KEY"].strip()
MODE = os.environ.get("MODE", "today").strip().lower()
SYNC_ONLY = os.environ.get("SYNC_ONLY", "0") == "1"
BROADCAST_TEXT = os.environ.get("BROADCAST_TEXT", "").strip()

TZ = ZoneInfo("Europe/Moscow")
WEEKDAYS = [
    "Понедельник",
    "Вторник",
    "Среда",
    "Четверг",
    "Пятница",
    "Суббота",
    "Воскресенье",
]
MONTHS = {
    "января": 1,
    "февраля": 2,
    "марта": 3,
    "апреля": 4,
    "мая": 5,
    "июня": 6,
    "июля": 7,
    "августа": 8,
    "сентября": 9,
    "октября": 10,
    "ноября": 11,
    "декабря": 12,
}
KEYCAP = {i: f"{i}\ufe0f\u20e3" for i in range(1, 10)}

def sb_headers(extra: dict[str, str] | None = None) -> dict[str, str]:
    headers = {
        "apikey": SUPABASE_KEY,
        "Content-Type": "application/json",
    }
    if extra:
        headers.update(extra)
    return headers

def fetch_bytes(client: httpx.Client, url: str) -> bytes:
    last_err: Exception | None = None
    for attempt in range(3):
        try:
            r = client.get(
                url,
                headers={
                    "User-Agent": (
                        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                        "AppleWebKit/537.36 (KHTML, like Gecko) "
                        "Chrome/131.0.0.0 Safari/537.36"
                    ),
                    "Accept-Language": "ru-RU,ru;q=0.9",
                },
            )
            r.raise_for_status()
            time.sleep(0.5)
            return r.content
        except httpx.HTTPError as e:
            last_err = e
            time.sleep(1.5 * (attempt + 1))
    assert last_err is not None
    raise last_err

def fetch_html(client: httpx.Client, url: str) -> str:
    return fetch_bytes(client, url).decode("utf-8", errors="replace")

def norm_key(name: str) -> str:
    lat_to_cyr = str.maketrans("abcehkmnoptx", "абсенкмнортх")
    cleaned = name.lower().replace("ё", "е").translate(lat_to_cyr)
    return re.sub(r"[^a-zа-я0-9]", "", cleaned)


def fetch_groups(client: httpx.Client) -> list[dict[str, str]]:
    r = client.get(
        f"{SUPABASE_URL}/rest/v1/groups?select=slug,name,url&order=name.asc",
        headers=sb_headers(),
    )
    r.raise_for_status()
    rows = r.json()
    return rows if rows else []

def upsert_rows(client: httpx.Client, table: str, on_conflict: str, rows: list[dict]) -> None:
    if not rows:
        return
    for i in range(0, len(rows), 100):
        r = client.post(
            f"{SUPABASE_URL}/rest/v1/{table}?on_conflict={on_conflict}",
            headers=sb_headers({"Prefer": "resolution=merge-duplicates,return=minimal"}),
            json=rows[i : i + 100],
        )
        r.raise_for_status()

def cleanup_old_cache(client: httpx.Client, cutoff_iso: str, logs_cutoff_iso: str) -> None:
    for table in ("daily_schedules", "teacher_schedules", "notified_days"):
        r = client.delete(
            f"{SUPABASE_URL}/rest/v1/{table}",
            headers=sb_headers({"Prefer": "return=minimal"}),
            params={"day": f"lt.{cutoff_iso}"},
        )
        r.raise_for_status()
    r = client.delete(
        f"{SUPABASE_URL}/rest/v1/group_logs",
        headers=sb_headers({"Prefer": "return=minimal"}),
        params={"created_at": f"lt.{logs_cutoff_iso}"},
    )
    r.raise_for_status()

def delete_stale_teacher_rows(client: httpx.Client, day: date, keep_keys: set[str]) -> None:
    """Drop teachers who had lessons in an earlier parse of this day but not now."""
    if not keep_keys:
        return
    quoted = ",".join(f'"{k}"' for k in sorted(keep_keys))
    r = client.delete(
        f"{SUPABASE_URL}/rest/v1/teacher_schedules",
        headers=sb_headers({"Prefer": "return=minimal"}),
        params={"day": f"eq.{day.isoformat()}", "teacher_key": f"not.in.({quoted})"},
    )
    r.raise_for_status()


def fetch_notified_days(client: httpx.Client) -> set[str]:
    r = client.get(
        f"{SUPABASE_URL}/rest/v1/notified_days",
        headers=sb_headers(),
        params={"select": "day"},
    )
    r.raise_for_status()
    return {row["day"] for row in r.json()}
def fetch_cached_group_texts(client: httpx.Client, days: list[date]) -> dict[tuple[str, str], str]:
    if not days:
        return {}
    in_days = ",".join(d.isoformat() for d in days)
    cached: dict[tuple[str, str], str] = {}
    step = 1000
    start = 0
    while True:
        r = client.get(
            f"{SUPABASE_URL}/rest/v1/daily_schedules",
            headers=sb_headers({"Range": f"{start}-{start + step - 1}"}),
            params={
                "select": "day,group_key,text",
                "day": f"in.({in_days})",
                "order": "day.asc,group_key.asc",
            },
        )
        r.raise_for_status()
        batch = r.json()
        for row in batch:
            cached[(row["day"], row["group_key"])] = row["text"]
        if len(batch) < step:
            break
        start += step
    return cached
def fetch_active_subscribers(client: httpx.Client) -> list[dict]:
    rows: list[dict] = []
    step = 1000
    start = 0
    while True:
        r = client.get(
            f"{SUPABASE_URL}/rest/v1/subscribers",
            headers=sb_headers({"Range": f"{start}-{start + step - 1}"}),
            params={
                "select": "chat_id,group_slug",
                "active": "eq.true",
                "group_slug": "not.is.null",
                "order": "chat_id.asc",
            },
        )
        r.raise_for_status()
        batch = r.json()
        rows.extend(batch)
        if len(batch) < step:
            break
        start += step
    return rows


def fetch_broadcast_subscribers(client: httpx.Client) -> list[dict]:
    """Return every registered subscriber for an administrator's manual broadcast.

    Unlike scheduled notifications, manual announcements are not filtered by
    whether a group has been selected. Users who blocked the bot are skipped
    (the worker sets active=true again when they unblock it).
    """
    rows: list[dict] = []
    step = 1000
    start = 0
    while True:
        r = client.get(
            f"{SUPABASE_URL}/rest/v1/subscribers",
            headers=sb_headers({"Range": f"{start}-{start + step - 1}"}),
            params={
                "select": "chat_id",
                "active": "eq.true",
                "order": "chat_id.asc",
            },
        )
        r.raise_for_status()
        batch = r.json()
        rows.extend(batch)
        if len(batch) < step:
            break
        start += step
    return rows

def deactivate_subscribers(client: httpx.Client, chat_ids: list[int]) -> None:
    if not chat_ids:
        return
    ids_list = ",".join(str(x) for x in chat_ids)
    r = client.patch(
        f"{SUPABASE_URL}/rest/v1/subscribers",
        headers=sb_headers({"Prefer": "return=minimal"}),
        params={"chat_id": f"in.({ids_list})"},
        json={"active": False},
    )
    r.raise_for_status()
def parse_ru_date(text: str) -> date | None:
    m = re.search(r"(\d{1,2})\s+([а-яё]+)\s+(\d{4})", text.lower())
    if not m:
        return None
    month = MONTHS.get(m.group(2))
    if not month:
        return None
    try:
        return date(int(m.group(3)), month, int(m.group(1)))
    except ValueError:
        return None

def find_daily_doc_urls(client: httpx.Client, min_day: date) -> dict[date, str]:
    soup = BeautifulSoup(fetch_html(client, DAILY_FILES_URL), "html.parser")
    found: dict[date, str] = {}
    for a in soup.select("a[href]"):
        href = (a.get("href") or "").strip()
        if not href:
            continue
        parent = a.find_parent(["div", "li", "article", "section", "tr"])
        context = " ".join((parent or a).get_text(" ", strip=True).split())
        if "расписание занятий" not in context.lower():
            continue
        day = parse_ru_date(context)
        if not day or day < min_day:
            continue
        if re.search(r"\.docx?(\?|$)", href, re.I) or "скачать" in a.get_text(" ", strip=True).lower():
            found[day] = urljoin(BASE_URL, href)
    return found

def doc_bytes_to_docx(data: bytes, src_url: str, workdir: Path, tag: str) -> Path:
    ext = ".docx" if ".docx" in src_url.lower() else ".doc"
    src = workdir / f"schedule_{tag}{ext}"
    src.write_bytes(data)
    if ext == ".docx":
        return src
    subprocess.run(
        ["libreoffice", "--headless", "--convert-to", "docx", "--outdir", str(workdir), str(src)],
        check=True,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
    )
    return workdir / f"schedule_{tag}.docx"

DASHES = "-\u2010\u2011\u2012\u2013\u2014\u2015\u2212"
PARSE_NOTES: list[str] = []


def parse_doc_tables(docx_path: Path) -> dict[str, dict]:
    """Parse schedule tables by their logical grid-column positions.

    Word tables can contain horizontally merged cells. Measuring every cell's
    tcW and adding it once per expanded grid slot shifts later columns and
    assigns lessons to the wrong groups. python-docx already expands merged
    cells in row.cells, so use the header's grid index to locate each lesson.
    """
    PARSE_NOTES.clear()
    seen_header_keys: set[str] = set()
    doc = Document(str(docx_path))
    result: dict[str, dict] = {}
    w_ns = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

    all_tables = [Table(tbl, doc) for tbl in doc.element.body.iter(f"{w_ns}tbl")]
    for table in all_tables:
        if len(table.rows) < 2:
            continue
        header_cells = table.rows[0].cells
        group_columns: list[tuple[int, list[tuple[str, str]]]] = []

        for col_idx, cell in enumerate(header_cells):
            header_text = " ".join(cell.text.split())
            # "М--10" (typo in the document) -> "М-10"
            header_text = re.sub(f"[{DASHES}]{{2,}}", "-", header_text)
            if not re.search(f"^[А-ЯЁA-Z]{{1,4}}\\s*[{DASHES}]*\\s*\\d", header_text):
                continue
            # The same header twice in one document: the second column is the
            # evening group ("ПБ-49" + "ПБ-49в"), the "в" was forgotten.
            base_key = norm_key(header_text)
            if base_key in seen_header_keys and not base_key.endswith("в") and (base_key + "в") not in seen_header_keys:
                PARSE_NOTES.append(
                    f"Заголовок «{header_text}» встречается дважды: второй столбец принят за «{header_text}в»."
                )
                header_text += "в"
            seen_header_keys.add(norm_key(header_text))
            keys_for_col: list[tuple[str, str]] = []
            main_key = norm_key(header_text)
            if main_key:
                keys_for_col.append((main_key, header_text))
            prefix_match = re.match(r"^\s*([А-ЯЁA-Z]{1,4})", header_text, re.I)
            if prefix_match:
                prefix = prefix_match.group(1)
                for part in re.split(r"[,/\s]+", header_text):
                    cleaned = part.strip("-–—")
                    if not cleaned or cleaned.lower() == prefix.lower():
                        continue
                    if not re.match(r"^[А-ЯЁA-Z]{1,4}", cleaned, re.I):
                        cleaned = f"{prefix}-{cleaned}"
                    key = norm_key(cleaned)
                    if key and not any(existing == key for existing, _ in keys_for_col):
                        keys_for_col.append((key, cleaned))
            if keys_for_col:
                group_columns.append((col_idx, keys_for_col))
                for key, name in keys_for_col:
                    result.setdefault(key, {"group_name": name, "meeting": "", "lessons": []})

        if not group_columns:
            continue

        # Track only actual repeated source cells (Word vertical-merge
        # continuations), separately for each group. Do not deduplicate equal
        # lesson text: different pairs may legitimately have the same subject.
        assigned_cells: set[tuple[str, object]] = set()
        for row in table.rows[1:]:
            cells = row.cells
            if len(cells) < 2:
                continue
            slot_raw = " ".join(cells[1].text.split())
            times = [t.replace(".", ":").zfill(5) for t in re.findall(r"\d{1,2}[:.]\d{2}", slot_raw)]
            time_str = f"{times[0]}-{times[1]}" if len(times) >= 2 else ""

            # Meeting / flag-raising row, if present.
            if time_str.startswith("09:00") and ("09:25" in time_str or "09:30" in time_str):
                for col_idx, keys_for_col in group_columns:
                    if col_idx >= len(cells):
                        continue
                    text = " ".join(cells[col_idx].text.split())
                    if text and "подъём флага" not in text.lower() and "классный час" not in text.lower():
                        for key, _ in keys_for_col:
                            result[key]["meeting"] = text
                continue

            num_match = re.match(r"^\s*([1-8])\b", slot_raw)
            if num_match:
                lesson_num = num_match.group(1)
            elif time_str.startswith(("09:00", "09:30")):
                lesson_num = "1"
            elif time_str.startswith(("10:40", "11:00")):
                lesson_num = "2"
            elif time_str.startswith(("12:40", "12:50")):
                lesson_num = "3"
            elif time_str.startswith(("14:20",)):
                lesson_num = "4"
            elif time_str.startswith(("16:00", "15:50")):
                lesson_num = "5"
            else:
                continue

            for col_idx, keys_for_col in group_columns:
                if col_idx >= len(cells):
                    continue
                cell = cells[col_idx]
                lines = [" ".join(paragraph.text.split()) for paragraph in cell.paragraphs if paragraph.text.strip()]
                if not lines:
                    continue
                for key, _ in keys_for_col:
                    cell_key = (key, cell._tc)
                    if cell_key in assigned_cells:
                        continue
                    result[key]["lessons"].append({"lesson": lesson_num, "time": time_str, "lines": lines})
                    assigned_cells.add(cell_key)

    return result

def split_lesson_lines(lines: list[str]) -> tuple[str, list[str]]:
    teacher_re = re.compile(r"^[А-ЯЁ][а-яё-]+\s+[А-ЯЁ]\.\s?[А-ЯЁ]\.?")
    subj_parts: list[str] = []
    meta_parts: list[str] = []
    in_meta = False

    for line in lines:
        if teacher_re.search(line) or "зал" in line.lower():
            in_meta = True
        if in_meta:
            meta_parts.append(line)
        else:
            subj_parts.append(line)

    subject = " ".join(subj_parts).strip()
    if not subject and meta_parts:
        subject = meta_parts.pop(0)

    groups_meta: list[str] = []
    for line in meta_parts:
        if teacher_re.search(line) or not groups_meta:
            groups_meta.append(line)
        else:
            groups_meta[-1] = f"{groups_meta[-1]} {line}"

    return subject, groups_meta


# ---- Несколько событий в одной ячейке и «комиссия» на экзамене -------------------------
_TEACHER_START_RE = re.compile(r"^[А-ЯЁ][а-яё-]+\s+[А-ЯЁ]\.\s?[А-ЯЁ]\.?")
_TEACHER_ONLY_RE = re.compile(r"[А-ЯЁ][а-яё-]+\s+[А-ЯЁ]\.\s?[А-ЯЁ]\.?\s*")
_TEACHER_FIND_RE = re.compile(r"([А-ЯЁ][а-яё-]+\s+[А-ЯЁ]\.\s?[А-ЯЁ]\.?)")
# Начало нового события в той же ячейке (после строки с преподавателем).
_EVENT_START_WORDS = (
    "дз",
    "консультац",
    "экзамен",
    "зачет",
    "зачёт",
    "дифференц",
    "практик",
    "учебная практика",
    "производственная практика",
)


def _split_event_segments(lines: list[str]) -> list[list[str]]:
    """Cell with 'subject, teacher, DZ, subject, teacher' holds two events.
    Split only when it is clear: after a teacher line comes a line that starts like a new
    event (ДЗ / консультация / экзамен / практика ...) AND another teacher line follows it.
    Everything else stays one event exactly as before."""
    segments: list[list[str]] = []
    cur: list[str] = []
    seen_teacher = False
    for i, line in enumerate(lines):
        is_teacher = bool(_TEACHER_START_RE.search(line))
        low = line.strip().lower()
        if (
            seen_teacher
            and not is_teacher
            and low.startswith(_EVENT_START_WORDS)
            and any(_TEACHER_START_RE.search(x) for x in lines[i + 1 :])
        ):
            segments.append(cur)
            cur = []
            seen_teacher = False
        cur.append(line)
        if is_teacher:
            seen_teacher = True
    if cur or not segments:
        segments.append(cur)
    return segments


def _joint_exam(subject: str, groups_meta: list[str]) -> dict | None:
    """Exam with two examiners and ONE room ('Николаева О.Ю.' + 'Большакова Ю.М. 702') is a
    commission, not two subgroups. Only for exams; subgroups of ordinary lessons have a room each."""
    low = subject.lower()
    if "экзамен" not in low or "консультац" in low or len(groups_meta) < 2:
        return None
    *first, last = groups_meta
    if not all(_TEACHER_ONLY_RE.fullmatch(g.strip()) for g in first):
        return None
    m = _TEACHER_FIND_RE.search(last)
    if not m or not _TEACHER_START_RE.search(last):
        return None
    room = last.replace(m.group(1), "").strip(" ,.-")
    if not room:
        return None
    names = [g.strip() for g in first] + [re.sub(r"\s+", " ", m.group(1)).strip()]
    return {"line": ", ".join(names) + f" {room}", "room": room}


def lesson_events(lines: list[str]) -> list[dict]:
    events = []
    for seg in _split_event_segments(lines):
        subject, groups_meta = split_lesson_lines(seg)
        events.append({"subject": subject, "meta": groups_meta, "joint": _joint_exam(subject, groups_meta)})
    return events


def _is_no_lesson(item: dict) -> bool:
    return " ".join(item.get("lines") or []).strip().lower().rstrip(".") == "нет пары"


def extract_teacher_rows(day: date, parsed: dict[str, dict]) -> list[dict[str, str]]:
    teacher_re = re.compile(r"([А-ЯЁ][а-яё-]+\s+[А-ЯЁ]\.\s?[А-ЯЁ]\.?)")
    by_teacher: dict[str, dict] = {}

    for entry in parsed.values():
        g_name = entry.get("group_name", "")
        for item in entry.get("lessons", []):
            for ev in lesson_events(item["lines"]):
                subject = ev["subject"]
                joint_room = ev["joint"]["room"] if ev["joint"] else None
                for gm in ev["meta"]:
                    m = teacher_re.search(gm)
                    if not m:
                        continue
                    t_name = re.sub(r"\s+", " ", m.group(1)).strip()
                    t_name = re.sub(r"\.\s+", ".", t_name)
                    if not t_name.endswith("."):
                        t_name += "."
                    t_key = norm_key(t_name)
                    room = joint_room if joint_room is not None else gm.replace(m.group(1), "").strip(" ,.-")
                    bucket = by_teacher.setdefault(t_key, {"name": t_name, "slots": []})
                    bucket["slots"].append(
                        {
                            "lesson": item["lesson"],
                            "time": item["time"],
                            "subject": subject,
                            "group": g_name,
                            "room": room,
                        }
                    )

    rows: list[dict[str, str]] = []
    weekday_name = WEEKDAYS[day.weekday()]
    for t_key, info in by_teacher.items():
        slots = sorted(info["slots"], key=lambda s: (int(s["lesson"]) if s["lesson"].isdigit() else 99, s["group"]))
        lines = [f"<b>{html.escape(info['name'])} · {weekday_name}, {day:%d.%m.%Y}</b>"]
        for s in slots:
            num = int(s["lesson"]) if s["lesson"].isdigit() else None
            icon = KEYCAP.get(num, f"#{html.escape(s['lesson'])}")
            time_part = f" <b>{html.escape(s['time'])}</b>" if s["time"] else ""
            meta = [f"👥 {html.escape(s['group'])}"]
            if s["room"]:
                meta.append(f"🏫 {html.escape(s['room'])}")
            block = [f"\n{icon}{time_part}"]
            if s["subject"]:
                block.append(f"<b>{html.escape(s['subject'])}</b>")
            block.append(" · ".join(meta))
            lines.append("\n".join(block))
        rows.append(
            {
                "day": day.isoformat(),
                "teacher_key": t_key,
                "teacher_name": info["name"],
                "text": "\n".join(lines),
            }
        )
    return rows

def check_day_quality(parsed: dict[str, dict], group_keys: dict[str, str], notes: list[str]) -> list[str]:
    """Things that usually mean the document was read wrongly or contains a typo."""
    issues = [f"ℹ️ {html.escape(n)}" for n in notes]

    unknown = sorted({e.get("group_name", k) for k, e in parsed.items() if k not in group_keys})
    if unknown:
        issues.append("❓ В документе есть группы, которых нет в боте: " + ", ".join(html.escape(x) for x in unknown))
    missing = sorted(name for k, name in group_keys.items() if k not in parsed)
    if missing:
        issues.append("❓ В документе не найдены группы бота: " + ", ".join(html.escape(x) for x in missing))

    dups: list[str] = []
    many: list[str] = []
    for k, entry in parsed.items():
        if k not in group_keys:
            continue
        lessons = entry.get("lessons", [])
        sigs = [(it["lesson"], tuple(it["lines"])) for it in lessons]
        if len(sigs) != len(set(sigs)):
            dups.append(group_keys[k])
        if len(lessons) > 6:
            many.append(f"{group_keys[k]} ({len(lessons)})")
    if dups:
        issues.append("⚠️ Возможно, пары продублированы: " + ", ".join(html.escape(x) for x in sorted(dups)))
    if many:
        issues.append("⚠️ Подозрительно много пар: " + ", ".join(html.escape(x) for x in sorted(many)))
    return issues


def is_morning_class_hour(item: dict) -> bool:
    t = re.sub(r"\s+", "", item.get("time", ""))
    joined = " ".join(item.get("lines") or []).lower()
    if t.startswith(("9:00", "09:00", "9.00", "09.00")):
        return True
    return any(
        kw in joined
        for kw in ("классный час", "подъём флага", "подъем флага", "разговоры о важном")
    )


WEEKDAYS_SHORT = ["Пн", "Вт", "Ср", "Чт", "Пт", "Сб", "Вс"]
MSG_SEPARATOR = "\n\n──────────\n\n"
_TAG_RE = re.compile(r"<[^>]+>")


def _plain(fragment: str) -> str:
    return html.unescape(_TAG_RE.sub("", fragment)).strip()


def parse_lesson_blocks(text: str) -> dict[str, tuple[str, str]]:
    """Turn a stored day text back into {lesson key: (time, description)}."""
    blocks: dict[str, tuple[str, str]] = {}
    seen: dict[str, int] = defaultdict(int)
    for part in text.split("\n\n")[1:]:  # the first part is the header
        lines = [ln for ln in part.split("\n") if _plain(ln)]
        if not lines:
            continue
        first = _plain(lines[0])
        m = re.match(r"^(\d)️?⃣\s*(.*)$", first)
        if m:
            num, time_part = m.group(1), m.group(2)
            body = " · ".join(_plain(ln) for ln in lines[1:] if _plain(ln))
        elif first.startswith("📣"):
            num, time_part, body = "📣", "", first[1:].strip()
        else:
            continue  # "Пар нет." and similar
        key = f"{num}#{seen[num]}"
        seen[num] += 1
        blocks[key] = (time_part, body)
    return blocks


def _lesson_str(item: tuple[str, str]) -> str:
    time_part, body = item
    return html.escape(f"{time_part} {body}".strip())


def diff_lessons(old_text: str, new_text: str) -> list[str]:
    """Compact human-readable list of what changed between two day texts."""
    old, new = parse_lesson_blocks(old_text), parse_lesson_blocks(new_text)

    def order(k: str) -> tuple[int, int, str]:
        num = k.split("#")[0]
        if num == "📣":
            return (0, 0, k)
        return (1, int(num) if num.isdigit() else 99, k)

    lines: list[str] = []
    for k in sorted(set(old) | set(new), key=order):
        num = k.split("#")[0]
        icon = "📣" if num == "📣" else KEYCAP.get(int(num), f"#{num}") if num.isdigit() else num
        o, n = old.get(k), new.get(k)
        if o == n:
            continue
        if o and n:
            if o[1] == n[1]:
                lines.append(f"{icon} {html.escape(o[1])}\n⏰ {html.escape(o[0])} → {html.escape(n[0])}")
            else:
                if o[0] == n[0]:  # same time: show it once, only the lesson changed
                    lines.append(f"{icon} <s>{html.escape(o[1])}</s>\n→ {html.escape(n[1])}")
                else:
                    lines.append(f"{icon} <s>{_lesson_str(o)}</s>\n→ {_lesson_str(n)}")
        elif n:
            lines.append(f"{icon} ➕ {_lesson_str(n)}")
        else:
            lines.append(f"{icon} ➖ <s>{_lesson_str(o)}</s>")
    return lines


def format_change(group_name: str, day: date, old_text: str, new_text: str) -> str:
    head = (
        f"✏️ <b>{html.escape(group_name)}</b> · "
        f"{WEEKDAYS_SHORT[day.weekday()]} {day:%d.%m} — изменения"
    )
    lines = diff_lessons(old_text, new_text)
    if not lines:
        # Something changed that we cannot describe line by line: show the new day.
        return f"{head}\n\n{new_text}"
    return head + "\n\n" + "\n".join(lines)


def format_change_for_owner(group_name: str, day: date, old_text: str, new_text: str) -> str:
    """Same as format_change, but without the "show the new day" shortcut:
    when the difference cannot be described line by line, show both versions."""
    lines = diff_lessons(old_text, new_text)
    head = (
        f"<b>{html.escape(group_name)}</b> · "
        f"{WEEKDAYS_SHORT[day.weekday()]} {day:%d.%m}"
    )
    if lines:
        return head + "\n" + "\n".join(lines)
    return f"{head}\n<i>Было:</i>\n{old_text}\n\n<i>Стало:</i>\n{new_text}"


def notify_owner_changes(
    client: httpx.Client,
    groups: list[dict],
    changed: dict[str, list[tuple[date, str, str]]],
    sync_only: bool,
) -> None:
    """Tell the owner which groups changed and how, so a wrong timetable can be spotted."""
    try:
        name_by_key = {norm_key(g["name"]): g["name"] for g in groups}
        items: list[tuple[str, date, str, str]] = []
        for g_key, entries in changed.items():
            name = name_by_key.get(g_key, g_key)
            for day, old, new in entries:
                items.append((name, day, old, new))
        if not items:
            return
        items.sort(key=lambda x: (x[1], x[0]))

        group_names = sorted({name for name, *_ in items})
        listing = "\n".join(
            f"• {html.escape(name)}: "
            + ", ".join(
                f"{WEEKDAYS_SHORT[d.weekday()]} {d:%d.%m}"
                for n, d, *_ in items
                if n == name
            )
            for name in group_names[:40]
        )
        if len(group_names) > 40:
            listing += f"\n… и ещё {len(group_names) - 40}"
        summary = f"🛠 <b>Изменилось расписание: групп — {len(group_names)}</b>\n\n{listing}"
        if sync_only:
            summary += "\n\n<i>Ручная синхронизация: студентам ничего не отправлено.</i>"
        send_one(client, OWNER_CHAT_ID, summary)

        details = pack_messages(
            [format_change_for_owner(name, d, old, new) for name, d, old, new in items]
        )
        for msg in details[:8]:
            send_one(client, OWNER_CHAT_ID, msg)
            time.sleep(0.05)
        if len(details) > 8:
            send_one(client, OWNER_CHAT_ID, f"… и ещё {len(details) - 8} сообщ. с изменениями (слишком много, не показываю).")
    except Exception as e:  # a failed report must never block the notifications
        print("Owner change report failed:", e)


def pack_messages(sections: list[str], limit: int = 3800) -> list[str]:
    """Glue sections into as few Telegram messages as possible."""
    out: list[str] = []
    cur = ""
    for sec in sections:
        if len(sec) > limit:
            sec = sec[:limit].rsplit("\n", 1)[0]
        if cur and len(cur) + len(MSG_SEPARATOR) + len(sec) <= limit:
            cur += MSG_SEPARATOR + sec
        else:
            if cur:
                out.append(cur)
            cur = sec
    if cur:
        out.append(cur)
    return out


def _diff_key(text: str) -> str:
    head, sep, rest = text.partition("\n")
    return head.rstrip(" ·") + sep + rest


def format_day(group_name: str, target: date, label: str, entry: dict | None) -> str:
    weekday_name = WEEKDAYS[target.weekday()]
    suffix = "" if not label or label.lower() == weekday_name.lower() else f" · {html.escape(label)}"
    lines = [f"<b>{html.escape(group_name)}</b> · {weekday_name}, {target:%d.%m.%Y}{suffix}"]

    raw_lessons = entry["lessons"] if entry else []
    meeting = entry["meeting"] if entry else ""

    class_hour_item = None
    lessons: list[dict] = []
    for item in raw_lessons:
        if target.weekday() == 0 and class_hour_item is None and is_morning_class_hour(item):
            class_hour_item = item
        else:
            lessons.append(item)

    lines.append(f"Пар: <b>{sum(1 for it in lessons if not _is_no_lesson(it))}</b>")

    if target.weekday() == 0:
        if class_hour_item is not None:
            t_str = html.escape(class_hour_item.get("time") or "09:00–09:25")
            subj, meta_lines = split_lesson_lines(class_hour_item.get("lines") or [])
            title = html.escape(subj) if subj else "Классный час"
            extra_parts = list(meta_lines)
            if meeting and meeting not in extra_parts:
                extra_parts.append(meeting)
            extra = f" ({html.escape(', '.join(extra_parts))})" if extra_parts else ""
            lines.append(f"\n📣 <b>{t_str}</b> · {title}{extra}")
        elif lessons:
            first_t = re.sub(r"\s+", "", lessons[0].get("time", ""))
            if first_t.startswith(("9:30", "09:30", "9.30", "09.30")):
                extra = f" ({html.escape(meeting)})" if meeting else ""
                lines.append(f"\n📣 <b>09:00–09:25</b> · Классный час{extra}")

    if not lessons:
        lines.append("\nПар нет.")
        return "\n".join(lines)

    for item in lessons:
        num = int(item["lesson"]) if item["lesson"].isdigit() else None
        icon = KEYCAP.get(num, f"#{html.escape(item['lesson'])}")
        time_part = f" <b>{html.escape(item['time'])}</b>" if item["time"] else ""
        block = [f"\n{icon}{time_part}"]
        for ev in lesson_events(item["lines"]):
            subject, groups_meta = ev["subject"], ev["meta"]
            if subject:
                block.append(f"<b>{html.escape(subject)}</b>")
            if ev["joint"]:
                block.append(html.escape(ev["joint"]["line"]))
            elif len(groups_meta) >= 2:
                for idx, gm in enumerate(groups_meta, 1):
                    block.append(f"{idx} группа: {html.escape(gm)}")
            elif len(groups_meta) == 1:
                block.append(html.escape(groups_meta[0]))
        lines.append("\n".join(block))

    return "\n".join(lines)

DEAD_CHAT_MARKERS = (
    "bot was blocked",
    "bot was kicked",
    "user is deactivated",
    "chat not found",
    "group chat was deleted",
)


def _tg_url(method: str) -> str:
    return "https://" + "api.telegram.org/bot" + BOT_TOKEN + "/" + method


def send_one(client: httpx.Client, chat_id: str | int, text: str, reply_markup: dict | None = None) -> None:
    # Inline buttons are handled by the worker. A reply_markup is attached only when
    # the caller passes one (the manual broadcast uses remove_keyboard to drop the
    # old bottom panel from users who still see it).
    payload: dict = {"chat_id": chat_id, "text": text, "parse_mode": "HTML"}
    if reply_markup:
        payload["reply_markup"] = reply_markup
    r = None
    for _ in range(4):
        r = client.post(_tg_url("sendMessage"), json=payload, timeout=20.0)
        if r.status_code == 429:
            try:
                wait = int(r.json().get("parameters", {}).get("retry_after", 2))
            except Exception:
                wait = 2
            time.sleep(min(wait, 30) + 1)
            continue
        r.raise_for_status()
        return
    assert r is not None
    r.raise_for_status()


def migrate_chat_id(client: httpx.Client, old_id: int, new_id: int) -> None:
    r = client.patch(
        f"{SUPABASE_URL}/rest/v1/subscribers",
        headers=sb_headers({"Prefer": "return=minimal"}),
        params={"chat_id": f"eq.{old_id}"},
        json={"chat_id": new_id, "active": True},
    )
    r.raise_for_status()


def broadcast_many(client: httpx.Client, messages: list[tuple[int, str, dict | None]]) -> None:
    blocked: list[int] = []
    failed: list[str] = []
    for chat_id, text, markup in messages:
        try:
            send_one(client, chat_id, text, markup)
        except httpx.HTTPStatusError as e:
            code = e.response.status_code
            try:
                body = e.response.json()
            except Exception:
                body = {}
            desc = str(body.get("description", "")).lower()
            new_id = (body.get("parameters") or {}).get("migrate_to_chat_id")
            if new_id:
                # Group was upgraded to a supergroup: follow it to the new id.
                try:
                    migrate_chat_id(client, chat_id, new_id)
                    send_one(client, new_id, text, markup)
                except Exception as e2:
                    failed.append(f"<code>{chat_id}</code>: migrate {html.escape(type(e2).__name__)}")
            elif code == 403 or any(m in desc for m in DEAD_CHAT_MARKERS):
                blocked.append(chat_id)
            else:
                failed.append(f"<code>{chat_id}</code>: HTTP {code}")
        except Exception as e:
            failed.append(f"<code>{chat_id}</code>: {html.escape(type(e).__name__)}")
        time.sleep(0.05)  # stay far below Telegram's ~30 msg/s limit

    deactivate_subscribers(client, blocked)
    if failed:
        shown = failed[:20]
        extra = f"\n… и ещё {len(failed) - 20}" if len(failed) > 20 else ""
        send_one(client, OWNER_CHAT_ID, "Не ушло в:\n" + "\n".join(shown) + extra)


def find_consultations_url(page_html: str) -> str | None:
    base_page = "https://" + "pltt.ru/ru/studentsPtz/schedule/index.php"
    docx_links = []
    for m in re.finditer(r'<a[^>]+href=["\']([^"\']+\.docx)["\'][^>]*>', page_html, re.I):
        href = m.group(1)
        start = max(0, m.start() - 400)
        context = re.sub(r"<[^>]+>", " ", page_html[start:m.end()]).lower()
        full_url = urljoin(base_page, href)
        if "консультац" in context or "konsult" in href.lower():
            return full_url
        docx_links.append(full_url)
    return docx_links[0] if docx_links else None


def parse_consultations_docx(docx_bytes: bytes) -> list[dict[str, str]]:
    with zipfile.ZipFile(io.BytesIO(docx_bytes)) as zf:
        xml_data = zf.read("word/document.xml")
    root = ET.fromstring(xml_data)
    w_ns = "http://schemas." + "openxmlformats.org/wordprocessingml/2006/main"
    ns = {"w": w_ns}

    records: dict[str, list[str]] = {}
    display_names: dict[str, str] = {}

    for tbl in root.findall(".//w:tbl", ns):
        for tr in tbl.findall(".//w:tr", ns):
            cells = []
            for tc in tr.findall(".//w:tc", ns):
                paras = [
                    "".join(t.text or "" for t in p.findall(".//w:t", ns))
                    for p in tc.findall(".//w:p", ns)
                ]
                txt = " ".join(p for p in paras if p.strip())
                cells.append(re.sub(r"\s+", " ", txt).strip())
            if len(cells) < 2:
                continue

            fio_idx = -1
            for idx, c in enumerate(cells):
                if re.search(r"[А-ЯЁ][а-яё]{2,}\s+[А-ЯЁ]\.\s*[А-ЯЁ]\.", c):
                    fio_idx = idx
                    break
            if fio_idx == -1:
                continue

            m_fio = re.search(r"([А-ЯЁ][а-яё]{2,}\s+[А-ЯЁ]\.\s*[А-ЯЁ]\.)", cells[fio_idx])
            if not m_fio:
                continue
            fio = re.sub(r"\s+", " ", m_fio.group(1)).strip()
            t_key = norm_key(fio).replace("ё", "е")

            rest = [c for i, c in enumerate(cells) if i != fio_idx and c]
            if not rest:
                continue
            if len(rest) >= 3:
                cab, day_w, tm = rest[0], rest[1], rest[2]
                tm = re.sub(r"(\d{1,2})\s*[.:]\s*(\d{2})", r"\1:\2", tm)
                info_line = f"{day_w}, {tm} · каб. {cab}"
            else:
                info_line = " · ".join(rest)

            display_names[t_key] = fio
            records.setdefault(t_key, [])
            if info_line not in records[t_key]:
                records[t_key].append(info_line)

    out = []
    for t_key, items in records.items():
        name = display_names[t_key]
        body = f"<b>Консультации · {html.escape(name)}</b>\n\n" + "\n".join(
            f"• {html.escape(line)}" for line in items
        )
        out.append({"teacher_key": t_key, "teacher_name": name, "text": body})
    return out
def main() -> None:
    today = datetime.now(TZ).date()
    if MODE == "tomorrow":
        target, label = today + timedelta(days=1), "завтра"
    elif MODE == "monday":
        days_ahead = (7 - today.weekday()) % 7 or 7
        target, label = today + timedelta(days=days_ahead), "понедельник"
    else:
        target, label = today, "сегодня"

    # "cache" runs 5 times a day: "no documents" is only logged there, real errors are sent.
    quiet = MODE == "cache"

    with httpx.Client(timeout=30.0, follow_redirects=True) as client:
        try:
            # Manual announcement: nothing else has to succeed for it to go out.
            if BROADCAST_TEXT:
                subs = fetch_broadcast_subscribers(client)
                if not subs:
                    return
                notice = f"<b>Объявление</b>\n\n{html.escape(BROADCAST_TEXT)}"
                broadcast_many(client, [(s["chat_id"], notice, {"remove_keyboard": True}) for s in subs])
                send_one(
                    client,
                    OWNER_CHAT_ID,
                    f"Объявление отправлено через GitHub: <b>{len(subs)}</b> чел.",
                )
                return

            cleanup_old_cache(
                client,
                (today - timedelta(days=7)).isoformat(),
                (today - timedelta(days=30)).isoformat(),
            )
            groups = fetch_groups(client)
            try:
                page_html = client.get("https://" + "pltt.ru/ru/studentsPtz/schedule/index.php").text
                cons_url = find_consultations_url(page_html)
                if cons_url:
                    cons_bytes = client.get(cons_url).content
                    cons_rows = parse_consultations_docx(cons_bytes)
                    if cons_rows:
                        upsert_rows(client, "teacher_consultations", "teacher_key", cons_rows)
            except Exception as e:
                print("Consultations sync skipped:", e)

            problems: list[str] = []
            doc_urls = find_daily_doc_urls(client, today - timedelta(days=1))
            if not doc_urls:
                no_docs = (
                    "На странице расписания не найдено ни одного документа "
                    "(каникулы или сайт изменил вёрстку)."
                )
                print(no_docs)
                if not quiet:
                    problems.append(no_docs)

            active_days = [d for d in sorted(doc_urls) if d >= today]
            old_texts = fetch_cached_group_texts(client, active_days)
            parsed_by_day: dict[date, dict[str, dict]] = {}
            notes_by_day: dict[date, list[str]] = {}
            group_cache_rows: list[dict[str, str]] = []
            teacher_cache_rows: list[dict[str, str]] = []
            teacher_keys_by_day: dict[date, set[str]] = {}
            changed_days_by_group: dict[str, list[tuple[date, str, str]]] = defaultdict(list)
            new_texts: dict[tuple[str, str], str] = {}

            if doc_urls:
                with tempfile.TemporaryDirectory() as tmp:
                    workdir = Path(tmp)
                    for day, url in sorted(doc_urls.items()):
                        # One broken file must not stop the other days. Old rows of a
                        # failed day stay in Supabase untouched.
                        try:
                            raw = fetch_bytes(client, url)
                            docx_path = doc_bytes_to_docx(raw, url, workdir, day.isoformat())
                            parsed = parse_doc_tables(docx_path)
                            notes_by_day[day] = list(PARSE_NOTES)
                            if not parsed:
                                raise RuntimeError("не удалось распознать таблицы расписания")
                            parsed_by_day[day] = parsed
                        except Exception as e:
                            msg = f"{day:%d.%m.%Y}: {type(e).__name__}: {e}"
                            print("Day skipped:", msg)
                            problems.append(msg)

                # Every parsed date is stored separately.
                for day, parsed in sorted(parsed_by_day.items()):
                    day_iso = day.isoformat()
                    for g in groups:
                        g_key = norm_key(g["name"])
                        new_text = format_day(g["name"], day, "", parsed.get(g_key))

                        prev_text = old_texts.get((day_iso, g_key)) if day >= today else None
                        if prev_text is not None and _diff_key(prev_text) != _diff_key(new_text):
                            changed_days_by_group[g_key].append((day, prev_text, new_text))

                        new_texts[(day_iso, g_key)] = new_text
                        group_cache_rows.append(
                            {
                                "day": day_iso,
                                "group_key": g_key,
                                "text": new_text,
                            }
                        )

                    t_rows = extract_teacher_rows(day, parsed)
                    teacher_cache_rows.extend(t_rows)
                    teacher_keys_by_day[day] = {r["teacher_key"] for r in t_rows}

            upsert_rows(client, "daily_schedules", "day,group_key", group_cache_rows)
            upsert_rows(client, "teacher_schedules", "day,teacher_key", teacher_cache_rows)
            for day, keys in teacher_keys_by_day.items():
                delete_stale_teacher_rows(client, day, keys)

            if changed_days_by_group:
                notify_owner_changes(client, groups, changed_days_by_group, SYNC_ONLY)

            # Self-check: tell the owner about typos / misread columns (once per new or changed day).
            try:
                already_seen = fetch_notified_days(client) if MODE == "cache" else set()
                changed_days = {d for items in changed_days_by_group.values() for d, _, _ in items}
                group_keys = {norm_key(g["name"]): g["name"] for g in groups}
                quality_msgs: list[str] = []
                for day, parsed in sorted(parsed_by_day.items()):
                    if MODE == "cache" and day.isoformat() in already_seen and day not in changed_days:
                        continue
                    issues = check_day_quality(parsed, group_keys, notes_by_day.get(day, []))
                    if issues:
                        quality_msgs.append(f"<b>{day:%d.%m.%Y}</b>\n" + "\n".join(issues))
                for msg in pack_messages(quality_msgs):
                    send_one(client, OWNER_CHAT_ID, "🔎 <b>Проверка расписания</b>\n\n" + msg)
            except Exception as e:
                print("Quality check failed:", e)

            if problems:
                send_one(
                    client,
                    OWNER_CHAT_ID,
                    "⚠️ Проблемы при синхронизации:\n" + "\n".join(html.escape(p) for p in problems[:10]),
                )

            if SYNC_ONLY:
                days_list = ", ".join(d.strftime("%d.%m") for d in sorted(parsed_by_day)) or "нет"
                send_one(
                    client,
                    OWNER_CHAT_ID,
                    f"Синхронизация ОК: групп — <b>{len(groups)}</b>, дней в кэше — {days_list}",
                )
                return

            subs = fetch_active_subscribers(client)
            if not subs:
                return

            groups_by_slug = {g["slug"]: g for g in groups}

            if changed_days_by_group:
                change_cache: dict[str, list[str]] = {}
                change_messages: list[tuple[int, str, dict | None]] = []
                for sub in subs:
                    group = groups_by_slug.get(sub["group_slug"])
                    if not group:
                        continue
                    items = changed_days_by_group.get(norm_key(group["name"]))
                    if not items:
                        continue
                    if group["slug"] not in change_cache:
                        change_cache[group["slug"]] = pack_messages(
                            [
                                format_change(group["name"], d, old, new)
                                for d, old, new in sorted(items, key=lambda x: x[0])
                            ]
                        )
                    for msg in change_cache[group["slug"]]:
                        change_messages.append((sub["chat_id"], msg, None))
                broadcast_many(client, change_messages)

            if MODE == "cache":
                already = fetch_notified_days(client)
                fresh_days = [
                    d
                    for d in sorted(parsed_by_day)
                    if d >= today and d.isoformat() not in already
                ]
                if not fresh_days:
                    return
                # The notification IS the schedule of the subscriber's group: no extra taps.
                fresh_cache: dict[str, list[str]] = {}
                fresh_messages: list[tuple[int, str, dict | None]] = []
                for sub in subs:
                    group = groups_by_slug.get(sub["group_slug"])
                    if not group:
                        continue
                    if group["slug"] not in fresh_cache:
                        g_key = norm_key(group["name"])
                        sections = [
                            "🆕 " + new_texts[(d.isoformat(), g_key)]
                            for d in fresh_days
                            if (d.isoformat(), g_key) in new_texts
                        ]
                        fresh_cache[group["slug"]] = pack_messages(sections)
                    for msg in fresh_cache[group["slug"]]:
                        fresh_messages.append((sub["chat_id"], msg, None))
                broadcast_many(client, fresh_messages)
                upsert_rows(client, "notified_days", "day", [{"day": d.isoformat()} for d in fresh_days])
                return

            if target.weekday() >= 5:
                return

            # No document for the target day (holiday, not published yet):
            # stay silent instead of messaging every subscriber.
            if target not in parsed_by_day:
                print(f"No schedule for {target.isoformat()}, daily message skipped")
                return

            groups_by_slug = {g["slug"]: g for g in groups}
            by_group: dict[str, list[int]] = defaultdict(list)
            for sub in subs:
                by_group[sub["group_slug"]].append(sub["chat_id"])

            messages: list[tuple[int, str, dict | None]] = []
            for slug, chat_ids in by_group.items():
                group = groups_by_slug.get(slug)
                if not group:
                    continue
                entry = parsed_by_day[target].get(norm_key(group["name"]))
                text = format_day(group["name"], target, label, entry)
                for chat_id in chat_ids:
                    messages.append((chat_id, text, None))

            broadcast_many(client, messages)
            upsert_rows(client, "notified_days", "day", [{"day": target.isoformat()}])
        except Exception as e:
            try:
                send_one(client, OWNER_CHAT_ID, f"Ошибка PLTT: {html.escape(type(e).__name__)}: {html.escape(str(e))}")
            except Exception:
                pass
            raise


if __name__ == "__main__":
    main()
