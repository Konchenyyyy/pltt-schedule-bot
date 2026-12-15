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

    def find_consultations_url(page_html: str) -> str | None:
        docx_links = []
        for m in re.finditer(r'<a[^>]+href=["\']([^"\']+\.docx)["\'][^>]*>', page_html, re.I):
            href = m.group(1)
            start = max(0, m.start() - 400)
            context = re.sub(r"<[^>]+>", " ", page_html[start:m.end()]).lower()
            base_page = "https://" + "pltt.ru/ru/studentsPtz/schedule/index.php"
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
                txt = " ".join(t.text for t in tc.findall(".//w:t", ns) if t.text)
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
def fetch_groups(client: httpx.Client) -> list[dict[str, str]]:
    r = client.get(
        f"{SUPABASE_URL}/rest/v1/groups?select=slug,name,url&order=name.asc",
        headers=sb_headers(),
    )
    r.raise_for_status()
    rows = r.json()
    return rows if rows else []

    return sorted(found.values(), key=lambda x: x["name"].lower())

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

def parse_doc_tables(docx_path: Path) -> dict[str, dict]:
    doc = Document(str(docx_path))
    result: dict[str, dict] = {}
    w_ns = "{http://" + "schemas.openxmlformats.org/wordprocessingml/2006/main}"

    def cell_width(tc) -> int:
        tcPr = tc.find(f"{w_ns}tcPr")
        if tcPr is not None:
            tcW = tcPr.find(f"{w_ns}tcW")
            if tcW is not None:
                val = tcW.get(f"{w_ns}w")
                if val and val.isdigit():
                    return int(val)
        return 1000

    def row_spans(table_row):
        raw = []
        x = 0
        seen = set()
        for c in table_row.cells:
            w = cell_width(c._tc)
            if c._tc not in seen:
                seen.add(c._tc)
                raw.append((x, x + w, c))
            x += w
        offset = 100000 - x
        return [(x0 + offset, x1 + offset, c) for x0, x1, c in raw]

    all_tables = [Table(tbl, doc) for tbl in doc.element.body.iter(f"{w_ns}tbl")]
    # Word may expose a vertically merged cell in several consecutive rows.
    # Remember which source cell has already been assigned to each group so
    # the same lesson is not duplicated into every pair covered by the merge.
    assigned_cells: set[tuple[str, object]] = set()
    for table in all_tables:
        rows_spans = [row_spans(r) for r in table.rows]
        if len(rows_spans) < 2:
            continue

        col_info: list[tuple[int, int, list[tuple[str, str]]]] = []

        for r_spans in rows_spans:
            texts = [" ".join(c.text.split()) for _, _, c in r_spans]
            matches = sum(1 for c in texts if re.search(r"^[А-ЯЁA-Z]{1,4}\s*[-–—]?\s*\d", c))
            if matches >= 2:
                col_info = []
                for x0, x1, cell in r_spans:
                    cell_text = " ".join(cell.text.split())
                    if not cell_text or not re.search(r"^[А-ЯЁA-Z]{1,4}\s*[-–—]?\s*\d", cell_text):
                        continue
                    keys_for_col: list[tuple[str, str]] = []
                    main_k = norm_key(cell_text)
                    if main_k:
                        keys_for_col.append((main_k, cell_text))
                    m_pref = re.match(r"^\s*([А-ЯЁA-Z]{1,4})", cell_text, re.I)
                    if m_pref:
                        pref = m_pref.group(1)
                        for part in re.split(r"[,/\s]+", cell_text):
                            part_clean = part.strip("-–—")
                            if not part_clean or part_clean.lower() == pref.lower():
                                continue
                            if not re.match(r"^[А-ЯЁA-Z]{1,4}", part_clean, re.I):
                                part_clean = f"{pref}-{part_clean}"
                            pk = norm_key(part_clean)
                            if pk and not any(x[0] == pk for x in keys_for_col):
                                keys_for_col.append((pk, part_clean))
                    if keys_for_col:
                        col_info.append((x0, x1, keys_for_col))
                        for k_item, k_name in keys_for_col:
                            result.setdefault(k_item, {"group_name": k_name, "meeting": "", "lessons": []})
                continue

            if not col_info or len(r_spans) < 2:
                continue

            slot_raw = ""
            for _, _, c in r_spans[:3]:
                txt = " ".join(c.text.split())
                if re.search(r"\d{1,2}[:.]\d{2}", txt):
                    slot_raw = txt
                    break
            times = re.findall(r"\d{1,2}[:.]\d{2}", slot_raw)
            time_str = f"{times[0].replace('.', ':')}-{times[1].replace('.', ':')}" if len(times) >= 2 else ""

            def find_cell_by_x(hx0: int, hx1: int):
                mid = (hx0 + hx1) // 2
                for cx0, cx1, cell in r_spans:
                    if cx0 <= mid <= cx1:
                        return cell
                return None

            if time_str.startswith("09:00") and ("09:25" in time_str or "09:30" in time_str):
                for hx0, hx1, keys_for_col in col_info:
                    cell = find_cell_by_x(hx0, hx1)
                    if cell is None:
                        continue
                    cell_text = " ".join(cell.text.split())
                    if cell_text and "подъём флага" not in cell_text.lower() and "классный час" not in cell_text.lower():
                        for key, _ in keys_for_col:
                            result[key]["meeting"] = cell_text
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

            for hx0, hx1, keys_for_col in col_info:
                cell = find_cell_by_x(hx0, hx1)
                if cell is None:
                    continue
                lines = [" ".join(p.text.split()) for p in cell.paragraphs if p.text.strip()]
                if not lines:
                    continue
                for key, _ in keys_for_col:
                    cell_key = (key, cell._tc)
                    if cell_key in assigned_cells:
                        continue
                    lessons = result[key]["lessons"]
                    if lessons and lessons[-1]["lesson"] == lesson_num:
                        continue
                    lessons.append({"lesson": lesson_num, "time": time_str, "lines": lines})
                    assigned_cells.add(cell_key)

    return result

def split_lesson_lines(lines: list[str]) -> tuple[str, list[str]]:
    teacher_re = re.compile(r"^[А-ЯЁ][а-яё-]+\s+[А-ЯЁ]\.[А-ЯЁ]\.?")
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
def extract_teacher_rows(day: date, parsed: dict[str, dict]) -> list[dict[str, str]]:
    teacher_re = re.compile(r"([А-ЯЁ][а-яё-]+\s+[А-ЯЁ]\.[А-ЯЁ]\.?)")
    by_teacher: dict[str, dict] = {}

    for entry in parsed.values():
        g_name = entry.get("group_name", "")
        for item in entry.get("lessons", []):
            subject, groups_meta = split_lesson_lines(item["lines"])
            for gm in groups_meta:
                m = teacher_re.search(gm)
                if not m:
                    continue
                t_name = re.sub(r"\s+", " ", m.group(1)).strip()
                if not t_name.endswith("."):
                    t_name += "."
                t_key = norm_key(t_name)
                room = gm.replace(m.group(1), "").strip(" ,.-")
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

def format_missing(group_name: str, target: date, label: str = "") -> str:
    weekday_name = WEEKDAYS[target.weekday()]
    suffix = "" if not label or label.lower() == weekday_name.lower() else f" · {html.escape(label)}"
    return (
        f"<b>{html.escape(group_name)} · {weekday_name}, {target:%d.%m.%Y}{suffix}</b>\n\n"
        "На выбранную дату расписания пока нет."
    )

def is_morning_class_hour(item: dict) -> bool:
    t = re.sub(r"\s+", "", item.get("time", ""))
    joined = " ".join(item.get("lines") or []).lower()
    if t.startswith(("9:00", "09:00", "9.00", "09.00")):
        return True
    return any(
        kw in joined
        for kw in ("классный час", "подъём флага", "подъем флага", "разговоры о важном")
    )


def format_day(group_name: str, target: date, label: str, entry: dict | None) -> str:
    weekday_name = WEEKDAYS[target.weekday()]
    suffix = "" if label.lower() == weekday_name.lower() else f" · {html.escape(label)}"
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

    lines.append(f"Пар: <b>{len(lessons)}</b>")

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
        subject, groups_meta = split_lesson_lines(item["lines"])

        block = [f"\n{icon}{time_part}"]
        if subject:
            block.append(f"<b>{html.escape(subject)}</b>")
        if len(groups_meta) >= 2:
            for idx, gm in enumerate(groups_meta, 1):
                block.append(f"{idx} группа: {html.escape(gm)}")
        elif len(groups_meta) == 1:
            block.append(html.escape(groups_meta[0]))
        lines.append("\n".join(block))

    return "\n".join(lines)

def get_main_keyboard(chat_id: str | int) -> dict:
    rows = [
        [{"text": "📅 Расписание"}, {"text": "👨‍🏫 Преподаватель"}],
        [{"text": "👥 Группа"}, {"text": "🔕 Рассылка"}],
        [{"text": "❓ Помощь"}, {"text": "💡 Предложка"}],
    ]
    if str(chat_id) == str(OWNER_CHAT_ID).strip():
        rows.append([{"text": "🛠 Админ"}])
    return {
        "keyboard": rows,
        "resize_keyboard": True,
        "is_persistent": True,
    }

def send_one(client: httpx.Client, chat_id: str | int, text: str, reply_markup: dict | None = None) -> None:
    payload: dict = {
        "chat_id": chat_id,
        "text": text,
        "parse_mode": "HTML",
        "reply_markup": reply_markup or get_main_keyboard(chat_id),
    }
    r = client.post(
        "https://api." + "telegram.org/bot" + BOT_TOKEN + "/sendMessage",
        json=payload,
        timeout=20.0,
    )
    r.raise_for_status()

def broadcast_many(client: httpx.Client, messages: list[tuple[int, str, dict | None]]) -> None:
    blocked: list[int] = []
    failed: list[str] = []
    for chat_id, text, markup in messages:
        try:
            send_one(client, chat_id, text, markup)
        except httpx.HTTPStatusError as e:
            if e.response.status_code == 403:
                blocked.append(chat_id)
            else:
                failed.append(f"<code>{chat_id}</code>: HTTP {e.response.status_code}")
        except Exception as e:
            failed.append(f"<code>{chat_id}</code>: {html.escape(type(e).__name__)}")

    deactivate_subscribers(client, blocked)
    if failed:
        send_one(client, OWNER_CHAT_ID, "Не ушло в:\n" + "\n".join(failed))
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
                txt = " ".join(t.text for t in tc.findall(".//w:t", ns) if t.text)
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

    with httpx.Client(timeout=30.0, follow_redirects=True) as client:
        try:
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
            doc_urls = find_daily_doc_urls(client, today - timedelta(days=1))
            active_days = [d for d in sorted(doc_urls) if d >= today]
            old_texts = fetch_cached_group_texts(client, active_days)
            parsed_by_day: dict[date, dict[str, dict]] = {}
            group_cache_rows: list[dict[str, str]] = []
            teacher_cache_rows: list[dict[str, str]] = []
            changed_days_by_group: dict[str, list[date]] = defaultdict(list)

            if doc_urls:
                with tempfile.TemporaryDirectory() as tmp:
                    workdir = Path(tmp)
                    for day, url in sorted(doc_urls.items()):
                        raw = fetch_bytes(client, url)
                        docx_path = doc_bytes_to_docx(raw, url, workdir, day.isoformat())
                        parsed = parse_doc_tables(docx_path)
                        if not parsed:
                            raise RuntimeError(
                                f"Не удалось распознать таблицы расписания за {day.isoformat()}; "
                                "старые записи в Supabase не будут перезаписаны пустыми данными."
                            )
                        parsed_by_day[day] = parsed

                # Сохраняем КАЖДУЮ дату отдельно. Раньше этот блок находился
                # вне цикла скачивания файлов и использовал только последнюю
                # переменную day/parsed — из-за этого в daily_schedules попадал
                # только последний обработанный день.
                for day, parsed in sorted(parsed_by_day.items()):
                    day_iso = day.isoformat()
                    for g in groups:
                        g_key = norm_key(g["name"])
                        new_text = format_day(g["name"], day, "", parsed.get(g_key))

                        prev_text = old_texts.get((day_iso, g_key)) if day >= today else None
                        if prev_text is not None and prev_text != new_text:
                            changed_days_by_group[g_key].append(day)

                        group_cache_rows.append(
                            {
                                "day": day_iso,
                                "group_key": g_key,
                                "text": new_text,
                            }
                        )

                    teacher_cache_rows.extend(extract_teacher_rows(day, parsed))

            upsert_rows(client, "daily_schedules", "day,group_key", group_cache_rows)
            upsert_rows(client, "teacher_schedules", "day,teacher_key", teacher_cache_rows)

            if SYNC_ONLY:
                days_list = ", ".join(d.strftime("%d.%m") for d in sorted(doc_urls)) or "нет"
                send_one(
                    client,
                    OWNER_CHAT_ID,
                    f"Синхронизация ОК: групп — <b>{len(groups)}</b>, дней в кэше — {days_list}",
                )
                return

            subs = fetch_active_subscribers(client)
            if not subs:
                return

            if changed_days_by_group:
                groups_by_slug = {g["slug"]: g for g in groups}
                markup = {"inline_keyboard": [[{"text": "Посмотреть расписание", "callback_data": "days"}]]}
                change_messages: list[tuple[int, str, dict | None]] = []
                for sub in subs:
                    group = groups_by_slug.get(sub["group_slug"])
                    if not group:
                        continue
                    c_days = changed_days_by_group.get(norm_key(group["name"]))
                    if not c_days:
                        continue
                    days_human = ", ".join(f"{WEEKDAYS[d.weekday()]} ({d:%d.%m})" for d in c_days)
                    notice = f"Обновили расписание: <b>{days_human}</b>."
                    change_messages.append((sub["chat_id"], notice, markup))
                broadcast_many(client, change_messages)

            if SYNC_ONLY:
                days_list = ", ".join(d.strftime("%d.%m") for d in sorted(doc_urls)) or "нет"
                send_one(
                    client,
                    OWNER_CHAT_ID,
                    f"Синхронизация ОК: групп — <b>{len(groups)}</b>, дней в кэше — {days_list}",
                )
                return

            subs = fetch_active_subscribers(client)
            if not subs:
                return

            if BROADCAST_TEXT:
                subs = fetch_active_subscribers(client)
                if not subs:
                    return
                notice = f"<b>Объявление</b>\n\n{html.escape(BROADCAST_TEXT)}"
                broadcast_many(client, [(s["chat_id"], notice, None) for s in subs])
                send_one(
                    client,
                    OWNER_CHAT_ID,
                    f"Объявление отправлено через GitHub: <b>{len(subs)}</b> чел.",
                )
                return

            if MODE == "cache":
                already = fetch_notified_days(client)
                fresh_days = [d for d in sorted(doc_urls) if d >= today and d.isoformat() not in already]
                if not fresh_days:
                    return
                days_human = ", ".join(f"{WEEKDAYS[d.weekday()]} ({d:%d.%m})" for d in fresh_days)
                notice = f"Выложили новое расписание: <b>{days_human}</b>."
                markup = {"inline_keyboard": [[{"text": "Посмотреть расписание", "callback_data": "days"}]]}
                broadcast_many(client, [(s["chat_id"], notice, markup) for s in subs])
                upsert_rows(client, "notified_days", "day", [{"day": d.isoformat()} for d in fresh_days])
                return

            if target.weekday() >= 5:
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
                if target not in parsed_by_day:
                    text = format_missing(group["name"], target, label)
                else:
                    entry = parsed_by_day[target].get(norm_key(group["name"]))
                    text = format_day(group["name"], target, label, entry)
                for chat_id in chat_ids:
                    messages.append((chat_id, text, None))

            broadcast_many(client, messages)
            if target in parsed_by_day:
                upsert_rows(client, "notified_days", "day", [{"day": target.isoformat()}])
        except Exception as e:
            send_one(client, OWNER_CHAT_ID, f"Ошибка PLTT: {html.escape(type(e).__name__)}: {html.escape(str(e))}")
            raise

if __name__ == "__main__":
    main()
