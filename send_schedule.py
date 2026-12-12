import html
import os
import re
import time
from collections import defaultdict
from datetime import date, datetime, timedelta
from urllib.parse import urljoin
from zoneinfo import ZoneInfo

import httpx
from bs4 import BeautifulSoup

BASE_URL = "https://pltt.ru"
SCHEDULE_INDEX = f"{BASE_URL}/ru/students/schedule/"

BOT_TOKEN = os.environ["BOT_TOKEN"]
OWNER_CHAT_ID = os.environ["OWNER_CHAT_ID"].strip()
SUPABASE_URL = os.environ["SUPABASE_URL"].rstrip("/")
SUPABASE_KEY = os.environ["SUPABASE_KEY"].strip()
MODE = os.environ.get("MODE", "today").strip().lower()
SYNC_ONLY = os.environ.get("SYNC_ONLY", "0").strip() == "1"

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
KEYCAP = {i: f"{i}\ufe0f\u20e3" for i in range(1, 10)}


def sb_headers(extra: dict[str, str] | None = None) -> dict[str, str]:
    headers = {
        "apikey": SUPABASE_KEY,
        "Content-Type": "application/json",
    }
    if extra:
        headers.update(extra)
    return headers


def fetch_html(client: httpx.Client, url: str) -> str:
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
            return r.text
        except httpx.HTTPError as e:
            last_err = e
            time.sleep(1.5 * (attempt + 1))
    assert last_err is not None
    raise last_err


def fetch_groups(client: httpx.Client) -> list[dict[str, str]]:
    found: dict[str, dict[str, str]] = {}
    queue = [SCHEDULE_INDEX]
    visited: set[str] = set()

    while queue and len(visited) < 15:
        page_url = queue.pop(0)
        if page_url in visited:
            continue
        visited.add(page_url)

        soup = BeautifulSoup(fetch_html(client, page_url), "html.parser")

        for a in soup.select('a[href*="/ru/students/schedule/"]'):
            href = (a.get("href") or "").strip()
            full_url = urljoin(BASE_URL, href).split("#")[0].split("?")[0]
            if not full_url.endswith("/"):
                full_url += "/"
            m = re.fullmatch(r"https://pltt\.ru/ru/students/schedule/([^/]+)/", full_url)
            if not m:
                continue
            slug = m.group(1)
            name = " ".join(a.get_text(" ", strip=True).split())
            if not name or slug.isdigit():
                continue
            found[slug] = {"slug": slug, "name": name, "url": full_url}

        for a in soup.select("a[href]"):
            href = (a.get("href") or "").strip()
            if "/ru/students/schedule/" not in href:
                continue
            if "PAGEN_" in href or "page=" in href:
                next_url = urljoin(BASE_URL, href).split("#")[0]
                if next_url not in visited and next_url not in queue:
                    queue.append(next_url)

    return sorted(found.values(), key=lambda x: x["name"].lower())


def upsert_groups(client: httpx.Client, groups: list[dict[str, str]]) -> None:
    if not groups:
        return
    r = client.post(
        f"{SUPABASE_URL}/rest/v1/groups?on_conflict=slug",
        headers=sb_headers({"Prefer": "resolution=merge-duplicates,return=minimal"}),
        json=groups,
    )
    r.raise_for_status()


def fetch_active_subscribers(client: httpx.Client) -> list[dict]:
    r = client.get(
        f"{SUPABASE_URL}/rest/v1/subscribers",
        headers=sb_headers(),
        params={
            "select": "chat_id,group_slug",
            "active": "eq.true",
            "group_slug": "not.is.null",
        },
    )
    r.raise_for_status()
    return r.json()
def normalize_time(raw: str) -> str:
    text = " ".join(raw.split()).replace(".", ":")
    text = re.sub(r"\s*[-–—]\s*", "–", text)
    return text



def detect_weekday(text: str) -> int | None:
    low = text.lower()
    for idx, day_name in enumerate(WEEKDAYS):
        if day_name.lower() in low:
            return idx
    return None


def parse_group_week(client: httpx.Client, url: str) -> dict[int, list[dict[str, str]]]:
    soup = BeautifulSoup(fetch_html(client, url), "html.parser")
    by_day: dict[int, list[dict[str, str]]] = defaultdict(list)

    for table in soup.find_all("table"):
        day_idx: int | None = None
        for prev in table.find_all_previous(["h1", "h2", "h3", "h4", "h5", "div", "p"], limit=8):
            txt = " ".join(prev.get_text(" ", strip=True).split())
            if len(txt) <= 40:
                found_day = detect_weekday(txt)
                if found_day is not None:
                    day_idx = found_day
                    break

        last_lesson = ""
        last_time = ""

        for tr in table.find_all("tr"):
            cells = [" ".join(td.get_text(" ", strip=True).split()) for td in tr.find_all(["th", "td"])]
            if not cells or all(not c for c in cells):
                continue

            if len(cells) == 1:
                found_day = detect_weekday(cells[0])
                if found_day is not None:
                    day_idx = found_day
                    last_lesson = ""
                    last_time = ""
                continue

            joined = " ".join(cells).lower()
            if "предмет" in joined and ("пара" in joined or "время" in joined):
                continue

            if day_idx is None:
                continue

            if len(cells) >= 5:
                lesson, raw_time, subject, room, teacher = cells[:5]
            elif len(cells) == 4 and re.search(r"\d{1,2}[:.]\d{2}", cells[0]):
                lesson = last_lesson
                raw_time, subject, room, teacher = cells
            elif len(cells) == 4:
                lesson, raw_time, subject, room = cells
                teacher = ""
            else:
                continue

            lesson = lesson or last_lesson
            time_str = normalize_time(raw_time) if raw_time else last_time
            if lesson:
                last_lesson = lesson
            if time_str:
                last_time = time_str

            if not subject or subject == "-":
                continue

            by_day[day_idx].append(
                {
                    "lesson": lesson,
                    "time": time_str,
                    "subject": subject,
                    "room": room,
                    "teacher": teacher,
                }
            )

    return by_day

def format_meta(item: dict[str, str]) -> str:
    parts = []
    if item["teacher"] and item["teacher"] != "-":
        parts.append(html.escape(item["teacher"]))
    if item["room"] and item["room"] != "-":
        room = item["room"]
        prefix = "🌐" if "онлайн" in room.lower() else "🏫"
        parts.append(f"{prefix} {html.escape(room)}")
    return " · ".join(parts)

def format_day(group_name: str, target: date, label: str, items: list[dict[str, str]]) -> str:
    weekday_name = WEEKDAYS[target.weekday()]
    suffix = "" if label.lower() == weekday_name.lower() else f" · {html.escape(label)}"
    lines = [f"<b>{html.escape(group_name)} · {weekday_name}, {target:%d.%m.%Y}{suffix}</b>"]

    grouped: list[list[dict[str, str]]] = []
    for item in items:
        if grouped and grouped[-1][0]["lesson"] == item["lesson"] and item["lesson"]:
            grouped[-1].append(item)
        else:
            grouped.append([item])

    lines.append(f"Пар: <b>{len(grouped)}</b>")

    if target.weekday() == 0:
        lines.append("\n📣 <b>09:00–09:30</b> · Совещание для детишек🤡")

    if not grouped:
        lines.append("\nПар нет.")
        return "\n".join(lines)

    for slot in grouped:
        first = slot[0]
        num_match = re.search(r"\d+", first["lesson"])
        num = int(num_match.group(0)) if num_match else None
        icon = KEYCAP.get(num, f"#{html.escape(first['lesson'])}" if first["lesson"] else "•")
        time_part = f" <b>{html.escape(first['time'])}</b>" if first["time"] else ""

        if len(slot) == 1:
            meta = format_meta(first)
            block = f"\n{icon}{time_part}\n<b>{html.escape(first['subject'])}</b>"
            if meta:
                block += f"\n{meta}"
            lines.append(block)
            continue

        subjects = {x["subject"] for x in slot}
        block_lines = [f"\n{icon}{time_part}"]
        if len(subjects) == 1:
            block_lines.append(f"<b>{html.escape(first['subject'])}</b>")
        for idx, sub in enumerate(slot, 1):
            meta = format_meta(sub)
            head = f"{idx} группа:"
            if len(subjects) > 1:
                head += f" <b>{html.escape(sub['subject'])}</b>"
                if meta:
                    head += f" — {meta}"
            elif meta:
                head += f" {meta}"
            block_lines.append(head)
        lines.append("\n".join(block_lines))

    return "\n".join(lines)
def send_one(client: httpx.Client, chat_id: str | int, text: str) -> None:
    r = client.post(
        "https://api." + "telegram.org/bot" + BOT_TOKEN + "/sendMessage",
        json={
            "chat_id": chat_id,
            "text": text,
            "parse_mode": "HTML",
            "reply_markup": {"remove_keyboard": True},
        },
        timeout=20.0,
    )
    r.raise_for_status()


def main() -> None:
    today = datetime.now(TZ).date()
    if MODE == "tomorrow":
        target, label = today + timedelta(days=1), "завтра"
    elif MODE == "monday":
        days_ahead = (7 - today.weekday()) % 7 or 7
        target, label = today + timedelta(days=days_ahead), "понедельник"
    else:
        target, label = today, "сегодня"


    with httpx.Client(timeout=25.0, follow_redirects=True) as client:
        try:
            groups = fetch_groups(client)
            upsert_groups(client, groups)
            if SYNC_ONLY:
                send_one(client, OWNER_CHAT_ID, f"Синхронизация ОК: найдено групп — <b>{len(groups)}</b>")
                return

            if target.weekday() >= 5:
                return

            groups_by_slug = {g["slug"]: g for g in groups}
            subs = fetch_active_subscribers(client)
            by_group: dict[str, list[int]] = defaultdict(list)
            for sub in subs:
                by_group[sub["group_slug"]].append(sub["chat_id"])

            failed: list[str] = []
            for slug, chat_ids in by_group.items():
                group = groups_by_slug.get(slug)
                if not group:
                    continue
                week = parse_group_week(client, group["url"])
                items = week.get(target.weekday(), [])
                text = format_day(group["name"], target, label, items)
                for chat_id in chat_ids:
                    try:
                        send_one(client, chat_id, text)
                    except Exception as e:
                        failed.append(f"<code>{chat_id}</code>: {html.escape(type(e).__name__)}")

            if failed:
                send_one(client, OWNER_CHAT_ID, "Не ушло в:\n" + "\n".join(failed))
        except Exception as e:
            send_one(client, OWNER_CHAT_ID, f"Ошибка PLTT: {html.escape(type(e).__name__)}: {html.escape(str(e))}")
            raise


if __name__ == "__main__":
    main()
