#!/usr/bin/env python3
import json
import os
import re
import tempfile
import urllib.parse
import urllib.request
from datetime import datetime, timezone, timedelta
from docx import Document

YANDEX_PUBLIC_URL = "https://disk.yandex.ru/d/-HCbF7nldKkmDQ"
GROUP_NAME = "342 ИСиП"
OUTPUT_JSON = "schedule.json"

DEFAULT_BELLS = {
    1: ("12:10", "13:10"),
    2: ("13:20", "14:20"),
    3: ("14:40", "15:40"),
    4: ("15:50", "16:50"),
    5: ("17:00", "18:00"),
}

SECOND_PAIR_IF_FIRST_EMPTY = "13:40"
PAIR_DURATION_MINUTES = 60

DAYS_MAP = {
    "понедельник": 1,
    "вторник": 2,
    "среда": 3,
    "четверг": 4,
    "пятница": 5,
    "суббота": 6,
}

USER_AGENT = "Mozilla/5.0 (compatible; Google-Agent; +https://developers.google.com/crawling/docs/crawlers-fetchers/google-agent)"


def http_get_bytes(url: str) -> bytes:
    req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT})
    with urllib.request.urlopen(req, timeout=30) as resp:
        return resp.read()


def extract_date_from_filename(name: str):
    m = re.search(r"(\d{2})\.(\d{2})\.(\d{2,4})", name)
    if not m:
        return datetime.min
    d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
    if y < 100:
        y += 2000
    try:
        return datetime(y, mo, d)
    except ValueError:
        return datetime.min


def fetch_latest_docx():
    api_url = (
        "https://cloud-api.yandex.net/v1/disk/public/resources?"
        + urllib.parse.urlencode({"public_key": YANDEX_PUBLIC_URL, "limit": 50})
    )
    data = json.loads(http_get_bytes(api_url).decode("utf-8"))
    items = [
        it for it in data.get("_embedded", {}).get("items", [])
        if it.get("type") == "file" and it.get("name", "").lower().endswith(".docx")
    ]
    if not items:
        raise RuntimeError("В папке Яндекс Диска не найдено .docx файлов")

    items.sort(
        key=lambda x: (extract_date_from_filename(x["name"]), x.get("modified", "")),
        reverse=True,
    )
    latest = items[0]
    dl_url = latest.get("file")
    if not dl_url:
        dl_api = (
            "https://cloud-api.yandex.net/v1/disk/public/resources/download?"
            + urllib.parse.urlencode({"public_key": YANDEX_PUBLIC_URL, "path": latest["path"]})
        )
        dl_url = json.loads(http_get_bytes(dl_api).decode("utf-8"))["href"]

    raw_bytes = http_get_bytes(dl_url)
    return latest["name"], latest.get("modified", ""), raw_bytes


def add_minutes(hhmm: str, minutes: int) -> str:
    h, m = map(int, hhmm.split(":"))
    total = h * 60 + m + minutes
    return f"{(total // 60) % 24:02d}:{total % 60:02d}"


def clean_spaces(s: str) -> str:
    return re.sub(r"\s+", " ", s).strip()


def parse_cell(text: str, pair_num: int):
    lines = [clean_spaces(line) for line in text.splitlines() if clean_spaces(line)]
    if not lines:
        return None

    first_line = lines[0]
    explicit_start = None

    m_time = re.match(r"^(\d{1,2})[-:](\d{2})\s*(.*)$", first_line)
    if m_time:
        explicit_start = f"{int(m_time.group(1)):02d}:{int(m_time.group(2)):02d}"
        first_line = m_time.group(3).strip()

    if not first_line and len(lines) == 1:
        return None

    subject = first_line
    teacher = ""
    room = ""

    if len(lines) >= 2:
        info = " ".join(lines[1:])
        m_room = re.search(
            r"(\d{2,3}(?:/\d+)?\s*(?:общ\.?)?|тренаж[её]р|спортзал|холл.*)$",
            info,
            re.IGNORECASE,
        )
        if m_room:
            room = clean_spaces(m_room.group(1))
            room = re.sub(r"(\d)(общ)", r"\1 \2", room, flags=re.IGNORECASE)
            teacher = clean_spaces(info[: m_room.start()])
        else:
            teacher = info

    default_start, default_end = DEFAULT_BELLS.get(pair_num, ("12:10", "13:10"))
    start = explicit_start or default_start
    end = add_minutes(start, PAIR_DURATION_MINUTES) if explicit_start else default_end

    return {
        "pair": pair_num,
        "start": start,
        "end": end,
        "subject": subject,
        "teacher": teacher,
        "room": room,
    }


def parse_docx(docx_bytes: bytes, group_name: str):
    with tempfile.NamedTemporaryFile(suffix=".docx", delete=False) as tmp:
        tmp.write(docx_bytes)
        tmp_path = tmp.name

    try:
        doc = Document(tmp_path)
    finally:
        if os.path.exists(tmp_path):
            os.remove(tmp_path)

    target_norm = clean_spaces(group_name).lower()
    target_table = None
    target_col = None

    for table in doc.tables:
        if not table.rows:
            continue
        header_cells = [clean_spaces(c.text).lower() for c in table.rows[0].cells]
        for idx, h in enumerate(header_cells):
            if target_norm in h:
                target_table = table
                target_col = idx
                break
        if target_table is not None:
            break

    if target_table is None:
        raise RuntimeError(f"Группа '{group_name}' не найдена ни в одной таблице")

    days = {str(d): [] for d in range(1, 7)}
    current_day = None

    for row in target_table.rows[1:]:
        day_raw = clean_spaces(row.cells[0].text).lower()
        for k, v in DAYS_MAP.items():
            if k in day_raw:
                current_day = v
                break
        if current_day is None:
            continue

        pair_raw = clean_spaces(row.cells[1].text)
        m_pair = re.search(r"(\d+)", pair_raw)
        if not m_pair:
            continue
        pair_num = int(m_pair.group(1))

        cell_text = row.cells[target_col].text
        parsed = parse_cell(cell_text, pair_num)
        if parsed:
            days[str(current_day)].append(parsed)

    if SECOND_PAIR_IF_FIRST_EMPTY:
        for d_key, lessons in days.items():
            if lessons and lessons[0]["pair"] == 2:
                lessons[0]["start"] = SECOND_PAIR_IF_FIRST_EMPTY
                lessons[0]["end"] = add_minutes(SECOND_PAIR_IF_FIRST_EMPTY, PAIR_DURATION_MINUTES)

    return days


def main():
    filename, modified, docx_bytes = fetch_latest_docx()
    days = parse_docx(docx_bytes, GROUP_NAME)

    barnaul_tz = timezone(timedelta(hours=7))
    payload = {
        "group": GROUP_NAME,
        "source_file": filename,
        "source_modified": modified,
        "updated_at": datetime.now(barnaul_tz).strftime("%Y-%m-%d %H:%M"),
        "days": days,
    }

    with open(OUTPUT_JSON, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)

    print(f"OK: {filename} -> {OUTPUT_JSON}")


if __name__ == "__main__":
    main()
