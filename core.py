"""Shared helpers for the YT Shorts Tool (used by both the CLI and the web server)."""
import re
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook

EXCEL_HEADER = ["#", "Title", "URL", "Views", "Fetched On"]

# Windows device names that cannot be used as file/folder names.
_WINDOWS_RESERVED = {
    "con", "prn", "aux", "nul",
    *(f"com{i}" for i in range(1, 10)),
    *(f"lpt{i}" for i in range(1, 10)),
}


def sanitize_channel(name):
    """Make a channel name safe to use as a file/folder name (blocks path traversal)."""
    name = re.sub(r"[^A-Za-z0-9@._-]", "_", str(name)).strip("._")
    if not name:
        return "channel"
    if name.split(".")[0].lower() in _WINDOWS_RESERVED:
        return "channel_" + name
    return name


def append_videos_to_excel(filepath, videos):
    """Append videos to an Excel workbook, skipping URLs already present.

    Returns the number of newly added videos. The '#' column keeps counting
    from the last existing row instead of resetting per batch.
    """
    filepath = Path(filepath)
    filepath.parent.mkdir(parents=True, exist_ok=True)
    try:
        wb = load_workbook(filepath)
        ws = wb.active
        existing = set()
        last_num = 0
        for row in ws.iter_rows(min_row=2, max_col=3, values_only=True):
            if row[2]:  # URL column
                existing.add(row[2])
            if isinstance(row[0], (int, float)):
                last_num = max(last_num, int(row[0]))
    except FileNotFoundError:
        wb = Workbook()
        ws = wb.active
        ws.append(EXCEL_HEADER)
        existing = set()
        last_num = 0

    new_count = 0
    fetched_on = datetime.now().strftime("%Y-%m-%d %H:%M")
    for v in videos:
        if v["url"] not in existing:
            last_num += 1
            ws.append([last_num, v["title"], v["url"], v["view_count"], fetched_on])
            existing.add(v["url"])
            new_count += 1
    wb.save(filepath)
    return new_count
