import subprocess
import json
import sys
import os

from core import append_videos_to_excel, sanitize_channel

EXCEL_DIR = "excel_files"
DOWNLOAD_DIR = "downloads"

def get_channel_name(channel_url):
    url = channel_url.rstrip("/")
    return url.split("/")[-1]

def fetch_shorts(channel_url):
    target_url = channel_url.rstrip("/") + "/shorts"
    safe_print(f"[*] Fetching shorts from: {target_url}")
    result = subprocess.run(
        ["yt-dlp", "--flat-playlist", "--dump-json", "--match-filters", "url *= shorts", target_url],
        capture_output=True, text=True, timeout=300
    )
    if result.returncode != 0:
        safe_print(f"[!] Error: {result.stderr}")
        sys.exit(1)
    videos = []
    for line in result.stdout.strip().split("\n"):
        if not line.strip():
            continue
        data = json.loads(line)
        vid_url = data.get("url") or data.get("webpage_url") or f"https://www.youtube.com/shorts/{data['id']}"
        if "/shorts/" not in vid_url:
            continue
        videos.append({
            "title": data.get("title", "Unknown"),
            "url": vid_url,
            "id": data.get("id"),
            "view_count": data.get("view_count", 0),
        })
    return videos

def save_to_excel(channel_name, videos):
    os.makedirs(EXCEL_DIR, exist_ok=True)
    filepath = os.path.join(EXCEL_DIR, f"{sanitize_channel(channel_name)}_shorts.xlsx")
    new_count = append_videos_to_excel(filepath, videos)
    safe_print(f"[+] Excel saved: {filepath}")
    return filepath, new_count

def safe_print(text):
    try:
        print(text)
    except UnicodeEncodeError:
        print(text.encode("ascii", "replace").decode())

def display_videos(videos):
    safe_print(f"\n{'='*70}")
    safe_print(f"Total shorts: {len(videos)}")
    safe_print(f"{'='*70}")
    for i, v in enumerate(videos, 1):
        title = v['title'].encode("ascii", "replace").decode()[:55]
        safe_print(f"{i:3}. {title:55s} | {v['url']}")
    safe_print(f"{'='*70}\n")

def download_shorts(videos, channel_name):
    dest = os.path.join(DOWNLOAD_DIR, channel_name)
    os.makedirs(dest, exist_ok=True)
    safe_print(f"[*] Downloading {len(videos)} shorts to {dest}...")
    for i, v in enumerate(videos, 1):
        cmd = ["yt-dlp", "-o", f"{dest}/Part{i}_%(title).50s_%(id)s.%(ext)s", v["url"]]
        subprocess.run(cmd)
    safe_print(f"[+] Downloads complete -> {dest}")

def main():
    if len(sys.argv) < 2:
        safe_print("Usage: python ytshorts_tool.py <youtube_channel_url> [--download] [--no-input]")
        safe_print("Example: python ytshorts_tool.py https://www.youtube.com/@MrBeast --download")
        sys.exit(1)
    channel_url = sys.argv[1]
    no_input = "--no-input" in sys.argv
    auto_download = "--download" in sys.argv
    channel_name = get_channel_name(channel_url)
    videos = fetch_shorts(channel_url)
    if not videos:
        safe_print("[!] No shorts found.")
        sys.exit(0)
    display_videos(videos)
    filepath, new_count = save_to_excel(channel_name, videos)
    safe_print(f"[+] {new_count} new shorts added to excel.")
    should_download = auto_download
    if not should_download and not no_input:
        ask = input("\n[?] Download all these shorts? (y/N): ").strip().lower()
        should_download = ask in ("y", "yes")
    if should_download:
        download_shorts(videos, channel_name)
    else:
        safe_print("[*] Skipped download. Data saved to excel.")

if __name__ == "__main__":
    main()
