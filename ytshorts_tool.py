import subprocess
import json
import sys
import os

from core import append_videos_to_excel, sanitize_channel

EXCEL_DIR = "excel_files"
DOWNLOAD_DIR = "downloads"

def get_channel_name(channel_url):
    url = channel_url.rstrip("/")
    if "?" in url:
        url = url.split("?")[0]
    if "#" in url:
        url = url.split("#")[0]
    return url.split("/")[-1] or "channel"

import re
from pathlib import Path


def get_ytdlp_cmd():
    import shutil
    y = shutil.which("yt-dlp")
    if y:
        return [y]
    venv_bin = Path(sys.executable).parent / ("yt-dlp.exe" if os.name == "nt" else "yt-dlp")
    if venv_bin.exists():
        return [str(venv_bin)]
    return [sys.executable, "-m", "yt_dlp"]


def parse_ytdlp_json_lines(stdout, is_tiktok=False, channel_name=""):
    videos = []
    for line in stdout.strip().split("\n"):
        if not line.strip():
            continue
        try:
            data = json.loads(line)
        except Exception:
            continue
        vid_url = data.get("url") or data.get("webpage_url") or ""
        if not vid_url.startswith("http"):
            if is_tiktok and data.get("id"):
                vid_url = f"https://www.tiktok.com/@{channel_name}/video/{data['id']}" if channel_name else f"https://www.tiktok.com/video/{data['id']}"
            elif data.get("id"):
                vid_url = f"https://www.youtube.com/shorts/{data['id']}"
        if not vid_url or not vid_url.startswith("http"):
            continue
        if not is_tiktok and "/shorts/" not in vid_url and "/watch" in vid_url:
            continue
        videos.append({
            "title": data.get("title", "Unknown"),
            "url": vid_url,
            "id": data.get("id"),
            "view_count": data.get("view_count") or 0,
        })
    return videos


def extract_tiktok_embed(username):
    try:
        from curl_cffi import requests as cffi_requests
        headers = {
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36",
            "Referer": "https://www.tiktok.com/",
        }
        resp = cffi_requests.get(
            f"https://www.tiktok.com/embed/@{username}",
            impersonate="chrome",
            headers=headers,
            timeout=25,
        )
        if resp.status_code != 200:
            return None, []

        sec_match = re.search(r'["\']secUid["\']\s*:\s*["\'](MS4wLjABAAAA[a-zA-Z0-9_-]+)["\']', resp.text)
        sec_uid = sec_match.group(1) if sec_match else None

        m = re.search(r'<script[^>]+id=[\'"]__FRONTITY_CONNECT_STATE__[\'"][^>]*>(.*?)</script>', resp.text, re.DOTALL)
        videos = []
        if m:
            data = json.loads(m.group(1))
            embed_data = (
                data.get("source", {}).get("data", {}).get(f"/embed/@{username}", {})
                or data.get("source", {}).get("data", {}).get(f"/embed/@{username}/", {})
            )
            video_list = embed_data.get("videoList", [])
            for item in video_list:
                vid_id = str(item.get("id") or "")
                if not vid_id:
                    continue
                title = item.get("title") or item.get("desc") or f"TikTok Video {vid_id}"
                stats = item.get("stats") or {}
                views = stats.get("playCount") or stats.get("views") or 0
                videos.append({
                    "title": title,
                    "url": f"https://www.tiktok.com/@{username}/video/{vid_id}",
                    "id": vid_id,
                    "view_count": int(views),
                })
        return sec_uid, videos
    except Exception:
        return None, []


def fetch_shorts(channel_url):
    clean_url = channel_url.strip().rstrip("/")
    if "?" in clean_url:
        clean_url = clean_url.split("?")[0]
    if "#" in clean_url:
        clean_url = clean_url.split("#")[0]

    is_tiktok = "tiktok.com" in clean_url.lower() or clean_url.startswith("tiktokuser:")
    is_youtube = "youtube.com" in clean_url.lower() or "youtu.be" in clean_url.lower()

    def run_ytdlp_fetch(args):
        cmd = get_ytdlp_cmd() + args
        return subprocess.run(cmd, capture_output=True, text=True, timeout=300)

    if is_tiktok:
        raw_user = (
            clean_url.split("@")[-1].split("/")[0].strip()
            if "@" in clean_url
            else clean_url.split("/")[-1].strip()
        )
        safe_print(f"[*] Fetching TikTok videos for @{raw_user}...")
        videos = []
        res = run_ytdlp_fetch(["--flat-playlist", "--dump-json", "--impersonate", "chrome", clean_url])
        if res.returncode == 0 and res.stdout.strip():
            videos = parse_ytdlp_json_lines(res.stdout, is_tiktok=True, channel_name=raw_user)

        if not videos:
            sec_uid, embed_videos = extract_tiktok_embed(raw_user)
            if sec_uid:
                res_sec = run_ytdlp_fetch(["--flat-playlist", "--dump-json", "--impersonate", "chrome", f"tiktokuser:{sec_uid}"])
                if res_sec.returncode == 0 and res_sec.stdout.strip():
                    videos = parse_ytdlp_json_lines(res_sec.stdout, is_tiktok=True, channel_name=raw_user)
            if not videos and embed_videos:
                videos = embed_videos

        if not videos:
            safe_print(f"[!] Error: {res.stderr or res.stdout}")
            if "impersonat" in str(res.stderr).lower() or "curl_cffi" in str(res.stderr).lower():
                safe_print("[!] TikTok needs curl_cffi: pip install -U yt-dlp curl_cffi")
            elif "secondary user id" in str(res.stderr).lower():
                safe_print("[!] TikTok blocked direct profile scraping. Try providing an individual TikTok video URL.")
            sys.exit(1)
        return videos

    if is_youtube:
        target_url = clean_url if "/shorts" in clean_url else clean_url + "/shorts"
    else:
        target_url = clean_url + "/shorts" if "/" in clean_url else clean_url

    safe_print(f"[*] Fetching videos from: {target_url}")
    cmd_args = ["--flat-playlist", "--dump-json"]
    if is_youtube:
        cmd_args += ["--match-filters", "url *= shorts"]
    cmd_args.append(target_url)
    result = run_ytdlp_fetch(cmd_args)
    if result.returncode != 0 or not result.stdout.strip():
        safe_print(f"[!] Error: {result.stderr or result.stdout}")
        sys.exit(1)
    return parse_ytdlp_json_lines(result.stdout, is_tiktok=False)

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
