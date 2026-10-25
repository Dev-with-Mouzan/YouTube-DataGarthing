import csv
import io
import json
import os
import re
import shutil
import signal
import subprocess
import sys
import threading
from pathlib import Path

from fastapi import FastAPI, HTTPException, Query
from fastapi.responses import JSONResponse, Response, StreamingResponse
from fastapi.staticfiles import StaticFiles
from openpyxl import load_workbook
from pydantic import BaseModel

from core import append_videos_to_excel, sanitize_channel

app = FastAPI(title="YT Shorts Tool")

EXCEL_DIR = Path("excel_files")
DOWNLOAD_DIR = Path("downloads")
STATIC_DIR = Path("static")
EXCEL_DIR.mkdir(exist_ok=True)
DOWNLOAD_DIR.mkdir(exist_ok=True)
STATIC_DIR.mkdir(exist_ok=True)

download_progress = {"status": "idle", "total": 0, "done": 0, "current": "", "errors": []}
progress_lock = threading.Lock()   # guards download_progress + current_proc
download_cancel = threading.Event()
current_proc = None                # in-flight yt-dlp process (guarded by progress_lock)
excel_lock = threading.Lock()      # serializes Excel read-modify-write


def get_channel_name(channel_url):
    url = channel_url.rstrip("/")
    # Strip query params/fragments
    if "?" in url:
        url = url.split("?")[0]
    if "#" in url:
        url = url.split("#")[0]
    return url.split("/")[-1] or "channel"


def apply_filters(videos, keyword=None, min_views=None, sort_by=None, sort_order="desc"):
    if keyword:
        kw = keyword.lower()
        videos = [v for v in videos if kw in v["title"].lower()]
    if min_views is not None:
        videos = [v for v in videos if v["view_count"] >= min_views]
    if sort_by == "views":
        reverse = sort_order != "asc"
        videos = sorted(videos, key=lambda v: v["view_count"], reverse=reverse)
    elif sort_by == "title":
        reverse = sort_order != "asc"
        videos = sorted(videos, key=lambda v: v["title"].lower(), reverse=reverse)
    return videos


def set_progress(**kw):
    with progress_lock:
        download_progress.update(kw)


def cleanup_temp(dest):
    """Remove leftover yt-dlp merge/partial files after a download attempt."""
    try:
        for pattern in ("*.temp.*", "*.part", "*.part.*"):
            for f in Path(dest).glob(pattern):
                f.unlink(missing_ok=True)
    except Exception:
        pass


def run_ytdlp(cmd):
    """Run yt-dlp while keeping a handle on the process so it can be killed on cancel."""
    global current_proc
    proc = subprocess.Popen(
        cmd,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
        start_new_session=True,
    )
    with progress_lock:
        current_proc = proc
    try:
        out, err = proc.communicate()
    finally:
        with progress_lock:
            current_proc = None
    return proc.returncode, out, err


def kill_current_proc():
    """Kill the in-flight yt-dlp process (and its children, e.g. ffmpeg)."""
    with progress_lock:
        proc = current_proc
    if proc is None:
        return
    try:
        if os.name == "nt":
            subprocess.run(
                ["taskkill", "/PID", str(proc.pid), "/T", "/F"],
                capture_output=True, text=True, timeout=10,
            )
        else:
            try:
                os.killpg(proc.pid, signal.SIGKILL)
            except (ProcessLookupError, PermissionError):
                proc.kill()
    except Exception:
        try:
            proc.kill()
        except Exception:
            pass


def append_error(url, err_output, prefix="Failed"):
    lines = (err_output or "").strip().splitlines()
    detail = lines[-1][:200] if lines else "unknown error"
    with progress_lock:
        errors = download_progress["errors"]
        errors.append(f"{prefix}: {url}: {detail}")
        if len(errors) > 20:
            del errors[:-20]


# Resolution selectors always prefer mp4 video + m4a audio so the merge into a
# single .mp4 is a simple remux that works even with an older ffmpeg build.
QUALITY_MAP = {
    "best": "best",
    "bestvideo": "bestvideo+bestaudio/best",
    "1080p": "bestvideo[height<=1080][ext=mp4]+bestaudio[ext=m4a]/best[height<=1080]",
    "720p": "bestvideo[height<=720][ext=mp4]+bestaudio[ext=m4a]/best[height<=720]",
    "480p": "bestvideo[height<=480][ext=mp4]+bestaudio[ext=m4a]/best[height<=480]",
}


def get_ytdlp_cmd():
    y = shutil.which("yt-dlp")
    if y:
        return [y]
    venv_bin = Path(sys.executable).parent / ("yt-dlp.exe" if os.name == "nt" else "yt-dlp")
    if venv_bin.exists():
        return [str(venv_bin)]
    return [sys.executable, "-m", "yt_dlp"]


def build_cmd(dest, i, url, fmt, needs_merge, thumbnails_only=False):
    out = f"{dest}/Part{i}_%(title).50s_%(id)s.%(ext)s"
    cmd = get_ytdlp_cmd() + ["-o", out, "--quiet", "--no-warnings", "-f", fmt]
    if "tiktok.com" in url.lower():
        cmd += ["--impersonate", "chrome"]
    if needs_merge:
        cmd += ["--merge-output-format", "mp4"]
    if thumbnails_only:
        cmd += ["--write-thumbnail", "--skip-download"]
    else:
        cmd += ["--no-write-thumbnail"]
    cmd.append(url)
    return cmd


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
        videos.append({
            "title": data.get("title") or "Unknown",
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


@app.get("/api/fetch")
def fetch_shorts(
    url: str = Query(...),
    keyword: str = Query(None),
    min_views: int = Query(None),
    sort_by: str = Query(None),
    sort_order: str = Query("desc"),
):
    clean_url = url.strip()
    if "?" in clean_url:
        clean_url = clean_url.split("?")[0]
    if "#" in clean_url:
        clean_url = clean_url.split("#")[0]
    clean_url = clean_url.rstrip("/")

    is_tiktok = "tiktok.com" in clean_url.lower() or clean_url.startswith("tiktokuser:")
    is_youtube = "youtube.com" in clean_url.lower() or "youtu.be" in clean_url.lower()

    def run_ytdlp_fetch(cmd_args):
        cmd = get_ytdlp_cmd() + cmd_args
        return subprocess.run(cmd, capture_output=True, text=True, timeout=300)

    try:
        if is_tiktok:
            raw_user = (
                clean_url.split("@")[-1].split("/")[0].strip()
                if "@" in clean_url
                else clean_url.split("/")[-1].strip()
            )
            videos = []
            target = clean_url
            # 1. Try yt-dlp with --impersonate chrome
            res = run_ytdlp_fetch(["--flat-playlist", "--dump-json", "--impersonate", "chrome", target])
            if res.returncode == 0 and res.stdout.strip():
                videos = parse_ytdlp_json_lines(res.stdout, is_tiktok=True, channel_name=raw_user)

            # 2. If yt-dlp failed or gave secondary user ID error, fetch embed page via curl_cffi
            if not videos:
                sec_uid, embed_videos = extract_tiktok_embed(raw_user)
                if sec_uid:
                    res_sec = run_ytdlp_fetch(["--flat-playlist", "--dump-json", "--impersonate", "chrome", f"tiktokuser:{sec_uid}"])
                    if res_sec.returncode == 0 and res_sec.stdout.strip():
                        videos = parse_ytdlp_json_lines(res_sec.stdout, is_tiktok=True, channel_name=raw_user)
                if not videos and embed_videos:
                    videos = embed_videos

            if not videos:
                err = res.stderr or res.stdout or "Failed to fetch TikTok videos"
                if "impersonat" in str(err).lower() or "curl_cffi" in str(err).lower():
                    err = "TikTok requires latest yt-dlp with curl_cffi. Run: pip install -U yt-dlp curl_cffi"
                elif "secondary user id" in str(err).lower():
                    err = "TikTok blocked direct profile extraction. Try providing an individual TikTok video URL from this creator."
                raise HTTPException(400, err)
        else:
            if is_youtube:
                target = clean_url if "/shorts" in clean_url else clean_url + "/shorts"
            else:
                target = clean_url + "/shorts" if "/" in clean_url else clean_url

            cmd_args = ["--flat-playlist", "--dump-json"]
            if is_youtube:
                cmd_args += ["--match-filters", "url *= shorts"]
            cmd_args.append(target)
            res = run_ytdlp_fetch(cmd_args)
            if res.returncode != 0 or not res.stdout.strip():
                err = res.stderr or res.stdout or "Failed to fetch videos"
                raise HTTPException(400, err)
            videos = parse_ytdlp_json_lines(res.stdout, is_tiktok=False)
    except HTTPException:
        raise
    except FileNotFoundError:
        raise HTTPException(500, "yt-dlp not found. Install with: pip install yt-dlp curl_cffi")
    except subprocess.TimeoutExpired:
        raise HTTPException(504, "Request timed out (300s)")

    raw_count = len(videos)
    videos = apply_filters(videos, keyword, min_views, sort_by, sort_order)

    channel_name = sanitize_channel(get_channel_name(clean_url))
    filepath = EXCEL_DIR / f"{channel_name}_shorts.xlsx"
    with excel_lock:
        new_count = append_videos_to_excel(filepath, videos)

    return {
        "videos": videos,
        "total": len(videos),
        "raw_total": raw_count,
        "new": new_count,
        "excel": str(filepath),
    }


class DownloadRequest(BaseModel):
    urls: list[str]
    channel: str = ""
    quality: str = "best"
    thumbnails: bool = False


@app.post("/api/download")
def start_download(req: DownloadRequest):
    with progress_lock:
        if download_progress["status"] == "downloading":
            raise HTTPException(409, "A download is already in progress. Cancel it first.")
        download_cancel.clear()
        download_progress.update(
            status="downloading",
            total=len(req.urls),
            done=0,
            current="",
            errors=[],
        )

    channel = sanitize_channel(req.channel or "youtube")
    dest = DOWNLOAD_DIR / channel
    dest.mkdir(parents=True, exist_ok=True)

    fmt = QUALITY_MAP.get(req.quality, "best")
    needs_merge = "+" in fmt

    if not shutil.which("ffmpeg"):
        if needs_merge:
            # Merging separate audio/video streams requires ffmpeg.
            fmt = fmt.split("/")[-1]  # fall back to a single combined format
            needs_merge = False
            with progress_lock:
                download_progress["errors"].append(
                    "ffmpeg not found - falling back to single combined formats (lower resolution)."
                )

    def task():
        try:
            for i, url in enumerate(req.urls, 1):
                if download_cancel.is_set():
                    set_progress(status="cancelled")
                    cleanup_temp(dest)
                    return
                set_progress(current=url)
                try:
                    if req.thumbnails:
                        tcmd = build_cmd(dest, i, url, fmt, needs_merge, thumbnails_only=True)
                        rc, out, err = run_ytdlp(tcmd)
                        if rc != 0:
                            append_error(url, err, "Thumbnail failed")
                    cmd = build_cmd(dest, i, url, fmt, needs_merge, thumbnails_only=False)
                    rc, out, err = run_ytdlp(cmd)
                    if rc != 0:
                        append_error(url, err)
                finally:
                    cleanup_temp(dest)
                if download_cancel.is_set():
                    set_progress(status="cancelled")
                    cleanup_temp(dest)
                    return
                with progress_lock:
                    download_progress["done"] += 1
            if not download_cancel.is_set():
                set_progress(status="done")
        except Exception as e:  # never let the worker thread die silently
            with progress_lock:
                download_progress["errors"].append(f"Unexpected error: {e}")
            set_progress(status="done")

    threading.Thread(target=task, daemon=True).start()
    return {"message": "Download started", "total": len(req.urls)}


@app.post("/api/download/cancel")
def cancel_download():
    with progress_lock:
        if download_progress["status"] != "downloading":
            return {"message": "Nothing to cancel"}
        download_progress["status"] = "cancelling"
    download_cancel.set()
    kill_current_proc()
    return {"message": "Cancelling..."}


@app.get("/api/progress")
def get_progress():
    with progress_lock:
        return {**download_progress, "errors": list(download_progress["errors"])}


@app.get("/api/export/csv")
def export_csv(url: str = Query(...)):
    channel_name = sanitize_channel(get_channel_name(url))
    filepath = EXCEL_DIR / f"{channel_name}_shorts.xlsx"
    with excel_lock:
        if not filepath.exists():
            raise HTTPException(404, "No data found. Fetch shorts first.")
        wb = load_workbook(filepath)
        ws = wb.active
        rows = list(ws.iter_rows(min_row=2, values_only=True))
    output = io.StringIO()
    w = csv.writer(output)
    w.writerow(["#", "Title", "URL", "Views", "Fetched On"])
    for row in rows:
        if row[2] is None:
            continue
        w.writerow(row)
    output.seek(0)
    return StreamingResponse(
        iter([output.getvalue()]),
        media_type="text/csv",
        headers={"Content-Disposition": f"attachment; filename={channel_name}_shorts.csv"},
    )


@app.get("/api/excel/{channel}")
def download_excel(channel: str):
    channel = sanitize_channel(channel)
    filepath = EXCEL_DIR / f"{channel}_shorts.xlsx"
    with excel_lock:
        if not filepath.exists():
            raise HTTPException(404, "Excel file not found")
        data = filepath.read_bytes()
    return Response(
        content=data,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment; filename={channel}_shorts.xlsx"},
    )


@app.get("/api/export/json")
def export_json(url: str = Query(...)):
    channel_name = sanitize_channel(get_channel_name(url))
    filepath = EXCEL_DIR / f"{channel_name}_shorts.xlsx"
    with excel_lock:
        if not filepath.exists():
            raise HTTPException(404, "No data found. Fetch shorts first.")
        wb = load_workbook(filepath)
        ws = wb.active
        data = []
        for row in ws.iter_rows(min_row=2, values_only=True):
            if row[2] is None:
                continue
            data.append({"index": row[0], "title": row[1], "url": row[2], "views": row[3],
                         "fetched_on": str(row[4]) if row[4] else ""})
    return JSONResponse(content=data, headers={"Content-Disposition": f"attachment; filename={channel_name}_shorts.json"})


app.mount("/", StaticFiles(directory=str(STATIC_DIR), html=True), name="static")

if __name__ == "__main__":
    import uvicorn
    uvicorn.run(app, host="127.0.0.1", port=8000)
