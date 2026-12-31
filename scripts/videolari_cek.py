#!/usr/bin/env python3
"""
videolari_cek.py
----------------
Çalışma dizinindeki tüm .docx dosyalarını tarar, YouTube video bağlantılarını çıkarır,
video yedek/ klasöründeki mevcut MP4 dosyalarıyla güvenli şekilde eşleştirir (salt okunur),
eksik olanları yt-dlp + ffmpeg kullanarak 720p MP4 formatında videolar/ klasörüne indirir.

Kullanım örnekleri:
    python videolari_cek.py --dry-run
    python videolari_cek.py --dry-run --no-fetch-titles
    python videolari_cek.py --limit 2
    python videolari_cek.py --only-id VIDEO_ID
"""

from __future__ import annotations

import argparse
import concurrent.futures
import difflib
import json
import os
import re
import shutil
import subprocess
import sys
import urllib.error
import urllib.parse
import urllib.request
import xml.etree.ElementTree as ET
import zipfile
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

# Windows konsolunda UTF-8 çıktıyı garanti altına al
if hasattr(sys.stdout, "reconfigure"):
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass
if hasattr(sys.stderr, "reconfigure"):
    try:
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

WORKSPACE_DIR = Path(__file__).resolve().parent.parent
GUIDES_DIR = WORKSPACE_DIR / "rehberler"
VIDEOLAR_DIR = WORKSPACE_DIR / "videolar"
VIDEO_YEDEK_DIR = WORKSPACE_DIR / "video yedek"
TRACKER_FILE = VIDEOLAR_DIR / ".indirilenler.json"
ARCHIVE_FILE = VIDEOLAR_DIR / "archive.txt"
DRY_RUN_REPORT_FILE = VIDEOLAR_DIR / "_rapor_dry_run.json"
USER_YEDEK_MAP_FILE = VIDEOLAR_DIR / "yedek_eslestirme.json"

WORD_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

URL_REGEX = re.compile(
    r"(?:https?://|(?<![@\w.])(?:www\.|m\.)?(?:youtube\.com|youtu\.be)/)[^\s<>\"'\]\)\}\|]+",
    re.IGNORECASE,
)

VIDEO_ID_RE = re.compile(r"^[A-Za-z0-9_-]{11}$")

YOUTUBE_HOSTS = {
    "youtube.com",
    "www.youtube.com",
    "m.youtube.com",
    "music.youtube.com",
    "youtube-nocookie.com",
    "www.youtube-nocookie.com",
    "youtu.be",
    "www.youtu.be",
}

NON_YOUTUBE_VIDEO_HOSTS = {
    "vimeo.com",
    "www.vimeo.com",
    "player.vimeo.com",
    "dailymotion.com",
    "www.dailymotion.com",
    "dai.ly",
    "tiktok.com",
    "www.tiktok.com",
    "vm.tiktok.com",
    "twitch.tv",
    "www.twitch.tv",
    "clips.twitch.tv",
    "rumble.com",
    "www.rumble.com",
    "odysee.com",
    "www.odysee.com",
    "bitchute.com",
    "www.bitchute.com",
    "fb.watch",
    "streamable.com",
    "www.streamable.com",
}

VIDEO_FILE_EXTENSIONS = (".mp4", ".webm", ".mov", ".mkv", ".avi", ".m4v")

WINDOWS_RESERVED_NAMES = {
    "CON", "PRN", "AUX", "NUL",
    *(f"COM{i}" for i in range(1, 10)),
    *(f"LPT{i}" for i in range(1, 10)),
}

YTDLP_FORMAT = (
    "bestvideo[height<=720][vcodec^=avc1]+bestaudio[ext=m4a]/"
    "bestvideo[height<=720][ext=mp4]+bestaudio[ext=m4a]/"
    "best[height<=720][ext=mp4]/"
    "best[height<=720]"
)

# Windows MAX_PATH (260) güvenliği: kök yol (~85) + alt klasör + uzantı/part payı için gövde sınırı
MAX_STEM_LENGTH = 95

# Başlık eşleştirme güven eşiği (yanlış pozitifleri önlemek için sıkı)
MATCH_CONFIDENCE_THRESHOLD = 0.82

# Süre tabanlı olası eşleştirme toleransı (saniye)
DURATION_TOLERANCE_SEC = 1.5

TURKISH_ASCII_TRANS = str.maketrans({
    "İ": "i",
    "I": "i",
    "ı": "i",
    "Ç": "c",
    "ç": "c",
    "Ğ": "g",
    "ğ": "g",
    "Ö": "o",
    "ö": "o",
    "Ş": "s",
    "ş": "s",
    "Ü": "u",
    "ü": "u",
})


def utc_now_iso() -> str:
    return datetime.now(timezone.utc).replace(microsecond=0).isoformat()


def clean_extracted_url(raw_url: str) -> str:
    """Metinden çıkarılan URL sonundaki noktalama işaretlerini temizler."""
    url = raw_url.strip()
    if not url.lower().startswith(("http://", "https://")):
        url = "https://" + url
    while url and url[-1] in ".,;:!?'\"":
        url = url[:-1]
    return url


def classify_url(raw_url: str) -> dict[str, Any] | None:
    """
    URL'yi sınıflandırır:
      - youtube_video: canonical 11 karakterlik video_id içerir
      - youtube_playlist: oynatma listesi (indirilmez, atlanır)
      - youtube_channel: kanal linki (indirilmez, atlanır)
      - non_youtube_video: YouTube dışı video linki (raporlanır)
      - None: video bağlantısı değil (örn. Wikipedia, blog vb.)
    """
    url = clean_extracted_url(raw_url)
    try:
        parsed = urllib.parse.urlparse(url)
    except ValueError:
        return None

    host = (parsed.hostname or "").lower()
    path = parsed.path or ""
    query = urllib.parse.parse_qs(parsed.query)

    if host in YOUTUBE_HOSTS:
        # 1) youtu.be/<ID>
        if host in ("youtu.be", "www.youtu.be"):
            segments = [s for s in path.split("/") if s]
            if segments:
                candidate = segments[0].strip()
                if len(candidate) == 11 and VIDEO_ID_RE.match(candidate):
                    return {
                        "kind": "youtube_video",
                        "video_id": candidate,
                        "url": f"https://www.youtube.com/watch?v={candidate}",
                        "raw_url": url,
                    }
            return None

        path_lower = path.lower().rstrip("/")

        # 2) Playlist URL'si (tekil v= olmadan)
        if path_lower == "/playlist" or ("list" in query and "v" not in query and path_lower in ("", "/watch")):
            return {
                "kind": "youtube_playlist",
                "reason": "playlist",
                "url": url,
            }

        # 3) Kanal URL'leri: /@handle, /channel/..., /c/..., /user/...
        if (
            path_lower.startswith("/@")
            or path_lower.startswith("/channel/")
            or path_lower.startswith("/c/")
            or path_lower.startswith("/user/")
        ):
            return {
                "kind": "youtube_channel",
                "reason": "channel",
                "url": url,
            }

        # 4) youtube.com/watch?v=<ID>
        if "v" in query and query["v"]:
            vid = query["v"][0].strip()
            if VIDEO_ID_RE.match(vid):
                return {
                    "kind": "youtube_video",
                    "video_id": vid,
                    "url": f"https://www.youtube.com/watch?v={vid}",
                    "raw_url": url,
                }

        # 5) /shorts/<ID>, /embed/<ID>, /live/<ID>, /v/<ID>
        segments = [s for s in path.split("/") if s]
        if len(segments) >= 2 and segments[0].lower() in ("shorts", "embed", "live", "v"):
            vid = segments[1].strip()
            if VIDEO_ID_RE.match(vid):
                return {
                    "kind": "youtube_video",
                    "video_id": vid,
                    "url": f"https://www.youtube.com/watch?v={vid}",
                    "raw_url": url,
                }

        return None

    # YouTube dışı video bağlantıları
    path_lower = path.lower()
    if host in NON_YOUTUBE_VIDEO_HOSTS:
        return {"kind": "non_youtube_video", "host": host, "url": url}
    if host in ("facebook.com", "www.facebook.com", "m.facebook.com") and (
        "/videos/" in path_lower or "/reel/" in path_lower or "/watch" in path_lower
    ):
        return {"kind": "non_youtube_video", "host": host, "url": url}
    if host in ("instagram.com", "www.instagram.com") and ("/reel/" in path_lower or "/tv/" in path_lower):
        return {"kind": "non_youtube_video", "host": host, "url": url}
    if any(path_lower.endswith(ext) for ext in VIDEO_FILE_EXTENSIONS):
        return {"kind": "non_youtube_video", "host": host, "url": url}

    return None


def extract_urls_from_docx(docx_path: Path) -> list[str]:
    """
    Bir .docx dosyasındaki tüm görünür metinlerden (document.xml, footnotes, endnotes,
    comments, header/footer) ve tüm .rels dosyalarındaki hyperlink Target alanlarından
    URL'leri çıkarır.
    """
    found_urls: list[str] = []
    seen: set[str] = set()

    def add_url(u: str) -> None:
        cleaned = clean_extracted_url(u)
        if cleaned and cleaned not in seen:
            seen.add(cleaned)
            found_urls.append(cleaned)

    try:
        with zipfile.ZipFile(docx_path, "r") as zf:
            for member in zf.namelist():
                member_lower = member.lower()
                if member_lower.endswith(".rels") and member_lower.startswith("word/"):
                    try:
                        root = ET.fromstring(zf.read(member))
                        for elem in root.iter():
                            target = elem.attrib.get("Target", "")
                            if target.startswith(("http://", "https://")):
                                add_url(target)
                    except ET.ParseError:
                        pass

                elif member_lower.startswith("word/") and member_lower.endswith(".xml"):
                    try:
                        root = ET.fromstring(zf.read(member))
                        paragraphs = root.findall(f".//{WORD_NS}p")
                        if paragraphs:
                            for p in paragraphs:
                                text = "".join(t.text or "" for t in p.findall(f".//{WORD_NS}t"))
                                for match in URL_REGEX.findall(text):
                                    add_url(match)
                        else:
                            text = "\n".join(root.itertext())
                            for match in URL_REGEX.findall(text):
                                add_url(match)
                    except ET.ParseError:
                        pass
    except zipfile.BadZipFile:
        print(f"[UYARI] Geçersiz veya bozuk .docx dosyası atlandı: {docx_path.name}", file=sys.stderr)

    return found_urls


def scan_workspace_docx(workspace_dir: Path) -> dict[str, Any]:
    """
    Çalışma dizinindeki tüm *.docx dosyalarını (~$*.docx hariç) tarar.
    Tekil YouTube videolarını Video ID'ye göre tekilleştirir, playlist/kanal ve
    YouTube dışı video bağlantılarını ayrı listelerde toplar.
    """
    scan_dir = GUIDES_DIR if GUIDES_DIR.exists() else workspace_dir
    docx_files = sorted(
        p for p in scan_dir.glob("*.docx")
        if p.is_file() and not p.name.startswith("~$")
    )

    videos_by_id: dict[str, dict[str, Any]] = {}
    skipped_playlists_channels: list[dict[str, Any]] = []
    non_youtube_videos: list[dict[str, Any]] = []

    seen_skipped: set[tuple[str, str]] = set()
    seen_non_yt: set[tuple[str, str]] = set()

    for docx_path in docx_files:
        urls = extract_urls_from_docx(docx_path)
        for u in urls:
            info = classify_url(u)
            if not info:
                continue

            kind = info["kind"]
            if kind == "youtube_video":
                vid = info["video_id"]
                if vid not in videos_by_id:
                    videos_by_id[vid] = {
                        "video_id": vid,
                        "url": info["url"],
                        "source_docx": [docx_path.name],
                    }
                else:
                    if docx_path.name not in videos_by_id[vid]["source_docx"]:
                        videos_by_id[vid]["source_docx"].append(docx_path.name)

            elif kind in ("youtube_playlist", "youtube_channel"):
                key = (docx_path.name, info["url"])
                if key not in seen_skipped:
                    seen_skipped.add(key)
                    skipped_playlists_channels.append({
                        "url": info["url"],
                        "reason": info["reason"],
                        "source_docx": docx_path.name,
                    })

            elif kind == "non_youtube_video":
                key = (docx_path.name, info["url"])
                if key not in seen_non_yt:
                    seen_non_yt.add(key)
                    non_youtube_videos.append({
                        "url": info["url"],
                        "host": info["host"],
                        "source_docx": docx_path.name,
                    })

    for v in videos_by_id.values():
        v["source_docx"].sort()

    return {
        "scanned_docx_count": len(docx_files),
        "scanned_docx_files": [p.name for p in docx_files],
        "videos": videos_by_id,
        "skipped_playlists_channels": skipped_playlists_channels,
        "non_youtube_video_links": non_youtube_videos,
    }


def sanitize_filename(name: str, fallback: str = "video", max_len: int = MAX_STEM_LENGTH) -> str:
    """
    Windows dosya adı kurallarına göre yasak karakterleri (<>:"/\\|?* ve kontrol karakterleri)
    temizler; Türkçe karakterleri (çğıöşüÇĞİÖŞÜ) korur; MAX_PATH güvenliği için gövdeyi sınırlar.
    """
    cleaned = re.sub(r'[<>:"/\\|?*\x00-\x1f]', " ", name)
    cleaned = re.sub(r"\s+", " ", cleaned).strip()
    cleaned = cleaned.rstrip(". ")
    if not cleaned:
        cleaned = fallback
    if cleaned.upper() in WINDOWS_RESERVED_NAMES:
        cleaned = f"{cleaned}_video"
    if len(cleaned) > max_len:
        cleaned = cleaned[:max_len].rstrip(". ")
    return cleaned


def normalize_for_matching(text: str) -> str:
    """
    Başlık ve dosya adı karşılaştırması için metni normalize eder.
    İ/I/ı -> i ve Türkçe aksanlı harfleri (çğöşü -> cgosu) her iki tarafta katlar.
    """
    s = text.translate(TURKISH_ASCII_TRANS).lower()
    s = re.sub(r"[_\-\.\,\!\?\:\;\(\)\[\]\{\}\/\\\|\"\'`~&+]+", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s


def compute_title_similarity(yt_title: str, local_stem: str, video_id: str) -> tuple[float, str]:
    """
    YouTube başlığı ile video yedek/ içindeki yerel MP4 dosya adı (uzantısız)
    arasındaki eşleşme güven skorunu [0.0, 1.0] ve nedenini döndürür.
    """
    if video_id and video_id in local_stem:
        return 1.0, "video_id_in_filename"

    if not yt_title:
        return 0.0, "no_title"

    sanitized_yt = sanitize_filename(yt_title, max_len=200)
    if sanitized_yt.lower() == local_stem.strip().lower():
        return 1.0, "exact_sanitized_title"

    norm_yt = normalize_for_matching(yt_title)
    norm_local = normalize_for_matching(local_stem)
    if not norm_yt or not norm_local:
        return 0.0, "empty_normalized"

    if norm_yt == norm_local:
        return 0.98, "exact_normalized_title"

    seq_ratio = difflib.SequenceMatcher(None, norm_yt, norm_local).ratio()
    yt_tokens = set(norm_yt.split())
    local_tokens = set(norm_local.split())
    union = yt_tokens | local_tokens
    inter = yt_tokens & local_tokens
    jaccard = (len(inter) / len(union)) if union else 0.0

    if len(norm_local) < 10 and seq_ratio < 0.92:
        return round(seq_ratio * 0.7, 3), "too_short_low_confidence"

    shorter = min(len(norm_yt), len(norm_local))
    if shorter >= 18 and (norm_local in norm_yt or norm_yt in norm_local):
        overlap_ratio = shorter / max(len(norm_yt), len(norm_local))
        if overlap_ratio >= 0.70:
            score = round(min(0.95, 0.80 + 0.15 * overlap_ratio), 3)
            return score, "substring_high_overlap"

    combined = 0.65 * seq_ratio + 0.35 * jaccard
    if seq_ratio >= 0.85 and jaccard >= 0.65:
        return round(combined, 3), "fuzzy_high_confidence"

    return round(combined, 3), "below_threshold"


def find_ffmpeg_location() -> str | None:
    """ffmpeg.exe dizinini bulur (önce PATH, sonra WinGet kurulum dizinleri)."""
    found = shutil.which("ffmpeg")
    if found:
        return str(Path(found).parent)

    local_app_data = os.environ.get("LOCALAPPDATA")
    if local_app_data:
        winget_links = Path(local_app_data) / "Microsoft" / "WinGet" / "Links" / "ffmpeg.exe"
        if winget_links.is_file():
            return str(winget_links.parent)

        winget_pkgs = Path(local_app_data) / "Microsoft" / "WinGet" / "Packages"
        if winget_pkgs.is_dir():
            for exe in winget_pkgs.glob("Gyan.FFmpeg*/*/bin/ffmpeg.exe"):
                if exe.is_file():
                    return str(exe.parent)

    return None


def find_js_runtime() -> str | None:
    """yt-dlp YouTube JS challenge çözümü için kurulu JS runtime (deno/node/bun) bulur."""
    for name in ("deno", "node", "bun"):
        found = shutil.which(name)
        if found:
            return f"{name}:{found}"
    return None


def find_ffprobe_executable(ffmpeg_dir: str | None) -> str | None:
    """ffprobe.exe yolunu bulur (ffmpeg'in yanında veya PATH'te)."""
    if ffmpeg_dir:
        candidate = Path(ffmpeg_dir) / ("ffprobe.exe" if os.name == "nt" else "ffprobe")
        if candidate.is_file():
            return str(candidate)
    return shutil.which("ffprobe")


def probe_local_duration(ffprobe_exe: str | None, mp4_path: Path) -> float | None:
    """ffprobe ile yerel MP4 dosyasının süresini (saniye) ölçer (salt okunur)."""
    if not ffprobe_exe or not mp4_path.is_file():
        return None
    cmd = [
        ffprobe_exe,
        "-v", "error",
        "-show_entries", "format=duration",
        "-of", "default=noprint_wrappers=1:nokey=1",
        str(mp4_path),
    ]
    try:
        res = subprocess.run(
            cmd,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=15,
            check=False,
        )
        if res.returncode == 0 and res.stdout.strip():
            return float(res.stdout.strip().splitlines()[0])
    except (subprocess.SubprocessError, ValueError, OSError):
        return None
    return None


def fetch_youtube_title_oembed(video_id: str, timeout: float = 8.0) -> str | None:
    """YouTube oEmbed üzerinden hızlıca video başlığını çeker."""
    watch_url = f"https://www.youtube.com/watch?v={video_id}"
    oembed_url = (
        "https://www.youtube.com/oembed?format=json&url="
        + urllib.parse.quote(watch_url, safe="")
    )
    req = urllib.request.Request(
        oembed_url,
        headers={"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"},
    )
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            if resp.status == 200:
                data = json.loads(resp.read().decode("utf-8", errors="replace"))
                title = data.get("title")
                if isinstance(title, str) and title.strip():
                    return title.strip()
    except (urllib.error.URLError, TimeoutError, json.JSONDecodeError, OSError):
        return None
    return None


def fetch_youtube_metadata_ytdlp(video_id: str, timeout: float = 30.0) -> tuple[str | None, float | None]:
    """yt-dlp --skip-download ile (title, duration_sec) döndürür."""
    url = f"https://www.youtube.com/watch?v={video_id}"
    cmd = [
        sys.executable, "-m", "yt_dlp",
        "--skip-download",
        "--no-playlist",
        "--no-warnings",
        "--print", "%(title)s\t%(duration)s",
        "--",
        url,
    ]
    try:
        res = subprocess.run(
            cmd,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=timeout,
            check=False,
        )
        if res.returncode == 0:
            for line in res.stdout.splitlines():
                line = line.strip()
                if not line:
                    continue
                if "\t" in line:
                    raw_title, raw_dur = line.rsplit("\t", 1)
                else:
                    raw_title, raw_dur = line, ""
                title = raw_title.strip() or None
                duration: float | None = None
                try:
                    if raw_dur.strip() and raw_dur.strip().lower() not in ("na", "none"):
                        duration = float(raw_dur.strip())
                except ValueError:
                    duration = None
                return title, duration
    except (subprocess.SubprocessError, OSError):
        return None, None
    return None, None


def fetch_youtube_metadata(video_id: str, need_duration: bool = True) -> tuple[str | None, float | None]:
    """YouTube video başlığını ve (gerekirse) süresini çeker."""
    if need_duration:
        title, duration = fetch_youtube_metadata_ytdlp(video_id)
        if title:
            return title, duration
        return fetch_youtube_title_oembed(video_id), duration

    title = fetch_youtube_title_oembed(video_id)
    if title:
        return title, None
    return fetch_youtube_metadata_ytdlp(video_id)


def load_tracker(tracker_path: Path) -> dict[str, dict[str, Any]]:
    """videolar/.indirilenler.json dosyasını yükler."""
    if not tracker_path.is_file():
        return {}
    try:
        data = json.loads(tracker_path.read_text(encoding="utf-8"))
        if isinstance(data, dict):
            if "videos" in data and isinstance(data["videos"], dict):
                return data["videos"]
            return data
    except (json.JSONDecodeError, OSError) as exc:
        print(f"[UYARI] Takip dosyası okunamadı ({tracker_path.name}): {exc}", file=sys.stderr)
    return {}


def load_user_yedek_map(map_path: Path) -> dict[str, str | None]:
    """
    Kullanıcı onaylı/reddedilmiş yedek eşleştirme haritasını yükler:
      videolar/yedek_eslestirme.json -> { "VIDEO_ID": "yedek dosya.mp4" | null }
    Değer string ise onaylı eşleşme, null/"" ise kullanıcı tarafından reddedilmiş olası eşleşmedir.
    """
    if not map_path.is_file():
        return {}
    try:
        data = json.loads(map_path.read_text(encoding="utf-8"))
        if isinstance(data, dict):
            result: dict[str, str | None] = {}
            for k, v in data.items():
                if isinstance(k, str) and VIDEO_ID_RE.match(k.strip()):
                    if isinstance(v, str) and v.strip():
                        result[k.strip()] = v.strip()
                    else:
                        result[k.strip()] = None
            return result
    except (json.JSONDecodeError, OSError) as exc:
        print(f"[UYARI] Yedek eşleştirme haritası okunamadı ({map_path.name}): {exc}", file=sys.stderr)
    return {}


def save_tracker_and_archive(
    tracker: dict[str, dict[str, Any]],
    tracker_path: Path,
    archive_path: Path,
) -> None:
    """videolar/.indirilenler.json ve videolar/archive.txt dosyalarını senkronize şekilde kaydeder."""
    tracker_path.parent.mkdir(parents=True, exist_ok=True)
    payload = {
        "updated_at": utc_now_iso(),
        "videos": dict(sorted(tracker.items())),
    }
    tracker_path.write_text(
        json.dumps(payload, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )

    archive_ids = sorted(
        vid for vid, rec in tracker.items()
        if rec.get("status") in ("mevcut", "indirildi", "kopyalandi")
        and rec.get("local_filename")
        and (VIDEOLAR_DIR / rec["local_filename"]).is_file()
    )
    archive_lines = [f"youtube {vid}" for vid in archive_ids]
    archive_path.write_text(
        ("\n".join(archive_lines) + "\n") if archive_lines else "",
        encoding="utf-8",
    )


def match_video_yedek(
    videos_to_match: list[dict[str, Any]],
    video_yedek_dir: Path,
    user_map: dict[str, str | None],
    ffprobe_exe: str | None,
) -> tuple[dict[str, dict[str, Any]], dict[str, dict[str, Any]]]:
    """
    video yedek/*.mp4 dosyalarını (salt okunur) taranan YouTube videolarıyla eşleştirir.

    Öncelik sırası:
      1) videolar/yedek_eslestirme.json içindeki kullanıcı onaylı eşleşmeler -> confirmed
      2) Yüksek güvenilirlikli başlık/Video ID eşleşmeleri -> confirmed
      3) ffprobe süre karşılaştırması (|Δ| <= 1.5s) -> probable (video_yedekte_olasi, ASLA otomatik kopyalanmaz!)

    Dönüş: (confirmed_matches, probable_matches)
    """
    if not video_yedek_dir.is_dir():
        return {}, {}

    yedek_files = sorted(
        p for p in video_yedek_dir.iterdir()
        if p.is_file() and p.suffix.lower() == ".mp4"
    )
    if not yedek_files:
        return {}, {}

    yedek_by_name = {p.name: p for p in yedek_files}
    confirmed: dict[str, dict[str, Any]] = {}
    probable: dict[str, dict[str, Any]] = {}
    used_files: set[Path] = set()

    # 1) Kullanıcı onaylı eşleştirmeler
    for item in videos_to_match:
        vid = item["video_id"]
        if vid in user_map and user_map[vid]:
            mapped_name = user_map[vid]
            if mapped_name in yedek_by_name:
                yp = yedek_by_name[mapped_name]
                confirmed[vid] = {
                    "source_path": yp,
                    "filename": yp.name,
                    "confidence": 1.0,
                    "reason": "user_confirmed_map",
                }
                used_files.add(yp)
            else:
                print(
                    f"[UYARI] yedek_eslestirme.json içindeki '{mapped_name}' dosyası "
                    f"video yedek/ içinde bulunamadı (ID: {vid}).",
                    file=sys.stderr,
                )

    # 2) Yüksek güvenilirlikli başlık / Video ID eşleştirmesi
    candidates: list[tuple[float, str, Path, str]] = []
    for item in videos_to_match:
        vid = item["video_id"]
        if vid in confirmed:
            continue
        title = item.get("title") or ""
        for yp in yedek_files:
            if yp in used_files:
                continue
            score, reason = compute_title_similarity(title, yp.stem, vid)
            if score >= MATCH_CONFIDENCE_THRESHOLD:
                candidates.append((score, vid, yp, reason))

    candidates.sort(key=lambda x: x[0], reverse=True)
    for score, vid, yp, reason in candidates:
        if vid in confirmed or yp in used_files:
            continue
        confirmed[vid] = {
            "source_path": yp,
            "filename": yp.name,
            "confidence": score,
            "reason": reason,
        }
        used_files.add(yp)

    # 3) Süre tabanlı olası eşleştirme (ffprobe, |Δ| <= 1.5s) - kullanıcı onayı olmadan kopyalanmaz!
    remaining_videos = [
        item for item in videos_to_match
        if item["video_id"] not in confirmed
        and not (item["video_id"] in user_map and user_map[item["video_id"]] is None)
        and item.get("duration_sec") is not None
    ]
    remaining_files = [yp for yp in yedek_files if yp not in used_files]

    if remaining_videos and remaining_files and ffprobe_exe:
        local_durations: dict[Path, float] = {}
        with concurrent.futures.ThreadPoolExecutor(max_workers=6) as pool:
            futs = {pool.submit(probe_local_duration, ffprobe_exe, yp): yp for yp in remaining_files}
            for fut, yp in futs.items():
                dur = fut.result()
                if dur is not None:
                    local_durations[yp] = dur

        for item in remaining_videos:
            vid = item["video_id"]
            yt_dur = float(item["duration_sec"])
            best_hit: tuple[float, Path, float] | None = None
            for yp, loc_dur in local_durations.items():
                delta = abs(yt_dur - loc_dur)
                if delta <= DURATION_TOLERANCE_SEC:
                    if best_hit is None or delta < best_hit[0]:
                        best_hit = (delta, yp, loc_dur)
            if best_hit is not None:
                delta, yp, loc_dur = best_hit
                probable[vid] = {
                    "source_path": yp,
                    "filename": yp.name,
                    "yt_duration_sec": round(yt_dur, 1),
                    "local_duration_sec": round(loc_dur, 1),
                    "delta_sec": round(delta, 2),
                    "reason": "duration_match_needs_confirmation",
                }

    return confirmed, probable


def choose_target_filename(
    title: str | None,
    video_id: str,
    tracker: dict[str, dict[str, Any]],
    videolar_dir: Path,
    exact_yedek_filename: str | None = None,
) -> str:
    """
    Hedef MP4 dosya adını üretir.
    - video yedek/'ten kopyalanıyorsa orijinal dosya adını (exact_yedek_filename) korur
      (build_handbook.py ve mevcut SRT/TXT eşleşmelerini bozmamak için).
    - YouTube'dan indiriliyorsa sanitize edilmiş başlığı (MAX_STEM_LENGTH sınırıyla) kullanır.
    """
    if exact_yedek_filename:
        return exact_yedek_filename

    base = sanitize_filename(title or video_id, fallback=video_id, max_len=MAX_STEM_LENGTH)
    candidate = f"{base}.mp4"

    conflict_in_tracker = any(
        other_id != video_id and (rec.get("local_filename") or "").lower() == candidate.lower()
        for other_id, rec in tracker.items()
    )
    existing_path = videolar_dir / candidate
    own_tracked = (tracker.get(video_id, {}).get("local_filename") or "").lower() == candidate.lower()

    if conflict_in_tracker or (existing_path.exists() and not own_tracked):
        short_base = base[: max(10, MAX_STEM_LENGTH - 14)].rstrip(". ")
        candidate = f"{short_base} [{video_id}].mp4"
    return candidate


def escape_ytdlp_template(path_str: str) -> str:
    """yt-dlp -o şablonunda literal '%' karakterlerini '%%' olarak kaçırır."""
    return path_str.replace("%", "%%")


def download_video_ytdlp(
    video_id: str,
    url: str,
    target_path: Path,
    ffmpeg_dir: str | None,
) -> tuple[bool, str]:
    """
    yt-dlp ile tek bir YouTube videosunu 720p MP4 olarak indirir.
    -o şablonunda '%' karakterlerini kaçırır ve --remux-video mp4 ile WebM fallback'inde
    bile gerçek MP4 konteynerine dönüştürülmesini garanti eder.
    """
    base_no_ext = target_path.with_suffix("")
    escaped_template = escape_ytdlp_template(str(base_no_ext)) + ".%(ext)s"

    cmd = [
        sys.executable, "-m", "yt_dlp",
        "--no-playlist",
        "-f", YTDLP_FORMAT,
        "--merge-output-format", "mp4",
        "--remux-video", "mp4",
        "-o", escaped_template,
        "--newline",
    ]
    js_runtime = find_js_runtime()
    if js_runtime:
        cmd.extend(["--js-runtimes", js_runtime])
    if ffmpeg_dir:
        cmd.extend(["--ffmpeg-location", ffmpeg_dir])
    cmd.extend(["--", url])

    try:
        res = subprocess.run(
            cmd,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            check=False,
        )
        if res.returncode == 0 and target_path.is_file() and target_path.stat().st_size > 0:
            return True, "ok"
        err_msg = (res.stderr or res.stdout or "").strip()
        tail = "\n".join(err_msg.splitlines()[-6:]) if err_msg else f"exit code {res.returncode}"
        return False, tail
    except (subprocess.SubprocessError, OSError) as exc:
        return False, str(exc)


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="DOCX dosyalarındaki YouTube videolarını tarar, video yedek/ ile eşleştirir ve eksikleri 720p MP4 indirir."
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Kopyalama veya indirme yapmaz; tarama ve eşleştirme raporunu ekrana ve videolar/_rapor_dry_run.json dosyasına yazar.",
    )
    parser.add_argument(
        "--limit",
        type=int,
        default=None,
        help="En fazla N eksik videoyu kopyalar/indirir (test için örn. --limit 2).",
    )
    parser.add_argument(
        "--only-id",
        type=str,
        default=None,
        help="Yalnızca belirtilen 11 karakterlik YouTube Video ID'sini işler.",
    )
    parser.add_argument(
        "--no-fetch-titles",
        action="store_true",
        help="Çevrimdışı hızlı mod: YouTube'dan video başlığı/süresi çekmez (mevcut önbellek/ID kullanılır).",
    )
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv)

    if args.limit is not None and args.limit < 0:
        print("[HATA] --limit 0 veya pozitif bir tam sayı olmalıdır.", file=sys.stderr)
        return 2

    if args.only_id and not VIDEO_ID_RE.match(args.only_id.strip()):
        print(f"[HATA] Geçersiz YouTube Video ID formatı: {args.only_id}", file=sys.stderr)
        return 2

    VIDEOLAR_DIR.mkdir(parents=True, exist_ok=True)
    ffmpeg_dir = find_ffmpeg_location()
    ffprobe_exe = find_ffprobe_executable(ffmpeg_dir)
    tracker = load_tracker(TRACKER_FILE)
    user_yedek_map = load_user_yedek_map(USER_YEDEK_MAP_FILE)

    print(f"[BILGI] Çalışma dizini : {WORKSPACE_DIR}")
    print(f"[BILGI] Hedef klasör   : {VIDEOLAR_DIR}")
    print(f"[BILGI] Yedek klasör   : {VIDEO_YEDEK_DIR} ({'mevcut' if VIDEO_YEDEK_DIR.is_dir() else 'bulunamadı'})")
    print(f"[BILGI] FFmpeg konumu  : {ffmpeg_dir or 'BULUNAMADI (720p birleştirme için gerekli!)'}")
    print(f"[BILGI] FFprobe konumu : {ffprobe_exe or 'bulunamadı (süre eşleştirmesi devre dışı)'}")

    scan = scan_workspace_docx(WORKSPACE_DIR)
    videos_by_id: dict[str, dict[str, Any]] = scan["videos"]

    if args.only_id:
        target_id = args.only_id.strip()
        if target_id not in videos_by_id:
            print(f"[HATA] '{target_id}' Video ID'si taranan .docx dosyalarında bulunamadı.", file=sys.stderr)
            return 1
        videos_by_id = {target_id: videos_by_id[target_id]}

    print(
        f"[BILGI] {scan['scanned_docx_count']} .docx dosyası tarandı -> "
        f"{len(videos_by_id)} tekil YouTube videosu, "
        f"{len(scan['skipped_playlists_channels'])} atlanan playlist/kanal, "
        f"{len(scan['non_youtube_video_links'])} YouTube dışı video linki."
    )

    # 1) Mevcut takip kayıtlarını kontrol et ve eksiklerin YouTube metadata'sını (başlık + süre) paralel çek
    sorted_vids = sorted(videos_by_id.keys())
    fetched_meta: dict[str, tuple[str | None, float | None]] = {}

    if not args.no_fetch_titles:
        to_fetch = []
        for vid in sorted_vids:
            rec = tracker.get(vid) or {}
            tracked_file = rec.get("local_filename")
            is_present = bool(tracked_file and (VIDEOLAR_DIR / tracked_file).is_file())
            if not is_present:
                to_fetch.append(vid)
            elif not rec.get("title"):
                to_fetch.append(vid)

        if to_fetch:
            need_duration = bool(ffprobe_exe and VIDEO_YEDEK_DIR.is_dir())
            print(f"[BILGI] {len(to_fetch)} video için YouTube başlık/süre bilgisi alınıyor...")
            with concurrent.futures.ThreadPoolExecutor(max_workers=6) as pool:
                futs = {
                    pool.submit(fetch_youtube_metadata, vid, need_duration): vid
                    for vid in to_fetch
                }
                for fut, vid in futs.items():
                    fetched_meta[vid] = fut.result()

    ordered_videos: list[dict[str, Any]] = []
    need_yedek_check: list[dict[str, Any]] = []

    for vid in sorted_vids:
        v = videos_by_id[vid]
        rec = tracker.get(vid)
        tracked_file = rec.get("local_filename") if rec else None
        is_present = bool(tracked_file and (VIDEOLAR_DIR / tracked_file).is_file())

        meta_title, meta_dur = fetched_meta.get(vid, (None, None))
        title = (rec.get("title") if rec else None) or meta_title
        duration_sec = meta_dur if meta_dur is not None else (rec.get("duration_sec") if rec else None)

        entry: dict[str, Any] = {
            "video_id": vid,
            "url": v["url"],
            "title": title,
            "duration_sec": duration_sec,
            "source_docx": v["source_docx"],
            "status": "mevcut" if is_present else "indirilecek",
            "local_filename": tracked_file if is_present else None,
            "origin": rec.get("origin") if (is_present and rec) else None,
            "yedek_match": None,
            "yedek_probable": None,
        }
        ordered_videos.append(entry)
        if not is_present:
            need_yedek_check.append(entry)

    # 2) Eksik videoları video yedek/ (salt okunur) ile eşleştir
    confirmed_matches, probable_matches = match_video_yedek(
        need_yedek_check, VIDEO_YEDEK_DIR, user_yedek_map, ffprobe_exe
    )
    for entry in ordered_videos:
        vid = entry["video_id"]
        if entry["status"] != "mevcut":
            if vid in confirmed_matches:
                m = confirmed_matches[vid]
                entry["status"] = "video_yedekte_eslesti"
                entry["yedek_match"] = {
                    "filename": m["filename"],
                    "confidence": m["confidence"],
                    "reason": m["reason"],
                }
                entry["planned_filename"] = choose_target_filename(
                    entry["title"], vid, tracker, VIDEOLAR_DIR, exact_yedek_filename=m["filename"]
                )
            elif vid in probable_matches:
                p = probable_matches[vid]
                entry["status"] = "video_yedekte_olasi"
                entry["yedek_probable"] = {
                    "filename": p["filename"],
                    "yt_duration_sec": p["yt_duration_sec"],
                    "local_duration_sec": p["local_duration_sec"],
                    "delta_sec": p["delta_sec"],
                    "reason": p["reason"],
                }
                entry["planned_filename"] = None
            else:
                entry["planned_filename"] = choose_target_filename(
                    entry["title"], vid, tracker, VIDEOLAR_DIR
                )
        else:
            entry["planned_filename"] = entry["local_filename"]

    counts = {
        "mevcut": sum(1 for e in ordered_videos if e["status"] == "mevcut"),
        "video_yedekte_eslesti": sum(1 for e in ordered_videos if e["status"] == "video_yedekte_eslesti"),
        "video_yedekte_olasi": sum(1 for e in ordered_videos if e["status"] == "video_yedekte_olasi"),
        "indirilecek": sum(1 for e in ordered_videos if e["status"] == "indirilecek"),
    }

    # Raporu ekrana yazdır
    print("\n================ VİDEO TARAMA RAPORU ================")
    for idx, e in enumerate(ordered_videos, start=1):
        title_disp = e["title"] or "(başlık alınamadı)"
        dur_disp = f" ({int(round(e['duration_sec']))}s)" if e.get("duration_sec") is not None else ""
        docx_disp = ", ".join(e["source_docx"])
        extra = ""
        if e["status"] == "mevcut":
            extra = f" -> {e['local_filename']} (kaynak: {e['origin']})"
        elif e["status"] == "video_yedekte_eslesti":
            ym = e["yedek_match"]
            extra = f" -> yedek: '{ym['filename']}' (güven={ym['confidence']}, {ym['reason']})"
        elif e["status"] == "video_yedekte_olasi":
            yp = e["yedek_probable"]
            extra = (
                f" -> OLASI yedek: '{yp['filename']}' "
                f"(YT={yp['yt_duration_sec']}s, yerel={yp['local_duration_sec']}s, Δ={yp['delta_sec']}s)"
            )
        print(f"{idx:2d}. [{e['status']:21s}] {e['video_id']}{dur_disp} | {title_disp}{extra}")
        print(f"    DOCX: {docx_disp}")

    if counts["video_yedekte_olasi"] > 0:
        print(
            f"\n[NOT] {counts['video_yedekte_olasi']} video 'video_yedekte_olasi' durumunda (süre eşleşmesi). "
            f"Otomatik kopyalanmaz ve indirilmez."
        )
        print(
            f"      Onaylamak için '{USER_YEDEK_MAP_FILE.name}' dosyasına "
            f'{{"VIDEO_ID": "dosya_adi.mp4"}}, reddetmek (YouTube\'dan indirmek) için {{"VIDEO_ID": null}} ekleyin.'
        )

    if scan["skipped_playlists_channels"]:
        print("\n--- Atlanan Playlist / Kanal Bağlantıları ---")
        for s in scan["skipped_playlists_channels"]:
            print(f"  - [{s['reason']}] {s['url']} (DOCX: {s['source_docx']})")

    if scan["non_youtube_video_links"]:
        print("\n--- YouTube Dışı Video Bağlantıları ---")
        for n in scan["non_youtube_video_links"]:
            print(f"  - [{n['host']}] {n['url']} (DOCX: {n['source_docx']})")

    print(
        f"\nÖZET: Toplam={len(ordered_videos)} | "
        f"Mevcut={counts['mevcut']} | "
        f"Yedekte Eşleşti={counts['video_yedekte_eslesti']} | "
        f"Yedekte Olası={counts['video_yedekte_olasi']} | "
        f"İndirilecek={counts['indirilecek']}"
    )
    print("=====================================================\n")

    # --dry-run modu: kopyalama/indirme yapma, JSON raporu yaz ve çık
    if args.dry_run:
        report = {
            "generated_at": utc_now_iso(),
            "mode": "dry_run",
            "no_fetch_titles": bool(args.no_fetch_titles),
            "scanned_docx_count": scan["scanned_docx_count"],
            "scanned_docx_files": scan["scanned_docx_files"],
            "summary": {
                "total_unique_videos": len(ordered_videos),
                **counts,
                "skipped_playlists_channels": len(scan["skipped_playlists_channels"]),
                "non_youtube_video_links": len(scan["non_youtube_video_links"]),
            },
            "videos": ordered_videos,
            "skipped_playlists_channels": scan["skipped_playlists_channels"],
            "non_youtube_video_links": scan["non_youtube_video_links"],
        }
        DRY_RUN_REPORT_FILE.write_text(
            json.dumps(report, ensure_ascii=False, indent=2) + "\n",
            encoding="utf-8",
        )
        print(f"[DRY-RUN] Rapor kaydedildi: {DRY_RUN_REPORT_FILE}")
        return 0

    # Gerçek çalışma modu: video_yedekte_olasi olanları ASLA otomatik kopyalama veya indirme
    actionable_entries = [
        e for e in ordered_videos
        if e["status"] in ("video_yedekte_eslesti", "indirilecek")
    ]
    # Önce kesin yedek eşleşmelerini, sonra YouTube indirmelerini işle (testte --limit 2 dengeli olur)
    # Eğer hem yedek eşleşmesi hem indirilecek varsa ve --limit 2 gibi küçük bir limit verildiyse
    # yedek + indirme sırasını korumak için yedekleri öne almak yerine mevcut sıralamayı koruyabiliriz;
    # ancak 1 yedek + 1 indirme testini kolaylaştırmak için sıralamayı dengeli bırakıyoruz.
    if args.limit is not None:
        actionable_entries = actionable_entries[: args.limit]

    if not actionable_entries:
        print("[BILGI] İşlenecek (kopyalanacak veya indirilecek) video yok.")
        for e in ordered_videos:
            vid = e["video_id"]
            if vid in tracker:
                tracker[vid]["source_docx"] = e["source_docx"]
        save_tracker_and_archive(tracker, TRACKER_FILE, ARCHIVE_FILE)
        return 0

    copied_count = 0
    downloaded_count = 0
    failed_count = 0

    for idx, entry in enumerate(actionable_entries, start=1):
        vid = entry["video_id"]
        title = entry["title"] or vid

        if entry["status"] == "video_yedekte_eslesti":
            src_path = confirmed_matches[vid]["source_path"]
            target_filename = choose_target_filename(
                entry["title"], vid, tracker, VIDEOLAR_DIR, exact_yedek_filename=src_path.name
            )
            target_path = VIDEOLAR_DIR / target_filename
            print(f"[{idx}/{len(actionable_entries)}] Yedekten kopyalanıyor: {src_path.name} -> {target_filename}")
            try:
                shutil.copy2(src_path, target_path)
                tracker[vid] = {
                    "video_id": vid,
                    "url": entry["url"],
                    "title": title,
                    "duration_sec": entry.get("duration_sec"),
                    "local_filename": target_filename,
                    "source_docx": entry["source_docx"],
                    "status": "mevcut",
                    "origin": "video_yedek",
                    "matched_from": src_path.name,
                    "match_confidence": confirmed_matches[vid]["confidence"],
                    "updated_at": utc_now_iso(),
                }
                save_tracker_and_archive(tracker, TRACKER_FILE, ARCHIVE_FILE)
                copied_count += 1
            except OSError as exc:
                print(f"[HATA] Kopyalama başarısız ({vid}): {exc}", file=sys.stderr)
                failed_count += 1
        else:
            target_filename = choose_target_filename(entry["title"], vid, tracker, VIDEOLAR_DIR)
            target_path = VIDEOLAR_DIR / target_filename
            print(f"[{idx}/{len(actionable_entries)}] YouTube'dan indiriliyor (720p MP4): {vid} | {title}")
            ok, msg = download_video_ytdlp(vid, entry["url"], target_path, ffmpeg_dir)
            if ok:
                size_mb = target_path.stat().st_size / (1024 * 1024)
                print(f"    [OK] İndirildi: {target_filename} ({size_mb:.1f} MB)")
                tracker[vid] = {
                    "video_id": vid,
                    "url": entry["url"],
                    "title": title,
                    "duration_sec": entry.get("duration_sec"),
                    "local_filename": target_filename,
                    "source_docx": entry["source_docx"],
                    "status": "mevcut",
                    "origin": "youtube",
                    "updated_at": utc_now_iso(),
                }
                save_tracker_and_archive(tracker, TRACKER_FILE, ARCHIVE_FILE)
                downloaded_count += 1
            else:
                print(f"    [HATA] İndirme başarısız ({vid}): {msg}", file=sys.stderr)
                failed_count += 1

    print(
        f"\n[TAMAMLANDI] Yedekten kopyalanan={copied_count} | "
        f"YouTube'dan indirilen={downloaded_count} | "
        f"Başarısız={failed_count}"
    )
    return 0 if failed_count == 0 else 1


if __name__ == "__main__":
    raise SystemExit(main())
