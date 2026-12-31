#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
srt_olustur.py
--------------
videolar/*.mp4 dosyalarını tarar, videolar/.indirilenler.json üzerinden YouTube
Video ID / URL eşleştirmesini okur ve build_handbook.py ile %100 uyumlu yol/ad
yapısında İngilizce (en) ve Türkçe (tr) altyazı (.srt) ile zaman damgasız temiz
düz metin transkript (.txt) dosyalarını üretir:

  - videolar/video srt dosyaları/<Video Başlığı> en.srt
  - videolar/video srt dosyaları/<Video Başlığı> tr.srt
  - videolar/video transkriptleri/<Video Başlığı> en.txt
  - videolar/video transkriptleri/<Video Başlığı> tr.txt

Temel kurallar:
  - Sıkı idempotency: Mevcut ve boş olmayan hiçbir .srt veya .txt dosyası
    yeniden indirilmez, yeniden çevrilmez veya üzerine yazılmaz.
  - Hibrit EN + TR hattı:
      1) yt-dlp ile YouTube resmi veya otomatik altyazıları çekme + VTT/SRT
         kayan (rolling) satır tekilleştirme ve temiz SRT dönüşümü
      2) YouTube'da hiç altyazı yoksa raporda 'no_youtube_subs' işaretleme ve
         yalnızca --whisper verildiğinde faster-whisper yerel ses tanıma yedeği
      3) Tek dil varsa (ör. EN var, TR yok) SRT sıra numarası ve zaman
         damgalarını birebir koruyarak eksik dili otomatik çevirme
         (deep-translator varsa öncelikli, yoksa yerleşik urllib yedeği;
         hız sınırı / ağ hatasında çökmeden rapora kaydetme)
      4) İlgili .srt mevcut olup .txt eksikse her zaman temiz, zaman damgasız
         transkript (.txt) üretme
  - Güvenlik: subprocess çağrıları yalnızca liste argümanlarıyla yapılır
    (asla shell=True kullanılmaz).

Kullanım örnekleri:
    python srt_olustur.py --dry-run
    python srt_olustur.py --limit 2
    python srt_olustur.py --only "Primitive Glassmaking"
    python srt_olustur.py --whisper
    python srt_olustur.py --no-translate
"""

from __future__ import annotations

import argparse
from dataclasses import dataclass
from datetime import datetime, timezone
import html
import importlib.util
import json
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
import time
from typing import Any
import urllib.error
import urllib.parse
import urllib.request

# Windows konsollarında Türkçe karakter ve UTF-8 çıktı güvenliği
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

# build_handbook.py ile %100 birebir aynı dizin sabitleri
ROOT = Path(__file__).resolve().parent.parent
DATA_DIR = ROOT / "veri"
VIDEOS_DIR = ROOT / "videolar"
SRT_DIR = VIDEOS_DIR / "video srt dosyaları"
TRANSCRIPTS_DIR = VIDEOS_DIR / "video transkriptleri"
VIDEO_YEDEK_DIR = ROOT / "video yedek"
YEDEK_SUB_DIRS = (
    VIDEO_YEDEK_DIR / "video srt txt dosyaları",
    VIDEO_YEDEK_DIR / "video transkriptleri",
)
TRACKER_FILE = VIDEOS_DIR / ".indirilenler.json"
YOUTUBE_VIDEOS_FILE = DATA_DIR / "youtube_videos.json"
DRY_RUN_VIDEO_REPORT = VIDEOS_DIR / "_rapor_dry_run.json"
REPORT_FILE = VIDEOS_DIR / "_rapor_srt.json"

VIDEO_ID_RE = re.compile(r"^[A-Za-z0-9_-]{11}$")
BRACKET_VIDEO_ID_RE = re.compile(r"\[([A-Za-z0-9_-]{11})\]\s*$")
BRACKET_CUE_LINE_RE = re.compile(
    r"^\s*\[(?:(?P<h>\d{1,2}):)?(?P<m>\d{1,3}):(?P<s>\d{2})(?:[.,](?P<ms>\d{1,3}))?\]\s*(?P<txt>.*?)\s*$"
)
PLAIN_LANG_HEADER_RE = re.compile(r"^\s*(?:türkçe|turkce|i̇ngilizce|ingilizce|english)\s*$", re.IGNORECASE)
PLAIN_DIVIDER_LINE_RE = re.compile(r"^\s*[-=_]{3,}\s*$")
YEDEK_TRAILING_TOKEN_RE = re.compile(r"(?:\s+(?:en|tr|turkce|2)|(?<=[a-z])2)+$")

TR_SPECIFIC_CHARS = frozenset("çğıöşüÇĞİÖŞÜ")
TR_COMMON_WORDS = frozenset({
    "bir", "ve", "bu", "için", "icin", "ile", "olan", "olarak", "gibi", "daha",
    "ama", "çok", "cok", "kadar", "sonra", "önce", "once", "var", "yok", "değil",
    "degil", "ancak", "veya", "hem", "ise", "da", "de", "ki", "nasıl", "nasil",
})
EN_COMMON_WORDS = frozenset({
    "the", "and", "to", "of", "in", "is", "that", "for", "it", "with", "as",
    "this", "on", "are", "be", "from", "you", "we", "have", "can", "will", "not",
    "but", "or", "by", "at", "into", "your", "they", "which",
})

# VTT ve SRT zaman damgası ayrıştırıcı (HH:MM:SS.mmm, HH:MM:SS,mmm veya MM:SS.mmm)
TIMESTAMP_PART_RE = r"(?:(?P<{p}_h>\d{{1,2}}):)?(?P<{p}_m>\d{{1,2}}):(?P<{p}_s>\d{{2}})[.,](?P<{p}_ms>\d{{1,3}})"
TIMING_LINE_RE = re.compile(
    r"^\s*"
    + TIMESTAMP_PART_RE.format(p="s")
    + r"\s*-->\s*"
    + TIMESTAMP_PART_RE.format(p="e")
    + r"(?:\s+.*)?$"
)

INLINE_VTT_TIME_RE = re.compile(r"<\d{1,2}:\d{2}(?::\d{2})?[.,]\d{1,3}>")
HTML_TAG_RE = re.compile(r"</?[A-Za-z][^>\n]*>")
SPEAKER_VTT_RE = re.compile(r"<v(?:\.[^>\s]+)?\s+([^>]+)>", re.IGNORECASE)
MULTI_SPACE_RE = re.compile(r"[ \t]+")


@dataclass
class SubtitleCue:
    """Tek bir SRT altyazı bloğunu temsil eder."""

    index: int
    start_ms: int
    end_ms: int
    text: str
    raw_timing_line: str | None = None

    @property
    def timing_line(self) -> str:
        if self.raw_timing_line:
            return self.raw_timing_line
        return f"{format_srt_timestamp(self.start_ms)} --> {format_srt_timestamp(self.end_ms)}"


def utc_now_iso() -> str:
    return datetime.now(timezone.utc).replace(microsecond=0).isoformat()


def norm_tr(text: str) -> str:
    """build_handbook.py ile uyumlu Türkçe karakter duyarsız normalizasyon."""
    if not text:
        return ""
    table = str.maketrans({
        "İ": "i", "I": "i", "ı": "i",
        "Ş": "s", "ş": "s",
        "Ğ": "g", "ğ": "g",
        "Ç": "c", "ç": "c",
        "Ö": "o", "ö": "o",
        "Ü": "u", "ü": "u",
        "Â": "a", "â": "a",
        "Î": "i", "î": "i",
        "Û": "u", "û": "u",
    })
    return text.translate(table).lower()


def norm_match_key(name: str) -> str:
    """build_handbook.py norm_match_key ile birebir aynı anahtar üretici."""
    base = Path(name).stem
    base = norm_tr(base)
    base = re.sub(r"[^a-z0-9]+", " ", base).strip()
    return base


def read_text_auto(path: Path) -> str:
    """build_handbook.py ile uyumlu çoklu kodlama okuyucu."""
    for enc in ("utf-8-sig", "utf-8", "cp1254", "latin-1"):
        try:
            return path.read_text(encoding=enc)
        except UnicodeDecodeError:
            continue
    return path.read_text(encoding="utf-8", errors="replace")


def is_nonempty_file(path: Path) -> bool:
    """Dosyanın var olduğunu, 0 bayttan büyük olduğunu ve boşluk dışı içerik taşıdığını doğrular."""
    if not path.is_file():
        return False
    try:
        if path.stat().st_size <= 0:
            return False
        return bool(read_text_auto(path).strip())
    except OSError:
        return False


def find_existing_target(primary: Path, alt: Path | None = None) -> Path | None:
    """Birincil (veya varsa alternatif boşluklu stem) hedef dosya mevcut ve doluysa yolunu döndürür."""
    if is_nonempty_file(primary):
        return primary
    if alt is not None and alt != primary and is_nonempty_file(alt):
        return alt
    return None


def safe_write_new_file(path: Path, content: str) -> bool:
    """
    Sıkı idempotency yazıcısı:
    Hedef dosya zaten mevcut ve boş değilse ASLA üzerine yazmaz.
    Yalnızca dosya eksik/boş ise ve yazılacak içerik doluysa UTF-8 olarak kaydeder.
    """
    if is_nonempty_file(path):
        return False
    cleaned = content.strip()
    if not cleaned:
        return False
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(cleaned + "\n", encoding="utf-8")
    return True


# ---------------------------------------------------------------------------
# Zaman damgası, VTT/SRT ayrıştırma ve kayan (rolling) altyazı tekilleştirme
# ---------------------------------------------------------------------------


def parse_timestamp_to_ms(hours: str | None, minutes: str, seconds: str, millis: str) -> int:
    h = int(hours) if hours is not None else 0
    m = int(minutes)
    s = int(seconds)
    ms_str = millis.ljust(3, "0")[:3]
    ms = int(ms_str)
    return ((h * 3600 + m * 60 + s) * 1000) + ms


def format_srt_timestamp(total_ms: int) -> str:
    if total_ms < 0:
        total_ms = 0
    hours, rem = divmod(total_ms, 3_600_000)
    minutes, rem = divmod(rem, 60_000)
    seconds, millis = divmod(rem, 1000)
    return f"{hours:02d}:{minutes:02d}:{seconds:02d},{millis:03d}"


def clean_subtitle_line(line: str) -> str:
    """VTT/SRT satırındaki satır içi zaman etiketlerini, <c> etiketlerini ve HTML varlıklarını temizler."""
    if not line:
        return ""
    # <v Konuşmacı> etiketini koruyup etiketi kaldır
    s = SPEAKER_VTT_RE.sub(r"\1: ", line)
    # <00:00:01.280> gibi kelime zaman damgalarını kaldır
    s = INLINE_VTT_TIME_RE.sub("", s)
    # <c>, </c>, <b>, <i>, <font ...> vb. etiketleri kaldır
    s = HTML_TAG_RE.sub("", s)
    # HTML varlıklarını çöz (&amp;, &nbsp;, &#39; vb.)
    s = html.unescape(s)
    s = s.replace("\u00a0", " ").replace("\u200b", "")
    s = MULTI_SPACE_RE.sub(" ", s).strip()
    return s


def norm_line_for_dedup(line: str) -> str:
    """Kayan altyazı satırı karşılaştırması için küçük harf + tek boşluk normalizasyonu."""
    return MULTI_SPACE_RE.sub(" ", line.strip()).lower()


def parse_raw_subtitle_blocks(raw_text: str) -> list[tuple[int, int, list[str], str]]:
    """
    Ham WebVTT veya SRT metnini (start_ms, end_ms, temiz_satırlar, ham_zaman_satırı)
    listesine ayrıştırır. WEBVTT başlığı, NOTE ve STYLE bloklarını yoksayar.
    """
    text = raw_text.lstrip("\ufeff").replace("\r\n", "\n").replace("\r", "\n")
    lines = text.split("\n")
    n = len(lines)
    idx = 0

    # WebVTT üstbilgisini atla
    if idx < n and lines[idx].strip().upper().startswith("WEBVTT"):
        idx += 1
        while idx < n and lines[idx].strip() != "":
            idx += 1

    raw_cues: list[tuple[int, int, list[str], str]] = []

    while idx < n:
        stripped = lines[idx].strip()
        if not stripped:
            idx += 1
            continue

        # VTT NOTE / STYLE / REGION bloklarını atla
        upper = stripped.upper()
        if upper.startswith(("NOTE", "STYLE", "REGION")) and (
            len(stripped) in (4, 5, 6) or stripped[len( stripped.split()[0] ):].startswith((" ", "\t"))
        ):
            idx += 1
            while idx < n and lines[idx].strip() != "":
                idx += 1
            continue

        # İsteğe bağlı cue kimliği / sıra numarası satırı
        m = TIMING_LINE_RE.match(stripped)
        if not m and idx + 1 < n:
            next_m = TIMING_LINE_RE.match(lines[idx + 1].strip())
            if next_m:
                idx += 1
                stripped = lines[idx].strip()
                m = next_m

        if not m:
            idx += 1
            continue

        start_ms = parse_timestamp_to_ms(m.group("s_h"), m.group("s_m"), m.group("s_s"), m.group("s_ms"))
        end_ms = parse_timestamp_to_ms(m.group("e_h"), m.group("e_m"), m.group("e_s"), m.group("e_ms"))
        raw_timing = stripped
        idx += 1

        cue_lines: list[str] = []
        while idx < n and lines[idx].strip() != "":
            # Boş satır olmadan yeni bir cue numarası + zaman satırı başlıyorsa dur
            if (
                lines[idx].strip().isdigit()
                and idx + 1 < n
                and TIMING_LINE_RE.match(lines[idx + 1].strip())
            ):
                break
            if TIMING_LINE_RE.match(lines[idx].strip()):
                break
            cleaned = clean_subtitle_line(lines[idx])
            if cleaned:
                cue_lines.append(cleaned)
            idx += 1

        if cue_lines:
            # Aynı cue içinde ardışık birebir aynı satırları tekilleştir
            dedup_in_cue: list[str] = []
            for cl in cue_lines:
                if not dedup_in_cue or norm_line_for_dedup(dedup_in_cue[-1]) != norm_line_for_dedup(cl):
                    dedup_in_cue.append(cl)
            raw_cues.append((start_ms, end_ms, dedup_in_cue, raw_timing))

    return raw_cues


def parse_srt_exact(srt_text: str) -> list[SubtitleCue]:
    """
    Mevcut temiz bir SRT dosyasını, sıra numaralarını ve ham zaman damgası satırını
    birebir koruyarak ayrıştırır (çeviri adımında tam zaman damgası koruması için).
    """
    text = srt_text.lstrip("\ufeff").replace("\r\n", "\n").replace("\r", "\n")
    blocks = re.split(r"\n\s*\n", text.strip())
    cues: list[SubtitleCue] = []

    for block in blocks:
        blines = [ln.rstrip() for ln in block.strip().split("\n") if ln.strip()]
        if not blines:
            continue

        cue_idx: int | None = None
        timing_pos = 0
        if blines[0].strip().isdigit() and len(blines) >= 2 and TIMING_LINE_RE.match(blines[1]):
            cue_idx = int(blines[0].strip())
            timing_pos = 1
        elif TIMING_LINE_RE.match(blines[0]):
            timing_pos = 0
        else:
            continue

        timing_raw = blines[timing_pos].strip()
        m = TIMING_LINE_RE.match(timing_raw)
        if not m:
            continue

        start_ms = parse_timestamp_to_ms(m.group("s_h"), m.group("s_m"), m.group("s_s"), m.group("s_ms"))
        end_ms = parse_timestamp_to_ms(m.group("e_h"), m.group("e_m"), m.group("e_s"), m.group("e_ms"))
        # Zaman satırında VTT hizalama eki yoksa ham zaman damgasını birebir koru
        has_vtt_attrs = bool(re.search(r"[A-Za-z]+:", timing_raw))
        preserved_timing = (
            f"{format_srt_timestamp(start_ms)} --> {format_srt_timestamp(end_ms)}"
            if has_vtt_attrs or "." in timing_raw
            else timing_raw
        )

        body_lines = [clean_subtitle_line(ln) for ln in blines[timing_pos + 1 :]]
        body_lines = [ln for ln in body_lines if ln]
        if not body_lines:
            continue

        cues.append(
            SubtitleCue(
                index=cue_idx if cue_idx is not None else (len(cues) + 1),
                start_ms=start_ms,
                end_ms=end_ms,
                text="\n".join(body_lines),
                raw_timing_line=preserved_timing,
            )
        )

    return cues


def deduplicate_rolling_cues(raw_cues: list[tuple[int, int, list[str], str]]) -> list[SubtitleCue]:
    """
    YouTube otomatik altyazılarındaki (auto-captions) kayan 2 satırlı tekrarları,
    10ms geçiş/dondurma bloklarını, kademeli kelime birikimlerini ve üst üste binen
    bitiş zamanlarını temizleyerek okunabilir SRT blokları üretir.
    """
    cleaned: list[SubtitleCue] = []
    prev_raw_norm_lines: list[str] = []

    for start_ms, end_ms, lines, _ in raw_cues:
        if end_ms < start_ms:
            end_ms = start_ms + 500

        norm_lines = [norm_line_for_dedup(ln) for ln in lines]

        # 1) Önceki ham bloğun son k satırı, bu bloğun ilk k satırıyla aynıysa kırp
        overlap = 0
        max_k = min(len(prev_raw_norm_lines), len(norm_lines))
        for k in range(max_k, 0, -1):
            if prev_raw_norm_lines[-k:] == norm_lines[:k]:
                overlap = k
                break

        new_lines = lines[overlap:]
        prev_raw_norm_lines = norm_lines

        if not new_lines:
            # 10ms dondurma / tam tekrar bloğu: yeni metin yok, bitiş zamanını hafifçe uzatabiliriz
            if cleaned and start_ms <= cleaned[-1].end_ms + 60 and end_ms > cleaned[-1].end_ms:
                if end_ms - start_ms <= 250:
                    cleaned[-1].end_ms = end_ms
            continue

        joined_text = "\n".join(new_lines).strip()
        if not joined_text:
            continue
        joined_flat = norm_line_for_dedup(" ".join(new_lines))

        if cleaned:
            last = cleaned[-1]
            last_flat = norm_line_for_dedup(last.text.replace("\n", " "))

            # 2) Ardışık birebir aynı metin tekrarı (1 sn içinde)
            if joined_flat == last_flat and start_ms <= last.end_ms + 1000:
                last.end_ms = max(last.end_ms, end_ms)
                continue

            # 3) Kademeli kelime birikimi: yeni blok bir öncekinin tam devamıysa birleştir
            if (
                len(last_flat) < 90
                and not last_flat.endswith((".", "!", "?"))
                and start_ms <= last.end_ms + 150
                and joined_flat.startswith(last_flat + " ")
            ):
                last.text = joined_text
                last.end_ms = max(last.end_ms, end_ms)
                continue

            # 4) Önceki blok yeni bloğun sonunu zaten içeriyorsa (nadir kayma)
            if (
                len(joined_flat) >= 12
                and start_ms < last.end_ms
                and last_flat.endswith(" " + joined_flat)
            ):
                last.end_ms = max(last.end_ms, end_ms)
                continue

        cleaned.append(
            SubtitleCue(
                index=len(cleaned) + 1,
                start_ms=start_ms,
                end_ms=max(end_ms, start_ms + 200),
                text=joined_text,
            )
        )

    # 5) Üst üste binen zaman damgalarını hizala (VLC / HTML5 çift satır binmesini önler)
    for i in range(len(cleaned) - 1):
        cur = cleaned[i]
        nxt = cleaned[i + 1]
        if cur.end_ms > nxt.start_ms and nxt.start_ms > cur.start_ms:
            cur.end_ms = nxt.start_ms
        cur.index = i + 1
    if cleaned:
        cleaned[-1].index = len(cleaned)

    return cleaned


def convert_raw_subtitle_to_cues(raw_text: str) -> list[SubtitleCue]:
    """Ham VTT veya SRT içeriğini tekilleştirilmiş temiz SubtitleCue listesine dönüştürür."""
    raw_blocks = parse_raw_subtitle_blocks(raw_text)
    return deduplicate_rolling_cues(raw_blocks)


def render_srt(cues: list[SubtitleCue], preserve_exact_timing: bool = False) -> str:
    """SubtitleCue listesini standart UTF-8 SRT metnine dönüştürür."""
    blocks: list[str] = []
    for pos, cue in enumerate(cues, start=1):
        idx = cue.index if preserve_exact_timing else pos
        t_line = (
            cue.timing_line
            if preserve_exact_timing and cue.raw_timing_line
            else f"{format_srt_timestamp(cue.start_ms)} --> {format_srt_timestamp(cue.end_ms)}"
        )
        text = cue.text.strip()
        if not text:
            continue
        blocks.append(f"{idx}\n{t_line}\n{text}")
    return "\n\n".join(blocks) + ("\n" if blocks else "")


def cues_to_clean_transcript(cues: list[SubtitleCue]) -> str:
    """
    Altyazı bloklarından zaman damgasız, sıra numarasız, okunabilir paragraflara
    bölünmüş temiz düz metin (.txt) transkript üretir.
    """
    if not cues:
        return ""

    paragraphs: list[str] = []
    current_parts: list[str] = []
    current_len = 0
    prev_end_ms: int | None = None

    for cue in cues:
        piece = MULTI_SPACE_RE.sub(" ", cue.text.replace("\n", " ")).strip()
        if not piece:
            continue

        long_pause = prev_end_ms is not None and (cue.start_ms - prev_end_ms) >= 2500
        if current_parts and long_pause and current_len >= 160:
            paragraphs.append(" ".join(current_parts))
            current_parts = []
            current_len = 0

        current_parts.append(piece)
        current_len += len(piece) + 1
        prev_end_ms = cue.end_ms

        ends_sentence = piece.endswith((".", "!", "?", '."', '!"', '?"'))
        if (ends_sentence and current_len >= 420) or current_len >= 720:
            paragraphs.append(" ".join(current_parts))
            current_parts = []
            current_len = 0

    if current_parts:
        paragraphs.append(" ".join(current_parts))

    return "\n\n".join(p.strip() for p in paragraphs if p.strip())


def srt_file_to_clean_transcript(srt_path: Path) -> str:
    """Mevcut bir .srt dosyasını okuyup (varsa kayan tekrarları da temizleyerek) düz metne çevirir."""
    raw = read_text_auto(srt_path)
    cues = convert_raw_subtitle_to_cues(raw)
    return cues_to_clean_transcript(cues)


# ---------------------------------------------------------------------------
# videolar/.indirilenler.json eşleştirmesi
# ---------------------------------------------------------------------------


def extract_video_id_from_url(url: str) -> str | None:
    if not url:
        return None
    try:
        parsed = urllib.parse.urlparse(url.strip())
    except ValueError:
        return None
    host = (parsed.hostname or "").lower()
    if "youtu.be" in host:
        segs = [s for s in (parsed.path or "").split("/") if s]
        if segs and VIDEO_ID_RE.match(segs[0][:11]):
            return segs[0][:11]
    qs = urllib.parse.parse_qs(parsed.query)
    if "v" in qs and qs["v"] and VIDEO_ID_RE.match(qs["v"][0].strip()):
        return qs["v"][0].strip()
    segs = [s for s in (parsed.path or "").split("/") if s]
    if len(segs) >= 2 and segs[0].lower() in ("shorts", "embed", "live", "v"):
        if VIDEO_ID_RE.match(segs[1].strip()):
            return segs[1].strip()
    return None


def _load_records_from_json(json_path: Path, source_label: str) -> list[dict[str, Any]]:
    records: list[dict[str, Any]] = []
    if not json_path.is_file():
        return records

    try:
        data = json.loads(read_text_auto(json_path))
    except (json.JSONDecodeError, OSError) as exc:
        print(f"[UYARI] {json_path.name} okunamadı: {exc}", file=sys.stderr)
        return records

    raw_items: list[tuple[str | None, Any]] = []
    if isinstance(data, dict):
        container = data.get("videos") if isinstance(data.get("videos"), (dict, list)) else data
        if isinstance(container, dict):
            raw_items = list(container.items())
        elif isinstance(container, list):
            raw_items = [(None, item) for item in container]
    elif isinstance(data, list):
        raw_items = [(None, item) for item in data]

    for key, item in raw_items:
        if not isinstance(item, dict):
            continue
        vid = (
            item.get("video_id")
            or item.get("youtubeId")
            or item.get("id")
            or item.get("youtube_id")
            or (key if isinstance(key, str) and VIDEO_ID_RE.match(key) else None)
            or extract_video_id_from_url(str(item.get("url") or ""))
        )
        if not isinstance(vid, str) or not VIDEO_ID_RE.match(vid.strip()):
            continue
        vid = vid.strip()
        local_fn = (
            item.get("local_filename")
            or item.get("filename")
            or item.get("file")
            or item.get("local_file")
            or item.get("planned_filename")
            or (key if isinstance(key, str) and key.lower().endswith(".mp4") else "")
        )
        title = str(item.get("title") or "").strip()
        url = f"https://www.youtube.com/watch?v={vid}"
        records.append({
            "video_id": vid,
            "url": url,
            "local_filename": Path(str(local_fn)).name if local_fn else "",
            "title": title,
            "source": source_label,
        })
    return records


def load_video_id_map(
    tracker_path: Path,
    youtube_videos_path: Path | None = YOUTUBE_VIDEOS_FILE,
) -> dict[str, list[dict[str, Any]]]:
    """
    Kök dizindeki youtube_videos.json ile videolar/.indirilenler.json dosyalarını
    birleştirerek yerel MP4 dosyalarını YouTube Video ID / URL bilgisine eşler.
    """
    merged: list[dict[str, Any]] = []
    seen_keys: set[tuple[str, str]] = set()

    sources: list[tuple[Path, str]] = []
    if youtube_videos_path is not None:
        sources.append((youtube_videos_path, "youtube_videos_json"))
    sources.append((tracker_path, "indirilenler_json"))

    for path, label in sources:
        for rec in _load_records_from_json(path, label):
            dedup_key = (rec["local_filename"].lower(), rec["video_id"])
            if dedup_key not in seen_keys:
                seen_keys.add(dedup_key)
                merged.append(rec)

    return {"records": merged}


def resolve_youtube_info(mp4_path: Path, tracker_index: dict[str, list[dict[str, Any]]]) -> tuple[str | None, str | None, str]:
    """
    Bir yerel MP4 dosyası için (video_id, youtube_url, eşleşme_kaynağı) döndürür.
    """
    records = tracker_index.get("records", [])
    mp4_name_lower = mp4_path.name.lower()
    mp4_stem_lower = mp4_path.stem.strip().lower()
    mp4_norm = norm_match_key(mp4_path.name)

    # 1) Tam local_filename eşleşmesi
    for rec in records:
        lfn = rec["local_filename"]
        if lfn and lfn.lower() == mp4_name_lower:
            src = rec.get("source") or "indirilenler_json"
            return rec["video_id"], rec["url"], f"{src}_filename"

    # 2) Uzantısız stem veya normalize başlık eşleşmesi
    for rec in records:
        lfn = rec["local_filename"]
        if lfn and Path(lfn).stem.strip().lower() == mp4_stem_lower:
            return rec["video_id"], rec["url"], "indirilenler_json_stem"
        if rec["title"] and norm_match_key(rec["title"]) == mp4_norm and mp4_norm:
            return rec["video_id"], rec["url"], "indirilenler_json_title"

    # 3) Dosya adı sonundaki [VIDEO_ID] kalıbı (ör. "Başlık [dQw4w9WgXcQ].mp4")
    m = BRACKET_VIDEO_ID_RE.search(mp4_path.stem.strip())
    if m:
        vid = m.group(1)
        return vid, f"https://www.youtube.com/watch?v={vid}", "filename_bracket_id"

    return None, None, "eslesmedi"


# ---------------------------------------------------------------------------
# Adım 0: video yedek/ içindeki mevcut altyazı/transkriptleri salt okunur aktarma
# ---------------------------------------------------------------------------


def detect_content_language(text: str) -> str:
    """
    Dosya adına bakmaksızın içerikten dil ('tr' | 'en') algılar.
    Türkçe harf oranı (çğışöüÇĞİÖŞÜ) ve yaygın Türkçe/İngilizce kelime sıklığını kullanır.
    """
    if not text:
        return "en"
    alpha_chars = [ch for ch in text if ch.isalpha()]
    if not alpha_chars:
        return "en"

    tr_char_count = sum(1 for ch in alpha_chars if ch in TR_SPECIFIC_CHARS)
    tr_ratio = tr_char_count / len(alpha_chars)
    if tr_ratio >= 0.008:
        return "tr"

    words = re.findall(r"[A-Za-zÇĞİÖŞÜçğıöşü]+", text.lower())
    if not words:
        return "en"
    tr_hits = sum(1 for w in words if w in TR_COMMON_WORDS)
    en_hits = sum(1 for w in words if w in EN_COMMON_WORDS)
    if tr_hits >= 3 and tr_hits > en_hits * 1.3:
        return "tr"
    return "en"


def parse_bracket_timestamp_cues(raw_text: str) -> list[SubtitleCue]:
    """
    '[0:00] metin' / '[12:34] metin' biçimindeki satırları SRT bloklarına dönüştürür
    (her bloğun bitiş zamanı bir sonraki bloğun başlangıç zamanıdır: end = next start).
    """
    text = raw_text.lstrip("\ufeff").replace("\r\n", "\n").replace("\r", "\n")
    nonempty_lines = [ln for ln in text.split("\n") if ln.strip()]
    if len(nonempty_lines) < 2:
        return []

    matched_count = sum(1 for ln in nonempty_lines if BRACKET_CUE_LINE_RE.match(ln))
    if matched_count < 2 or (matched_count / len(nonempty_lines)) < 0.35:
        return []

    items: list[tuple[int, list[str]]] = []
    for ln in nonempty_lines:
        m = BRACKET_CUE_LINE_RE.match(ln)
        if m:
            start_ms = parse_timestamp_to_ms(
                m.group("h"),
                m.group("m"),
                m.group("s"),
                m.group("ms") or "0",
            )
            cleaned = clean_subtitle_line(m.group("txt"))
            items.append((start_ms, [cleaned] if cleaned else []))
        elif items:
            cleaned = clean_subtitle_line(ln)
            if cleaned:
                items[-1][1].append(cleaned)

    filtered = [(s_ms, " ".join(parts).strip()) for s_ms, parts in items if " ".join(parts).strip()]
    if not filtered:
        return []

    cues: list[SubtitleCue] = []
    for idx, (start_ms, body) in enumerate(filtered):
        if idx + 1 < len(filtered):
            next_start = filtered[idx + 1][0]
            end_ms = next_start if next_start > start_ms else (start_ms + 2000)
        else:
            end_ms = start_ms + 4000
        cues.append(
            SubtitleCue(
                index=idx + 1,
                start_ms=start_ms,
                end_ms=end_ms,
                text=body,
            )
        )
    return cues


def split_plain_transcript_sections(raw_text: str) -> list[str]:
    """
    Metin içinde 'Türkçe' / 'İngilizce' gibi tek satırlık bölüm başlıkları varsa
    bölümleri temizce ayırır; yoksa ham metni tek parça olarak korur.
    """
    text = raw_text.lstrip("\ufeff").replace("\r\n", "\n").replace("\r", "\n")
    lines = text.split("\n")
    has_header = any(PLAIN_LANG_HEADER_RE.match(ln.strip()) for ln in lines)
    if not has_header:
        stripped_all = text.strip()
        return [stripped_all] if stripped_all else []

    sections: list[list[str]] = [[]]
    for ln in lines:
        stripped = ln.strip()
        if PLAIN_DIVIDER_LINE_RE.match(stripped):
            continue
        if PLAIN_LANG_HEADER_RE.match(stripped):
            if sections[-1]:
                sections.append([])
            continue
        sections[-1].append(ln.rstrip())

    out: list[str] = []
    for sec in sections:
        joined = "\n".join(sec).strip()
        if joined:
            out.append(joined)
    return out


def yedek_key_matches_video(candidate_name: str, video_key: str) -> bool:
    """
    Aday dosyanın norm_match_key değeri, sondaki 'en|tr|turkce|2' ve '(2)' ekleri
    atıldıktan sonra videonun norm_match_key değerine BİREBİR eşitse True döndürür
    (önek veya alt dize eşleştirmesi yapılmaz).
    """
    if not video_key:
        return False
    cand_key = norm_match_key(candidate_name)
    if not cand_key:
        return False
    if cand_key == video_key:
        return True
    stripped_cand = YEDEK_TRAILING_TOKEN_RE.sub("", cand_key).strip()
    return stripped_cand == video_key


def scan_yedek_imports_for_video(mp4_path: Path) -> dict[str, dict[str, Any]]:
    """
    video yedek/ altındaki 'video srt txt dosyaları/' ve 'video transkriptleri/'
    klasörlerini SALT OKUNUR tarar; eşleşen dosyaların biçimini ve dilini içerikten
    algılayarak {'en_srt': ..., 'tr_srt': ..., 'en_txt': ..., 'tr_txt': ...} döndürür.
    """
    video_key = norm_match_key(mp4_path.name)
    best: dict[str, dict[str, Any]] = {}

    for subdir in YEDEK_SUB_DIRS:
        if not subdir.is_dir():
            continue
        for cand_path in sorted(subdir.iterdir()):
            if not cand_path.is_file() or cand_path.suffix.lower() not in (".srt", ".txt", ".vtt"):
                continue
            if not yedek_key_matches_video(cand_path.name, video_key):
                continue

            try:
                raw = read_text_auto(cand_path)
            except OSError:
                continue
            if not raw.strip():
                continue

            rel_src = cand_path.relative_to(ROOT).as_posix()

            for section_raw in split_plain_transcript_sections(raw):
                # 1) Bölümde SRT/VTT zaman satırları varsa -> SRT
                raw_blocks = parse_raw_subtitle_blocks(section_raw)
                if len(raw_blocks) >= 2 or (len(raw_blocks) == 1 and "-->" in section_raw):
                    cues = deduplicate_rolling_cues(raw_blocks)
                    if cues:
                        lang = detect_content_language(" ".join(c.text for c in cues))
                        slot = f"{lang}_srt"
                        priority = 20
                        if slot not in best or priority > best[slot]["priority"]:
                            best[slot] = {
                                "slot": slot,
                                "kind": "srt",
                                "lang": lang,
                                "format": "srt",
                                "content": render_srt(cues),
                                "cue_count": len(cues),
                                "source_rel": rel_src,
                                "priority": priority,
                            }
                    continue

                # 2) Bölümde [m:ss] satırları varsa -> SRT'ye dönüştür (end = next start)
                bracket_cues = parse_bracket_timestamp_cues(section_raw)
                if bracket_cues:
                    lang = detect_content_language(" ".join(c.text for c in bracket_cues))
                    slot = f"{lang}_srt"
                    priority = 10
                    if slot not in best or priority > best[slot]["priority"]:
                        best[slot] = {
                            "slot": slot,
                            "kind": "srt",
                            "lang": lang,
                            "format": "bracket_timestamps",
                            "content": render_srt(bracket_cues),
                            "cue_count": len(bracket_cues),
                            "source_rel": rel_src,
                            "priority": priority,
                        }
                    continue

                # 3) Diğer her şey -> düz metin transkript (.txt)
                lang = detect_content_language(section_raw)
                slot = f"{lang}_txt"
                priority = 15
                if slot not in best or priority > best[slot]["priority"]:
                    best[slot] = {
                        "slot": slot,
                        "kind": "txt",
                        "lang": lang,
                        "format": "plain_text",
                        "content": section_raw,
                        "cue_count": 0,
                        "source_rel": rel_src,
                        "priority": priority,
                    }

    return best


# ---------------------------------------------------------------------------
# Adım 1: yt-dlp ile YouTube resmi / otomatik altyazı indirme
# ---------------------------------------------------------------------------


def resolve_ytdlp_cmd() -> list[str] | None:
    """yt-dlp komutunu liste argümanı olarak döndürür (shell=True asla kullanılmaz)."""
    if importlib.util.find_spec("yt_dlp") is not None:
        return [sys.executable, "-m", "yt_dlp"]
    exe = shutil.which("yt-dlp")
    if exe:
        return [exe]
    return None


def classify_downloaded_sub_file(sub_path: Path) -> tuple[str | None, int]:
    """
    yt-dlp tarafından geçici klasöre indirilen 'sub.<lang>.<ext>' dosyasının hedef
    dilini ('en' | 'tr' | None) ve kalite öncelik puanını belirler.
    Resmi/manuel altyazılar her zaman otomatik (ASR) altyazılardan yüksek puan alır.
    """
    ext = sub_path.suffix.lower()
    if ext not in (".vtt", ".srt"):
        return None, -1

    # Beklenen ad: sub.<lang>.vtt veya sub.<lang>.srt
    parts = sub_path.name.split(".")
    if len(parts) < 3:
        return None, -1
    lang_tag = ".".join(parts[1:-1]).lower()

    target_lang: str | None = None
    if lang_tag == "en" or lang_tag.startswith(("en-", "en_")):
        target_lang = "en"
    elif lang_tag == "tr" or lang_tag.startswith(("tr-", "tr_")):
        target_lang = "tr"
    else:
        return None, -1

    try:
        raw = read_text_auto(sub_path)
    except OSError:
        return None, -1
    if not raw.strip():
        return None, -1

    score = 0
    # YouTube ASR (otomatik) VTT dosyalarında <c> kelime etiketleri veya align:start position:0% bulunur
    is_auto_vtt = bool("<c>" in raw or "<c." in raw or "align:start position:0%" in raw)
    if not is_auto_vtt:
        score += 100  # Resmi / insan yapımı altyazı önceliği
    if lang_tag.endswith("-orig"):
        score += 50   # Orijinal konuşma dili (çift makine çevirisi değil)
    elif lang_tag in ("en", "tr", "en-us", "en-gb", "tr-tr"):
        score += 25
    if ext == ".srt":
        score += 5

    return target_lang, score


def fetch_youtube_subtitles(
    video_url: str,
    need_en: bool,
    need_tr: bool,
    timeout_sec: int = 120,
) -> dict[str, Any]:
    """
    Yalnızca eksik olan dil(ler) için yt-dlp ile YouTube resmi ve otomatik
    altyazılarını geçici bir klasöre indirir, kayan satırları tekilleştirerek
    SubtitleCue listesine dönüştürür.
    """
    result: dict[str, Any] = {
        "attempted": False,
        "cues": {},          # {"en": list[SubtitleCue], "tr": list[SubtitleCue]}
        "track_kind": {},    # {"en": "youtube_official" | "youtube_auto", ...}
        "rate_limited": False,
        "no_youtube_subs": False,
        "error": None,
    }

    if not need_en and not need_tr:
        return result

    ytdlp_base = resolve_ytdlp_cmd()
    if not ytdlp_base:
        result["error"] = "yt-dlp bulunamadı (ne Python modülü ne de PATH üzerinde)."
        return result

    lang_patterns: list[str] = []
    if need_en:
        lang_patterns.extend(["en", "en-US", "en-GB", "en-orig"])
    if need_tr:
        lang_patterns.extend(["tr", "tr-TR", "tr-orig"])

    result["attempted"] = True
    js_runtime = next(
        (f"{rt}:{p}" for rt in ("deno", "node", "bun") if (p := shutil.which(rt))),
        None,
    )

    with tempfile.TemporaryDirectory(prefix="srt_olustur_") as tmpdir:
        escaped_tmpdir = str(Path(tmpdir)).replace("%", "%%")
        out_tpl = f"{escaped_tmpdir}/sub.%(ext)s"
        cmd = [
            *ytdlp_base,
            "--ignore-errors",
            "--no-playlist",
            "--skip-download",
            "--write-subs",
            "--write-auto-subs",
            "--sub-format",
            "srt/vtt/best",
            "--sleep-subtitles",
            "2",
            "--sub-langs",
            ",".join(lang_patterns),
            "-o",
            out_tpl,
        ]
        if js_runtime:
            cmd.extend(["--js-runtimes", js_runtime])
        cmd.extend(["--", video_url])

        try:
            proc = subprocess.run(
                cmd,
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="replace",
                timeout=timeout_sec,
                check=False,
            )
        except subprocess.TimeoutExpired:
            result["error"] = f"yt-dlp zaman aşımına uğradı ({timeout_sec} sn)."
            return result
        except (subprocess.SubprocessError, OSError) as exc:
            result["error"] = f"yt-dlp çalıştırma hatası: {exc}"
            return result

        combined_out = f"{proc.stdout or ''}\n{proc.stderr or ''}"
        lower_out = combined_out.lower()
        if "429" in lower_out or "too many requests" in lower_out:
            result["rate_limited"] = True

        best_files: dict[str, tuple[int, Path]] = {}
        for fp in sorted(Path(tmpdir).iterdir()):
            if not fp.is_file():
                continue
            lang, score = classify_downloaded_sub_file(fp)
            if lang is None:
                continue
            if lang == "en" and not need_en:
                continue
            if lang == "tr" and not need_tr:
                continue
            if lang not in best_files or score > best_files[lang][0]:
                best_files[lang] = (score, fp)

        for lang, (score, fp) in best_files.items():
            raw_content = read_text_auto(fp)
            cues = convert_raw_subtitle_to_cues(raw_content)
            if cues:
                result["cues"][lang] = cues
                result["track_kind"][lang] = "youtube_official" if score >= 100 else "youtube_auto"

        if not result["cues"]:
            # Ağ / erişim hatası mı yoksa videoda gerçekten altyazı mı yok ayırt et
            if "there are no subtitles for the requested languages" in lower_out or (
                proc.returncode == 0 and not result["rate_limited"]
            ):
                result["no_youtube_subs"] = True
            elif "error:" in lower_out:
                err_lines = [
                    ln.strip()
                    for ln in combined_out.splitlines()
                    if "error:" in ln.lower() or "warning:" in ln.lower()
                ]
                result["error"] = "; ".join(err_lines[-3:]) if err_lines else f"yt-dlp çıkış kodu: {proc.returncode}"
                if not result["rate_limited"] and "subtitles" in lower_out and "not available" in lower_out:
                    result["no_youtube_subs"] = True
            else:
                result["no_youtube_subs"] = True

    return result


# ---------------------------------------------------------------------------
# Adım 2: Zaman damgalarını birebir koruyan EN <-> TR otomatik altyazı çevirisi
# ---------------------------------------------------------------------------


def has_deep_translator() -> bool:
    return importlib.util.find_spec("deep_translator") is not None


def has_faster_whisper() -> bool:
    return importlib.util.find_spec("faster_whisper") is not None


def _translate_text_deep_translator(text: str, source_lang: str, target_lang: str) -> str:
    from deep_translator import GoogleTranslator  # type: ignore[import-not-found]

    translated = GoogleTranslator(source=source_lang, target=target_lang).translate(text)
    return (translated or "").strip()


def _translate_text_urllib_gtx(text: str, source_lang: str, target_lang: str, timeout: float = 15.0) -> str:
    """
    deep-translator kurulu olmadığında devreye giren, standart kütüphane (urllib)
    tabanlı çeviri yedeği.
    """
    params = urllib.parse.urlencode({
        "client": "gtx",
        "sl": source_lang,
        "tl": target_lang,
        "dt": "t",
        "q": text,
    })
    url = f"https://translate.googleapis.com/translate_a/single?{params}"
    req = urllib.request.Request(
        url,
        headers={"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"},
    )
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        payload = json.loads(resp.read().decode("utf-8", errors="replace"))
    if not isinstance(payload, list) or not payload or not isinstance(payload[0], list):
        raise RuntimeError("Beklenmeyen çeviri yanıtı biçimi.")
    parts = [seg[0] for seg in payload[0] if isinstance(seg, list) and seg and isinstance(seg[0], str)]
    return "".join(parts).strip()


def _translate_chunk_lines(
    lines: list[str],
    source_lang: str,
    target_lang: str,
    translate_fn: Any,
) -> list[str]:
    """
    Satır sayısını ve sıra hizasını %100 koruyarak toplu çeviri yapar.
    Toplu çeviride satır birleşmesi/bölünmesi olursa otomatik olarak alt gruplara
    veya tekil satıra düşerek zaman damgası kaymasını kesin biçimde önler.
    """
    if not lines:
        return []
    if len(lines) == 1:
        out = translate_fn(lines[0], source_lang, target_lang)
        return [MULTI_SPACE_RE.sub(" ", out.replace("\n", " ")).strip() or lines[0]]

    joined = "\n".join(lines)
    out = translate_fn(joined, source_lang, target_lang)
    split_lines = [ln.strip() for ln in out.replace("\r\n", "\n").split("\n")]

    if len(split_lines) == len(lines) and all(split_lines):
        return split_lines

    # Satır sayısı uyuşmadıysa ikiye bölerek hizayı garanti altına al
    mid = len(lines) // 2
    left = _translate_chunk_lines(lines[:mid], source_lang, target_lang, translate_fn)
    right = _translate_chunk_lines(lines[mid:], source_lang, target_lang, translate_fn)
    return left + right


SENTENCE_END_RE = re.compile(r'[.?!]["\')\]]*$')


def group_cues_into_sentences(
    source_cues: list[SubtitleCue],
    max_group_cues: int = 6,
    max_group_chars: int = 320,
) -> list[list[tuple[SubtitleCue, str]]]:
    """
    Ardışık altyazı bloklarını cümle bütünlüğünü koruyacak şekilde gruplar:
    - Cümle sonu noktalama işaretinde (.?!) grubu kapatır.
    - Noktalamasız otomatik altyazılar için ~4 blok, ~300 karakter veya >=2 sn
      sessizlik sınırında grubu kapatır.
    """
    groups: list[list[tuple[SubtitleCue, str]]] = []
    cur_group: list[tuple[SubtitleCue, str]] = []
    cur_chars = 0

    for cue in source_cues:
        flat = MULTI_SPACE_RE.sub(" ", cue.text.replace("\n", " ")).strip() or "..."
        if cur_group:
            long_gap = (cue.start_ms - cur_group[-1][0].end_ms) >= 2000
            if (
                len(cur_group) >= max_group_cues
                or (cur_chars + len(flat) + 1) > max_group_chars
                or long_gap
            ):
                groups.append(cur_group)
                cur_group = []
                cur_chars = 0

        cur_group.append((cue, flat))
        cur_chars += len(flat) + (1 if len(cur_group) > 1 else 0)

        if SENTENCE_END_RE.search(flat):
            groups.append(cur_group)
            cur_group = []
            cur_chars = 0

    if cur_group:
        groups.append(cur_group)

    return groups


def redistribute_translated_sentence(
    translated_group: str,
    src_flats: list[str],
    per_cue_fallback: Any = None,
) -> list[str]:
    """
    Çevrilmiş bir cümle grubunu, gruptaki her kaynak bloğun kelime sayısı oranında
    kelime sınırlarından bölerek bloklara geri dağıtır; hiçbir bloğu boş bırakmaz.
    """
    k = len(src_flats)
    cleaned = MULTI_SPACE_RE.sub(" ", translated_group.replace("\n", " ")).strip()
    if k == 1:
        return [cleaned or src_flats[0]]

    words = cleaned.split()
    total_words = len(words)

    if total_words >= k:
        weights = [max(1, len(s.split())) for s in src_flats]
        total_weight = sum(weights)
        parts: list[str] = []
        prev_cut = 0
        cum_weight = 0
        for i in range(1, k):
            cum_weight += weights[i - 1]
            ideal_cut = int(round(total_words * cum_weight / total_weight))
            min_cut = prev_cut + 1
            max_cut = total_words - (k - i)
            cut = max(min_cut, min(max_cut, ideal_cut))
            parts.append(" ".join(words[prev_cut:cut]))
            prev_cut = cut
        parts.append(" ".join(words[prev_cut:total_words]))
        return parts

    # Çok nadir durum: çevrilen toplam kelime sayısı blok sayısından azsa (ör. 2 blok -> 1 kelime)
    if per_cue_fallback is not None:
        try:
            indiv = per_cue_fallback(src_flats)
            if len(indiv) == k and all(x.strip() for x in indiv):
                return [x.strip() for x in indiv]
        except Exception:
            pass

    # Kesin boş-olmayan yedek dağılım
    fallback_parts: list[str] = []
    for idx in range(k):
        if idx < total_words:
            fallback_parts.append(words[idx])
        else:
            fallback_parts.append("…")
    return fallback_parts


def translate_srt_cues(
    source_cues: list[SubtitleCue],
    source_lang: str,
    target_lang: str,
) -> tuple[list[SubtitleCue] | None, str, str | None]:
    """
    Kaynak SRT bloklarını cümle grupları halinde hedef dile çevirir ve kelime
    oranına göre bloklara geri dağıtır.
    Her bir bloğun SRT sıra numarasını (index) ve zaman damgasını (timing_line)
    birebir korur.
    Dönüş: (çevrilmiş_cues | None, kullanılan_yöntem, hata_mesajı | None)
    """
    if not source_cues:
        return None, "none", "Çevrilecek altyazı bloğu boş."

    use_deep = has_deep_translator()
    backend_name = "deep-translator" if use_deep else "urllib-fallback"
    translate_fn = _translate_text_deep_translator if use_deep else _translate_text_urllib_gtx

    if not use_deep:
        print(
            "  [BİLGİ] 'deep-translator' kurulu değil; standart kütüphane çeviri yedeği kullanılıyor."
        )

    sentence_groups = group_cues_into_sentences(source_cues)
    group_strings = [" ".join(flat for _, flat in grp) for grp in sentence_groups]

    translated_groups: list[str] = []
    batch_lines: list[str] = []
    batch_chars = 0
    max_batch_lines = 14
    max_batch_chars = 1800

    def flush_batch(batch: list[str]) -> list[str]:
        last_exc: Exception | None = None
        for attempt in range(3):
            try:
                return _translate_chunk_lines(batch, source_lang, target_lang, translate_fn)
            except Exception as exc:
                last_exc = exc
                msg = str(exc).lower()
                # Hız sınırı veya geçici ağ hatasında kısa bekleme
                if attempt < 2 and any(k in msg for k in ("429", "too many", "timeout", "temporar", "503")):
                    time.sleep(1.5 * (attempt + 1))
                    continue
                break
        raise RuntimeError(str(last_exc) if last_exc else "Bilinmeyen çeviri hatası")

    try:
        for g_line in group_strings:
            if batch_lines and (
                len(batch_lines) >= max_batch_lines or (batch_chars + len(g_line) + 1) > max_batch_chars
            ):
                translated_groups.extend(flush_batch(batch_lines))
                batch_lines = []
                batch_chars = 0
                time.sleep(0.15)
            batch_lines.append(g_line)
            batch_chars += len(g_line) + 1

        if batch_lines:
            translated_groups.extend(flush_batch(batch_lines))
    except Exception as exc:
        return None, backend_name, f"Çeviri başarısız ({backend_name}): {exc}"

    if len(translated_groups) != len(sentence_groups):
        return (
            None,
            backend_name,
            f"Çeviri grup sayısı uyuşmazlığı ({len(translated_groups)} != {len(sentence_groups)}).",
        )

    translated_cues: list[SubtitleCue] = []
    for grp, tr_group_str in zip(sentence_groups, translated_groups):
        src_flats = [flat for _, flat in grp]
        cue_texts = redistribute_translated_sentence(
            tr_group_str,
            src_flats,
            per_cue_fallback=flush_batch,
        )
        for (src_cue, _), tr_text in zip(grp, cue_texts):
            translated_cues.append(
                SubtitleCue(
                    index=src_cue.index,
                    start_ms=src_cue.start_ms,
                    end_ms=src_cue.end_ms,
                    text=tr_text.strip() or src_cue.text,
                    raw_timing_line=src_cue.timing_line,
                )
            )

    if len(translated_cues) != len(source_cues):
        return (
            None,
            backend_name,
            f"Çeviri blok sayısı uyuşmazlığı ({len(translated_cues)} != {len(source_cues)}).",
        )

    return translated_cues, backend_name, None


# ---------------------------------------------------------------------------
# Adım 3: İsteğe bağlı faster-whisper yerel ses tanıma yedeği (--whisper)
# ---------------------------------------------------------------------------


def transcribe_with_faster_whisper(
    mp4_path: Path,
    model_size: str = "small",
) -> tuple[str | None, list[SubtitleCue] | None, str | None]:
    """
    Yalnızca --whisper bayrağı verildiğinde çağrılır.
    faster-whisper kurulu değilse model indirmeye çalışmaz ve temiz uyarı döndürür.
    Dönüş: (algılanan_dil 'en'|'tr', cues, hata_mesajı)
    """
    if not has_faster_whisper():
        return (
            None,
            None,
            "--whisper istendi ancak 'faster-whisper' paketi kurulu değil (kurmak için: pip install faster-whisper).",
        )

    try:
        import numpy as np  # type: ignore[import-not-found]
        from faster_whisper import WhisperModel  # type: ignore[import-not-found]

        # PyAV sürüm uyumsuzluklarından kaçınmak için sesi ffmpeg ile 16kHz mono PCM olarak çöz
        ffmpeg_exe = shutil.which("ffmpeg")
        if not ffmpeg_exe:
            winget_ff = Path.home() / "AppData" / "Local" / "Microsoft" / "WinGet" / "Links" / "ffmpeg.exe"
            if winget_ff.exists():
                ffmpeg_exe = str(winget_ff)
        if not ffmpeg_exe:
            return None, None, "ffmpeg bulunamadı (faster-whisper ses çözümleme için gerekli)."

        ff_proc = subprocess.run(
            [ffmpeg_exe, "-v", "error", "-i", str(mp4_path), "-ar", "16000", "-ac", "1", "-f", "s16le", "-"],
            capture_output=True,
            check=False,
        )
        if ff_proc.returncode != 0 or not ff_proc.stdout:
            err_msg = ff_proc.stderr.decode("utf-8", errors="replace").strip()
            return None, None, f"ffmpeg ses çıkarma hatası: {err_msg or 'boş çıktı'}"
        audio_input = np.frombuffer(ff_proc.stdout, dtype=np.int16).astype(np.float32) / 32768.0

        print(f"  [WHISPER] faster-whisper ({model_size}) ile ses çözümleniyor: {mp4_path.name}")
        model = WhisperModel(model_size, device="auto", compute_type="int8")
        segments, info = model.transcribe(audio_input, vad_filter=True)
        detected = (getattr(info, "language", None) or "en").lower()

        # Konuşma dili Türkçe veya İngilizce değilse doğrudan İngilizceye çevirerek üret
        target_lang = "tr" if detected.startswith("tr") else "en"
        if not detected.startswith(("en", "tr")):
            segments, _ = model.transcribe(audio_input, task="translate", vad_filter=True)
            target_lang = "en"

        cues: list[SubtitleCue] = []
        for seg in segments:
            txt = MULTI_SPACE_RE.sub(" ", (seg.text or "").strip())
            if not txt:
                continue
            s_ms = max(0, int(round(float(seg.start) * 1000)))
            e_ms = max(s_ms + 200, int(round(float(seg.end) * 1000)))
            cues.append(
                SubtitleCue(
                    index=len(cues) + 1,
                    start_ms=s_ms,
                    end_ms=e_ms,
                    text=txt,
                )
            )

        if not cues:
            return None, None, "faster-whisper konuşma segmenti bulamadı."
        return target_lang, cues, None
    except Exception as exc:
        return None, None, f"faster-whisper hatası: {exc}"


# ---------------------------------------------------------------------------
# Ana tarama, işleme ve raporlama akışı
# ---------------------------------------------------------------------------


def matches_only_filter(mp4_path: Path, only_query: str) -> bool:
    q = only_query.strip()
    if not q:
        return True
    q_low = q.lower()
    if mp4_path.name.lower() == q_low or mp4_path.stem.lower() == q_low or mp4_path.stem.strip().lower() == q_low:
        return True
    q_norm = norm_match_key(q)
    v_norm = norm_match_key(mp4_path.name)
    if q_norm and (q_norm == v_norm or q_norm in v_norm):
        return True
    return q_low in mp4_path.name.lower()


def inspect_video_targets(mp4_path: Path) -> dict[str, Any]:
    """
    Bir MP4 dosyası için build_handbook.py ile %100 uyumlu 4 hedef yolu ve
    mevcut (dolu) dosya durumlarını döndürür.
    """
    clean_stem = mp4_path.stem.strip()
    raw_stem = mp4_path.stem

    en_srt_primary = SRT_DIR / f"{clean_stem} en.srt"
    tr_srt_primary = SRT_DIR / f"{clean_stem} tr.srt"
    en_txt_primary = TRANSCRIPTS_DIR / f"{clean_stem} en.txt"
    tr_txt_primary = TRANSCRIPTS_DIR / f"{clean_stem} tr.txt"

    en_srt_alt = (SRT_DIR / f"{raw_stem} en.srt") if raw_stem != clean_stem else None
    tr_srt_alt = (SRT_DIR / f"{raw_stem} tr.srt") if raw_stem != clean_stem else None
    en_txt_alt = (TRANSCRIPTS_DIR / f"{raw_stem} en.txt") if raw_stem != clean_stem else None
    tr_txt_alt = (TRANSCRIPTS_DIR / f"{raw_stem} tr.txt") if raw_stem != clean_stem else None

    en_srt_existing = find_existing_target(en_srt_primary, en_srt_alt)
    tr_srt_existing = find_existing_target(tr_srt_primary, tr_srt_alt)
    en_txt_existing = find_existing_target(en_txt_primary, en_txt_alt)
    tr_txt_existing = find_existing_target(tr_txt_primary, tr_txt_alt)

    return {
        "stem": clean_stem,
        "en_srt_target": en_srt_existing or en_srt_primary,
        "tr_srt_target": tr_srt_existing or tr_srt_primary,
        "en_txt_target": en_txt_existing or en_txt_primary,
        "tr_txt_target": tr_txt_existing or tr_txt_primary,
        "has_en_srt": en_srt_existing is not None,
        "has_tr_srt": tr_srt_existing is not None,
        "has_en_txt": en_txt_existing is not None,
        "has_tr_txt": tr_txt_existing is not None,
    }


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description=(
            "videolar/*.mp4 dosyaları için build_handbook.py ile %100 uyumlu "
            "İngilizce/Türkçe SRT altyazı ve düz metin transkript (.txt) üretici."
        )
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="İndirme veya dosya yazma yapmadan mevcut ve eksik EN/TR .srt ve .txt durumunu raporlar.",
    )
    parser.add_argument(
        "--limit",
        type=int,
        default=None,
        help="Eksik dosyası bulunan en fazla N videoyu işler (örn. --limit 2).",
    )
    parser.add_argument(
        "--only",
        type=str,
        default=None,
        help="Yalnızca belirtilen stem veya dosya adıyla eşleşen videoyu işler.",
    )
    parser.add_argument(
        "--whisper",
        action="store_true",
        help="YouTube altyazısı olmayan videolar için isteğe bağlı faster-whisper yerel ses tanıma yedeğini etkinleştirir.",
    )
    parser.add_argument(
        "--whisper-model",
        type=str,
        default="small",
        help="--whisper etkinleştirildiğinde kullanılacak faster-whisper model boyutu (varsayılan: small).",
    )
    parser.add_argument(
        "--no-translate",
        action="store_true",
        help="Tek dil altyazı bulunduğunda eksik dile otomatik çeviri adımını devre dışı bırakır.",
    )
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv)

    if args.limit is not None and args.limit < 0:
        print("[HATA] --limit değeri 0 veya pozitif bir tam sayı olmalıdır.", file=sys.stderr)
        return 2

    ytdlp_cmd = resolve_ytdlp_cmd()
    deep_tr_ok = has_deep_translator()
    whisper_ok = has_faster_whisper()
    tracker_index = load_video_id_map(TRACKER_FILE)

    print("=== SRT ve Transkript Üretici (srt_olustur.py) ===")
    print(f"Mod               : {'DRY-RUN (salt okunur tarama)' if args.dry_run else 'ÜRETİM'}")
    print(f"Videolar dizini   : {VIDEOS_DIR}")
    print(f"SRT dizini        : {SRT_DIR}")
    print(f"Transkript dizini : {TRANSCRIPTS_DIR}")
    print(
        f"Takip dosyası     : {TRACKER_FILE.name} "
        f"({'mevcut, ' + str(len(tracker_index['records'])) + ' kayıt' if TRACKER_FILE.is_file() else 'henüz yok'})"
    )
    print(
        f"Araç durumu       : yt-dlp={'VAR' if ytdlp_cmd else 'YOK'} | "
        f"deep-translator={'VAR' if deep_tr_ok else 'YOK (urllib yedeği hazır)'} | "
        f"faster-whisper={'VAR' if whisper_ok else 'YOK'}"
    )

    mp4_files: list[Path] = []
    if VIDEOS_DIR.is_dir():
        mp4_files = sorted(
            p for p in VIDEOS_DIR.iterdir()
            if p.is_file() and p.suffix.lower() == ".mp4"
        )

    if args.only:
        mp4_files = [p for p in mp4_files if matches_only_filter(p, args.only)]
        if not mp4_files:
            print(f"[UYARI] '--only {args.only}' ile eşleşen .mp4 dosyası bulunamadı.")

    if not mp4_files:
        print("\n[BİLGİ] videolar/ klasöründe işlenecek yerel .mp4 dosyası bulunamadı (0 dosya).")
        if DRY_RUN_VIDEO_REPORT.is_file():
            try:
                dry_info = json.loads(read_text_auto(DRY_RUN_VIDEO_REPORT))
                planned = dry_info.get("summary", {}).get("total_unique_videos")
                if planned is not None:
                    print(
                        f"[BİLGİ] Not: {DRY_RUN_VIDEO_REPORT.name} içinde planlanan {planned} YouTube videosu kayıtlı; "
                        "videolar indirildikten/kopyalandıktan sonra srt_olustur.py çalıştırılabilir."
                    )
            except Exception:
                pass

    if not args.dry_run and mp4_files:
        SRT_DIR.mkdir(parents=True, exist_ok=True)
        TRANSCRIPTS_DIR.mkdir(parents=True, exist_ok=True)

    video_reports: list[dict[str, Any]] = []
    no_youtube_subs_videos: list[str] = []
    processed_work_count = 0

    counts = {
        "total_mp4": len(mp4_files),
        "already_complete": 0,
        "needs_work": 0,
        "processed": 0,
        "deferred_by_limit": 0,
        "existing_en_srt": 0,
        "existing_tr_srt": 0,
        "existing_en_txt": 0,
        "existing_tr_txt": 0,
        "missing_en_srt": 0,
        "missing_tr_srt": 0,
        "missing_en_txt": 0,
        "missing_tr_txt": 0,
        "created_en_srt": 0,
        "created_tr_srt": 0,
        "created_en_txt": 0,
        "created_tr_txt": 0,
        "imported_from_yedek": 0,
        "no_youtube_subs": 0,
        "unmapped_video_id": 0,
        "translation_errors": 0,
    }

    for mp4_path in mp4_files:
        tinfo = inspect_video_targets(mp4_path)
        stem = tinfo["stem"]
        video_id, video_url, id_source = resolve_youtube_info(mp4_path, tracker_index)

        has_en_srt = tinfo["has_en_srt"]
        has_tr_srt = tinfo["has_tr_srt"]
        has_en_txt = tinfo["has_en_txt"]
        has_tr_txt = tinfo["has_tr_txt"]

        counts["existing_en_srt"] += int(has_en_srt)
        counts["existing_tr_srt"] += int(has_tr_srt)
        counts["existing_en_txt"] += int(has_en_txt)
        counts["existing_tr_txt"] += int(has_tr_txt)
        counts["missing_en_srt"] += int(not has_en_srt)
        counts["missing_tr_srt"] += int(not has_tr_srt)
        counts["missing_en_txt"] += int(not has_en_txt)
        counts["missing_tr_txt"] += int(not has_tr_txt)
        if not video_id:
            counts["unmapped_video_id"] += 1

        all_four_present = has_en_srt and has_tr_srt and has_en_txt and has_tr_txt
        if all_four_present:
            counts["already_complete"] += 1
        else:
            counts["needs_work"] += 1

        yedek_candidates = scan_yedek_imports_for_video(mp4_path) if not all_four_present else {}
        missing_flags = {
            "en_srt": not has_en_srt,
            "tr_srt": not has_tr_srt,
            "en_txt": not has_en_txt,
            "tr_txt": not has_tr_txt,
        }
        yedek_importable = {
            slot: {
                "source": info["source_rel"],
                "format": info["format"],
                "cue_count": info["cue_count"],
            }
            for slot, info in sorted(yedek_candidates.items())
            if missing_flags.get(slot, False)
        }

        entry: dict[str, Any] = {
            "filename": mp4_path.name,
            "stem": stem,
            "video_id": video_id,
            "youtube_url": video_url,
            "id_match_source": id_source,
            "initial_state": {
                "en_srt": has_en_srt,
                "tr_srt": has_tr_srt,
                "en_txt": has_en_txt,
                "tr_txt": has_tr_txt,
            },
            "yedek_importable": yedek_importable,
            "paths": {
                "en_srt": str(tinfo["en_srt_target"].relative_to(ROOT).as_posix()),
                "tr_srt": str(tinfo["tr_srt_target"].relative_to(ROOT).as_posix()),
                "en_txt": str(tinfo["en_txt_target"].relative_to(ROOT).as_posix()),
                "tr_txt": str(tinfo["tr_txt_target"].relative_to(ROOT).as_posix()),
            },
            "actions": [],
            "no_youtube_subs": False,
            "status": "mevcut_tam" if all_four_present else "eksik_var",
            "warnings": [],
        }

        # Dry-run modunda yalnızca mevcut/eksik durumunu ve video yedek/ aktarım adaylarını yazdır
        if args.dry_run:
            st_parts = [
                f"EN.srt={'VAR' if has_en_srt else 'EKSİK'}",
                f"TR.srt={'VAR' if has_tr_srt else 'EKSİK'}",
                f"EN.txt={'VAR' if has_en_txt else 'EKSİK'}",
                f"TR.txt={'VAR' if has_tr_txt else 'EKSİK'}",
            ]
            id_label = f"ID={video_id}" if video_id else "ID=YOK"
            print(f"\n- {mp4_path.name} [{id_label}] -> {' | '.join(st_parts)}")
            if yedek_importable:
                for slot, yinfo in yedek_importable.items():
                    extra = f", {yinfo['cue_count']} blok" if yinfo["cue_count"] else ""
                    print(f"    [YEDEKTEN AKTARILABİLİR] {slot} <- {yinfo['source']} ({yinfo['format']}{extra})")
            video_reports.append(entry)
            continue

        # Sıkı idempotency: 4 dosyanın tamamı mevcut ve doluysa hiçbir işlem yapma
        if all_four_present:
            print(f"\n[ATLA - MEVCUT] {mp4_path.name} (EN/TR .srt ve .txt tam)")
            entry["actions"].append("skip_all_present")
            entry["final_state"] = dict(entry["initial_state"])
            video_reports.append(entry)
            continue

        # --limit N kontrolü (yalnızca eksik işi olan videoları sayar)
        if args.limit is not None and processed_work_count >= args.limit:
            counts["deferred_by_limit"] += 1
            entry["status"] = "limit_nedeniyle_ertelendi"
            video_reports.append(entry)
            continue

        processed_work_count += 1
        counts["processed"] += 1
        print(f"\n[{processed_work_count}] İşleniyor: {mp4_path.name} ({'ID=' + video_id if video_id else 'YouTube ID eşleşmedi'})")

        en_srt_path: Path = tinfo["en_srt_target"]
        tr_srt_path: Path = tinfo["tr_srt_target"]
        en_txt_path: Path = tinfo["en_txt_target"]
        tr_txt_path: Path = tinfo["tr_txt_target"]

        # 0) Önce video yedek/ içindeki kullanıcı onaylı mevcut altyazı/transkriptleri salt okunur aktar
        if yedek_candidates:
            slot_targets: list[tuple[str, bool, Path, str]] = [
                ("en_srt", has_en_srt, en_srt_path, "created_en_srt"),
                ("tr_srt", has_tr_srt, tr_srt_path, "created_tr_srt"),
                ("en_txt", has_en_txt, en_txt_path, "created_en_txt"),
                ("tr_txt", has_tr_txt, tr_txt_path, "created_tr_txt"),
            ]
            for slot, already_has, target_path, counter_key in slot_targets:
                if already_has or slot not in yedek_candidates:
                    continue
                yitem = yedek_candidates[slot]
                if safe_write_new_file(target_path, yitem["content"]):
                    if slot == "en_srt":
                        has_en_srt = True
                    elif slot == "tr_srt":
                        has_tr_srt = True
                    elif slot == "en_txt":
                        has_en_txt = True
                    elif slot == "tr_txt":
                        has_tr_txt = True
                    counts[counter_key] += 1
                    counts["imported_from_yedek"] += 1
                    entry["actions"].append(f"{slot}:yedek_import")
                    extra = f", {yitem['cue_count']} blok" if yitem["cue_count"] else ""
                    print(
                        f"  [OK - YEDEK] Aktarıldı: {target_path.name} "
                        f"<- {yitem['source_rel']} ({yitem['format']}{extra})"
                    )

        # 1) Eksik SRT dili varsa ve YouTube URL biliniyorsa yt-dlp ile indir
        if (not has_en_srt or not has_tr_srt) and video_url:
            need_langs = "/".join(
                lang_code for lang_code, missing in (("EN", not has_en_srt), ("TR", not has_tr_srt)) if missing
            )
            print(f"  -> YouTube altyazısı aranıyor ({need_langs}): {video_url}")
            yt_res = fetch_youtube_subtitles(
                video_url=video_url,
                need_en=not has_en_srt,
                need_tr=not has_tr_srt,
            )

            if yt_res.get("error"):
                entry["warnings"].append(str(yt_res["error"]))
                print(f"  [UYARI] {yt_res['error']}")
            if yt_res.get("rate_limited"):
                entry["warnings"].append("YouTube altyazı isteğinde HTTP 429 hız sınırı algılandı.")

            if not has_en_srt and "en" in yt_res["cues"]:
                srt_text = render_srt(yt_res["cues"]["en"])
                if safe_write_new_file(en_srt_path, srt_text):
                    has_en_srt = True
                    counts["created_en_srt"] += 1
                    kind = yt_res["track_kind"].get("en", "youtube")
                    entry["actions"].append(f"en_srt:{kind}")
                    print(f"  [OK] Yazıldı: {en_srt_path.name} ({len(yt_res['cues']['en'])} blok, {kind})")

            if not has_tr_srt and "tr" in yt_res["cues"]:
                srt_text = render_srt(yt_res["cues"]["tr"])
                if safe_write_new_file(tr_srt_path, srt_text):
                    has_tr_srt = True
                    counts["created_tr_srt"] += 1
                    kind = yt_res["track_kind"].get("tr", "youtube")
                    entry["actions"].append(f"tr_srt:{kind}")
                    print(f"  [OK] Yazıldı: {tr_srt_path.name} ({len(yt_res['cues']['tr'])} blok, {kind})")

            # Videoda önceden hiç SRT yoktuysa ve YouTube hiçbir altyazı döndürmediyse
            if not has_en_srt and not has_tr_srt and yt_res.get("no_youtube_subs"):
                entry["no_youtube_subs"] = True
                counts["no_youtube_subs"] += 1
                no_youtube_subs_videos.append(mp4_path.name)
                print("  [UYARI] Bu videoda YouTube EN/TR altyazısı bulunmuyor (no_youtube_subs).")

        elif (not has_en_srt and not has_tr_srt) and not video_url:
            msg = "videolar/.indirilenler.json içinde YouTube Video ID bulunamadı."
            entry["warnings"].append(msg)
            print(f"  [UYARI] {msg}")

        # 2) Hiç SRT yoksa ve --whisper etkinleştirildiyse faster-whisper yedeği
        if not has_en_srt and not has_tr_srt and args.whisper:
            w_lang, w_cues, w_err = transcribe_with_faster_whisper(mp4_path, model_size=args.whisper_model)
            if w_err:
                entry["warnings"].append(w_err)
                print(f"  [UYARI] {w_err}")
            elif w_lang and w_cues:
                srt_text = render_srt(w_cues)
                if w_lang == "tr":
                    if safe_write_new_file(tr_srt_path, srt_text):
                        has_tr_srt = True
                        counts["created_tr_srt"] += 1
                        entry["actions"].append("tr_srt:faster_whisper")
                        print(f"  [OK] Whisper ile yazıldı: {tr_srt_path.name} ({len(w_cues)} blok)")
                else:
                    if safe_write_new_file(en_srt_path, srt_text):
                        has_en_srt = True
                        counts["created_en_srt"] += 1
                        entry["actions"].append("en_srt:faster_whisper")
                        print(f"  [OK] Whisper ile yazıldı: {en_srt_path.name} ({len(w_cues)} blok)")

        # 3) Tek dil SRT mevcutsa ve diğer dil eksikse zaman damgalarını koruyarak çevir
        if not args.no_translate and (has_en_srt != has_tr_srt):
            if has_en_srt and not has_tr_srt:
                src_path, dst_path, src_lang, dst_lang = en_srt_path, tr_srt_path, "en", "tr"
            else:
                src_path, dst_path, src_lang, dst_lang = tr_srt_path, en_srt_path, "tr", "en"

            print(f"  -> Eksik {dst_lang.upper()} SRT için zaman damgalı çeviri yapılıyor ({src_lang} -> {dst_lang})...")
            src_cues = parse_srt_exact(read_text_auto(src_path))
            if not src_cues:
                src_cues = convert_raw_subtitle_to_cues(read_text_auto(src_path))

            tr_cues, backend_used, tr_err = translate_srt_cues(src_cues, src_lang, dst_lang)
            if tr_err or not tr_cues:
                counts["translation_errors"] += 1
                err_msg = tr_err or "Çeviri boş sonuç döndürdü."
                entry["warnings"].append(err_msg)
                print(f"  [UYARI] {err_msg}")
            else:
                translated_srt = render_srt(tr_cues, preserve_exact_timing=True)
                if safe_write_new_file(dst_path, translated_srt):
                    if dst_lang == "tr":
                        has_tr_srt = True
                        counts["created_tr_srt"] += 1
                    else:
                        has_en_srt = True
                        counts["created_en_srt"] += 1
                    entry["actions"].append(f"{dst_lang}_srt:translated_{backend_used}")
                    print(f"  [OK] Çevrildi ve yazıldı: {dst_path.name} ({len(tr_cues)} blok, {backend_used})")

        # 4) İlgili .srt mevcut olup .txt eksikse her zaman temiz zaman damgasız transkript üret
        if has_en_srt and not has_en_txt:
            en_plain = srt_file_to_clean_transcript(en_srt_path)
            if safe_write_new_file(en_txt_path, en_plain):
                has_en_txt = True
                counts["created_en_txt"] += 1
                entry["actions"].append("en_txt:generated_from_srt")
                print(f"  [OK] Transkript yazıldı: {en_txt_path.name}")

        if has_tr_srt and not has_tr_txt:
            tr_plain = srt_file_to_clean_transcript(tr_srt_path)
            if safe_write_new_file(tr_txt_path, tr_plain):
                has_tr_txt = True
                counts["created_tr_txt"] += 1
                entry["actions"].append("tr_txt:generated_from_srt")
                print(f"  [OK] Transkript yazıldı: {tr_txt_path.name}")

        # Son durum sınıflandırması
        entry["final_state"] = {
            "en_srt": has_en_srt,
            "tr_srt": has_tr_srt,
            "en_txt": has_en_txt,
            "tr_txt": has_tr_txt,
        }
        if has_en_srt and has_tr_srt and has_en_txt and has_tr_txt:
            entry["status"] = "tamamlandi"
        elif entry["no_youtube_subs"] and not has_en_srt and not has_tr_srt:
            entry["status"] = "no_youtube_subs"
        elif has_en_srt or has_tr_srt:
            entry["status"] = "kismi_tamamlandi"
        else:
            entry["status"] = "altyazi_uretilemedi"

        video_reports.append(entry)

    # Özet çıktısı
    print("\n=== ÖZET RAPOR ===")
    print(f"Taranan MP4 sayısı        : {counts['total_mp4']}")
    print(f"Önceden tam (atlanan)     : {counts['already_complete']}")
    print(f"Eksik dosyası olan        : {counts['needs_work']}")
    print(
        f"Mevcut dosyalar (başta)   : EN.srt={counts['existing_en_srt']}, TR.srt={counts['existing_tr_srt']}, "
        f"EN.txt={counts['existing_en_txt']}, TR.txt={counts['existing_tr_txt']}"
    )
    print(
        f"Eksik dosyalar (başta)    : EN.srt={counts['missing_en_srt']}, TR.srt={counts['missing_tr_srt']}, "
        f"EN.txt={counts['missing_en_txt']}, TR.txt={counts['missing_tr_txt']}"
    )

    if not args.dry_run:
        print(f"Bu çalıştırmada işlenen   : {counts['processed']}")
        if counts["deferred_by_limit"]:
            print(f"--limit ile ertelenen     : {counts['deferred_by_limit']}")
        print(
            f"Yeni oluşturulan dosyalar : EN.srt={counts['created_en_srt']}, TR.srt={counts['created_tr_srt']}, "
            f"EN.txt={counts['created_en_txt']}, TR.txt={counts['created_tr_txt']}"
        )
        print(f"YouTube altyazısız video  : {counts['no_youtube_subs']}")
        if counts["translation_errors"]:
            print(f"Çeviri uyarısı/hatası     : {counts['translation_errors']}")

        VIDEOS_DIR.mkdir(parents=True, exist_ok=True)
        report_payload = {
            "generated_at": utc_now_iso(),
            "mode": "run",
            "options": {
                "limit": args.limit,
                "only": args.only,
                "whisper": args.whisper,
                "whisper_model": args.whisper_model if args.whisper else None,
                "no_translate": args.no_translate,
            },
            "environment": {
                "yt_dlp_available": bool(ytdlp_cmd),
                "deep_translator_available": deep_tr_ok,
                "faster_whisper_available": whisper_ok,
            },
            "summary": counts,
            "no_youtube_subs": no_youtube_subs_videos,
            "videos": video_reports,
        }
        REPORT_FILE.write_text(
            json.dumps(report_payload, ensure_ascii=False, indent=2) + "\n",
            encoding="utf-8",
        )
        print(f"Rapor dosyası yazıldı     : {REPORT_FILE}")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
