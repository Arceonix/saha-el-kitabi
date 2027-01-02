#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
rehberler/ altındaki "Hayatta Kalma Barınakları" .docx dosyasını
Google Gemini TTS (gemini-3.8-flash-tts, v1beta, voice: Fola) ile
tek bir .wav dosyasına dönüştürür:
  sesler/hayatta_kalma_barinaklari_fola.wav

Gereksinim:
  GEMINI_API_KEY ortam değişkeni tanımlı olmalıdır.
"""

from __future__ import annotations

import base64
import io
import os
import re
import sys
import time
import wave
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph
from google import genai
from google.genai import types

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")
if hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(encoding="utf-8")

ROOT = Path(__file__).resolve().parent.parent
GUIDES_DIR = ROOT / "rehberler"
OUTPUT_PATH = ROOT / "sesler" / "hayatta_kalma_barinaklari_fola.wav"

MODEL_NAME = "gemini-3.8-flash-tts"
API_VERSION = "v1beta"
VOICE_NAME = "Fola"

TARGET_CHUNK_CHARS = 3500
MAX_CHUNK_CHARS = 4000
MAX_RETRIES = 4
RETRY_BASE_DELAY = 3.0


def find_target_docx() -> Path:
    """rehberler/ altında Hayatta Kalma Barınakları .docx dosyasını bulur."""
    exact = GUIDES_DIR / "Hayatta Kalma Barınakları.docx"
    if exact.exists():
        return exact
    matches = [
        p for p in GUIDES_DIR.glob("*.docx")
        if "hayatta" in p.name.lower() and "bar" in p.name.lower()
    ]
    if matches:
        return matches[0]
    raise FileNotFoundError(
        f"'Hayatta Kalma Barınakları' .docx dosyası bulunamadı: {GUIDES_DIR}"
    )


def extract_document_blocks(docx_path: Path) -> list[tuple[bool, str]]:
    """
    DOCX dosyasındaki tüm paragraf ve tabloları gövde sırasıyla okur.
    Her öğe (is_heading, text) çifti olarak döner.
    """
    doc = Document(docx_path)
    blocks: list[tuple[bool, str]] = []

    for child in doc.element.body:
        tag = child.tag
        if tag == qn("w:p"):
            para = Paragraph(child, doc)
            text = re.sub(r"\s+", " ", (para.text or "").replace("\u00a0", " ")).strip()
            if not text:
                continue
            style_name = (para.style.name if para.style else "").strip().lower()
            is_heading = style_name.startswith(("heading", "başlık", "title"))
            blocks.append((is_heading, text))
        elif tag == qn("w:tbl"):
            table = Table(child, doc)
            rows_text: list[str] = []
            for row in table.rows:
                seen_cells: set[int] = set()
                cell_texts: list[str] = []
                for cell in row.cells:
                    tc_id = id(cell._tc)
                    if tc_id in seen_cells:
                        continue
                    seen_cells.add(tc_id)
                    c_text = re.sub(
                        r"\s+", " ", (cell.text or "").replace("\u00a0", " ")
                    ).strip()
                    if c_text:
                        cell_texts.append(c_text)
                if cell_texts:
                    rows_text.append(" | ".join(cell_texts))
            if rows_text:
                blocks.append((False, "\n".join(rows_text)))

    return blocks


def split_long_block(text: str, max_chars: int = MAX_CHUNK_CHARS) -> list[str]:
    """Tek başına max_chars'ı aşan bir bloğu satır veya cümle sınırlarından böler."""
    if len(text) <= max_chars:
        return [text]

    parts: list[str] = []
    units = text.split("\n")
    if len(units) == 1:
        units = re.split(r"(?<=[.!?])\s+", text)

    current = ""
    for unit in units:
        unit = unit.strip()
        if not unit:
            continue
        if len(unit) > max_chars:
            # Son çare: kelime sınırından böl
            if current:
                parts.append(current)
                current = ""
            words = unit.split()
            for word in words:
                candidate = f"{current} {word}".strip() if current else word
                if len(candidate) <= max_chars:
                    current = candidate
                else:
                    if current:
                        parts.append(current)
                    current = word
            continue

        candidate = f"{current}\n{unit}" if current else unit
        if len(candidate) <= max_chars:
            current = candidate
        else:
            if current:
                parts.append(current)
            current = unit

    if current:
        parts.append(current)
    return parts


def build_chunks(
    blocks: list[tuple[bool, str]],
    target_chars: int = TARGET_CHUNK_CHARS,
    max_chars: int = MAX_CHUNK_CHARS,
) -> list[str]:
    """Başlık ve paragraf sınırlarına uyarak ~3.000-4.000 karakterlik parçalar oluşturur."""
    chunks: list[str] = []
    current_parts: list[str] = []
    current_len = 0

    def flush() -> None:
        nonlocal current_parts, current_len
        if current_parts:
            chunks.append("\n\n".join(current_parts))
            current_parts = []
            current_len = 0

    for is_heading, text in blocks:
        sub_blocks = split_long_block(text, max_chars=max_chars)
        for idx, sub in enumerate(sub_blocks):
            sub_len = len(sub)
            sep_len = 2 if current_parts else 0
            # Yeni başlık geldiğinde ve mevcut parça yeterince dolduysa sınır koy
            if is_heading and idx == 0 and current_len >= 2200:
                flush()
                sep_len = 0
            elif current_len > 0 and current_len + sep_len + sub_len > max_chars:
                flush()
                sep_len = 0
            elif current_len >= target_chars and (current_len + sep_len + sub_len > max_chars):
                flush()
                sep_len = 0

            current_parts.append(sub)
            current_len += sep_len + sub_len

    flush()
    return chunks


def extract_pcm_from_response(
    response: types.GenerateContentResponse,
) -> tuple[bytes, int, int, int]:
    """
    GenerateContentResponse içinden ses verisini çıkarır.
    Dönüş: (pcm_bytes, nchannels, sampwidth, framerate)
    """
    audio_bytes: bytes | None = None
    mime_type = ""

    if response.candidates:
        for cand in response.candidates:
            if not cand.content or not cand.content.parts:
                continue
            for part in cand.content.parts:
                inline = getattr(part, "inline_data", None)
                if inline and inline.data:
                    raw = inline.data
                    if isinstance(raw, str):
                        audio_bytes = base64.b64decode(raw)
                    else:
                        audio_bytes = bytes(raw)
                    mime_type = getattr(inline, "mime_type", "") or ""
                    break
            if audio_bytes is not None:
                break

    if not audio_bytes:
        raise RuntimeError("API yanıtında ses verisi (inline_data) bulunamadı.")

    # Eğer yanıt doğrudan WAV kapsayıcısıysa header'dan parametreleri oku
    if audio_bytes[:4] == b"RIFF" and audio_bytes[8:12] == b"WAVE":
        with wave.open(io.BytesIO(audio_bytes), "rb") as wf:
            return (
                wf.readframes(wf.getnframes()),
                wf.getnchannels(),
                wf.getsampwidth(),
                wf.getframerate(),
            )

    # Ham PCM (ör. audio/L16;codec=pcm;rate=24000)
    rate_match = re.search(r"rate=(\d+)", mime_type)
    framerate = int(rate_match.group(1)) if rate_match else 24000
    nchannels = 1
    sampwidth = 2  # 16-bit signed LE PCM
    return audio_bytes, nchannels, sampwidth, framerate


def synthesize_chunk(
    client: genai.Client,
    text: str,
    chunk_idx: int,
    total_chunks: int,
) -> tuple[bytes, int, int, int, dict[str, int]]:
    """Tek bir metin parçasını Gemini TTS ile seslendirir (yeniden denemeli)."""
    config = types.GenerateContentConfig(
        response_modalities=["AUDIO"],
        speech_config=types.SpeechConfig(
            voice_config=types.VoiceConfig(
                prebuilt_voice_config=types.PrebuiltVoiceConfig(
                    voice_name=VOICE_NAME
                )
            )
        ),
    )

    last_err: Exception | None = None
    for attempt in range(1, MAX_RETRIES + 1):
        try:
            response = client.models.generate_content(
                model=MODEL_NAME,
                contents=text,
                config=config,
            )
            pcm, nchannels, sampwidth, framerate = extract_pcm_from_response(response)
            usage = {
                "input_tokens": 0,
                "output_tokens": 0,
                "total_tokens": 0,
                "has_usage": 0,
            }
            um = getattr(response, "usage_metadata", None)
            if um is not None:
                usage["has_usage"] = 1
                usage["input_tokens"] = int(getattr(um, "prompt_token_count", 0) or 0)
                usage["output_tokens"] = int(getattr(um, "candidates_token_count", 0) or 0)
                usage["total_tokens"] = int(getattr(um, "total_token_count", 0) or 0)
            return pcm, nchannels, sampwidth, framerate, usage
        except Exception as exc:
            last_err = exc
            if attempt < MAX_RETRIES:
                wait = RETRY_BASE_DELAY * (2 ** (attempt - 1))
                print(
                    f"  [Uyarı] Parça {chunk_idx}/{total_chunks} deneme {attempt} "
                    f"başarısız: {exc}. {wait:.1f} sn sonra yeniden deneniyor...",
                    flush=True,
                )
                time.sleep(wait)
            else:
                break

    raise RuntimeError(
        f"Parça {chunk_idx}/{total_chunks} {MAX_RETRIES} denemede de başarısız oldu: {last_err}"
    )


def format_duration(seconds: float) -> str:
    total_sec = int(round(seconds))
    mins, secs = divmod(total_sec, 60)
    return f"{mins:02d}:{secs:02d}"


def main() -> int:
    api_key = os.environ.get("GEMINI_API_KEY", "").strip()
    if not api_key:
        print(
            "HATA: GEMINI_API_KEY ortam değişkeni tanımlı değil.",
            file=sys.stderr,
        )
        return 1

    docx_path = find_target_docx()
    print(f"Girdi dosyası : {docx_path}")
    print(f"Model / Sürüm : {MODEL_NAME} ({API_VERSION})")
    print(f"Ses           : {VOICE_NAME}")

    blocks = extract_document_blocks(docx_path)
    chunks = build_chunks(blocks)
    total_chars = sum(len(c) for c in chunks)

    print(f"Toplam blok   : {len(blocks)}")
    print(f"Toplam parça  : {len(chunks)} (toplam {total_chars} karakter)")
    print("-" * 60)

    client = genai.Client(
        api_key=api_key,
        http_options=types.HttpOptions(api_version=API_VERSION),
    )

    OUTPUT_PATH.parent.mkdir(parents=True, exist_ok=True)

    audio_params: tuple[int, int, int] | None = None
    total_frames = 0
    total_input_tokens = 0
    total_output_tokens = 0
    total_tokens = 0
    any_usage = False
    api_requests = 0

    with wave.open(str(OUTPUT_PATH), "wb") as wf:
        for i, chunk in enumerate(chunks, start=1):
            t0 = time.monotonic()
            print(
                f"[{i}/{len(chunks)}] Seslendiriliyor ({len(chunk)} karakter)...",
                end=" ",
                flush=True,
            )
            pcm, nchannels, sampwidth, framerate, usage = synthesize_chunk(
                client, chunk, i, len(chunks)
            )
            api_requests += 1

            if audio_params is None:
                audio_params = (nchannels, sampwidth, framerate)
                wf.setnchannels(nchannels)
                wf.setsampwidth(sampwidth)
                wf.setframerate(framerate)
            elif (nchannels, sampwidth, framerate) != audio_params:
                raise RuntimeError(
                    f"Parça {i} ses formatı uyumsuz: {(nchannels, sampwidth, framerate)} "
                    f"!= {audio_params}"
                )

            wf.writeframes(pcm)
            frame_size = nchannels * sampwidth
            frames_written = len(pcm) // frame_size
            total_frames += frames_written
            chunk_dur = frames_written / framerate

            if usage["has_usage"]:
                any_usage = True
                total_input_tokens += usage["input_tokens"]
                total_output_tokens += usage["output_tokens"]
                total_tokens += usage["total_tokens"]

            elapsed = time.monotonic() - t0
            print(f"Tamam ({format_duration(chunk_dur)} ses, {elapsed:.1f} sn)", flush=True)

    duration_sec = (total_frames / audio_params[2]) if audio_params else 0.0
    file_size_mb = OUTPUT_PATH.stat().st_size / (1024 * 1024)

    print("-" * 60)
    print(f"Çıktı dosyası          : {OUTPUT_PATH}")
    print(f"Toplam karakter sayısı : {total_chars}")
    print(f"Toplam ses süresi      : {format_duration(duration_sec)} ({duration_sec:.2f} sn)")
    print(f"Çıktı dosya boyutu     : {file_size_mb:.2f} MB")
    print(f"Toplam API istek sayısı: {api_requests}")
    if any_usage:
        print(f"Input token tüketimi   : {total_input_tokens}")
        print(f"Output token tüketimi  : {total_output_tokens}")
        print(f"Toplam token tüketimi  : {total_tokens}")
    else:
        print("Token tüketimi         : API yanıtında usage_metadata dönmedi.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
