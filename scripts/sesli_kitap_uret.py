#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
rehberler/*.docx dosyalarını edge-tts (tr-TR-AhmetNeural) ile
çevrimdışı MP3 sesli kitaba dönüştürür -> sesler/<slug>.mp3

Kullanım:
  python scripts/sesli_kitap_uret.py
  python scripts/sesli_kitap_uret.py --force
"""

from __future__ import annotations

import argparse
import asyncio
import re
import sys
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

ROOT = Path(__file__).resolve().parent.parent
GUIDES_DIR = ROOT / "rehberler"
AUDIO_DIR = ROOT / "sesler"
VOICE = "tr-TR-AhmetNeural"

TR_SLUG_MAP = str.maketrans({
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

CHEM_SPEECH_MAP: list[tuple[str, str]] = [
    ("CO₂", "karbon dioksit"),
    ("H₂O", "su"),
    ("O₂", "oksijen"),
    ("CH₄", "metan"),
    ("K₂CO₃", "potasyum karbonat"),
    ("Na₂CO₃", "sodyum karbonat"),
    ("CaCO₃", "kalsiyum karbonat"),
    ("Ca(OH)₂", "kalsiyum hidroksit"),
    ("CaO", "kalsiyum oksit"),
    ("KNO₃", "potasyum nitrat"),
    ("KOH", "potasyum hidroksit"),
    ("NaOH", "sodyum hidroksit"),
    ("Fe₂O₃", "demir oksit"),
    ("Fe₃O₄", "manyetit demir oksit"),
    ("SiO₂", "silisyum dioksit"),
    ("Al₂O₃", "alüminyum oksit"),
    ("H₃PO₄", "fosforik asit"),
    ("K₂O", "potasyum oksit"),
    ("Na₂O", "sodyum oksit"),
    ("°C", " derece santigrat"),
    ("→", " dönüştürür "),
    ("⇌", " dengededir "),
    ("≈", " yaklaşık "),
    ("≥", " en az "),
    ("≤", " en fazla "),
    ("±", " artı eksi "),
    ("×", " çarpı "),
    ("·", " "),
]


def slug_for_audio(stem: str) -> str:
    """build_handbook.py ile birebir aynı deterministik ses dosyası slug üretici."""
    s = stem.translate(TR_SLUG_MAP).lower()
    s = re.sub(r"[^a-z0-9]+", "-", s).strip("-")
    return re.sub(r"-+", "-", s)[:90].strip("-") or "rehber"


def clean_text_for_tts(text: str) -> str:
    """URL, markdown işaretleri ve kimyasal simgeleri seslendirmeye uygun Türkçeye çevirir."""
    s = text.replace("\u00a0", " ").replace("\u200b", "")
    # Markdown linklerini sadece metnine indirge
    s = re.sub(r"\[([^\]]+)\]\(https?://[^\s)]+\)", r"\1", s)
    # Çıplak URL'leri kaldır
    s = re.sub(r"https?://\S+", "", s)
    s = re.sub(r"www\.\S+", "", s)
    # Markdown vurguları ve başlık işaretleri
    s = re.sub(r"\*\*([^*]+)\*\*", r"\1", s)
    s = re.sub(r"\*([^*]+)\*", r"\1", s)
    s = s.replace("`", "").replace("#", "")
    # Kimyasal formül ve birimler
    for sym, spoken in CHEM_SPEECH_MAP:
        s = s.replace(sym, spoken)
    # Madde işaretleri ve fazla boşluklar
    s = re.sub(r"^[\s•\-*+]+", "", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s


def extract_readable_text(docx_path: Path) -> str:
    """DOCX gövdesinden paragraf ve tabloları okunabilir düz Türkçe metne çevirir."""
    doc = Document(docx_path)
    parts: list[str] = []
    skip_section = False

    for child in doc.element.body:
        tag = child.tag
        if tag == qn("w:p"):
            p = Paragraph(child, doc)
            raw = (p.text or "").strip()
            if not raw:
                continue
            style_name = (p.style.name if p.style else "").strip().lower()
            # Dış bağlantı / video listesi bölümlerini seslendirmede atla
            if style_name.startswith(("heading", "başlık")) and any(
                k in raw.lower()
                for k in ("dış bağlantılar", "ilgili videolar", "kaynak videolar", "kaynak video", "uygulamalı kaynak videolar")
            ):
                skip_section = True
                continue
            if style_name.startswith(("heading", "başlık")):
                skip_section = False
            if skip_section:
                continue

            cleaned = clean_text_for_tts(raw)
            if not cleaned or len(cleaned) < 2:
                continue
            if not cleaned.endswith((".", "!", "?", ":")):
                cleaned += "."
            parts.append(cleaned)

        elif tag == qn("w:tbl") and not skip_section:
            rows: list[list[str]] = []
            for tr in child.findall(qn("w:tr")):
                cells = []
                for tc in tr.findall(qn("w:tc")):
                    c_text = " ".join(
                        "".join(t.text or "" for t in p_el.findall(f".//{qn('w:t')}")).strip()
                        for p_el in tc.findall(qn("w:p"))
                    ).strip()
                    cells.append(clean_text_for_tts(c_text))
                if any(cells):
                    rows.append(cells)
            if not rows:
                continue
            if len(rows) == 1:
                parts.append(" ".join(c for c in rows[0] if c))
            else:
                headers = rows[0]
                for row in rows[1:]:
                    items = []
                    for h, val in zip(headers, row):
                        if h and val:
                            items.append(f"{h}: {val}")
                        elif val:
                            items.append(val)
                    if items:
                        sentence = ", ".join(items)
                        if not sentence.endswith("."):
                            sentence += "."
                        parts.append(sentence)

    return "\n\n".join(parts)


async def synthesize_to_mp3(text: str, out_path: Path, voice: str = VOICE) -> None:
    """Uzun metni edge-tts ile tek MP3 dosyasına sentezler (retry destekli)."""
    import edge_tts

    tmp_path = out_path.with_suffix(".mp3.tmp")
    last_err: Exception | None = None
    for attempt in range(3):
        try:
            comm = edge_tts.Communicate(text, voice)
            await comm.save(str(tmp_path))
            if tmp_path.exists() and tmp_path.stat().st_size > 1024:
                tmp_path.replace(out_path)
                return
            last_err = RuntimeError("Bos veya cok kucuk MP3 uretildi.")
        except Exception as exc:
            last_err = exc
            await asyncio.sleep(2.0 * (attempt + 1))
    if tmp_path.exists():
        tmp_path.unlink(missing_ok=True)
    raise RuntimeError(f"TTS hatasi ({out_path.name}): {last_err}")


async def main_async(force: bool = False, only_slug: str = "") -> int:
    AUDIO_DIR.mkdir(parents=True, exist_ok=True)
    guides = sorted(
        p for p in GUIDES_DIR.glob("*.docx")
        if p.is_file() and not p.name.startswith("~$")
    )
    print(f"Toplam rehber: {len(guides)} | Ses: {VOICE} | Hedef: {AUDIO_DIR}")

    done = skipped = failed = 0
    for idx, fp in enumerate(guides, 1):
        slug = slug_for_audio(fp.stem)
        if only_slug and slug != only_slug:
            continue
        out_mp3 = AUDIO_DIR / f"{slug}.mp3"
        if not force and out_mp3.exists() and out_mp3.stat().st_size > 10240:
            mb = out_mp3.stat().st_size / (1024 * 1024)
            print(f"[{idx:02d}/{len(guides)}] ATLANDI (mevcut, {mb:.2f} MB): {out_mp3.name}", flush=True)
            skipped += 1
            continue

        text = extract_readable_text(fp)
        words = len(text.split())
        print(f"[{idx:02d}/{len(guides)}] Uretiliyor ({words} kelime): {out_mp3.name} ...", flush=True)
        try:
            await synthesize_to_mp3(text, out_mp3, VOICE)
            mb = out_mp3.stat().st_size / (1024 * 1024)
            print(f"  -> OK ({mb:.2f} MB): {out_mp3.name}", flush=True)
            done += 1
        except Exception as exc:
            print(f"  -> HATA: {exc}", flush=True)
            failed += 1

    print(f"\nOzet: uretilen={done}, atlanan={skipped}, hatali={failed}")
    return 0 if failed == 0 else 1


def main() -> int:
    parser = argparse.ArgumentParser(description="DOCX rehberlerini edge-tts ile MP3 sesli kitaba cevirir.")
    parser.add_argument("--force", action="store_true", help="Mevcut MP3 dosyalarinin uzerine yaz")
    parser.add_argument("--only", default="", help="Sadece belirtilen slug icin uret")
    args = parser.parse_args()
    return asyncio.run(main_async(force=args.force, only_slug=args.only.strip()))


if __name__ == "__main__":
    raise SystemExit(main())
