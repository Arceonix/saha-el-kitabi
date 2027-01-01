#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Tüm rehberler/*.docx dosyalarındaki Wikipedia (wikipedia.org/wiki/...) bağlantılarını
tekilleştirip MediaWiki REST API üzerinden giriş özetlerini çeker ve
veri/wiki_ozetler.json dosyasına önbellekli olarak kaydeder.

Kullanım:
    python scripts/wiki_ozet_cek.py
    python scripts/wiki_ozet_cek.py --force
"""

from __future__ import annotations

import argparse
import json
import re
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Any

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

ROOT = Path(__file__).resolve().parent.parent
GUIDES_DIR = ROOT / "rehberler"
DATA_DIR = ROOT / "veri"
OUT_FILE = DATA_DIR / "wiki_ozetler.json"

USER_AGENT = "SahaElKitabi/1.0 (https://github.com/Arceonix/saha-el-kitabi; offline field handbook)"
WIKI_URL_RE = re.compile(
    r"https?://([a-z]{2,3})(?:\.m)?\.wikipedia\.org/wiki/([^\s<>\"'\]]+)",
    re.IGNORECASE,
)
IGNORED_NAMESPACES = ("file:", "help:", "special:", "wikipedia:", "template:", "category:", "dosya:", "yardım:", "özel:", "vikipedi:", "kategori:", "şablon:")


def normalize_wiki_title(raw_title: str) -> str:
    """URL'den gelen madde başlığını decode edip temizler (#anchor atılır)."""
    title = raw_title.split("#", 1)[0].split("?", 1)[0]
    title = urllib.parse.unquote(title)
    title = title.replace("_", " ").strip()
    # Dengesiz sondaki noktalama işaretini temizle, ancak dengeli parantezi koru
    while title and title[-1] in ".,;:":
        title = title[:-1].strip()
    if title.endswith(")") and title.count("(") < title.count(")"):
        title = title[:-1].strip()
    return title


def is_ignored_namespace(title: str) -> bool:
    return title.lower().startswith(IGNORED_NAMESPACES)


def make_wiki_key(lang: str, title: str) -> str:
    """Eşleştirme ve tekilleştirme için kanonik anahtar üretir."""
    lang_clean = lang.lower().strip()
    title_clean = re.sub(r"\s+", " ", title).strip()
    return f"{lang_clean}:{title_clean}"


def extract_wiki_links_from_docx(docx_path: Path) -> list[tuple[str, str, str]]:
    """
    Bir .docx dosyasından (lang, title, original_url) listesi döndürür.
    Hem köprü ilişkilerini (document.xml.rels) hem metin içi ham URL'leri tarar.
    """
    found: list[tuple[str, str, str]] = []
    with zipfile.ZipFile(docx_path, "r") as zf:
        # 1. Hyperlink relationships
        rels_name = "word/_rels/document.xml.rels"
        if rels_name in zf.namelist():
            try:
                rels_root = ET.fromstring(zf.read(rels_name))
                for rel in rels_root:
                    target = rel.attrib.get("Target", "")
                    if "wikipedia.org/wiki/" in target.lower():
                        m = WIKI_URL_RE.search(target)
                        if m:
                            lang = m.group(1).lower()
                            title = normalize_wiki_title(m.group(2))
                            if title and not is_ignored_namespace(title):
                                found.append((lang, title, target))
            except ET.ParseError:
                pass

        # 2. Plain text URLs inside document.xml (in case any link isn't wrapped in hyperlink rel)
        doc_name = "word/document.xml"
        if doc_name in zf.namelist():
            raw_xml = zf.read(doc_name).decode("utf-8", errors="ignore")
            for m in WIKI_URL_RE.finditer(raw_xml):
                lang = m.group(1).lower()
                title = normalize_wiki_title(m.group(2))
                if title and not is_ignored_namespace(title):
                    found.append((lang, title, m.group(0)))

    return found


def collect_unique_wiki_pages() -> dict[str, dict[str, str]]:
    """Tüm rehberler/*.docx dosyalarındaki tekil Wikipedia maddelerini toplar."""
    pages: dict[str, dict[str, str]] = {}
    if not GUIDES_DIR.exists():
        print(f"[HATA] Rehber klasörü bulunamadı: {GUIDES_DIR}", file=sys.stderr)
        return pages

    docx_files = sorted(
        f for f in GUIDES_DIR.iterdir()
        if f.is_file() and f.suffix.lower() == ".docx" and not f.name.startswith("~$")
    )
    for fp in docx_files:
        for lang, title, url in extract_wiki_links_from_docx(fp):
            key = make_wiki_key(lang, title)
            if key not in pages:
                pages[key] = {
                    "lang": lang,
                    "title": title,
                    "source_url": url,
                }
    return pages


def fetch_summary(lang: str, title: str, timeout: int = 15) -> dict[str, Any]:
    """MediaWiki REST API üzerinden sayfa özetini çeker."""
    api_title = urllib.parse.quote(title.replace(" ", "_"), safe="")
    api_url = f"https://{lang}.wikipedia.org/api/rest_v1/page/summary/{api_title}"
    req = urllib.request.Request(
        api_url,
        headers={
            "User-Agent": USER_AGENT,
            "Accept": "application/json",
        },
    )
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        payload = json.loads(resp.read().decode("utf-8"))

    extract = (payload.get("extract") or "").strip()
    if not extract:
        raise ValueError("Boş özet (extract)")

    thumb = payload.get("thumbnail") or {}
    thumb_url = thumb.get("source") if isinstance(thumb, dict) else None
    content_urls = payload.get("content_urls") or {}
    desktop_url = (
        content_urls.get("desktop", {}).get("page")
        if isinstance(content_urls, dict)
        else None
    )
    canonical_url = desktop_url or f"https://{lang}.wikipedia.org/wiki/{api_title}"

    entry: dict[str, Any] = {
        "lang": lang,
        "title": (payload.get("title") or title).strip(),
        "extract": extract,
        "url": canonical_url,
    }
    if thumb_url:
        entry["thumbnail"] = thumb_url
    return entry


def main() -> int:
    parser = argparse.ArgumentParser(description="Rehberlerdeki Wikipedia linkleri için çevrimdışı özet çeker.")
    parser.add_argument("--force", action="store_true", help="Önbellekteki mevcut maddeleri de yeniden çek")
    parser.add_argument("--delay", type=float, default=0.25, help="İstekler arası bekleme süresi (saniye)")
    args = parser.parse_args()

    DATA_DIR.mkdir(parents=True, exist_ok=True)

    existing: dict[str, Any] = {}
    if OUT_FILE.exists():
        try:
            loaded = json.loads(OUT_FILE.read_text(encoding="utf-8"))
            if isinstance(loaded, dict):
                existing = loaded
        except json.JSONDecodeError:
            print("[UYARI] Mevcut wiki_ozetler.json okunamadı, sıfırdan oluşturulacak.")

    pages = collect_unique_wiki_pages()
    print(f"Bulunan tekil Wikipedia maddesi: {len(pages)}")

    fetched_count = 0
    cached_count = 0
    failed: list[tuple[str, str]] = []

    result = dict(existing)

    for idx, (key, info) in enumerate(sorted(pages.items()), start=1):
        if not args.force and key in existing and existing[key].get("extract"):
            cached_count += 1
            continue

        lang = info["lang"]
        title = info["title"]
        try:
            entry = fetch_summary(lang, title)
            result[key] = entry
            fetched_count += 1
            print(f"  [{idx}/{len(pages)}] OK: {key} -> {entry['title']}")
        except urllib.error.HTTPError as e:
            failed.append((key, f"HTTP {e.code} {e.reason}"))
            print(f"  [{idx}/{len(pages)}] HATA: {key} -> HTTP {e.code} {e.reason}")
        except Exception as e:
            failed.append((key, str(e)))
            print(f"  [{idx}/{len(pages)}] HATA: {key} -> {e}")

        if args.delay > 0:
            time.sleep(args.delay)

    OUT_FILE.write_text(json.dumps(result, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")

    print("\n--- Özet Rapor ---")
    print(f"Toplam yakalanan tekil madde : {len(pages)}")
    print(f"Yeni çekilen özet            : {fetched_count}")
    print(f"Önbellekten korunan          : {cached_count}")
    print(f"Toplam kayıtlı (JSON)        : {len(result)}")
    print(f"Başarısız / bulunamayan      : {len(failed)}")
    if failed:
        print("Hata veren maddeler:")
        for k, reason in failed:
            print(f"  - {k}: {reason}")
    print(f"Çıktı: {OUT_FILE}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
