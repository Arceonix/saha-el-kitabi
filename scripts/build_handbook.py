#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Saha El Kitabı derleyicisi.
Bu klasördeki tüm .docx dosyalarını (gömülü görseller ve tablolar dahil),
videolar/ klasöründeki yerel video bağlantılarını, SRT altyazılarını ve
gömülü video transkriptlerini tek dosyalık (single-file) çevrimdışı bir
HTML dosyasına (saha_el_kitabi.html) dönüştürür.

Hiçbir harici Python kütüphanesi gerektirmez (yalnızca standart kütüphane).
Kullanım:
    python build_handbook.py
"""

from __future__ import annotations

import base64
import html
import json
import mimetypes
import os
import re
import struct
import sys
import urllib.parse
import zipfile
import xml.etree.ElementTree as ET
from datetime import datetime
from pathlib import Path
from typing import Any

# Windows konsollarında Türkçe karakter sorunu yaşanmaması için

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

ROOT = Path(__file__).resolve().parent.parent
GUIDES_DIR = ROOT / "rehberler"
DATA_DIR = ROOT / "veri"
VIDEOS_DIR = ROOT / "videolar"
AUDIO_DIR = ROOT / "sesler"
CARDS_FILE = DATA_DIR / "ozet_kartlar.json"
WIKI_PREVIEWS_FILE = DATA_DIR / "wiki_ozetler.json"

_AUDIO_TR_MAP = str.maketrans({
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


def slug_for_audio(stem: str) -> str:
    s = stem.translate(_AUDIO_TR_MAP).lower()
    s = re.sub(r"[^a-z0-9]+", "-", s).strip("-")
    return re.sub(r"-+", "-", s)[:90].strip("-") or "rehber"
TRANSCRIPTS_DIR = VIDEOS_DIR / "video transkriptleri"
SRT_DIR = VIDEOS_DIR / "video srt dosyaları"
OUTPUT_HTML = ROOT / "saha_el_kitabi.html"
OUTPUT_INDEX = ROOT / "index.html"

# XML ad alanları
NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    "pic": "http://schemas.openxmlformats.org/drawingml/2006/picture",
    "v": "urn:schemas-microsoft-com:vml",
}

CATEGORIES = [
    {
        "id": "ates-barinak",
        "name": "Ateş & Barınak",
        "icon": "🔥",
        "desc": "Isı yönetimi, ateş geometrisi ve hayatta kalma barınakları",
    },
    {
        "id": "su-hijyen",
        "name": "Su & Hijyen",
        "icon": "💧",
        "desc": "Su filtreleme, odun külünden küllü su ve sabun üretimi",
    },
    {
        "id": "yapistirici-kimya",
        "name": "Yapıştırıcı & Kimya",
        "icon": "⚗️",
        "desc": "Çam reçinesi, huş katranı ve hayvansal tutkal üretimi",
    },
    {
        "id": "deri-ip",
        "name": "Deri & İp",
        "icon": "🪢",
        "desc": "Bitkisel lif/ip yapımı, doğal tanen ve deri tabaklama",
    },
    {
        "id": "seramik-cam",
        "name": "Seramik & Cam",
        "icon": "🏺",
        "desc": "Kil arıtma, ateş kili, kireç, çimento/beton ve kül sırrı",
    },
    {
        "id": "metal-alet",
        "name": "Metal & Alet",
        "icon": "⚒️",
        "desc": "İzabe ocağı, körük/tüyer ve bıçak ağız geometrileri",
    },
    {
        "id": "genel-yeni",
        "name": "Genel / Yeni",
        "icon": "📄",
        "desc": "Yeni eklenen ve henüz özel kategoriye atanmamış rehberler",
    },
]

# Bilinen dosyalar için kesin kategori, etiket ve video eşleştirmeleri
DOC_META: dict[str, dict[str, Any]] = {
    "Hayatta kalma barınakları.docx": {
        "title": "Hayatta Kalma Barınakları",
        "category": "ates-barinak",
        "tags": ["barınak", "ısı yalıtımı", "kış", "quinzee", "debris hut", "super shelter"],
        "videos": [
            "Every Survival Shelter Explained.mp4",
            "How To Build A Quinzee or Snow Cave - All You Need To Know!.mp4",
            "How to Build a Debris Hut _ The Survival Summit.mp4",
            "Mors Kochanski Super Shelter Build - Winter SURVIVAL Overnight Camping Challenge (NO SLEEPING BAG).mp4",
            "Storm Camping Shelters.mp4",
        ],
    },
    "Kamp Termodinamiği ve Ateş Geometrisi.docx": {
        "title": "Kamp Termodinamiği ve Ateş Geometrisi",
        "category": "ates-barinak",
        "tags": ["ateş", "termodinamik", "ısı", "yansıtıcı", "yakıt"],
        "videos": [
            "Mors Kochanski Super Shelter Build - Winter SURVIVAL Overnight Camping Challenge (NO SLEEPING BAG).mp4",
            "Storm Camping Shelters.mp4",
        ],
    },
    "Çok Katmanlı Su Filtresi Mantığı.docx": {
        "title": "Çok Katmanlı Su Filtresi",
        "category": "su-hijyen",
        "tags": ["su", "filtre", "kömür", "kum", "çakıl", "arıtma"],
        "videos": [],
    },
    "Doğal Kömürden Aktif Karbon Üretimi.docx": {
        "title": "Doğal Kömürden Aktif Karbon Üretimi",
        "category": "su-hijyen",
        "tags": ["kömür", "filtre", "su", "arıtma", "kimya"],
        "videos": [],
    },
    "Odun Külünden Küllü Su (Potas) Üretimi.docx": {
        "title": "Odun Külünden Küllü Su",
        "category": "su-hijyen",
        "tags": ["odun külü", "küllü su", "potas", "alkali", "sabun"],
        "videos": [
            "Soapmaking from Scratch_ Woodash Lye.mp4",
            "how to make soap from wood ashes (lye water and tallow_lard).mp4",
        ],
    },
    "Sabun Üretimi (Saponifikasyon).docx": {
        "title": "Sabun Üretimi",
        "category": "su-hijyen",
        "tags": ["sabun", "odun külü", "küllü su", "yağ", "kimya"],
        "videos": [
            "Soapmaking from Scratch_ Woodash Lye.mp4",
            "how to make soap from wood ashes (lye water and tallow_lard).mp4",
        ],
    },
    "Çam Reçinesi Yapıştırıcı Üretimi.docx": {
        "title": "Çam Reçinesi Yapıştırıcı",
        "category": "yapistirici-kimya",
        "tags": ["reçine", "yapıştırıcı", "çam", "kömür tozu", "balmumu"],
        "videos": [
            "çam reçinesi yapıştırıcı.mp4",
        ],
    },
    "Huş Ağacından Katran Üretimi.docx": {
        "title": "Huş Ağacından Katran Üretimi",
        "category": "yapistirici-kimya",
        "tags": ["huş", "katran", "piroliz", "yapıştırıcı", "su yalıtımı"],
        "videos": [
            "huş ağacından katran.mp4",
            "huşdan katran 2.mp4",
        ],
    },
    "Hayvan Derisi ve Tendonundan Tutkal (Hide Glue) Üretimi.docx": {
        "title": "Deri ve Tendon Tutkalı",
        "category": "yapistirici-kimya",
        "tags": ["deri", "tendon", "tutkal", "kolajen", "yapıştırıcı"],
        "videos": [
            "deri tutkalı.mp4",
        ],
    },
    "Doğal Boyarmadde ve Mordan Kimyası.docx": {
        "title": "Doğal Boyarmadde ve Mordan Kimyası",
        "category": "yapistirici-kimya",
        "tags": ["kimya", "tanen", "alkali", "odun külü", "ekstraksiyon"],
        "videos": [
            "Natural Dye Basics Mordanting.mp4",
        ],
    },
    "Söğüt Ağacı ve İp Üretim Kimyası.docx": {
        "title": "Söğüt Lifi ve İp Üretimi",
        "category": "deri-ip",
        "tags": ["söğüt", "ip", "lif", "ters burulma", "havuzlama"],
        "videos": [
            "ters burulma ve ekleme ile ip yapım süreci.mp4",
            "Reverse Wrap - How to Reverse wrap cordage.mp4",
            "How To Make Natural Reverse Twist Cordage #survival #bushcrafters #outdoorsurvival.mp4",
        ],
    },
    "Doğal Liflerin Bitkisel Boyanması ve Renk Sabitleme.docx": {
        "title": "Bitkisel Lif Boyama ve Renk Sabitleme",
        "category": "deri-ip",
        "tags": ["lif", "ip", "tanen", "kabuk", "kimya"],
        "videos": [
            "How to Make Black Walnut Dye.mp4",
            "I Tried to Plant Dye with Walnut and Madder.mp4",
        ],
    },
    "Doğal Tanen Ekstraksiyonu (Meşe Palamudu ve Ağaç Kabuğu).docx": {
        "title": "Doğal Tanen Ekstraksiyonu",
        "category": "deri-ip",
        "tags": ["tanen", "meşe palamudu", "kabuk", "ekstraksiyon", "deri"],
        "videos": [
            "Leather Tanning with Fat, Smoke & Bark.mp4",
            "The Magic Ingredients That Turn Skin Into Leather, Barks, Roots and Leaves for Natural Hide Tan.mp4",
            "Bushcraft Knife Techniques I The Chest Lever Grip.mp4",
            "Bushcraft Knife Techniques II Kneecap Hold.mp4",
        ],
    },
    "Bitkisel Deri Tabaklama (Meşe Palamudu Taneni ile Sepileme).docx": {
        "title": "Bitkisel Deri Tabaklama",
        "category": "deri-ip",
        "tags": ["deri", "tabaklama", "tanen", "sepileme", "meşe palamudu"],
        "videos": [
            "Leather Tanning with Fat, Smoke & Bark.mp4",
            "Hide Tanning 101 - How to make Leather from Animal Skins, NATURALY.mp4",
            "The Magic Ingredients That Turn Skin Into Leather, Barks, Roots and Leaves for Natural Hide Tan.mp4",
        ],
    },
    "İlkel Seramik, Kap Kacak ve Tava Üretimi.docx": {
        "title": "İlkel Seramik Üretimi",
        "category": "seramik-cam",
        "tags": ["kil", "seramik", "ateş kili", "çömlek", "beton"],
        "videos": [
            "Kili Tortulaştırma ve Çömlek Yapımı ile Arıtma.mp4",
            "kilden kase.mp4",
        ],
    },
    "İlkel Çimento ve Beton Üretimi.docx": {
        "title": "İlkel Çimento ve Beton Üretimi",
        "category": "seramik-cam",
        "tags": ["çimento", "beton", "kireç", "kalsinasyon", "harç"],
        "videos": [
            "kireç yapımı.mp4",
        ],
    },
    "İlkel Cam ve Seramik Sırrı (Ash Glaze).docx": {
        "title": "İlkel Cam ve Seramik Sırrı",
        "category": "seramik-cam",
        "tags": ["cam", "sır", "ash glaze", "odun külü", "silika", "kum"],
        "videos": [
            "Primitive Glassmaking (Creating Glass from Sand).mp4",
            "How to make a pottery glaze from recycled wood ash with 3 simple ingredients + water.mp4",
        ],
    },
    "İzabe Ocağı, Körük ve Tüyer Sistemleri.docx": {
        "title": "İzabe Ocağı, Körük ve Tüyer",
        "category": "metal-alet",
        "tags": ["izabe", "körük", "tüyer", "maden", "metal", "fırın"],
        "videos": [
            "su körüğü .mp4",
            "çifte su körüğü.mp4",
            "Prehistoric copper smelting in a pit!.mp4",
        ],
    },
    "Bıçak Kesit Geometrileri ve Ağız Açısı (Grind).docx": {
        "title": "Bıçak Kesit ve Ağız Geometrileri",
        "category": "metal-alet",
        "tags": ["bıçak", "grind", "ağız açısı", "scandi", "convex", "flat", "hollow"],
        "videos": [
            "You Might Have The Wrong Bushcraft Knife!.mp4",
            "Knife Grind Basics Hollow Flat Scandi Convex and Chisel Grinds.mp4",
            "Bushcraft Knife Techniques I The Chest Lever Grip.mp4",
            "Bushcraft Knife Techniques II Kneecap Hold.mp4",
        ],
    },
}

VIDEO_CATEGORIES: dict[str, str] = {
    "ters burulma ve ekleme ile ip yapım süreci.mp4": "deri-ip",
    "çam reçinesi yapıştırıcı.mp4": "yapistirici-kimya",
    "Kili Tortulaştırma ve Çömlek Yapımı ile Arıtma.mp4": "seramik-cam",
    "kireç yapımı.mp4": "seramik-cam",
    "huşdan katran 2.mp4": "yapistirici-kimya",
    "huş ağacından katran.mp4": "yapistirici-kimya",
    "kilden kase.mp4": "seramik-cam",
    "deri tutkalı.mp4": "yapistirici-kimya",
    "çifte su körüğü.mp4": "metal-alet",
    "su körüğü .mp4": "metal-alet",
    "You Might Have The Wrong Bushcraft Knife!.mp4": "metal-alet",
    "Knife Grind Basics Hollow Flat Scandi Convex and Chisel Grinds.mp4": "metal-alet",
    "Soapmaking from Scratch_ Woodash Lye.mp4": "su-hijyen",
    "how to make soap from wood ashes (lye water and tallow_lard).mp4": "su-hijyen",
    "Leather Tanning with Fat, Smoke & Bark.mp4": "deri-ip",
    "Hide Tanning 101 - How to make Leather from Animal Skins, NATURALY.mp4": "deri-ip",
    "Primitive Glassmaking (Creating Glass from Sand).mp4": "seramik-cam",
    "How To Build A Quinzee or Snow Cave - All You Need To Know!.mp4": "ates-barinak",
    "How to Build a Debris Hut _ The Survival Summit.mp4": "ates-barinak",
    "Mors Kochanski Super Shelter Build - Winter SURVIVAL Overnight Camping Challenge (NO SLEEPING BAG).mp4": "ates-barinak",
}


def norm_tr(text: str) -> str:
    """Türkçe karakterleri duyarsızlaştıran normalizasyon."""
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
    """Video / transkript / SRT eşleştirmesi için sadeleştirilmiş anahtar."""
    base = Path(name).stem
    base = norm_tr(base)
    base = re.sub(r"[^a-z0-9]+", " ", base).strip()
    return base


def slugify(text: str) -> str:
    s = norm_tr(text)
    s = re.sub(r"[^a-z0-9]+", "-", s).strip("-")
    return s or "bolum"


def rel_url(path: Path) -> str:
    """Klasör köküne göre URL-kodlanmış göreceli yol üretir."""
    rel = path.relative_to(ROOT).as_posix()
    return "/".join(urllib.parse.quote(part) for part in rel.split("/"))


def read_text_auto(path: Path) -> str:
    for enc in ("utf-8-sig", "utf-8", "cp1254", "latin-1"):
        try:
            return path.read_text(encoding=enc)
        except UnicodeDecodeError:
            continue
    return path.read_text(encoding="utf-8", errors="replace")


def human_size(num_bytes: int) -> str:
    value = float(num_bytes)
    for unit in ("B", "KB", "MB", "GB"):
        if value < 1024 or unit == "GB":
            return f"{value:.0f} {unit}" if unit == "B" else f"{value:.1f} {unit}"
        value /= 1024
    return f"{num_bytes} B"


def guess_category_from_name(filename: str) -> str:
    low = norm_tr(filename)
    if any(k in low for k in (
        "barinak", "ates", "termodinamik", "kamp", "quinzee", "shelter", "hut",
        "yanma", "piroliz", "ocak", "komur", "kav", "kivilcim", "termal",
        "yalitim", "briket", "biyogaz", "baca", "dakota", "roket", "kor ",
    )):
        return "ates-barinak"
    if any(k in low for k in ("su ", "filtre", "sabun", "kul", "lye", "soap")):
        return "su-hijyen"
    if any(k in low for k in ("recine", "katran", "tutkal", "glue", "yapistirici")):
        return "yapistirici-kimya"
    if any(k in low for k in ("deri", "tanen", "tabak", "ip ", "sogut", "leather", "tanning")):
        return "deri-ip"
    if any(k in low for k in ("seramik", "kil", "cam", "cimento", "beton", "kirec", "glass", "ash glaze")):
        return "seramik-cam"
    if any(k in low for k in ("izabe", "koruk", "tuyer", "maden", "metal", "demir", "bicak", "balta", "grind", "knife", "firin")):
        return "metal-alet"
    return "genel-yeni"


def build_tag_pool() -> list[str]:
    """DOC_META içindeki tüm benzersiz etiketlerden otomatik etiket havuzu oluşturur."""
    pool: set[str] = set()
    for meta in DOC_META.values():
        for t in meta.get("tags", []):
            pool.add(t)
    return sorted(pool, key=norm_tr)


def extract_auto_tags(title: str, text: str, tag_pool: list[str], limit: int = 5) -> list[str]:
    """DOC_META'da olmayan dosyalar için içerikten mevcut etiket havuzundan ilk 3-5 etiketi seçer."""
    n_title = norm_tr(title)
    n_text = norm_tr(text)
    scored: list[tuple[int, str]] = []

    for tag in tag_pool:
        n_tag = norm_tr(tag)
        if not n_tag:
            continue
        pattern = r"(?<![a-z0-9])" + re.escape(n_tag) + r"(?![a-z0-9])"
        title_hits = len(re.findall(pattern, n_title))
        text_hits = len(re.findall(pattern, n_text))
        # Türkçe ek alan kelimeler için alt dize yedeği (en az 4 harf)
        if title_hits == 0 and text_hits == 0 and len(n_tag) >= 4:
            title_hits = 1 if n_tag in n_title else 0
            text_hits = n_text.count(n_tag)
        score = title_hits * 10 + min(text_hits, 20)
        if score > 0:
            scored.append((score, tag))

    scored.sort(key=lambda item: (-item[0], norm_tr(item[1])))
    return [tag for _, tag in scored[:limit]]


def parse_docx_rels(zf: zipfile.ZipFile) -> dict[str, dict[str, str]]:
    rels: dict[str, dict[str, str]] = {}
    rels_path = "word/_rels/document.xml.rels"
    if rels_path not in zf.namelist():
        return rels
    root = ET.fromstring(zf.read(rels_path))
    for rel in root:
        rid = rel.attrib.get("Id")
        target = rel.attrib.get("Target", "")
        rtype = rel.attrib.get("Type", "")
        tmode = rel.attrib.get("TargetMode", "")
        if rid:
            rels[rid] = {"target": target, "type": rtype, "mode": tmode}
    return rels


def parse_docx_styles(zf: zipfile.ZipFile) -> dict[str, str]:
    """styleId -> style name eşleştirmesi döndürür."""
    styles: dict[str, str] = {}
    if "word/styles.xml" not in zf.namelist():
        return styles
    root = ET.fromstring(zf.read("word/styles.xml"))
    for st in root.findall("w:style", NS):
        sid = st.attrib.get(f"{{{NS['w']}}}styleId")
        name_el = st.find("w:name", NS)
        if sid and name_el is not None:
            styles[sid] = name_el.attrib.get(f"{{{NS['w']}}}val", "")
    return styles


def get_image_dimensions(data: bytes) -> tuple[int, int] | None:
    """Gömülü görselin doğal (width, height) piksel boyutlarını standart kütüphane ile okur (CLS / TOC kaymasını önler)."""
    if data[:8] == b"\x89PNG\r\n\x1a\n" and len(data) >= 24:
        w, h = struct.unpack(">II", data[16:24])
        return (w, h) if w > 0 and h > 0 else None
    if data[:3] == b"GIF" and len(data) >= 10:
        w, h = struct.unpack("<HH", data[6:10])
        return (w, h) if w > 0 and h > 0 else None
    if data[:4] == b"RIFF" and data[8:12] == b"WEBP":
        chunk = data[12:16]
        if chunk == b"VP8 " and len(data) >= 30:
            w, h = struct.unpack("<HH", data[26:30])
            return (w & 0x3FFF, h & 0x3FFF)
        if chunk == b"VP8L" and len(data) >= 25:
            b0, b1, b2, b3 = data[21:25]
            w = 1 + (((b1 & 0x3F) << 8) | b0)
            h = 1 + (((b3 & 0x0F) << 10) | (b2 << 2) | ((b1 & 0xC0) >> 6))
            return (w, h)
        if chunk == b"VP8X" and len(data) >= 30:
            w = 1 + int.from_bytes(data[24:27], "little")
            h = 1 + int.from_bytes(data[27:30], "little")
            return (w, h)
    if data[:2] == b"\xff\xd8":
        i = 2
        n = len(data)
        while i + 4 <= n:
            if data[i] != 0xFF:
                i += 1
                continue
            marker = data[i + 1]
            while marker == 0xFF and i + 2 < n:
                i += 1
                marker = data[i + 1]
            if marker in (0xD8, 0xD9) or (0xD0 <= marker <= 0xD7):
                i += 2
                continue
            if i + 4 > n:
                break
            seg_len = struct.unpack(">H", data[i + 2 : i + 4])[0]
            if marker in (0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7, 0xC9, 0xCA, 0xCB, 0xCD, 0xCE, 0xCF):
                if i + 9 <= n:
                    h, w = struct.unpack(">HH", data[i + 5 : i + 9])
                    return (w, h) if w > 0 and h > 0 else None
            i += 2 + seg_len
    return None


def optimize_image_for_html(data: bytes, mime: str, max_width: int = 1024, quality: int = 78) -> tuple[bytes, str, tuple[int, int] | None]:
    """Derleme sırasında base64 görselleri max 1024px WebP olarak sıkıştırır (orijinal .docx'e dokunmaz)."""
    if mime == "image/svg+xml":
        return data, mime, get_image_dimensions(data)
    try:
        import io
        from PIL import Image, ImageOps

        with Image.open(io.BytesIO(data)) as img:
            img = ImageOps.exif_transpose(img)
            w, h = img.size
            if w > max_width:
                new_h = max(1, int(round(h * (max_width / w))))
                img = img.resize((max_width, new_h), Image.Resampling.LANCZOS)
                w, h = img.size
            if img.mode in ("RGBA", "LA") or (img.mode == "P" and "transparency" in img.info):
                save_img = img.convert("RGBA")
            else:
                save_img = img.convert("RGB")
            buf = io.BytesIO()
            save_img.save(buf, format="WEBP", quality=quality, method=4)
            webp_data = buf.getvalue()
            if len(webp_data) < len(data):
                return webp_data, "image/webp", (w, h)
            return data, mime, (w, h)
    except Exception:
        return data, mime, get_image_dimensions(data)


def load_embedded_image(zf: zipfile.ZipFile, target: str) -> dict[str, Any] | None:
    clean = target.lstrip("/")
    if not clean.startswith("word/"):
        clean = "word/" + clean
    if clean not in zf.namelist():
        return None
    data = zf.read(clean)
    mime, _ = mimetypes.guess_type(clean)
    if not mime:
        ext = Path(clean).suffix.lower()
        mime = {
            ".png": "image/png",
            ".jpg": "image/jpeg",
            ".jpeg": "image/jpeg",
            ".gif": "image/gif",
            ".webp": "image/webp",
            ".bmp": "image/bmp",
            ".svg": "image/svg+xml",
        }.get(ext, "image/png")
    data, mime, dims = optimize_image_for_html(data, mime)
    b64 = base64.b64encode(data).decode("ascii")
    return {
        "uri": f"data:{mime};base64,{b64}",
        "width": dims[0] if dims else None,
        "height": dims[1] if dims else None,
    }


def render_embedded_figure(img_info: dict[str, Any]) -> str:
    dim_attrs = ""
    if img_info.get("width") and img_info.get("height"):
        dim_attrs = f' width="{img_info["width"]}" height="{img_info["height"]}"'
    return (
        f'<figure class="doc-fig">'
        f'<img src="{img_info["uri"]}" alt="Belge görseli"{dim_attrs} loading="lazy" decoding="async" onclick="openLightbox(this.src)">'
        f"</figure>"
    )


def extract_paragraph_content(
    p_el: ET.Element,
    zf: zipfile.ZipFile,
    rels: dict[str, dict[str, str]],
    image_cache: dict[str, dict[str, Any]],
) -> tuple[str, str, list[str]]:
    """
    Paragraftan (html_içeriği, düz_metin, görsel_html_listesi) döndürür.
    """
    html_parts: list[str] = []
    text_parts: list[str] = []
    images: list[str] = []

    def handle_run(r_el: ET.Element) -> str:
        rpr = r_el.find("w:rPr", NS)
        is_bold = False
        is_italic = False
        is_under = False
        is_strike = False
        if rpr is not None:
            b = rpr.find("w:b", NS)
            if b is not None and b.attrib.get(f"{{{NS['w']}}}val", "1") not in ("0", "false"):
                is_bold = True
            i = rpr.find("w:i", NS)
            if i is not None and i.attrib.get(f"{{{NS['w']}}}val", "1") not in ("0", "false"):
                is_italic = True
            u = rpr.find("w:u", NS)
            if u is not None and u.attrib.get(f"{{{NS['w']}}}val", "single") != "none":
                is_under = True
            s = rpr.find("w:strike", NS)
            if s is not None and s.attrib.get(f"{{{NS['w']}}}val", "1") not in ("0", "false"):
                is_strike = True

        run_html: list[str] = []
        for child in r_el:
            tag = child.tag
            if tag == f"{{{NS['w']}}}t":
                txt = child.text or ""
                if txt:
                    text_parts.append(txt)
                    run_html.append(html.escape(txt))
            elif tag == f"{{{NS['w']}}}tab":
                text_parts.append(" ")
                run_html.append("&emsp;")
            elif tag == f"{{{NS['w']}}}br":
                text_parts.append("\n")
                run_html.append("<br>")
            elif tag in (f"{{{NS['w']}}}drawing", f"{{{NS['w']}}}pict"):
                # DrawingML blips
                for blip in child.findall(".//a:blip", NS):
                    rid = blip.attrib.get(f"{{{NS['r']}}}embed")
                    if rid and rid in rels:
                        target = rels[rid]["target"]
                        if target not in image_cache:
                            info = load_embedded_image(zf, target)
                            if info:
                                image_cache[target] = info
                        if target in image_cache:
                            images.append(render_embedded_figure(image_cache[target]))
                # Legacy VML imagedata
                for imd in child.findall(".//v:imagedata", NS):
                    rid = imd.attrib.get(f"{{{NS['r']}}}id")
                    if rid and rid in rels:
                        target = rels[rid]["target"]
                        if target not in image_cache:
                            info = load_embedded_image(zf, target)
                            if info:
                                image_cache[target] = info
                        if target in image_cache:
                            images.append(render_embedded_figure(image_cache[target]))

        out = "".join(run_html)
        if not out:
            return ""
        if is_strike:
            out = f"<s>{out}</s>"
        if is_under:
            out = f"<u>{out}</u>"
        if is_italic:
            out = f"<em>{out}</em>"
        if is_bold:
            out = f"<strong>{out}</strong>"
        return out

    for child in p_el:
        if child.tag == f"{{{NS['w']}}}r":
            html_parts.append(handle_run(child))
        elif child.tag == f"{{{NS['w']}}}hyperlink":
            rid = child.attrib.get(f"{{{NS['r']}}}id")
            inner = "".join(handle_run(r) for r in child.findall("w:r", NS))
            if inner:
                if rid and rid in rels and rels[rid].get("mode") == "External":
                    href = html.escape(rels[rid]["target"], quote=True)
                    html_parts.append(f'<a href="{href}" target="_blank" rel="noopener">{inner}</a>')
                else:
                    html_parts.append(inner)

    return "".join(html_parts).strip(), "".join(text_parts).strip(), images


def detect_heading_level(p_el: ET.Element, styles: dict[str, str], plain: str) -> int:
    if not plain:
        return 0
    ppr = p_el.find("w:pPr", NS)
    if ppr is not None:
        pst = ppr.find("w:pStyle", NS)
        if pst is not None:
            sid = pst.attrib.get(f"{{{NS['w']}}}val", "")
            sname = (styles.get(sid, "") + " " + sid).lower()
            if "title" in sname and "sub" not in sname:
                return 1
            for lvl in (1, 2, 3, 4):
                if f"heading {lvl}" in sname or f"heading{lvl}" in sname or f"baslik {lvl}" in norm_tr(sname):
                    return lvl
            if "subtitle" in sname:
                return 2
        outline = ppr.find("w:outlineLvl", NS)
        if outline is not None:
            val = outline.attrib.get(f"{{{NS['w']}}}val")
            if val and val.isdigit():
                lv = int(val) + 1
                if 1 <= lv <= 4:
                    return lv
    return 0


def is_list_item(p_el: ET.Element, styles: dict[str, str]) -> bool:
    ppr = p_el.find("w:pPr", NS)
    if ppr is None:
        return False
    if ppr.find("w:numPr", NS) is not None:
        return True
    pst = ppr.find("w:pStyle", NS)
    if pst is not None:
        sid = pst.attrib.get(f"{{{NS['w']}}}val", "")
        sname = (styles.get(sid, "") + " " + sid).lower()
        if "list" in sname:
            return True
    return False


def parse_docx(path: Path, strip_first_h1: bool = False) -> dict[str, Any]:
    with zipfile.ZipFile(path, "r") as zf:
        rels = parse_docx_rels(zf)
        styles = parse_docx_styles(zf)
        doc_xml = zf.read("word/document.xml")
        root = ET.fromstring(doc_xml)
        body = root.find("w:body", NS)
        if body is None:
            return {"html": "", "text": "", "toc": [], "image_count": 0, "first_h1": None}

        blocks: list[str] = []
        plain_chunks: list[str] = []
        toc: list[dict[str, Any]] = []
        image_cache: dict[str, dict[str, Any]] = {}
        in_list = False
        used_ids: dict[str, int] = {}
        doc_slug = slugify(path.stem)
        first_h1: str | None = None

        def close_list() -> None:
            nonlocal in_list
            if in_list:
                blocks.append("</ul>")
                in_list = False

        for child in body:
            if child.tag == f"{{{NS['w']}}}p":
                p_html, p_text, p_imgs = extract_paragraph_content(child, zf, rels, image_cache)
                if p_text:
                    lvl = detect_heading_level(child, styles, p_text)
                    list_flag = is_list_item(child, styles)

                    # Numaralı başlık benzeri kısa ve tamamen kalın satırları destekle
                    if lvl == 0 and not list_flag and len(p_text) <= 95:
                        stripped_html = re.sub(r"</?(strong|b|span)[^>]*>", "", p_html).strip()
                        if p_html.startswith("<strong>") and p_html.endswith("</strong>") and "</strong>" not in p_html[:-9]:
                            if stripped_html and not p_text.endswith("."):
                                lvl = 2 if re.match(r"^\d+[\.\)]\s", p_text) else 3

                    if lvl > 0:
                        close_list()
                        if lvl == 1 and first_h1 is None:
                            first_h1 = p_text
                            if strip_first_h1:
                                plain_chunks.append(p_text)
                                if p_imgs:
                                    blocks.extend(p_imgs)
                                continue
                        base_id = f"{doc_slug}-{slugify(p_text)[:48]}"
                        cnt = used_ids.get(base_id, 0) + 1
                        used_ids[base_id] = cnt
                        hid = base_id if cnt == 1 else f"{base_id}-{cnt}"
                        tag = f"h{min(lvl + 1, 4)}"  # Belge başlığı h1 olduğu için
                        blocks.append(f'<{tag} id="{hid}">{p_html}</{tag}>')
                        if lvl <= 3:
                            toc.append({"id": hid, "level": lvl, "text": p_text})
                    elif list_flag:
                        if not in_list:
                            blocks.append('<ul class="doc-list">')
                            in_list = True
                        blocks.append(f"<li>{p_html}</li>")
                    else:
                        close_list()
                        blocks.append(f"<p>{p_html}</p>")
                    plain_chunks.append(p_text)

                if p_imgs:
                    close_list()
                    blocks.extend(p_imgs)

            elif child.tag == f"{{{NS['w']}}}tbl":
                close_list()
                trs = child.findall("w:tr", NS)
                # 1x1 vurgulu kutular (örn. Saha Özet Kutusu) -> callout-box
                if len(trs) == 1:
                    single_tcs = trs[0].findall("w:tc", NS)
                    if len(single_tcs) == 1:
                        box_parts: list[str] = []
                        box_imgs: list[str] = []
                        for p_idx, p_el in enumerate(single_tcs[0].findall("w:p", NS)):
                            ch, ct, ci = extract_paragraph_content(p_el, zf, rels, image_cache)
                            if ch:
                                if p_idx == 0:
                                    box_parts.append(f'<div class="callout-title">{ch}</div>')
                                else:
                                    box_parts.append(f"<p>{ch}</p>")
                            if ct:
                                plain_chunks.append(ct)
                            if ci:
                                box_imgs.extend(ci)
                        if box_parts or box_imgs:
                            blocks.append('<div class="callout-box">' + "".join(box_parts) + "".join(box_imgs) + "</div>")
                        continue

                rows_html: list[str] = []
                for r_idx, tr in enumerate(trs):
                    cells_html: list[str] = []
                    cell_tag = "th" if r_idx == 0 else "td"
                    for tc in tr.findall("w:tc", NS):
                        c_parts: list[str] = []
                        c_imgs: list[str] = []
                        for p_el in tc.findall("w:p", NS):
                            ch, ct, ci = extract_paragraph_content(p_el, zf, rels, image_cache)
                            if ch:
                                c_parts.append(ch)
                            if ct:
                                plain_chunks.append(ct)
                            if ci:
                                c_imgs.extend(ci)
                        cell_inner = "<br>".join(c_parts) + "".join(c_imgs)
                        cells_html.append(f"<{cell_tag}>{cell_inner}</{cell_tag}>")
                    rows_html.append("<tr>" + "".join(cells_html) + "</tr>")
                if rows_html:
                    blocks.append('<div class="table-wrap"><table class="doc-table">' + "".join(rows_html) + "</table></div>")

        close_list()

        return {
            "html": "\n".join(blocks),
            "text": "\n".join(plain_chunks),
            "toc": toc,
            "image_count": len(image_cache),
            "first_h1": first_h1,
        }


def detect_subtitle_lang(filename: str) -> tuple[str, str]:
    """Dosya adından altyazı dil kodunu ve görünen etiketini döndürür."""
    nkey = norm_match_key(filename)
    if re.search(r"\b(?:tr|turkce)\b$", nkey):
        return "tr", "Türkçe"
    if re.search(r"\b(?:en|ingilizce|english)\b$", nkey):
        return "en", "English"
    return "und", Path(filename).stem


def load_youtube_video_meta() -> dict[str, dict[str, Any]]:
    """
    youtube_videos.json (ve yedek olarak videolar/.indirilenler.json) içinden
    dosya adı -> {youtubeId, title, duration, category, excluded} bilgilerini okur.
    videolar/ klasörü gitignore'da olduğu için youtube_videos.json tek başına da yeterlidir.
    """
    mapping: dict[str, dict[str, Any]] = {}

    # 1) Birincil kaynak: veri/youtube_videos.json
    yt_json = DATA_DIR / "youtube_videos.json"
    if yt_json.exists():
        try:
            raw = json.loads(yt_json.read_text(encoding="utf-8"))
            entries = raw.get("videos", raw) if isinstance(raw, dict) else {}
            if isinstance(entries, dict):
                for fname, meta in entries.items():
                    if not fname:
                        continue
                    if isinstance(meta, dict):
                        if meta.get("excluded") or meta.get("local_only"):
                            continue
                        vid_id = str(meta.get("id") or meta.get("youtubeId") or meta.get("video_id") or "").strip()
                        yt_title = str(meta.get("title") or "").strip()
                        dur_raw = meta.get("duration") if meta.get("duration") is not None else meta.get("durationSec")
                        dur_sec = int(round(float(dur_raw))) if isinstance(dur_raw, (int, float)) and dur_raw > 0 else 0
                        cat = str(meta.get("category") or "").strip()
                    elif isinstance(meta, str):
                        vid_id = meta.strip()
                        yt_title = ""
                        dur_sec = 0
                        cat = ""
                    else:
                        continue
                    mapping[fname] = {
                        "youtubeId": vid_id if len(vid_id) == 11 else "",
                        "title": yt_title,
                        "duration": dur_sec,
                        "category": cat,
                    }
        except Exception:
            pass

    # 2) Yedek: videolar/.indirilenler.json (yeni indirilen videolar için)
    tracker = VIDEOS_DIR / ".indirilenler.json"
    if tracker.exists():
        try:
            raw = json.loads(tracker.read_text(encoding="utf-8"))
            entries = raw.get("videos", raw) if isinstance(raw, dict) else {}
            if isinstance(entries, dict):
                for vid_id, meta in entries.items():
                    if not isinstance(meta, dict):
                        continue
                    fname = str(meta.get("local_filename") or "").strip()
                    if not fname:
                        continue
                    dur_raw = meta.get("duration_sec")
                    dur_sec = int(round(float(dur_raw))) if isinstance(dur_raw, (int, float)) and dur_raw > 0 else 0
                    yt_title = str(meta.get("title") or "").strip()
                    if fname not in mapping:
                        mapping[fname] = {
                            "youtubeId": vid_id if isinstance(vid_id, str) and len(vid_id) == 11 else "",
                            "title": yt_title,
                            "duration": dur_sec,
                            "category": "",
                        }
                    else:
                        if not mapping[fname]["youtubeId"] and isinstance(vid_id, str) and len(vid_id) == 11:
                            mapping[fname]["youtubeId"] = vid_id
                        if not mapping[fname]["title"] and yt_title:
                            mapping[fname]["title"] = yt_title
                        if not mapping[fname]["duration"] and dur_sec:
                            mapping[fname]["duration"] = dur_sec
        except Exception:
            pass

    return mapping


def collect_videos() -> list[dict[str, Any]]:
    """
    Videoları, gömülü SRT altyazılarını ve transkriptlerini toplar.
    - videolar/*.mp4 mevcutsa doğrudan kök dizindeki dosyaları okur (alt klasörler, örn.
      'gemini notebook videoları/' kesinlikle hariç tutulur).
    - videolar/ klasörü hiç yoksa (örn. taze Git klonu / CI ortamı), youtube_videos.json
      üzerinden tam yedek (fallback) modunda tüm YouTube video kartlarını oluşturur.
    """
    videos: list[dict[str, Any]] = []
    yt_meta_map = load_youtube_video_meta()

    transcript_files: list[Path] = []
    if TRANSCRIPTS_DIR.exists():
        transcript_files.extend(sorted(TRANSCRIPTS_DIR.glob("*.txt")))
    srt_txt_files: list[Path] = []
    srt_files: list[Path] = []
    if SRT_DIR.exists():
        srt_txt_files.extend(sorted(SRT_DIR.glob("*.txt")))
        srt_files.extend(sorted(SRT_DIR.glob("*.srt")))

    video_exts = {".mp4", ".webm", ".mkv", ".mov"}
    if VIDEOS_DIR.exists():
        # Yalnızca videolar/ kökündeki dosyalar (gemini notebook videoları/ vb. alt dizinler hariç)
        video_filenames = [
            vp.name
            for vp in sorted(VIDEOS_DIR.iterdir())
            if vp.is_file() and vp.suffix.lower() in video_exts
        ]
    else:
        video_filenames = []

    # Yerel .mp4 dosyaları ile veri/youtube_videos.json kayıtlarını birleştir (tekilleştirilmiş)
    if yt_meta_map:
        seen_names = {norm_match_key(fn) for fn in video_filenames}
        for yt_fn in sorted(yt_meta_map.keys()):
            if yt_fn not in video_filenames and norm_match_key(yt_fn) not in seen_names:
                video_filenames.append(yt_fn)
                seen_names.add(norm_match_key(yt_fn))

    all_video_keys = {norm_match_key(fn) for fn in video_filenames}

    def match_files(video_stem_key: str, candidates: list[Path]) -> list[Path]:
        if not video_stem_key:
            return []
        matched: list[Path] = []
        for c in candidates:
            ckey = norm_match_key(c.name)
            if not ckey:
                continue
            if ckey == video_stem_key:
                matched.append(c)
                continue
            # Yalnızca dosya sonundaki dil belirteçlerini soy (kısmi önek / alt dize eşleşmesi yapılmaz)
            c_no_lang = re.sub(r"(?:\s+(?:en|tr|turkce|ingilizce|english))+$", "", ckey).strip()
            if c_no_lang == video_stem_key:
                matched.append(c)
                continue
            # Sondaki '2' / '(2)' kopya eki yalnızca başka bir videonun kendi tam adı değilse soyulur
            if c_no_lang and c_no_lang not in all_video_keys:
                c_no_num = re.sub(r"(?:\s+2|(?<=[a-z])2)$", "", c_no_lang).strip()
                if c_no_num == video_stem_key:
                    matched.append(c)
        return matched

    for fname in video_filenames:
        stem = Path(fname).stem
        vkey = norm_match_key(fname)
        meta = yt_meta_map.get(fname, {})

        # Önce video transkriptleri/, yoksa video srt dosyaları/*.txt içinden al
        t_matches = match_files(vkey, transcript_files)
        if not t_matches:
            t_matches = match_files(vkey, srt_txt_files)

        transcripts_data: list[dict[str, str]] = []
        for tf in t_matches:
            txt = read_text_auto(tf).strip()
            if txt:
                transcripts_data.append({
                    "name": tf.name,
                    "text": txt,
                })

        s_matches = match_files(vkey, srt_files)
        subtitles_data: list[dict[str, str]] = []
        for sf in s_matches:
            lang, label = detect_subtitle_lang(sf.name)
            srt_text = read_text_auto(sf).strip()
            if srt_text:
                subtitles_data.append({
                    "name": sf.name,
                    "lang": lang,
                    "label": label,
                    "srt": srt_text,
                })
        # TR önce gelsin
        subtitles_data.sort(key=lambda x: 0 if x["lang"] == "tr" else (1 if x["lang"] == "en" else 2))

        yt_title = re.sub(r"\s+", " ", (meta.get("title") or "")).strip()
        display_title = yt_title or stem.strip()
        cat = meta.get("category") or VIDEO_CATEGORIES.get(fname) or guess_category_from_name(fname)
        duration_sec = int(meta.get("duration") or 0)

        videos.append({
            "id": "vid-" + slugify(stem)[:48],
            "filename": fname,
            "localStem": stem.strip(),
            "title": display_title,
            "duration": duration_sec,
            "category": cat,
            "youtubeId": meta.get("youtubeId", ""),
            "transcripts": transcripts_data,
            "subtitles": subtitles_data,
        })

    return videos


def build_handbook() -> None:
    videos = collect_videos()
    video_by_name = {v["filename"]: v for v in videos}

    docx_files = sorted(
        f for f in GUIDES_DIR.iterdir()
        if f.is_file() and f.suffix.lower() == ".docx" and not f.name.startswith("~$")
    )

    docs: list[dict[str, Any]] = []
    tag_pool = build_tag_pool()
    all_tags: set[str] = set()
    total_images = 0

    summary_cards_map: dict[str, Any] = {}
    if CARDS_FILE.exists():
        try:
            summary_cards_map = json.loads(CARDS_FILE.read_text(encoding="utf-8"))
        except Exception:
            summary_cards_map = {}

    wiki_previews_map: dict[str, Any] = {}
    if WIKI_PREVIEWS_FILE.exists():
        try:
            loaded_wiki = json.loads(WIKI_PREVIEWS_FILE.read_text(encoding="utf-8"))
            if isinstance(loaded_wiki, dict):
                wiki_previews_map = loaded_wiki
        except Exception:
            wiki_previews_map = {}

    for fp in docx_files:
        print(f"İşleniyor: {fp.name}")
        meta = DOC_META.get(fp.name, {})
        parsed = parse_docx(fp, strip_first_h1=(fp.name not in DOC_META))
        title = meta.get("title") or parsed.get("first_h1") or fp.stem
        category = meta.get("category") or guess_category_from_name(fp.name)
        tags = meta.get("tags") or extract_auto_tags(title, parsed["text"], tag_pool, limit=5)
        for t in tags:
            all_tags.add(t)

        linked_video_ids: list[str] = []
        for vname in meta.get("videos", []):
            vobj = video_by_name.get(vname)
            if vobj:
                linked_video_ids.append(vobj["id"])

        total_images += parsed["image_count"]
        words = len(parsed["text"].split())
        read_min = max(1, round(words / 180))

        audio_slug = slug_for_audio(fp.stem)
        audio_path = AUDIO_DIR / f"{audio_slug}.mp3"
        audio_url = f"sesler/{audio_slug}.mp3" if audio_path.exists() and audio_path.stat().st_size > 10240 else ""

        docs.append({
            "id": "doc-" + slugify(fp.stem)[:48],
            "filename": fp.name,
            "title": title,
            "category": category,
            "tags": tags,
            "words": words,
            "readMin": read_min,
            "imageCount": parsed["image_count"],
            "toc": parsed["toc"],
            "html": parsed["html"],
            "plainText": parsed["text"],
            "videoIds": linked_video_ids,
            "sourceUrl": rel_url(fp),
            "audioUrl": audio_url,
            "summaryCards": summary_cards_map.get(fp.name),
        })

    cat_order = {c["id"]: i for i, c in enumerate(CATEGORIES)}
    docs.sort(key=lambda d: (cat_order.get(d["category"], 99), norm_tr(d["title"])))

    payload = {
        "generatedAt": datetime.now().strftime("%d.%m.%Y %H:%M"),
        "categories": CATEGORIES,
        "tags": sorted(all_tags, key=norm_tr),
        "docs": docs,
        "videos": videos,
        "wikiPreviews": wiki_previews_map,
    }

    # </script> güvenliği
    data_json = json.dumps(payload, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")

    html_out = HTML_TEMPLATE.replace("__DATA_JSON__", data_json)
    html_out = html_out.replace("__DOC_COUNT__", str(len(docs)))
    html_out = html_out.replace("__VIDEO_COUNT__", str(len(videos)))
    html_out = html_out.replace("__GEN_DATE__", payload["generatedAt"])

    OUTPUT_HTML.write_text(html_out, encoding="utf-8")
    OUTPUT_INDEX.write_text(html_out, encoding="utf-8")

    # Service Worker (sw.js) önbellek sürümünü otomatik güncelle
    sw_path = ROOT / "sw.js"
    if sw_path.exists():
        stamp = datetime.now().strftime("%Y%m%d-%H%M%S")
        sw_text = sw_path.read_text(encoding="utf-8")
        new_sw_text, count = re.subn(
            r'const CACHE_NAME = "[^"]+";',
            f'const CACHE_NAME = "saha-el-kitabi-{stamp}";',
            sw_text,
            count=1,
        )
        if count:
            sw_path.write_text(new_sw_text, encoding="utf-8")
            print(f"sw.js önbellek sürümü güncellendi: saha-el-kitabi-{stamp}")
    size_str = human_size(OUTPUT_HTML.stat().st_size)
    print(
        f"\nTamamlandı! -> {OUTPUT_HTML.name} & {OUTPUT_INDEX.name} ({size_str})\n"
        f"Rehber sayısı: {len(docs)} | Gömülü görsel: {total_images} | "
        f"Video bağlantısı: {len(videos)} | "
        f"Gömülü transkriptli video: {sum(1 for v in videos if v['transcripts'])}"
    )


HTML_TEMPLATE = r"""<!DOCTYPE html>
<html lang="tr" data-theme="dark">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0, viewport-fit=cover">
<meta name="theme-color" content="#171411">
<meta name="apple-mobile-web-app-capable" content="yes">
<meta name="apple-mobile-web-app-status-bar-style" content="black-translucent">
<link rel="manifest" href="manifest.json">
<link rel="icon" type="image/png" sizes="192x192" href="icon-192.png">
<link rel="apple-touch-icon" href="icon-192.png">
<title>Saha El Kitabı — Çevrimdışı Rehber</title>
<style>
:root {
  --bg: #14120f;
  --bg-elev: #1d1915;
  --bg-card: #231e19;
  --bg-hover: #2c251f;
  --border: #383028;
  --text: #efe9de;
  --text-muted: #b5a998;
  --text-soft: #8e8272;
  --accent: #e09f3e;
  --accent-dim: rgba(224, 159, 62, 0.16);
  --sage: #7ea87e;
  --sage-dim: rgba(126, 168, 126, 0.16);
  --mark-bg: #e09f3e;
  --mark-fg: #14120f;
  --shadow: 0 8px 28px rgba(0, 0, 0, 0.38);
  --radius: 14px;
  --radius-sm: 10px;
  --sidebar-w: 300px;
  --topbar-h: 62px;
  --font-size: 16.5px;
}

[data-theme="light"] {
  --bg: #f5f1e8;
  --bg-elev: #ece6d8;
  --bg-card: #fbf8f2;
  --bg-hover: #e6decb;
  --border: #d4cab4;
  --text: #1f1b16;
  --text-muted: #564c3e;
  --text-soft: #756856;
  --accent: #a66512;
  --accent-dim: rgba(166, 101, 18, 0.12);
  --sage: #3d6b41;
  --sage-dim: rgba(61, 107, 65, 0.12);
  --mark-bg: #f6c453;
  --mark-fg: #1f1b16;
  --shadow: 0 6px 20px rgba(31, 27, 22, 0.08);
}

/* Sesli Kitap & Hızlı Tekrar / Quiz Kartları */
.audio-player-card {
  background: var(--bg-card);
  border: 1px solid var(--border);
  border-radius: var(--radius);
  padding: 12px 14px;
  margin: 14px 0 18px;
  display: flex;
  flex-direction: column;
  gap: 8px;
}
.audio-player-top {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 10px;
  flex-wrap: wrap;
}
.audio-player-title {
  font-weight: 650;
  color: var(--accent);
  font-size: 14px;
}
.audio-controls {
  display: flex;
  align-items: center;
  gap: 6px;
  flex-wrap: wrap;
}
.audio-controls button {
  background: var(--bg-elev);
  color: var(--text);
  border: 1px solid var(--border);
  border-radius: 8px;
  padding: 5px 10px;
  font-size: 12.5px;
  cursor: pointer;
}
.audio-controls button:hover { background: var(--bg-hover); }
.audio-controls button.active {
  background: var(--accent-dim);
  border-color: var(--accent);
  color: var(--accent);
}
.audio-player-card audio {
  width: 100%;
  height: 36px;
}
.study-section {
  background: var(--bg-card);
  border: 1px solid var(--border);
  border-radius: var(--radius);
  padding: 14px 16px;
  margin: 22px 0;
}
.study-section summary {
  cursor: pointer;
  font-weight: 700;
  font-size: 15px;
  color: var(--accent);
  list-style: none;
}
.study-section ul { margin: 10px 0 0; padding-left: 18px; }
.study-section li { margin-bottom: 6px; line-height: 1.5; }
.quiz-item {
  border-top: 1px solid var(--border);
  padding: 8px 0 2px;
  margin-top: 8px;
}
.quiz-item summary {
  font-weight: 600;
  font-size: 14px;
  color: var(--text);
}
.quiz-answer {
  margin: 6px 0 4px 12px;
  color: var(--sage);
  font-size: 14px;
  line-height: 1.5;
}

.toc-list li.lvl-3 { padding-left: 28px; font-size: 13px; color: var(--text-soft); }

/* Modern Video Kütüphanesi Izgarası */
.video-search-row {
  display: flex;
  gap: 8px;
  align-items: center;
  margin-top: 12px;
  flex-wrap: wrap;
}
.video-search-input {
  flex: 1;
  min-width: 220px;
  background: var(--bg-elev);
  color: var(--text);
  border: 1px solid var(--border);
  border-radius: 10px;
  padding: 9px 12px;
  font-size: 14px;
  outline: none;
}
.video-search-input:focus { border-color: var(--accent); }
.video-grid {
  display: grid;
  grid-template-columns: repeat(3, minmax(0, 1fr));
  gap: 14px;
  margin-top: 14px;
}
@media (max-width: 900px) {
  .video-grid { grid-template-columns: repeat(2, minmax(0, 1fr)); }
}
@media (max-width: 560px) {
  .video-grid { grid-template-columns: 1fr; }
}
.vcard-compact {
  background: var(--bg-card);
  border: 1px solid var(--border);
  border-radius: var(--radius);
  overflow: hidden;
  display: flex;
  flex-direction: column;
  transition: transform 0.16s ease, border-color 0.16s ease, box-shadow 0.16s ease;
}
.vcard-compact:hover {
  transform: translateY(-2px);
  border-color: var(--accent);
  box-shadow: var(--shadow);
}
.vcard-thumb {
  position: relative;
  aspect-ratio: 16 / 9;
  background: #0d0b09;
  cursor: pointer;
  overflow: hidden;
}
.vcard-thumb img {
  width: 100%;
  height: 100%;
  object-fit: cover;
  display: block;
  transition: transform 0.22s ease;
}
.vcard-compact:hover .vcard-thumb img { transform: scale(1.03); }
.vcard-play-badge {
  position: absolute;
  inset: 0;
  display: flex;
  align-items: center;
  justify-content: center;
  background: rgba(0, 0, 0, 0.22);
}
.vcard-play-badge span {
  width: 48px;
  height: 34px;
  border-radius: 10px;
  background: rgba(20, 18, 15, 0.86);
  border: 1px solid rgba(224, 159, 62, 0.85);
  color: var(--accent);
  display: flex;
  align-items: center;
  justify-content: center;
  font-size: 16px;
}
.vcard-dur {
  position: absolute;
  right: 8px;
  bottom: 8px;
  background: rgba(0, 0, 0, 0.82);
  color: #fff;
  font-size: 11.5px;
  font-weight: 600;
  padding: 2px 7px;
  border-radius: 6px;
}
.vcard-cat-pill {
  position: absolute;
  left: 8px;
  top: 8px;
  background: rgba(20, 18, 15, 0.82);
  color: var(--text);
  font-size: 11px;
  padding: 2px 8px;
  border-radius: 999px;
  border: 1px solid rgba(255, 255, 255, 0.14);
}
.vcard-body {
  padding: 11px 12px 12px;
  display: flex;
  flex-direction: column;
  gap: 9px;
  flex: 1;
}
.vcard-title {
  margin: 0;
  font-size: 14px;
  line-height: 1.38;
  font-weight: 650;
  display: -webkit-box;
  -webkit-line-clamp: 2;
  -webkit-box-orient: vertical;
  overflow: hidden;
  min-height: 2.75em;
}
.vcard-actions {
  display: flex;
  align-items: center;
  gap: 6px;
  margin-top: auto;
  flex-wrap: wrap;
}
.vcard-actions .btn-sm {
  padding: 5px 10px;
  font-size: 12px;
  border-radius: 8px;
  border: 1px solid var(--border);
  background: var(--bg-elev);
  color: var(--text);
  cursor: pointer;
  text-decoration: none;
}
.vcard-actions .btn-sm:hover { background: var(--bg-hover); }
.vcard-actions .btn-sm.primary {
  background: var(--accent-dim);
  border-color: var(--accent);
  color: var(--accent);
  font-weight: 600;
}
.video-expanded-wrap {
  grid-column: 1 / -1;
  background: var(--bg-card);
  border: 1px solid var(--accent);
  border-radius: var(--radius);
  padding: 12px;
}
.video-expanded-head {
  display: flex;
  justify-content: flex-end;
  margin-bottom: 8px;
}

* { box-sizing: border-box; -webkit-tap-highlight-color: transparent; }
html { scroll-behavior: smooth; }
body {
  margin: 0;
  font-family: system-ui, -apple-system, "Segoe UI", Roboto, "Helvetica Neue", Arial, sans-serif;
  background: var(--bg);
  color: var(--text);
  font-size: 15px;
  line-height: 1.55;
  overflow-x: hidden;
}

a { color: var(--accent); text-decoration: none; }
a:hover { text-decoration: underline; }
button, input { font-family: inherit; }

/* Üst çubuk */
.topbar {
  position: fixed;
  top: 0; left: 0; right: 0;
  height: var(--topbar-h);
  background: var(--bg-elev);
  border-bottom: 1px solid var(--border);
  display: flex;
  align-items: center;
  gap: 10px;
  padding: 0 12px;
  z-index: 60;
}

.icon-btn {
  width: 40px; height: 40px;
  border-radius: var(--radius-sm);
  border: 1px solid var(--border);
  background: var(--bg-card);
  color: var(--text);
  display: inline-flex;
  align-items: center;
  justify-content: center;
  cursor: pointer;
  font-size: 17px;
  flex-shrink: 0;
  transition: background .15s, border-color .15s;
}
.icon-btn:hover { background: var(--bg-hover); border-color: var(--accent); }
.icon-btn.active { border-color: var(--accent); color: var(--accent); background: var(--accent-dim); }

.brand {
  display: flex;
  align-items: center;
  gap: 8px;
  font-weight: 700;
  letter-spacing: -0.01em;
  cursor: pointer;
  white-space: nowrap;
  flex-shrink: 0;
  color: var(--text);
}
.brand-badge {
  width: 34px; height: 34px;
  border-radius: 10px;
  background: var(--accent-dim);
  border: 1px solid var(--accent);
  display: grid; place-items: center;
  font-size: 18px;
}

.search-box {
  flex: 1;
  min-width: 0;
  position: relative;
  max-width: 680px;
  margin: 0 auto;
}
.search-box input {
  width: 100%;
  height: 40px;
  padding: 0 38px 0 38px;
  border-radius: 999px;
  border: 1px solid var(--border);
  background: var(--bg);
  color: var(--text);
  font-size: 15px;
  outline: none;
  transition: border-color .15s, box-shadow .15s;
}
.search-box input:focus {
  border-color: var(--accent);
  box-shadow: 0 0 0 3px var(--accent-dim);
}
.search-box .search-ico {
  position: absolute;
  left: 13px; top: 50%;
  transform: translateY(-50%);
  color: var(--text-soft);
  pointer-events: none;
  font-size: 15px;
}
.search-box .clear-btn {
  position: absolute;
  right: 8px; top: 50%;
  transform: translateY(-50%);
  width: 26px; height: 26px;
  border-radius: 50%;
  border: none;
  background: var(--bg-hover);
  color: var(--text-muted);
  cursor: pointer;
  display: none;
  align-items: center;
  justify-content: center;
  font-size: 14px;
}
.search-box .clear-btn.show { display: inline-flex; }

.topbar-actions {
  display: flex;
  align-items: center;
  gap: 6px;
  flex-shrink: 0;
}

.read-progress {
  position: fixed;
  top: var(--topbar-h);
  left: 0;
  height: 3px;
  width: 0;
  background: var(--accent);
  z-index: 61;
  transition: width 0.1s linear;
}

/* İskelet */
.shell {
  display: flex;
  padding-top: var(--topbar-h);
  min-height: 100vh;
}

.sidebar {
  position: fixed;
  top: var(--topbar-h);
  left: 0; bottom: 0;
  width: var(--sidebar-w);
  background: var(--bg-elev);
  border-right: 1px solid var(--border);
  overflow-y: auto;
  padding: 14px 12px 32px;
  z-index: 50;
  transition: transform .22s ease;
}

.backdrop {
  position: fixed;
  inset: var(--topbar-h) 0 0 0;
  background: rgba(0, 0, 0, 0.55);
  z-index: 45;
  display: none;
}
.backdrop.show { display: block; }

.main {
  flex: 1;
  margin-left: var(--sidebar-w);
  padding: 20px 24px 80px;
  max-width: 1080px;
  width: 100%;
  min-width: 0;
}

/* Sidebar öğeleri */
.nav-quick {
  display: grid;
  grid-template-columns: 1fr 1fr;
  gap: 6px;
  margin-bottom: 14px;
}
.nav-pill {
  padding: 9px 10px;
  border-radius: var(--radius-sm);
  border: 1px solid var(--border);
  background: var(--bg-card);
  color: var(--text);
  font-size: 13px;
  font-weight: 600;
  cursor: pointer;
  display: flex;
  align-items: center;
  justify-content: center;
  gap: 5px;
  transition: background .15s, border-color .15s;
}
.nav-pill:hover { background: var(--bg-hover); }
.nav-pill.active { border-color: var(--accent); background: var(--accent-dim); color: var(--accent); }

.side-group { margin-bottom: 14px; }
.side-cat-btn {
  width: 100%;
  background: none;
  border: none;
  color: var(--text-muted);
  font-size: 12px;
  font-weight: 700;
  text-transform: uppercase;
  letter-spacing: 0.05em;
  display: flex;
  align-items: center;
  justify-content: space-between;
  padding: 6px 8px;
  cursor: pointer;
  border-radius: 8px;
}
.side-cat-btn:hover { background: var(--bg-hover); color: var(--text); }
.side-doc-btn {
  width: 100%;
  text-align: left;
  background: none;
  border: 1px solid transparent;
  color: var(--text);
  padding: 7px 10px;
  margin: 2px 0;
  border-radius: 8px;
  font-size: 13.5px;
  line-height: 1.3;
  cursor: pointer;
  display: flex;
  align-items: flex-start;
  justify-content: space-between;
  gap: 6px;
}
.side-doc-btn:hover { background: var(--bg-hover); }
.side-doc-btn.active {
  background: var(--accent-dim);
  border-color: var(--accent);
  color: var(--accent);
  font-weight: 600;
}
.side-doc-btn .fav-dot { color: var(--accent); font-size: 12px; flex-shrink: 0; }

/* Ana sayfa */
.hero {
  background: linear-gradient(135deg, var(--bg-card) 0%, var(--bg-elev) 100%);
  border: 1px solid var(--border);
  border-radius: var(--radius);
  padding: 22px;
  margin-bottom: 18px;
  box-shadow: var(--shadow);
}
.hero h1 { margin: 0 0 6px; font-size: 26px; letter-spacing: -0.02em; }
.hero p { margin: 0 0 14px; color: var(--text-muted); max-width: 68ch; }
.stat-row { display: flex; flex-wrap: wrap; gap: 8px; }
.stat-chip {
  padding: 6px 12px;
  border-radius: 999px;
  background: var(--bg);
  border: 1px solid var(--border);
  font-size: 13px;
  color: var(--text-muted);
}
.stat-chip strong { color: var(--accent); }

.section-title {
  display: flex;
  align-items: center;
  justify-content: space-between;
  margin: 22px 0 10px;
  gap: 10px;
}
.section-title h2 { margin: 0; font-size: 17px; }

.tag-bar {
  display: flex;
  flex-wrap: wrap;
  gap: 6px;
  margin-bottom: 16px;
}
.tag-chip {
  padding: 5px 11px;
  border-radius: 999px;
  border: 1px solid var(--border);
  background: var(--bg-card);
  color: var(--text-muted);
  font-size: 12.5px;
  cursor: pointer;
  transition: all .15s;
}
.tag-chip:hover { border-color: var(--accent); color: var(--text); }
.tag-chip.active {
  background: var(--accent);
  border-color: var(--accent);
  color: #14120f;
  font-weight: 700;
}

.cat-grid {
  display: grid;
  grid-template-columns: repeat(auto-fill, minmax(260px, 1fr));
  gap: 12px;
  margin-bottom: 22px;
}
.cat-card {
  background: var(--bg-card);
  border: 1px solid var(--border);
  border-radius: var(--radius);
  padding: 15px;
  cursor: pointer;
  transition: transform .12s, border-color .15s, background .15s;
}
.cat-card:hover { border-color: var(--accent); background: var(--bg-hover); transform: translateY(-1px); }
.cat-head { display: flex; align-items: center; justify-content: space-between; margin-bottom: 6px; }
.cat-head .cat-ico { font-size: 22px; }
.cat-count {
  font-size: 12px;
  padding: 2px 8px;
  border-radius: 999px;
  background: var(--accent-dim);
  color: var(--accent);
  font-weight: 700;
}
.cat-card h3 { margin: 0 0 4px; font-size: 16px; }
.cat-card p { margin: 0; font-size: 13px; color: var(--text-muted); }

.doc-grid {
  display: grid;
  grid-template-columns: repeat(auto-fill, minmax(290px, 1fr));
  gap: 12px;
}
.doc-card {
  background: var(--bg-card);
  border: 1px solid var(--border);
  border-radius: var(--radius);
  padding: 15px;
  cursor: pointer;
  display: flex;
  flex-direction: column;
  gap: 8px;
  transition: border-color .15s, background .15s;
}
.doc-card:hover { border-color: var(--accent); background: var(--bg-hover); }
.doc-card-top { display: flex; align-items: flex-start; justify-content: space-between; gap: 8px; }
.doc-card h3 { margin: 0; font-size: 15.5px; line-height: 1.32; }
.doc-meta { display: flex; flex-wrap: wrap; gap: 8px; font-size: 12px; color: var(--text-soft); }
.doc-tags { display: flex; flex-wrap: wrap; gap: 5px; }
.mini-tag {
  font-size: 11.5px;
  padding: 2px 8px;
  border-radius: 6px;
  background: var(--bg);
  color: var(--text-muted);
  border: 1px solid var(--border);
}

/* Okuma görünümü */
.doc-header {
  background: var(--bg-card);
  border: 1px solid var(--border);
  border-radius: var(--radius);
  padding: 18px 20px;
  margin-bottom: 16px;
}
.doc-crumb {
  display: flex;
  align-items: center;
  flex-wrap: wrap;
  gap: 8px;
  font-size: 13px;
  color: var(--text-muted);
  margin-bottom: 10px;
}
.doc-header h1 {
  margin: 0 0 10px;
  font-size: 25px;
  line-height: 1.25;
  letter-spacing: -0.02em;
}
.doc-actions {
  display: flex;
  flex-wrap: wrap;
  gap: 8px;
  margin-top: 12px;
}
.btn {
  padding: 8px 13px;
  border-radius: var(--radius-sm);
  border: 1px solid var(--border);
  background: var(--bg);
  color: var(--text);
  font-size: 13.5px;
  font-weight: 600;
  cursor: pointer;
  display: inline-flex;
  align-items: center;
  gap: 6px;
  text-decoration: none;
}
.btn:hover { border-color: var(--accent); background: var(--bg-hover); text-decoration: none; }
.btn.primary { background: var(--accent); border-color: var(--accent); color: #14120f; }
.btn.active { border-color: var(--accent); color: var(--accent); background: var(--accent-dim); }

.toc-box {
  background: var(--bg-elev);
  border: 1px solid var(--border);
  border-radius: var(--radius);
  padding: 12px 16px;
  margin-bottom: 18px;
}
.toc-box summary {
  cursor: pointer;
  font-weight: 700;
  font-size: 14px;
  color: var(--accent);
}
.toc-list {
  list-style: none;
  padding: 8px 0 0;
  margin: 0;
  display: grid;
  gap: 4px;
}
.toc-list a {
  color: var(--text-muted);
  font-size: 13.5px;
  display: block;
  padding: 3px 6px;
  border-radius: 6px;
}
.toc-list a:hover { background: var(--bg-hover); color: var(--text); text-decoration: none; }
.toc-list .lvl-2 { padding-left: 18px; font-size: 13px; }

.doc-body {
  font-size: var(--font-size);
  line-height: 1.72;
  color: var(--text);
  background: var(--bg-card);
  border: 1px solid var(--border);
  border-radius: var(--radius);
  padding: 22px 24px;
  margin-bottom: 20px;
}
.doc-body h1,
.doc-body h2,
.doc-body h3,
.doc-body h4 {
  scroll-margin-top: calc(var(--topbar-h) + 18px);
}
.doc-body h2 {
  margin: 1.5em 0 0.6em;
  padding-bottom: 6px;
  border-bottom: 1px solid var(--border);
  font-size: 1.32em;
  color: var(--accent);
}
.doc-body h3 {
  margin: 1.25em 0 0.45em;
  font-size: 1.12em;
}
.doc-body h4 { margin: 1.1em 0 0.35em; font-size: 1em; color: var(--text-muted); }
.heading-flash {
  animation: headingPulse 1.5s ease-out;
  border-radius: 6px;
}
@keyframes headingPulse {
  0% { background-color: var(--accent-dim); box-shadow: 0 0 0 4px var(--accent-dim); }
  100% { background-color: transparent; box-shadow: 0 0 0 0 transparent; }
}
.doc-body p { margin: 0 0 0.9em; }
.doc-body .doc-list { margin: 0.4em 0 1em; padding-left: 1.4em; }
.doc-body .doc-list li { margin-bottom: 0.35em; }
.doc-body > :first-child { margin-top: 0; }

.doc-fig {
  margin: 16px 0;
  text-align: center;
  background: var(--bg);
  border: 1px solid var(--border);
  border-radius: var(--radius-sm);
  padding: 10px;
}
.doc-fig img {
  max-width: 100%;
  height: auto;
  border-radius: 6px;
  cursor: zoom-in;
}

.table-wrap {
  width: 100%;
  overflow-x: auto;
  margin: 14px 0;
  border: 1px solid var(--border);
  border-radius: var(--radius-sm);
}
.doc-table {
  width: 100%;
  border-collapse: collapse;
  font-size: 0.92em;
  min-width: 420px;
}
.doc-table th, .doc-table td {
  border-bottom: 1px solid var(--border);
  border-right: 1px solid var(--border);
  padding: 9px 11px;
  text-align: left;
  vertical-align: top;
}
.doc-table th:last-child, .doc-table td:last-child { border-right: none; }
.doc-table tr:last-child td { border-bottom: none; }
.doc-table th { background: var(--bg-elev); color: var(--accent); font-weight: 700; }

/* Vurgulu Saha Özet Kutusu (1x1 callout tablosu) */
.callout-box {
  margin: 14px 0 18px;
  padding: 14px 16px;
  border-radius: var(--radius-sm);
  border: 1px solid rgba(224, 159, 62, 0.35);
  border-left: 4px solid var(--accent);
  background: var(--accent-dim);
}
.callout-box .callout-title {
  font-size: 1.04em;
  font-weight: 700;
  color: var(--accent);
  margin-bottom: 8px;
}
.callout-box p {
  margin: 0 0 6px;
  font-size: 0.95em;
  line-height: 1.5;
}
.callout-box p:last-child { margin-bottom: 0; }

/* Video & transkript kartları */
.video-panel {
  display: grid;
  gap: 14px;
  margin-top: 10px;
}
.video-card {
  background: var(--bg-card);
  border: 1px solid var(--border);
  border-radius: var(--radius);
  padding: 15px;
}
.video-head {
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  justify-content: space-between;
  gap: 8px;
  margin-bottom: 8px;
}
.video-head h3 { margin: 0; font-size: 15px; line-height: 1.35; }
.video-player-wrap {
  margin-top: 10px;
  border-radius: var(--radius-sm);
  overflow: hidden;
  border: 1px solid var(--border);
  background: #0f0d0b;
  scroll-margin-top: calc(var(--topbar-h) + 16px);
}
.yt-frame-slot {
  position: relative;
  width: 100%;
  aspect-ratio: 16 / 9;
  background: #0b0908;
}
.yt-frame-slot iframe,
.video-yt-frame {
  width: 100%;
  height: 100%;
  aspect-ratio: 16 / 9;
  border: 0;
  display: block;
}
.live-sub-panel {
  background: #12100d;
  border-top: 1px solid var(--border);
}
.live-sub-bar {
  min-height: 60px;
  padding: 10px 16px;
  background: linear-gradient(180deg, #0d0b09 0%, #15120e 100%);
  border-bottom: 1px solid rgba(224, 159, 62, 0.22);
  display: flex;
  align-items: center;
  justify-content: center;
  text-align: center;
}
.live-sub-text {
  color: #fffdf8;
  font-size: clamp(14.5px, 1.7vw, 17px);
  font-weight: 600;
  line-height: 1.45;
  letter-spacing: 0.01em;
  text-shadow: 0 1px 3px rgba(0, 0, 0, 0.85);
  max-width: 66ch;
}
.live-sub-text.idle {
  color: #a89c8a;
  font-size: 13px;
  font-weight: 500;
  text-shadow: none;
}
.live-sub-toolbar {
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  justify-content: space-between;
  gap: 8px;
  padding: 7px 12px;
  background: var(--bg-elev);
}
.live-sub-toggle {
  padding: 5px 11px;
  font-size: 12.5px;
}
.live-sub-meta {
  font-size: 12px;
  color: var(--text-soft);
}
.yt-facade {
  position: relative;
  width: 100%;
  aspect-ratio: 16 / 9;
  background: radial-gradient(circle at center, #2a241d 0%, #12100d 100%);
  cursor: pointer;
  overflow: hidden;
  display: flex;
  align-items: center;
  justify-content: center;
}
.yt-facade-img {
  width: 100%;
  height: 100%;
  object-fit: cover;
  display: block;
  opacity: 0.88;
  transition: transform .22s ease, opacity .22s ease;
}
.yt-facade:hover .yt-facade-img {
  transform: scale(1.025);
  opacity: 1;
}
.yt-facade::after {
  content: "";
  position: absolute;
  inset: 0;
  background: linear-gradient(180deg, rgba(0,0,0,0.12) 0%, rgba(0,0,0,0.48) 100%);
  pointer-events: none;
}
.yt-facade-play {
  position: absolute;
  z-index: 2;
  width: 64px;
  height: 46px;
  border-radius: 13px;
  background: rgba(20, 18, 15, 0.84);
  border: 1.5px solid var(--accent);
  color: var(--accent);
  display: flex;
  align-items: center;
  justify-content: center;
  font-size: 22px;
  box-shadow: 0 6px 22px rgba(0, 0, 0, 0.55);
  transition: transform .16s ease, background .16s ease, color .16s ease;
}
.yt-facade:hover .yt-facade-play {
  transform: scale(1.08);
  background: var(--accent);
  color: #14120f;
}
.yt-facade-dur {
  position: absolute;
  right: 10px;
  bottom: 10px;
  z-index: 2;
  padding: 3px 8px;
  border-radius: 6px;
  background: rgba(12, 10, 8, 0.86);
  border: 1px solid rgba(255, 255, 255, 0.14);
  color: #f5efe6;
  font-size: 12px;
  font-weight: 700;
  font-variant-numeric: tabular-nums;
  letter-spacing: 0.02em;
}
.offline-video-notice {
  padding: 15px 16px;
  background: var(--bg-elev);
  color: var(--text);
  font-size: 13.5px;
  line-height: 1.55;
  display: flex;
  align-items: flex-start;
  gap: 10px;
}
.offline-pill {
  display: none;
  align-items: center;
  gap: 5px;
  padding: 5px 10px;
  border-radius: 999px;
  border: 1px solid var(--accent);
  background: var(--accent-dim);
  color: var(--accent);
  font-size: 12px;
  font-weight: 700;
  white-space: nowrap;
}
.offline-pill.show { display: inline-flex; }
.transcript-box {
  margin-top: 10px;
  border: 1px solid var(--border);
  border-radius: var(--radius-sm);
  background: var(--bg);
}
.transcript-box summary {
  padding: 9px 12px;
  cursor: pointer;
  font-size: 13.5px;
  font-weight: 600;
  color: var(--sage);
}
.transcript-text {
  padding: 12px;
  border-top: 1px solid var(--border);
  max-height: 360px;
  overflow-y: auto;
  white-space: pre-wrap;
  font-size: 13.5px;
  line-height: 1.65;
  color: var(--text-muted);
}
.cue-list {
  padding: 8px;
  border-top: 1px solid var(--border);
  max-height: 360px;
  overflow-y: auto;
  display: grid;
  gap: 2px;
}
.cue-line {
  display: flex;
  align-items: baseline;
  gap: 9px;
  width: 100%;
  text-align: left;
  background: none;
  border: 1px solid transparent;
  border-radius: 7px;
  padding: 5px 8px;
  color: var(--text-muted);
  font-size: 13.5px;
  line-height: 1.52;
  cursor: pointer;
  transition: background .12s, border-color .12s, color .12s;
}
.cue-line:hover {
  background: var(--bg-hover);
  color: var(--text);
}
.cue-line.active {
  background: var(--accent-dim);
  border-color: var(--accent);
  color: var(--text);
}
.cue-time {
  flex-shrink: 0;
  font-family: ui-monospace, SFMono-Regular, Menlo, Consolas, monospace;
  font-size: 12px;
  font-weight: 700;
  color: var(--accent);
  background: var(--bg-card);
  border: 1px solid var(--border);
  border-radius: 5px;
  padding: 1px 6px;
  font-variant-numeric: tabular-nums;
}

/* Arama sonuçları */
.search-summary {
  background: var(--bg-card);
  border: 1px solid var(--border);
  border-radius: var(--radius);
  padding: 12px 16px;
  margin-bottom: 14px;
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  justify-content: space-between;
  gap: 8px;
  font-size: 14px;
}
.result-card {
  background: var(--bg-card);
  border: 1px solid var(--border);
  border-radius: var(--radius);
  padding: 14px 16px;
  margin-bottom: 10px;
  cursor: pointer;
  transition: border-color .15s, background .15s;
}
.result-card:hover { border-color: var(--accent); background: var(--bg-hover); }
.result-kind {
  font-size: 11.5px;
  font-weight: 700;
  padding: 2px 8px;
  border-radius: 999px;
  text-transform: uppercase;
}
.kind-doc { background: var(--accent-dim); color: var(--accent); }
.kind-vid { background: var(--sage-dim); color: var(--sage); }
.result-snippet {
  margin-top: 6px;
  font-size: 13.5px;
  color: var(--text-muted);
  line-height: 1.5;
}
mark {
  background: var(--mark-bg);
  color: var(--mark-fg);
  padding: 0 3px;
  border-radius: 3px;
}

.doc-nav-footer {
  display: flex;
  justify-content: space-between;
  gap: 10px;
  margin-top: 18px;
  flex-wrap: wrap;
}

/* Yükari çık & Lightbox */
.fab-top {
  position: fixed;
  right: 16px;
  bottom: 18px;
  width: 44px; height: 44px;
  border-radius: 50%;
  border: 1px solid var(--accent);
  background: var(--bg-elev);
  color: var(--accent);
  font-size: 18px;
  cursor: pointer;
  box-shadow: var(--shadow);
  display: none;
  align-items: center;
  justify-content: center;
  z-index: 40;
}
.fab-top.show { display: inline-flex; }

.lightbox {
  position: fixed;
  inset: 0;
  background: rgba(0,0,0,0.9);
  display: none;
  align-items: center;
  justify-content: center;
  padding: 16px;
  z-index: 100;
  cursor: zoom-out;
}
.lightbox.show { display: flex; }
.lightbox img { max-width: 100%; max-height: 92vh; border-radius: 8px; }

.empty-state {
  text-align: center;
  padding: 36px 20px;
  background: var(--bg-card);
  border: 1px dashed var(--border);
  border-radius: var(--radius);
  color: var(--text-muted);
}

/* Yeni rehber bildirim şeridi */
.new-guide-banner {
  position: fixed;
  top: calc(var(--topbar-h) + 8px);
  left: 50%;
  transform: translateX(-50%);
  width: min(760px, calc(100% - 24px));
  z-index: 55;
  display: flex;
  align-items: center;
  gap: 10px;
  padding: 10px 14px;
  border-radius: var(--radius-sm);
  border: 1px solid var(--accent);
  background: var(--bg-card);
  box-shadow: var(--shadow);
  color: var(--text);
  font-size: 14px;
}
.new-guide-banner[hidden] { display: none !important; }
.new-guide-main {
  flex: 1;
  min-width: 0;
  display: flex;
  align-items: center;
  gap: 8px;
  cursor: pointer;
}
.new-guide-badge {
  background: var(--accent);
  color: #14120f;
  font-weight: 700;
  font-size: 11px;
  padding: 2px 7px;
  border-radius: 999px;
  white-space: nowrap;
}
.new-guide-text {
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}
.new-guide-actions {
  display: flex;
  align-items: center;
  gap: 6px;
  flex-shrink: 0;
}
.new-guide-banner .btn {
  padding: 4px 10px;
  font-size: 12px;
}
.new-guide-close {
  border: none;
  background: transparent;
  color: var(--text-muted);
  font-size: 18px;
  line-height: 1;
  cursor: pointer;
  padding: 2px 4px;
}
.new-guide-close:hover { color: var(--text); }

/* Mobil */
.menu-btn { display: none; }
@media (max-width: 900px) {
  .menu-btn { display: inline-flex; }
  .brand-text { display: none; }
  .sidebar {
    transform: translateX(-100%);
    box-shadow: var(--shadow);
  }
  .sidebar.open { transform: translateX(0); }
  .main { margin-left: 0; padding: 14px 12px 76px; }
  .doc-body { padding: 16px 14px; }
  .doc-header h1 { font-size: 21px; }
  .hero h1 { font-size: 22px; }
}

@media (max-width: 480px) {
  .font-btn { display: none; }
  .topbar { gap: 6px; padding: 0 8px; }
}

/* Wikipedia Önizleme Kartı (Çevrimdışı PWA uyumlu) */
a.wiki-preview-link {
  text-decoration: underline;
  text-decoration-style: dotted;
  text-underline-offset: 3px;
}
.wiki-preview-card {
  position: fixed;
  z-index: 95;
  width: min(350px, calc(100vw - 24px));
  max-height: min(72vh, 460px);
  overflow-y: auto;
  background: var(--bg-card);
  border: 1px solid var(--accent);
  border-radius: var(--radius);
  box-shadow: 0 14px 36px rgba(0, 0, 0, 0.52);
  color: var(--text);
  padding: 0;
  display: none;
  animation: wikiCardIn .16s ease-out;
}
.wiki-preview-card.show { display: block; }
@keyframes wikiCardIn {
  from { opacity: 0; transform: translateY(6px); }
  to { opacity: 1; transform: translateY(0); }
}
.wiki-preview-thumb-wrap {
  width: 100%;
  max-height: 150px;
  overflow: hidden;
  background: var(--bg-elev);
  border-bottom: 1px solid var(--border);
  border-radius: var(--radius) var(--radius) 0 0;
}
.wiki-preview-thumb {
  width: 100%;
  height: 150px;
  object-fit: cover;
  display: block;
}
.wiki-preview-inner {
  padding: 12px 14px 13px;
}
.wiki-preview-head {
  display: flex;
  align-items: flex-start;
  justify-content: space-between;
  gap: 8px;
  margin-bottom: 6px;
}
.wiki-preview-badge {
  font-size: 10.5px;
  font-weight: 700;
  letter-spacing: 0.04em;
  text-transform: uppercase;
  color: var(--accent);
  background: var(--accent-dim);
  padding: 2px 7px;
  border-radius: 999px;
  display: inline-block;
  margin-bottom: 4px;
}
.wiki-preview-title {
  margin: 0;
  font-size: 15px;
  line-height: 1.3;
  color: var(--text);
}
.wiki-preview-close {
  width: 28px;
  height: 28px;
  border-radius: 8px;
  border: 1px solid var(--border);
  background: var(--bg);
  color: var(--text-muted);
  font-size: 17px;
  line-height: 1;
  cursor: pointer;
  flex-shrink: 0;
  display: inline-flex;
  align-items: center;
  justify-content: center;
}
.wiki-preview-close:hover { color: var(--text); border-color: var(--accent); }
.wiki-preview-extract {
  margin: 0 0 11px;
  font-size: 13px;
  line-height: 1.55;
  color: var(--text-muted);
}
.wiki-preview-footer {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 8px;
}
.wiki-preview-open {
  padding: 6px 11px;
  font-size: 12.5px;
  font-weight: 600;
  border-radius: 8px;
  background: var(--accent);
  color: #14120f;
  text-decoration: none;
  display: inline-flex;
  align-items: center;
  gap: 5px;
}
.wiki-preview-open:hover { text-decoration: none; filter: brightness(1.06); }
.wiki-preview-note {
  font-size: 11px;
  color: var(--text-soft);
}

/* Yazdırma */
@media print {
  .topbar, .sidebar, .backdrop, .fab-top, .doc-actions, .video-panel, .toc-box, .read-progress, .wiki-preview-card { display: none !important; }
  .main { margin: 0; padding: 0; max-width: none; }
  body { background: #fff; color: #000; }
  .doc-body, .doc-header { border: none; background: #fff; padding: 0; }
}
</style>
</head>
<body>

<header class="topbar">
  <button class="icon-btn menu-btn" id="menuBtn" aria-label="Menü">☰</button>
  <div class="brand" id="brandBtn" title="Ana sayfa">
    <div class="brand-badge">🧭</div>
    <span class="brand-text">Saha El Kitabı</span>
  </div>
  <div class="search-box">
    <span class="search-ico">🔍</span>
    <input type="search" id="searchInput" placeholder="Rehber, malzeme veya transkript ara (örn. reçine, kül, scandi)..." autocomplete="off">
    <button class="clear-btn" id="clearSearchBtn" aria-label="Aramayı temizle">×</button>
  </div>
  <div class="topbar-actions">
    <span class="offline-pill" id="netStatusBadge" title="İnternet bağlantısı yok — gömülü rehberler ve transkriptler çevrimdışı kullanılabilir">📴 Çevrimdışı</span>
    <button class="icon-btn font-btn" id="fontDecBtn" title="Yazıyı küçült">A-</button>
    <button class="icon-btn font-btn" id="fontIncBtn" title="Yazıyı büyüt">A+</button>
    <button class="icon-btn" id="themeBtn" title="Tema değiştir">☀️</button>
  </div>
</header>
<div class="read-progress" id="readProgress"></div>

<div class="new-guide-banner" id="newGuideBanner" role="status" aria-live="polite" hidden></div>

<div class="backdrop" id="backdrop"></div>

<div class="shell">
  <aside class="sidebar" id="sidebar"></aside>
  <main class="main" id="main"></main>
</div>

<button class="fab-top" id="fabTop" title="Yukarı çık">↑</button>
<div class="lightbox" id="lightbox"><img id="lightboxImg" alt="Büyütülmüş görsel"></div>
<div class="wiki-preview-card" id="wikiPreviewCard" role="dialog" aria-label="Wikipedia Önizleme Kartı" aria-hidden="true"></div>

<script id="handbook-data" type="application/json">__DATA_JSON__</script>
<script>
(function () {
  "use strict";

  const DATA = JSON.parse(document.getElementById("handbook-data").textContent);
  const catMap = Object.fromEntries(DATA.categories.map(c => [c.id, c]));
  const docMap = Object.fromEntries(DATA.docs.map(d => [d.id, d]));
  const vidMap = Object.fromEntries(DATA.videos.map(v => [v.id, v]));

  // Durum
  const state = {
    view: "home", // home | doc | videos | favorites | search
    activeDocId: null,
    activeCategory: null,
    activeTag: null,
    searchQuery: "",
    highlightQuery: "",
    favs: new Set(JSON.parse(localStorage.getItem("saha_favs") || "[]")),
    fontSize: parseFloat(localStorage.getItem("saha_font") || "16.5"),
    theme: localStorage.getItem("saha_theme") || "dark",
    lastDocId: localStorage.getItem("saha_last_doc") || null,
  };

  // Türkçe duyarsız arama normalizasyonu
  const TR_MAP = {
    "İ":"i","I":"i","ı":"i","Ş":"s","ş":"s","Ğ":"g","ğ":"g",
    "Ç":"c","ç":"c","Ö":"o","ö":"o","Ü":"u","ü":"u",
    "Â":"a","â":"a","Î":"i","î":"i","Û":"u","û":"u"
  };
  function normTR(str) {
    if (!str) return "";
    return str.replace(/[İIıŞşĞğÇçÖöÜüÂâÎîÛû]/g, ch => TR_MAP[ch] || ch).toLowerCase();
  }
  function escapeHtml(s) {
    return (s || "").replace(/[&<>"']/g, m => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[m]));
  }
  function escapeRegExp(s) {
    return s.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  }

  // Ön-indeksleme (anlık arama + başlık->rehber URL hash yönlendirmesi için)
  const headingToDocId = Object.create(null);
  DATA.docs.forEach(d => {
    d._nTitle = normTR(d.title);
    d._nTags = normTR(d.tags.join(" "));
    d._nCat = normTR(catMap[d.category]?.name || "");
    d._nText = normTR(d.plainText);
    (d.toc || []).forEach(item => {
      if (item.id) headingToDocId[item.id] = d.id;
    });
    const hRe = /<h[1-6]\s+id="([^"]+)"/g;
    let hm;
    while ((hm = hRe.exec(d.html)) !== null) {
      headingToDocId[hm[1]] = d.id;
    }
  });

  function formatDuration(totalSec) {
    const s = Math.max(0, Math.round(Number(totalSec) || 0));
    if (!s) return "";
    const hrs = Math.floor(s / 3600);
    const mins = Math.floor((s % 3600) / 60);
    const secs = s % 60;
    if (hrs > 0) {
      return `${hrs}:${String(mins).padStart(2, "0")}:${String(secs).padStart(2, "0")}`;
    }
    return `${mins}:${String(secs).padStart(2, "0")}`;
  }

  function parseSrtCues(srtText) {
    if (!srtText) return [];
    const blocks = srtText.replace(/\ufeff/g, "").replace(/\r\n/g, "\n").replace(/\r/g, "\n").trim().split(/\n\s*\n/);
    const cues = [];
    const timeRe = /(?:(\d{1,2}):)?(\d{1,2}):(\d{2})[.,](\d{1,3})\s*-->\s*(?:(\d{1,2}):)?(\d{1,2}):(\d{2})[.,](\d{1,3})/;
    for (const blk of blocks) {
      const lines = blk.split("\n").map(l => l.trim()).filter(Boolean);
      if (lines.length < 2) continue;
      let tIdx = 0;
      let m = timeRe.exec(lines[0]);
      if (!m && lines.length >= 2) {
        m = timeRe.exec(lines[1]);
        tIdx = 1;
      }
      if (!m) continue;
      const sH = m[1] ? parseInt(m[1], 10) : 0;
      const sM = parseInt(m[2], 10);
      const sS = parseInt(m[3], 10);
      const sMs = parseInt(String(m[4]).padEnd(3, "0").slice(0, 3), 10);
      const eH = m[5] ? parseInt(m[5], 10) : 0;
      const eM = parseInt(m[6], 10);
      const eS = parseInt(m[7], 10);
      const eMs = parseInt(String(m[8]).padEnd(3, "0").slice(0, 3), 10);

      const start = sH * 3600 + sM * 60 + sS + sMs / 1000;
      const end = Math.max(start + 0.4, eH * 3600 + eM * 60 + eS + eMs / 1000);
      const startSec = Math.floor(start);
      const text = lines.slice(tIdx + 1).join(" ").replace(/\s+/g, " ").trim();
      if (!text) continue;
      const label = sH > 0
        ? `${sH}:${String(sM).padStart(2, "0")}:${String(sS).padStart(2, "0")}`
        : `${String(sM).padStart(2, "0")}:${String(sS).padStart(2, "0")}`;
      cues.push({ start, end, startSec, label, text });
    }
    return cues;
  }

  function findActiveCueIndex(cues, currentTime) {
    if (!cues || !cues.length || typeof currentTime !== "number" || currentTime < 0) return -1;
    let lo = 0;
    let hi = cues.length - 1;
    let cand = -1;
    while (lo <= hi) {
      const mid = (lo + hi) >> 1;
      if (cues[mid].start <= currentTime + 0.08) {
        cand = mid;
        lo = mid + 1;
      } else {
        hi = mid - 1;
      }
    }
    if (cand !== -1 && currentTime <= cues[cand].end + 0.25) {
      return cand;
    }
    return -1;
  }

  DATA.videos.forEach(v => {
    v._nTitle = normTR((v.title || "") + " " + (v.localStem || ""));
    v._nCat = normTR(catMap[v.category]?.name || "");
    v._parsedSubs = (v.subtitles || []).map(s => ({
      ...s,
      cues: parseSrtCues(s.srt),
    }));
    v._trSub = v._parsedSubs.find(s => s.lang === "tr" && s.cues.length > 0) || null;
    const transParts = v.transcripts.map(t => t.text);
    if (!transParts.length && v._parsedSubs.length) {
      v._parsedSubs.forEach(ps => transParts.push(ps.cues.map(c => c.text).join(" ")));
    }
    v._transcriptAll = transParts.join("\n\n");
    v._nTrans = normTR(v._transcriptAll);
  });

  // Tema & font ayarları
  function applyTheme() {
    document.documentElement.setAttribute("data-theme", state.theme);
    const tb = document.getElementById("themeBtn");
    tb.textContent = state.theme === "dark" ? "☀️" : "🌙";
    tb.title = state.theme === "dark" ? "Aydınlık kâğıt teması" : "Saha koyu teması";
    localStorage.setItem("saha_theme", state.theme);
  }
  function applyFont() {
    state.fontSize = Math.max(13.5, Math.min(22, state.fontSize));
    document.documentElement.style.setProperty("--font-size", state.fontSize + "px");
    localStorage.setItem("saha_font", String(state.fontSize));
  }
  function saveFavs() {
    localStorage.setItem("saha_favs", JSON.stringify([...state.favs]));
  }

  // Sidebar
  const sidebarEl = document.getElementById("sidebar");
  const mainEl = document.getElementById("main");
  if ("scrollRestoration" in history) {
    history.scrollRestoration = "manual";
  }
  window.scrollTo(0, 0);
  const backdropEl = document.getElementById("backdrop");

  function closeDrawer() {
    sidebarEl.classList.remove("open");
    backdropEl.classList.remove("show");
  }

  function renderSidebar() {
    let html = `
      <div class="nav-quick">
        <button class="nav-pill ${state.view === "home" && !state.activeCategory ? "active" : ""}" data-nav="home">🏠 Ana Sayfa</button>
        <button class="nav-pill ${state.view === "videos" ? "active" : ""}" data-nav="videos">🎬 Videolar (${DATA.videos.length})</button>
        <button class="nav-pill ${state.view === "favorites" ? "active" : ""}" data-nav="favorites">⭐ Kayıtlı (${state.favs.size})</button>
        <button class="nav-pill" data-nav="last" ${state.lastDocId && docMap[state.lastDocId] ? "" : "disabled style='opacity:.45;cursor:default'"}>🕘 Son Okunan</button>
      </div>
    `;

    DATA.categories.forEach(cat => {
      const docsInCat = DATA.docs.filter(d => d.category === cat.id);
      if (!docsInCat.length) return;
      html += `<div class="side-group">
        <button class="side-cat-btn" data-cat="${cat.id}">
          <span>${cat.icon} ${escapeHtml(cat.name)}</span>
          <span>${docsInCat.length}</span>
        </button>`;
      docsInCat.forEach(d => {
        const isAct = state.view === "doc" && state.activeDocId === d.id;
        const favDot = state.favs.has(d.id) ? `<span class="fav-dot">★</span>` : "";
        html += `<button class="side-doc-btn ${isAct ? "active" : ""}" data-doc="${d.id}">
          <span>${escapeHtml(d.title)}</span>${favDot}
        </button>`;
      });
      html += `</div>`;
    });

    sidebarEl.innerHTML = html;

    sidebarEl.querySelectorAll("[data-nav]").forEach(btn => {
      btn.addEventListener("click", () => {
        const nav = btn.dataset.nav;
        if (nav === "home") {
          state.view = "home";
          state.activeCategory = null;
          state.activeTag = null;
          state.highlightQuery = "";
        } else if (nav === "videos") {
          state.view = "videos";
          state.activeCategory = null;
        } else if (nav === "favorites") {
          state.view = "favorites";
        } else if (nav === "last" && state.lastDocId && docMap[state.lastDocId]) {
          openDoc(state.lastDocId);
          return;
        }
        closeDrawer();
        render();
        window.scrollTo({ top: 0 });
      });
    });

    sidebarEl.querySelectorAll("[data-cat]").forEach(btn => {
      btn.addEventListener("click", () => {
        state.view = "home";
        state.activeCategory = btn.dataset.cat;
        state.activeTag = null;
        closeDrawer();
        render();
        window.scrollTo({ top: 0 });
      });
    });

    sidebarEl.querySelectorAll("[data-doc]").forEach(btn => {
      btn.addEventListener("click", () => {
        openDoc(btn.dataset.doc, "");
        closeDrawer();
      });
    });
  }

  // Vurgulama yardımcıları
  function trCharRegex(normChar) {
    const groups = {
      a: "[aâAÂ]", c: "[cçCÇ]", g: "[gğGĞ]", i: "[iıİIîÎ]",
      o: "[oöOÖ]", s: "[sşSŞ]", u: "[uüUÜûÛ]"
    };
    return groups[normChar] || escapeRegExp(normChar);
  }
  function buildTrRegex(tokens) {
    const parts = tokens
      .filter(t => t.length >= 2)
      .map(t => Array.from(t).map(trCharRegex).join(""));
    if (!parts.length) return null;
    return new RegExp("(" + parts.join("|") + ")", "gi");
  }

  function highlightSnippet(text, query) {
    const tokens = normTR(query).split(/\s+/).filter(Boolean);
    if (!tokens.length) return escapeHtml(text.slice(0, 200));
    const nText = normTR(text);
    let idx = -1;
    for (const tk of tokens) {
      const i = nText.indexOf(tk);
      if (i !== -1 && (idx === -1 || i < idx)) idx = i;
    }
    const start = Math.max(0, idx - 65);
    const end = Math.min(text.length, (idx === -1 ? 0 : idx) + 165);
    let chunk = text.slice(start, end).replace(/\s+/g, " ").trim();
    if (start > 0) chunk = "…" + chunk;
    if (end < text.length) chunk = chunk + "…";
    let safe = escapeHtml(chunk);
    const rx = buildTrRegex(tokens);
    if (rx) safe = safe.replace(rx, "<mark>$1</mark>");
    return safe;
  }

  function highlightInElement(container, query) {
    const tokens = normTR(query).split(/\s+/).filter(t => t.length >= 2);
    const rx = buildTrRegex(tokens);
    if (!rx) return 0;
    let count = 0;
    const walker = document.createTreeWalker(container, NodeFilter.SHOW_TEXT, {
      acceptNode(node) {
        if (!node.nodeValue.trim()) return NodeFilter.FILTER_REJECT;
        const p = node.parentElement;
        if (!p || ["SCRIPT", "STYLE", "MARK"].includes(p.tagName)) return NodeFilter.FILTER_REJECT;
        return NodeFilter.FILTER_ACCEPT;
      }
    });
    const nodes = [];
    while (walker.nextNode()) nodes.push(walker.currentNode);
    for (const node of nodes) {
      const txt = node.nodeValue;
      rx.lastIndex = 0;
      if (!rx.test(txt)) continue;
      rx.lastIndex = 0;
      const frag = document.createDocumentFragment();
      let lastIdx = 0;
      let m;
      while ((m = rx.exec(txt)) !== null) {
        if (m.index > lastIdx) frag.appendChild(document.createTextNode(txt.slice(lastIdx, m.index)));
        const mk = document.createElement("mark");
        mk.textContent = m[0];
        frag.appendChild(mk);
        lastIdx = rx.lastIndex;
        count++;
      }
      if (lastIdx < txt.length) frag.appendChild(document.createTextNode(txt.slice(lastIdx)));
      node.parentNode.replaceChild(frag, node);
    }
    return count;
  }

  function isOffline() {
    return typeof navigator !== "undefined" && navigator.onLine === false;
  }

  function getTopbarOffset() {
    const tb = document.querySelector(".topbar");
    return (tb ? tb.getBoundingClientRect().height : 62) + 16;
  }

  function scrollElementBelowTopbar(el, smooth) {
    if (!el) return;
    const computeTop = () => Math.max(0, window.scrollY + el.getBoundingClientRect().top - getTopbarOffset());
    window.scrollTo({ top: computeTop(), behavior: smooth ? "smooth" : "auto" });
    // Doğrulama: kaydırma veya görsel/font yerleşimi sonrasında hedef başlık sapmışsa hassas hizala
    setTimeout(() => {
      if (!document.body.contains(el)) return;
      const delta = el.getBoundingClientRect().top - getTopbarOffset();
      if (Math.abs(delta) > 14) {
        window.scrollTo({ top: Math.max(0, window.scrollY + delta), behavior: "auto" });
      }
      el.classList.remove("heading-flash");
      void el.offsetWidth;
      el.classList.add("heading-flash");
    }, smooth ? 420 : 60);
  }

  function renderFacadeInnerHtml(v) {
    const durStr = formatDuration(v.duration);
    return `<div class="yt-facade" data-play-facade="${v.id}" role="button" tabindex="0" aria-label="${escapeHtml(v.title)} videosunu oynat">
      <img class="yt-facade-img" src="https://i.ytimg.com/vi/${escapeHtml(v.youtubeId)}/hqdefault.jpg" alt="${escapeHtml(v.title)}" loading="lazy" referrerpolicy="no-referrer" onerror="this.style.display='none'">
      <div class="yt-facade-play" aria-hidden="true">▶</div>
      ${durStr ? `<span class="yt-facade-dur">${escapeHtml(durStr)}</span>` : ""}
    </div>`;
  }

  function renderOfflineVideoNoticeHtml() {
    return `<div class="offline-video-notice">
      <span style="font-size:18px;line-height:1.2">📴</span>
      <div>
        <strong>Çevrimdışı moddasınız</strong> — YouTube video oynatıcısı internet bağlantısı gerektirir.
        Aşağıdaki gömülü Türkçe transkript çevrimdışı okuma için otomatik olarak açıldı.
      </div>
    </div>`;
  }

  function autoExpandTurkishTranscript(cardEl) {
    if (!cardEl) return null;
    const trDet = cardEl.querySelector('details.transcript-box[data-trans-lang="tr"]')
      || cardEl.querySelector("details.transcript-box");
    if (trDet) trDet.open = true;
    return trDet;
  }

  // YouTube IFrame API tembel (lazy) yükleyici ve aktif oynatıcı yöneticisi
  const activePlayers = Object.create(null);
  const liveSubEnabledByVid = Object.create(null);
  let ytApiPromise = null;

  function isLiveSubOpen(vidId) {
    return liveSubEnabledByVid[vidId] !== false;
  }

  function ensureYouTubeIframeApi(timeoutMs) {
    if (window.YT && typeof window.YT.Player === "function") {
      return Promise.resolve(window.YT);
    }
    if (ytApiPromise) return ytApiPromise;
    const waitMs = timeoutMs || 4200;
    ytApiPromise = new Promise((resolve, reject) => {
      let settled = false;
      const finishOk = () => {
        if (!settled && window.YT && typeof window.YT.Player === "function") {
          settled = true;
          clearTimeout(timer);
          clearInterval(pollIv);
          resolve(window.YT);
        }
      };
      const finishErr = err => {
        if (!settled) {
          settled = true;
          clearTimeout(timer);
          clearInterval(pollIv);
          ytApiPromise = null;
          reject(err);
        }
      };

      const timer = setTimeout(() => finishErr(new Error("YT IFrame API timeout")), waitMs);
      const pollIv = setInterval(finishOk, 100);

      const prevCb = window.onYouTubeIframeAPIReady;
      window.onYouTubeIframeAPIReady = function () {
        if (typeof prevCb === "function") {
          try { prevCb(); } catch (_) {}
        }
        finishOk();
      };

      if (!document.getElementById("yt-iframe-api-script")) {
        const sc = document.createElement("script");
        sc.id = "yt-iframe-api-script";
        sc.src = "https://www.youtube.com/iframe_api";
        sc.async = true;
        sc.onerror = () => finishErr(new Error("YT IFrame API script error"));
        document.head.appendChild(sc);
      }
    });
    return ytApiPromise;
  }

  function destroyPlayer(vidId) {
    const entry = activePlayers[vidId];
    if (!entry) return;
    delete activePlayers[vidId];
    if (entry.pollTimer) clearInterval(entry.pollTimer);
    if (entry.fallbackTimer) clearTimeout(entry.fallbackTimer);
    if (entry.player && typeof entry.player.destroy === "function") {
      try { entry.player.destroy(); } catch (_) {}
    }
  }

  function destroyAllPlayers() {
    Object.keys(activePlayers).forEach(destroyPlayer);
  }

  function updateLiveSubBarText(vidId, text, isIdle) {
    const bar = document.getElementById("sub-bar-" + vidId);
    if (!bar) return;
    const span = bar.querySelector(".live-sub-text");
    if (!span) return;
    span.textContent = text;
    span.classList.toggle("idle", Boolean(isIdle));
  }

  function syncLiveSubAtTime(vObj, currentTime) {
    if (!vObj || !vObj._trSub || !isLiveSubOpen(vObj.id)) return -1;
    const idx = findActiveCueIndex(vObj._trSub.cues, currentTime);
    const txt = idx >= 0 ? vObj._trSub.cues[idx].text : "";
    updateLiveSubBarText(vObj.id, txt, false);
    return idx;
  }

  function renderLiveSubPanelHtml(v) {
    if (!v._trSub) return "";
    const open = isLiveSubOpen(v.id);
    return `<div class="live-sub-panel" id="sub-panel-${v.id}">
      <div class="live-sub-bar" id="sub-bar-${v.id}" aria-live="polite" style="${open ? "" : "display:none"}">
        <span class="live-sub-text idle">▶ Videoyu başlattığınızda Türkçe altyazı burada canlı senkronize görünür.</span>
      </div>
      <div class="live-sub-toolbar">
        <button type="button" class="btn live-sub-toggle ${open ? "active" : ""}" data-toggle-livesub="${v.id}" aria-pressed="${open ? "true" : "false"}">TR Altyazı Şeridi: ${open ? "Açık" : "Kapalı"}</button>
        <span class="live-sub-meta">🇹🇷 ${v._trSub.cues.length} satır gömülü TR SRT ile anlık senkron</span>
      </div>
    </div>`;
  }

  function renderPlayerStageHtml(v, offlineNow) {
    if (offlineNow) return renderOfflineVideoNoticeHtml();
    return `<div class="yt-frame-slot" id="yt-slot-${v.id}">${renderFacadeInnerHtml(v)}</div>${renderLiveSubPanelHtml(v)}`;
  }

  // Video kartı render
  function renderVideoCard(v, openTranscriptQuery) {
    const cat = catMap[v.category];
    const hasYt = Boolean(v.youtubeId);
    const offlineNow = isOffline();
    const durStr = formatDuration(v.duration);

    const subsHtml = v.subtitles.length
      ? v.subtitles.map((s, idx) => `<button type="button" class="btn" data-dl-sub="${v.id}" data-dl-idx="${idx}">⬇ ${escapeHtml(s.label || s.lang.toUpperCase())} SRT</button>`).join("")
      : "";

    let transHtml = "";
    if (v._parsedSubs && v._parsedSubs.length) {
      const rx = openTranscriptQuery ? buildTrRegex(normTR(openTranscriptQuery).split(/\s+/).filter(t => t.length >= 2)) : null;
      transHtml = v._parsedSubs.map(ps => {
        const shouldOpen = Boolean(openTranscriptQuery) || (offlineNow && ps.lang === "tr");
        const langTitle = ps.label || (ps.lang === "tr" ? "Türkçe" : ps.lang.toUpperCase());
        const cueRows = ps.cues.map(cue => {
          let safeTxt = escapeHtml(cue.text);
          if (rx) safeTxt = safeTxt.replace(rx, "<mark>$1</mark>");
          return `<button type="button" class="cue-line" data-seek-vid="${v.id}" data-seek-sec="${cue.start.toFixed(2)}" title="Videoda ${cue.label} saniyesine git">
            <span class="cue-time">[${cue.label}]</span>
            <span>${safeTxt}</span>
          </button>`;
        }).join("");
        return `<details class="transcript-box" data-trans-lang="${escapeHtml(ps.lang)}" ${shouldOpen ? "open" : ""}>
          <summary>📄 Zaman Damgalı Transkript — ${escapeHtml(langTitle)} (${ps.cues.length} satır • satıra tıkla &amp; o saniyeye git)</summary>
          <div class="cue-list">${cueRows}</div>
        </details>`;
      }).join("");
    } else if (v.transcripts.length) {
      transHtml = v.transcripts.map((t, idx) => {
        const isTr = /\btr\.txt$/i.test(t.name) || idx === 0;
        const shouldOpen = Boolean(openTranscriptQuery) || (offlineNow && isTr);
        const body = openTranscriptQuery
          ? t.text.split(/\n+/).filter(Boolean).map(p => `<p style="margin:0 0 8px">${highlightSnippet(p, openTranscriptQuery)}</p>`).join("")
          : escapeHtml(t.text);
        return `<details class="transcript-box" data-trans-lang="${isTr ? "tr" : "en"}" ${shouldOpen ? "open" : ""}>
          <summary>📄 Transkript: ${escapeHtml(t.name)} (gömülü, aranabilir)</summary>
          <div class="transcript-text">${body}</div>
        </details>`;
      }).join("");
    }

    const badgeParts = [];
    if (cat) badgeParts.push(cat.icon + " " + escapeHtml(cat.name));
    if (durStr) badgeParts.push("⏱ " + escapeHtml(durStr));
    badgeParts.push(hasYt ? (offlineNow ? "📴 Çevrimdışı" : "YouTube") : "Eşleşme Yok");

    const playerInner = hasYt ? renderPlayerStageHtml(v, offlineNow) : "";

    return `<div class="video-card" id="${v.id}">
      <div class="video-head">
        <h3>🎬 ${escapeHtml(v.title)}</h3>
        <span class="mini-tag">${badgeParts.join(" • ")}</span>
      </div>
      <div style="display:flex;flex-wrap:wrap;gap:8px;margin-top:6px;">
        ${hasYt
          ? `<button type="button" class="btn primary" data-toggle-player="${v.id}">▶ Sayfada Oynat</button>
             <a class="btn" href="https://www.youtube.com/watch?v=${escapeHtml(v.youtubeId)}" target="_blank" rel="noopener">▶ YouTube'da Aç</a>`
          : `<span class="mini-tag" style="padding:6px 10px">ℹ️ Bu video yalnızca yerel sunum olarak üretildi (YouTube bağlantısı yok).</span>`}
        ${subsHtml}
      </div>
      ${hasYt ? `<div class="video-player-wrap" id="wrap-${v.id}" data-player-state="${offlineNow ? "offline" : "facade"}">${playerInner}</div>` : ""}
      ${transHtml}
    </div>`;
  }

  function downloadEmbeddedSubtitle(vidId, idx) {
    const vObj = vidMap[vidId];
    const sub = vObj && vObj.subtitles && vObj.subtitles[idx];
    if (!sub || !sub.srt) return;
    const blob = new Blob([sub.srt], { type: "text/plain;charset=utf-8" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = sub.name || `${vObj.title}.srt`;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  }

  function mountPlainFallbackIframe(vObj, slotEl, startSec) {
    const params = new URLSearchParams({
      autoplay: "1",
      rel: "0",
      cc_load_policy: "1",
      cc_lang_pref: "tr",
      hl: "tr",
      playsinline: "1",
    });
    if (typeof startSec === "number" && startSec > 0) {
      params.set("start", String(Math.floor(startSec)));
    }
    const iframe = document.createElement("iframe");
    iframe.className = "video-yt-frame";
    iframe.src = `https://www.youtube-nocookie.com/embed/${encodeURIComponent(vObj.youtubeId)}?${params.toString()}`;
    iframe.title = vObj.title;
    iframe.setAttribute("referrerpolicy", "strict-origin-when-cross-origin");
    iframe.setAttribute("allow", "accelerometer; autoplay; clipboard-write; encrypted-media; gyroscope; picture-in-picture; web-share");
    iframe.setAttribute("allowfullscreen", "");
    slotEl.innerHTML = "";
    slotEl.appendChild(iframe);
    if (vObj._trSub) {
      updateLiveSubBarText(
        vObj.id,
        "Yerleşik oynatıcı yedeği aktif — zaman damgalı Türkçe metni aşağıdaki transkriptten tıklayarak takip edebilirsiniz.",
        true
      );
    }
  }

  function playYouTubeVideo(vObj, startSec) {
    if (!vObj || !vObj.youtubeId) return;
    const card = document.getElementById(vObj.id);
    const wrap = document.getElementById("wrap-" + vObj.id);
    const toggleBtn = card ? card.querySelector(`[data-toggle-player="${vObj.id}"]`) : null;
    if (!wrap) return;

    const exactSec = typeof startSec === "number" && startSec > 0 ? startSec : 0;
    const targetSec = Math.floor(exactSec);

    if (isOffline()) {
      destroyPlayer(vObj.id);
      wrap.innerHTML = renderOfflineVideoNoticeHtml();
      wrap.dataset.playerState = "offline";
      if (toggleBtn) toggleBtn.textContent = "▶ Sayfada Oynat";
      const det = autoExpandTurkishTranscript(card);
      if (det) scrollElementBelowTopbar(det, true);
      return;
    }

    // Oynatıcı zaten açıksa iframe'i yeniden yüklemeden doğrudan seekTo ile atla
    const existing = activePlayers[vObj.id];
    if (existing && wrap.dataset.playerState === "playing") {
      if (existing.ready && existing.player && typeof existing.player.seekTo === "function") {
        existing.player.seekTo(exactSec, true);
        if (typeof existing.player.playVideo === "function") {
          existing.player.playVideo();
        }
        existing.lastCueIdx = syncLiveSubAtTime(vObj, exactSec + 0.02);
        return;
      }
      if (!existing.fallbackMode) {
        existing.pendingSeekSec = exactSec;
        syncLiveSubAtTime(vObj, exactSec + 0.02);
        return;
      }
      const slotExisting = document.getElementById("yt-slot-" + vObj.id);
      if (slotExisting) {
        mountPlainFallbackIframe(vObj, slotExisting, targetSec);
        return;
      }
    }

    destroyPlayer(vObj.id);

    // Çevrimdışı görünümünden çıkıldıysa sahneyi yeniden kur
    let slotEl = document.getElementById("yt-slot-" + vObj.id);
    if (!slotEl) {
      wrap.innerHTML = renderPlayerStageHtml(vObj, false);
      bindLiveSubToggle(wrap);
      slotEl = document.getElementById("yt-slot-" + vObj.id);
    }
    if (!slotEl) return;

    wrap.dataset.playerState = "playing";
    if (toggleBtn) toggleBtn.textContent = "⏹ Oynatıcıyı Gizle";
    if (vObj._trSub) {
      if (exactSec > 0) {
        syncLiveSubAtTime(vObj, exactSec + 0.02);
      } else {
        updateLiveSubBarText(vObj.id, "Oynatıcı yükleniyor…", true);
      }
    }

    const mountId = "yt-mount-" + vObj.id;
    slotEl.innerHTML = `<div id="${mountId}"></div>`;

    const entry = {
      player: null,
      ready: false,
      fallbackMode: false,
      pendingSeekSec: exactSec > 0 ? exactSec : null,
      lastCueIdx: -2,
      pollTimer: null,
      fallbackTimer: null,
    };
    activePlayers[vObj.id] = entry;

    const activateFallback = () => {
      if (activePlayers[vObj.id] !== entry || entry.ready || entry.fallbackMode) return;
      entry.fallbackMode = true;
      if (entry.pollTimer) { clearInterval(entry.pollTimer); entry.pollTimer = null; }
      if (entry.fallbackTimer) { clearTimeout(entry.fallbackTimer); entry.fallbackTimer = null; }
      if (entry.player && typeof entry.player.destroy === "function") {
        try { entry.player.destroy(); } catch (_) {}
      }
      entry.player = null;
      const curSlot = document.getElementById("yt-slot-" + vObj.id);
      if (curSlot) {
        mountPlainFallbackIframe(vObj, curSlot, entry.pendingSeekSec || targetSec);
      }
    };

    entry.fallbackTimer = setTimeout(activateFallback, 5200);

    ensureYouTubeIframeApi(4200).then(YT => {
      if (activePlayers[vObj.id] !== entry || entry.fallbackMode) return;
      const mountNode = document.getElementById(mountId);
      if (!mountNode) return;

      const playerVars = {
        rel: 0,
        cc_load_policy: vObj._trSub ? 0 : 1,
        hl: "tr",
        playsinline: 1,
        autoplay: 1,
      };
      if (targetSec > 0) {
        playerVars.start = targetSec;
      }
      if (location.protocol === "http:" || location.protocol === "https:") {
        playerVars.origin = location.origin;
      }

      try {
        entry.player = new YT.Player(mountId, {
          host: "https://www.youtube-nocookie.com",
          videoId: vObj.youtubeId,
          width: "100%",
          height: "100%",
          playerVars,
          events: {
            onReady: ev => {
              if (activePlayers[vObj.id] !== entry || entry.fallbackMode) return;
              entry.ready = true;
              if (entry.fallbackTimer) {
                clearTimeout(entry.fallbackTimer);
                entry.fallbackTimer = null;
              }
              try {
                const ifr = ev.target && typeof ev.target.getIframe === "function" ? ev.target.getIframe() : null;
                if (ifr) {
                  ifr.classList.add("video-yt-frame");
                  ifr.setAttribute("referrerpolicy", "strict-origin-when-cross-origin");
                  ifr.setAttribute("allowfullscreen", "");
                }
              } catch (_) {}

              if (entry.pendingSeekSec !== null && entry.pendingSeekSec > 0) {
                const sk = entry.pendingSeekSec;
                entry.pendingSeekSec = null;
                try { ev.target.seekTo(sk, true); } catch (_) {}
              }
              try { ev.target.playVideo(); } catch (_) {}

              if (vObj._trSub) {
                const initT = typeof ev.target.getCurrentTime === "function" ? ev.target.getCurrentTime() : targetSec;
                entry.lastCueIdx = syncLiveSubAtTime(vObj, initT);
                entry.pollTimer = setInterval(() => {
                  if (activePlayers[vObj.id] !== entry || !document.body.contains(wrap)) {
                    destroyPlayer(vObj.id);
                    return;
                  }
                  if (!isLiveSubOpen(vObj.id)) return;
                  let curT = -1;
                  try {
                    curT = typeof entry.player.getCurrentTime === "function" ? entry.player.getCurrentTime() : -1;
                  } catch (_) {
                    return;
                  }
                  const idx = findActiveCueIndex(vObj._trSub.cues, curT);
                  if (idx !== entry.lastCueIdx) {
                    entry.lastCueIdx = idx;
                    updateLiveSubBarText(vObj.id, idx >= 0 ? vObj._trSub.cues[idx].text : "", false);
                  }
                }, 250);
              }
            },
            onError: () => {
              activateFallback();
            },
          },
        });
      } catch (_) {
        activateFallback();
      }
    }).catch(() => {
      activateFallback();
    });
  }

  function resetVideoToFacade(vObj) {
    if (!vObj || !vObj.youtubeId) return;
    destroyPlayer(vObj.id);
    const card = document.getElementById(vObj.id);
    const wrap = document.getElementById("wrap-" + vObj.id);
    const toggleBtn = card ? card.querySelector(`[data-toggle-player="${vObj.id}"]`) : null;
    if (!wrap) return;
    if (isOffline()) {
      wrap.innerHTML = renderOfflineVideoNoticeHtml();
      wrap.dataset.playerState = "offline";
      autoExpandTurkishTranscript(card);
    } else {
      wrap.innerHTML = renderPlayerStageHtml(vObj, false);
      wrap.dataset.playerState = "facade";
      bindFacadeTriggers(wrap);
      bindLiveSubToggle(wrap);
    }
    if (toggleBtn) toggleBtn.textContent = "▶ Sayfada Oynat";
  }

  function bindFacadeTriggers(container) {
    container.querySelectorAll("[data-play-facade]").forEach(fac => {
      const trigger = () => {
        const vObj = vidMap[fac.dataset.playFacade];
        if (vObj) playYouTubeVideo(vObj, 0);
      };
      fac.addEventListener("click", trigger);
      fac.addEventListener("keydown", e => {
        if (e.key === "Enter" || e.key === " ") {
          e.preventDefault();
          trigger();
        }
      });
    });
  }

  function bindLiveSubToggle(container) {
    container.querySelectorAll("[data-toggle-livesub]").forEach(btn => {
      btn.addEventListener("click", () => {
        const vidId = btn.dataset.toggleLivesub;
        const vObj = vidMap[vidId];
        const nextOpen = !isLiveSubOpen(vidId);
        liveSubEnabledByVid[vidId] = nextOpen;
        btn.classList.toggle("active", nextOpen);
        btn.setAttribute("aria-pressed", nextOpen ? "true" : "false");
        btn.textContent = "TR Altyazı Şeridi: " + (nextOpen ? "Açık" : "Kapalı");
        const bar = document.getElementById("sub-bar-" + vidId);
        if (bar) {
          bar.style.display = nextOpen ? "" : "none";
        }
        if (nextOpen && vObj && activePlayers[vidId] && activePlayers[vidId].ready && activePlayers[vidId].player) {
          try {
            const t = activePlayers[vidId].player.getCurrentTime();
            activePlayers[vidId].lastCueIdx = syncLiveSubAtTime(vObj, t);
          } catch (_) {}
        }
      });
    });
  }

  function bindVideoPlayers(root) {
    bindFacadeTriggers(root);
    bindLiveSubToggle(root);

    root.querySelectorAll("[data-toggle-player]").forEach(btn => {
      btn.addEventListener("click", () => {
        const vid = btn.dataset.togglePlayer;
        const wrap = document.getElementById("wrap-" + vid);
        const vObj = vidMap[vid];
        if (!wrap || !vObj) return;
        if (wrap.dataset.playerState === "playing") {
          resetVideoToFacade(vObj);
        } else {
          playYouTubeVideo(vObj, 0);
        }
      });
    });

    root.querySelectorAll("[data-seek-vid]").forEach(btn => {
      btn.addEventListener("click", () => {
        const vid = btn.dataset.seekVid;
        const sec = Number(btn.dataset.seekSec || "0");
        const vObj = vidMap[vid];
        if (!vObj) return;
        const card = document.getElementById(vObj.id);
        if (card) {
          card.querySelectorAll(".cue-line.active").forEach(el => el.classList.remove("active"));
        }
        btn.classList.add("active");
        playYouTubeVideo(vObj, sec);
        const wrap = document.getElementById("wrap-" + vObj.id);
        if (wrap && !isOffline()) {
          scrollElementBelowTopbar(wrap, true);
        }
      });
    });

    root.querySelectorAll("[data-dl-sub]").forEach(btn => {
      btn.addEventListener("click", () => {
        downloadEmbeddedSubtitle(btn.dataset.dlSub, Number(btn.dataset.dlIdx));
      });
    });
  }

  // Doküman kartı render
  function renderDocCard(d) {
    const cat = catMap[d.category];
    const isFav = state.favs.has(d.id);
    const vCount = d.videoIds.length;
    return `<div class="doc-card" data-open-doc="${d.id}">
      <div class="doc-card-top">
        <h3>${escapeHtml(d.title)}</h3>
        <span style="color:var(--accent);font-size:15px">${isFav ? "★" : ""}</span>
      </div>
      <div class="doc-meta">
        <span>${cat ? cat.icon + " " + escapeHtml(cat.name) : ""}</span>
        <span>⏱ ${d.readMin} dk</span>
        ${d.imageCount ? `<span>🖼 ${d.imageCount}</span>` : ""}
        ${vCount ? `<span>🎬 ${vCount} video</span>` : ""}
      </div>
      <div class="doc-tags">
        ${d.tags.slice(0, 4).map(t => `<span class="mini-tag">#${escapeHtml(t)}</span>`).join("")}
      </div>
    </div>`;
  }

  // Görünümler
  function renderHome() {
    destroyAllPlayers();
    const activeCatObj = state.activeCategory ? catMap[state.activeCategory] : null;
    let filtered = DATA.docs;
    if (state.activeCategory) filtered = filtered.filter(d => d.category === state.activeCategory);
    if (state.activeTag) filtered = filtered.filter(d => d.tags.includes(state.activeTag));

    const totalTrans = DATA.videos.filter(v => v.transcripts.length > 0).length;
    const activeCatCount = DATA.categories.filter(c => DATA.docs.some(d => d.category === c.id)).length;

    let html = "";
    if (!state.activeCategory && !state.activeTag) {
      html += `<section class="hero">
        <h1>Saha El Kitabı</h1>
        <p>İnternet olmadan telefon ve bilgisayarda hızlıca açılıp aranabilen, tüm rehber görsellerini ve video transkriptlerini tek dosyada barındıran çevrimdışı başvuru kaynağı.</p>
        <div class="stat-row">
          <span class="stat-chip"><strong>${DATA.docs.length}</strong> rehber</span>
          <span class="stat-chip"><strong>${activeCatCount}</strong> kategori</span>
          <span class="stat-chip"><strong>${DATA.videos.length}</strong> video</span>
          <span class="stat-chip"><strong>${totalTrans}</strong> gömülü transkript</span>
          <span class="stat-chip">Güncelleme: ${escapeHtml(DATA.generatedAt)}</span>
        </div>
      </section>`;

      html += `<div class="section-title"><h2>Kategoriler</h2></div>
      <div class="cat-grid">
        ${DATA.categories.map(c => {
          const cnt = DATA.docs.filter(d => d.category === c.id).length;
          if (!cnt) return "";
          return `<div class="cat-card" data-filter-cat="${c.id}">
            <div class="cat-head"><span class="cat-ico">${c.icon}</span><span class="cat-count">${cnt} rehber</span></div>
            <h3>${escapeHtml(c.name)}</h3>
            <p>${escapeHtml(c.desc)}</p>
          </div>`;
        }).join("")}
      </div>`;
    } else {
      html += `<div class="search-summary">
        <span>
          ${activeCatObj ? `${activeCatObj.icon} <strong>${escapeHtml(activeCatObj.name)}</strong>` : ""}
          ${state.activeTag ? ` • Etiket: <strong>#${escapeHtml(state.activeTag)}</strong>` : ""}
          (${filtered.length} rehber)
        </span>
        <button class="btn" id="resetFiltersBtn">Filtreleri Temizle</button>
      </div>`;
    }

    html += `<div class="section-title"><h2>Etiketlerle Hızlı Filtre</h2></div>
    <div class="tag-bar">
      ${DATA.tags.map(t => `<button class="tag-chip ${state.activeTag === t ? "active" : ""}" data-filter-tag="${escapeHtml(t)}">#${escapeHtml(t)}</button>`).join("")}
    </div>`;

    html += `<div class="section-title"><h2>${activeCatObj ? escapeHtml(activeCatObj.name) + " Rehberleri" : "Tüm Rehberler"} (${filtered.length})</h2></div>
    <div class="doc-grid">
      ${filtered.length ? filtered.map(renderDocCard).join("") : `<div class="empty-state">Bu filtreyle eşleşen rehber bulunamadı.</div>`}
    </div>`;

    mainEl.innerHTML = html;

    mainEl.querySelectorAll("[data-filter-cat]").forEach(el => {
      el.addEventListener("click", () => {
        state.activeCategory = el.dataset.filterCat;
        state.activeTag = null;
        render();
        window.scrollTo({ top: 0 });
      });
    });
    mainEl.querySelectorAll("[data-filter-tag]").forEach(el => {
      el.addEventListener("click", () => {
        const tag = el.dataset.filterTag;
        state.activeTag = state.activeTag === tag ? null : tag;
        render();
      });
    });
    mainEl.querySelectorAll("[data-open-doc]").forEach(el => {
      el.addEventListener("click", () => openDoc(el.dataset.openDoc, ""));
    });
    const rbtn = document.getElementById("resetFiltersBtn");
    if (rbtn) rbtn.addEventListener("click", () => { state.activeCategory = null; state.activeTag = null; render(); });
  }

  function renderDoc(docId) {
    destroyAllPlayers();
    const d = docMap[docId];
    if (!d) { state.view = "home"; render(); return; }
    const cat = catMap[d.category];
    const isFav = state.favs.has(d.id);
    const idx = DATA.docs.findIndex(x => x.id === d.id);
    const prevDoc = idx > 0 ? DATA.docs[idx - 1] : null;
    const nextDoc = idx < DATA.docs.length - 1 ? DATA.docs[idx + 1] : null;
    const linkedVideos = d.videoIds.map(id => vidMap[id]).filter(Boolean);

    const tocHtml = d.toc.length >= 2
      ? `<details class="toc-box" open>
          <summary>📑 İçindekiler (${d.toc.length} bölüm)</summary>
          <ul class="toc-list">
            ${d.toc.map(item => `<li class="lvl-${item.level}"><a href="#${item.id}">${escapeHtml(item.text)}</a></li>`).join("")}
          </ul>
        </details>`
      : "";

    const audioHtml = d.audioUrl
      ? `<div class="audio-player-card" id="audioPlayerCard">
          <div class="audio-player-top">
            <span class="audio-player-title">🎧 Sesli Dinle</span>
            <div class="audio-controls">
              <button type="button" id="audioBackBtn" title="15 saniye geri">↺ -15 sn</button>
              <button type="button" id="audioPlayBtn" title="Oynat / Duraklat">▶ Oynat</button>
              <button type="button" id="audioFwdBtn" title="15 saniye ileri">+15 sn ↻</button>
              <button type="button" class="active" data-audio-rate="1">1x</button>
              <button type="button" data-audio-rate="1.25">1.25x</button>
              <button type="button" data-audio-rate="1.5">1.5x</button>
            </div>
          </div>
          <audio id="guideAudioEl" controls preload="none" src="${escapeHtml(d.audioUrl)}"></audio>
        </div>`
      : "";

    const sc = d.summaryCards;
    const studyCardsHtml = sc && ((sc.ozet && sc.ozet.length) || (sc.quiz && sc.quiz.length))
      ? `${sc.ozet && sc.ozet.length ? `<details class="study-section" open>
            <summary>⚡ Hızlı Saha Özeti (${sc.ozet.length} madde)</summary>
            <ul>${sc.ozet.map(item => `<li>${escapeHtml(item)}</li>`).join("")}</ul>
          </details>` : ""}
         ${sc.quiz && sc.quiz.length ? `<details class="study-section">
            <summary>🧠 Kendini Test Et (${sc.quiz.length} soru)</summary>
            ${sc.quiz.map((q, qi) => `<details class="quiz-item">
              <summary>${qi + 1}. ${escapeHtml(q.soru)}</summary>
              <div class="quiz-answer">✅ ${escapeHtml(q.cevap)}</div>
            </details>`).join("")}
          </details>` : ""}`
      : "";

    const videosHtml = `<div id="linkedVideosSection"${linkedVideos.length ? "" : ' style="display:none"'}>
           <div class="section-title"><h2>🎬 İlgili Videolar (${linkedVideos.length})</h2></div>
           <div id="linkedVideosGridMount"></div>
         </div>`;

    const hlNotice = state.highlightQuery
      ? `<div class="search-summary">
          <span>Arama vurgusu: <strong>${escapeHtml(state.highlightQuery)}</strong> <span id="hlCount"></span></span>
          <button class="btn" id="clearHlBtn">Vurguyu Temizle</button>
         </div>`
      : "";

    mainEl.innerHTML = `
      <div class="doc-header">
        <div class="doc-crumb">
          <a href="javascript:void(0)" id="crumbHome">Ana Sayfa</a>
          <span>/</span>
          <a href="javascript:void(0)" id="crumbCat">${cat ? cat.icon + " " + escapeHtml(cat.name) : ""}</a>
        </div>
        <h1>${escapeHtml(d.title)}</h1>
        <div class="doc-meta">
          <span>⏱ ~${d.readMin} dk okuma</span>
          <span>📝 ${d.words.toLocaleString("tr-TR")} kelime</span>
          ${d.imageCount ? `<span>🖼 ${d.imageCount} görsel</span>` : ""}
          <span id="docMetaVideoCount"${linkedVideos.length ? "" : ' style="display:none"'}>${linkedVideos.length ? `🎬 ${linkedVideos.length} video` : ""}</span>
        </div>
        <div class="doc-tags" style="margin-top:8px">
          ${d.tags.map(t => `<button class="mini-tag" style="cursor:pointer" data-jump-tag="${escapeHtml(t)}">#${escapeHtml(t)}</button>`).join("")}
        </div>
        <div class="doc-actions">
          <button class="btn ${isFav ? "active" : ""}" id="favToggleBtn">${isFav ? "★ Kayıtlı" : "☆ Kaydet"}</button>
          <button class="btn" id="printBtn">🖨 Yazdır</button>
          <a class="btn" href="${d.sourceUrl}" target="_blank" rel="noopener">📎 Orijinal .docx</a>
        </div>
      </div>

      ${hlNotice}
      ${audioHtml}
      ${tocHtml}

      <article class="doc-body" id="docBody">${d.html}</article>

      <div id="studyCardsMount">${studyCardsHtml}</div>
      ${videosHtml}

      <div class="doc-nav-footer">
        ${prevDoc ? `<button class="btn" data-open-doc="${prevDoc.id}">← ${escapeHtml(prevDoc.title)}</button>` : `<span></span>`}
        ${nextDoc ? `<button class="btn" data-open-doc="${nextDoc.id}">${escapeHtml(nextDoc.title)} →</button>` : `<span></span>`}
      </div>
    `;

    document.getElementById("crumbHome").onclick = () => { state.view = "home"; state.activeCategory = null; state.activeTag = null; render(); };
    document.getElementById("crumbCat").onclick = () => { state.view = "home"; state.activeCategory = d.category; state.activeTag = null; render(); };
    document.getElementById("favToggleBtn").onclick = () => {
      if (state.favs.has(d.id)) state.favs.delete(d.id);
      else state.favs.add(d.id);
      saveFavs();
      renderSidebar();
      renderDoc(d.id);
    };
    document.getElementById("printBtn").onclick = () => window.print();

    // Sesli kitap oynatıcı kontrolleri
    const audioEl = document.getElementById("guideAudioEl");
    const audioPlayBtn = document.getElementById("audioPlayBtn");
    const audioBackBtn = document.getElementById("audioBackBtn");
    const audioFwdBtn = document.getElementById("audioFwdBtn");
    if (audioEl && audioPlayBtn) {
      const syncPlayBtn = () => {
        audioPlayBtn.textContent = audioEl.paused ? "▶ Oynat" : "⏸ Duraklat";
      };
      audioPlayBtn.onclick = () => {
        if (audioEl.paused) audioEl.play().catch(() => {});
        else audioEl.pause();
      };
      audioEl.addEventListener("play", syncPlayBtn);
      audioEl.addEventListener("pause", syncPlayBtn);
      audioEl.addEventListener("ended", syncPlayBtn);
      if (audioBackBtn) audioBackBtn.onclick = () => { audioEl.currentTime = Math.max(0, audioEl.currentTime - 15); };
      if (audioFwdBtn) audioFwdBtn.onclick = () => { audioEl.currentTime = Math.min(audioEl.duration || 1e9, audioEl.currentTime + 15); };
      mainEl.querySelectorAll("[data-audio-rate]").forEach(btn => {
        btn.onclick = () => {
          const r = parseFloat(btn.dataset.audioRate || "1");
          audioEl.playbackRate = r;
          mainEl.querySelectorAll("[data-audio-rate]").forEach(b => b.classList.toggle("active", b === btn));
        };
      });
    }

    // Tüm YouTube videolarını (DOC_META videoIds + #docBody içindeki YouTube <a> linkleri) tek bir
    // birleşik ve tekilleştirilmiş (youtubeId bazlı, sıra koruyarak) 3'lü ızgarada topla.
    const docBodyEl = document.getElementById("docBody");
    const vidByYtId = {};
    DATA.videos.forEach(v => { if (v.youtubeId) vidByYtId[v.youtubeId] = v; });

    const seenYtKeys = new Set();
    const unifiedVideos = [];
    const addUnifiedVideo = (v) => {
      if (!v) return;
      const key = v.youtubeId || v.id;
      if (!key || seenYtKeys.has(key)) return;
      seenYtKeys.add(key);
      unifiedVideos.push(v);
    };

    // 1) DOC_META'dan gelen videoları ekle
    linkedVideos.forEach(addUnifiedVideo);

    const isBulletOrEmpty = (el) => {
      if (!el) return true;
      const txt = (el.textContent || "").replace(/\u00a0/g, " ").trim();
      return /^[\s•·\-–—,:;().]*$/.test(txt);
    };
    const isYtHref = (href) => /youtube\.com\/watch|youtu\.be\/|youtube\.com\/shorts\//i.test(href || "");
    const hasNonYtLink = (el) => {
      if (!el) return false;
      return Array.from(el.querySelectorAll("a[href]")).some(link => !isYtHref(link.getAttribute("href")));
    };
    const isVideoSectionHeading = (el) => {
      if (!el || !/^H[2-4]$/.test(el.tagName)) return false;
      const t = (el.textContent || "").toLocaleLowerCase("tr-TR");
      return t.includes("ilgili videolar") || t.includes("kaynak video") || t.includes("uygulamalı kaynak videolar");
    };

    if (docBodyEl) {
      // Varsa gömülü eski inline video grid sarmalayıcılarını kaldır
      docBodyEl.querySelectorAll(".doc-inline-video-grid").forEach(el => el.remove());

      // 2) #docBody içindeki "İlgili Videolar" / "Kaynak Video" / "Uygulamalı Kaynak Videolar" başlıklarını bul
      const vidHeadings = Array.from(docBodyEl.querySelectorAll("h2, h3, h4")).filter(isVideoSectionHeading);
      const vidSectionEls = new Set();
      vidHeadings.forEach(h => {
        let sib = h.nextElementSibling;
        while (sib && !/^H[2-4]$/.test(sib.tagName)) {
          vidSectionEls.add(sib);
          sib = sib.nextElementSibling;
        }
      });

      // 3) #docBody içindeki tüm YouTube <a> linklerini çıkar, birleşik listeye ekle ve temizle
      const ytLinks = Array.from(docBodyEl.querySelectorAll('a[href*="youtube.com/watch"], a[href*="youtu.be/"], a[href*="youtube.com/shorts/"]'));
      const affectedLists = new Set();
      const affectedPs = new Set();

      ytLinks.forEach(a => {
        const href = a.getAttribute("href") || "";
        const m = href.match(/(?:v=|youtu\.be\/|shorts\/)([A-Za-z0-9_-]{11})/);
        if (m && vidByYtId[m[1]]) {
          addUnifiedVideo(vidByYtId[m[1]]);
        }
        const parentLi = a.closest("li");
        const parentUl = parentLi ? parentLi.closest("ul, ol") : null;
        if (parentLi) {
          if (parentUl) affectedLists.add(parentUl);
          if (!hasNonYtLink(parentLi)) {
            parentLi.remove();
          } else {
            a.remove();
          }
          return;
        }
        const pWrap = a.closest("p");
        if (pWrap) {
          affectedPs.add(pWrap);
          if (!hasNonYtLink(pWrap) && vidSectionEls.has(pWrap)) {
            pWrap.remove();
          } else {
            a.remove();
          }
          return;
        }
        a.remove();
      });

      // Boşalan veya yalnızca "•" / noktalama bırakan <p> ve <ul>/<ol>/<li> öğelerini temizle
      affectedPs.forEach(p => {
        if (!p.isConnected) return;
        if (!hasNonYtLink(p) && isBulletOrEmpty(p)) {
          p.remove();
        }
      });
      affectedLists.forEach(listEl => {
        if (!listEl.isConnected) return;
        Array.from(listEl.querySelectorAll("li")).forEach(li => {
          if (!hasNonYtLink(li) && isBulletOrEmpty(li)) {
            li.remove();
          }
        });
        if (!listEl.querySelector("li")) {
          listEl.remove();
        }
      });

      // 4) Duplicate video başlıklarını ve altlarında kalan boş/bullet-only kardeş öğeleri kaldır
      //    (Wikipedia gibi YouTube dışı link içeren hiçbir öğeye dokunulmaz.)
      vidHeadings.forEach(h => {
        if (!h.isConnected) return;
        let sib = h.nextElementSibling;
        while (sib && !/^H[2-4]$/.test(sib.tagName)) {
          const next = sib.nextElementSibling;
          if (!hasNonYtLink(sib)) {
            const tag = sib.tagName;
            if ((tag === "UL" || tag === "OL") && (!sib.querySelector("li") || Array.from(sib.querySelectorAll("li")).every(isBulletOrEmpty))) {
              sib.remove();
            } else if ((tag === "P" || tag === "DIV") && isBulletOrEmpty(sib)) {
              sib.remove();
            } else {
              break;
            }
          } else {
            break;
          }
          sib = next;
        }
        h.remove();
      });
    }

    // 5) studyCardsMount (⚡ Hızlı Saha Özeti + 🧠 Kendini Test Et) DOM'da zaten #linkedVideosSection'ın
    //    hemen üstündedir; burada tek birleşik 🎬 İlgili Videolar (N) 3'lü ızgarayı oluştur veya gizle.
    const linkedSec = document.getElementById("linkedVideosSection");
    const linkedMount = document.getElementById("linkedVideosGridMount");
    const metaVidEl = document.getElementById("docMetaVideoCount");
    if (metaVidEl) {
      if (unifiedVideos.length) {
        metaVidEl.textContent = `🎬 ${unifiedVideos.length} video`;
        metaVidEl.style.display = "";
      } else {
        metaVidEl.style.display = "none";
      }
    }
    if (linkedSec && linkedMount) {
      if (!unifiedVideos.length) {
        linkedSec.remove();
      } else {
        linkedSec.style.display = "";
        const h2 = linkedSec.querySelector("h2");
        if (h2) h2.textContent = `🎬 İlgili Videolar (${unifiedVideos.length})`;
        mountVideoGrid(linkedMount, unifiedVideos);
      }
    }

    mainEl.querySelectorAll("[data-jump-tag]").forEach(btn => {
      btn.onclick = () => { state.view = "home"; state.activeCategory = null; state.activeTag = btn.dataset.jumpTag; render(); window.scrollTo({ top: 0 }); };
    });
    mainEl.querySelectorAll("[data-open-doc]").forEach(btn => {
      btn.onclick = () => openDoc(btn.dataset.openDoc, "");
    });
    // TOC ve belge içi #anchor bağlantıları: görsel yükleme kayması veya hash çakışması olmadan tam başlığa kaydır
    mainEl.querySelectorAll('.toc-list a[href^="#"], #docBody a[href^="#"]').forEach(link => {
      link.addEventListener("click", e => {
        const rawHref = link.getAttribute("href") || "";
        const targetId = decodeURIComponent(rawHref.slice(1));
        if (!targetId) return;
        const targetEl = document.getElementById(targetId);
        if (!targetEl) return;
        e.preventDefault();
        history.replaceState(null, "", "#" + targetId);
        scrollElementBelowTopbar(targetEl, true);
      });
    });

    // Wikipedia önizleme kartı (masaüstü 2 sn hover + mobil ilk dokunuş)
    if (docBodyEl) bindWikiPreviews(docBodyEl);

    bindVideoPlayers(mainEl);

    if (state.highlightQuery) {
      const bodyEl = document.getElementById("docBody");
      const cnt = highlightInElement(bodyEl, state.highlightQuery);
      const cntEl = document.getElementById("hlCount");
      if (cntEl) cntEl.textContent = `(${cnt} eşleşme)`;
      const clrBtn = document.getElementById("clearHlBtn");
      if (clrBtn) clrBtn.onclick = () => { state.highlightQuery = ""; renderDoc(d.id); };
      const firstMark = bodyEl.querySelector("mark");
      if (firstMark) setTimeout(() => firstMark.scrollIntoView({ behavior: "smooth", block: "center" }), 120);
    }
  }

  function renderCompactVideoCard(v) {
    const cat = catMap[v.category];
    const durStr = v.duration ? formatDuration(v.duration) : "";
    const hasTr = v.transcripts && v.transcripts.length > 0;
    return `<article class="vcard-compact" data-compact-vid="${v.id}">
      <div class="vcard-thumb" data-expand-vid="${v.id}" role="button" tabindex="0" aria-label="${escapeHtml(v.title)}">
        <img src="https://i.ytimg.com/vi/${escapeHtml(v.youtubeId)}/hqdefault.jpg" alt="${escapeHtml(v.title)}" loading="lazy" decoding="async">
        <div class="vcard-play-badge"><span>▶</span></div>
        ${cat ? `<span class="vcard-cat-pill">${cat.icon} ${escapeHtml(cat.name)}</span>` : ""}
        ${durStr ? `<span class="vcard-dur">${escapeHtml(durStr)}</span>` : ""}
      </div>
      <div class="vcard-body">
        <h3 class="vcard-title">${escapeHtml(v.title)}</h3>
        <div class="vcard-actions">
          <button type="button" class="btn-sm primary" data-expand-vid="${v.id}">▶ Oynat</button>
          ${hasTr ? `<button type="button" class="btn-sm" data-expand-tr="${v.id}">📝 Transkript</button>` : ""}
          <a class="btn-sm" href="https://www.youtube.com/watch?v=${escapeHtml(v.youtubeId)}" target="_blank" rel="noopener" title="YouTube'da Aç">↗ YouTube</a>
        </div>
      </div>
    </article>`;
  }

  function renderExpandedVideoCard(v) {
    return `<div class="video-expanded-wrap" data-expanded-vid="${v.id}">
      <div class="video-expanded-head">
        <button type="button" class="btn" data-close-vid="${v.id}">✕ Küçült</button>
      </div>
      <div class="video-panel">${renderVideoCard(v, "")}</div>
    </div>`;
  }

  function mountVideoGrid(containerEl, vids) {
    let localExpandedId = null;
    const draw = (openTranscript) => {
      destroyAllPlayers();
      const cardsHtml = vids.map(v => localExpandedId === v.id ? renderExpandedVideoCard(v) : renderCompactVideoCard(v)).join("");
      containerEl.innerHTML = `<div class="video-grid">${cardsHtml}</div>`;
      containerEl.querySelectorAll("[data-expand-vid]").forEach(el => {
        el.onclick = () => {
          localExpandedId = el.dataset.expandVid;
          draw(false);
          const target = containerEl.querySelector(`[data-expanded-vid="${localExpandedId}"]`);
          if (target) target.scrollIntoView({ behavior: "smooth", block: "nearest" });
        };
      });
      containerEl.querySelectorAll("[data-expand-tr]").forEach(el => {
        el.onclick = () => {
          localExpandedId = el.dataset.expandTr;
          draw(true);
          const target = containerEl.querySelector(`[data-expanded-vid="${localExpandedId}"]`);
          if (target) {
            const det = target.querySelector("details");
            if (det) det.open = true;
            target.scrollIntoView({ behavior: "smooth", block: "nearest" });
          }
        };
      });
      containerEl.querySelectorAll("[data-close-vid]").forEach(el => {
        el.onclick = () => { localExpandedId = null; draw(false); };
      });
      bindVideoPlayers(containerEl);
    };
    draw(false);
  }

  let videoFilterQuery = "";

  function renderVideos() {
    destroyAllPlayers();
    let vids = DATA.videos;
    if (state.activeCategory) vids = vids.filter(v => v.category === state.activeCategory);
    if (videoFilterQuery.trim()) {
      const qn = normTR(videoFilterQuery.trim());
      vids = vids.filter(v => normTR(v.title || "").includes(qn) || normTR(catMap[v.category]?.name || "").includes(qn));
    }

    mainEl.innerHTML = `
      <div class="hero" style="padding:18px 20px">
        <h1 style="font-size:22px">🎬 Videolar & Transkriptler</h1>
        <p style="margin-bottom:10px">Kartlara tıklayarak videoyu oynatabilir, gömülü EN/TR transkriptleri ve SRT altyazılarını çevrimdışı okuyabilirsiniz.</p>
        <div class="tag-bar" style="margin-bottom:0">
          <button class="tag-chip ${!state.activeCategory ? "active" : ""}" data-vcat="">Tümü (${DATA.videos.length})</button>
          ${DATA.categories.map(c => {
            const cnt = DATA.videos.filter(v => v.category === c.id).length;
            return cnt ? `<button class="tag-chip ${state.activeCategory === c.id ? "active" : ""}" data-vcat="${c.id}">${c.icon} ${escapeHtml(c.name)} (${cnt})</button>` : "";
          }).join("")}
        </div>
        <div class="video-search-row">
          <input type="search" class="video-search-input" id="videoSearchInput" value="${escapeHtml(videoFilterQuery)}" placeholder="Video başlığında ara (${vids.length} sonuç)...">
        </div>
      </div>
      ${vids.length ? `<div id="videoGridMount"></div>` : `<div class="empty-state">Aramanızla eşleşen video bulunamadı.</div>`}
    `;

    const gridMount = document.getElementById("videoGridMount");
    if (gridMount && vids.length) mountVideoGrid(gridMount, vids);

    mainEl.querySelectorAll("[data-vcat]").forEach(btn => {
      btn.onclick = () => { state.activeCategory = btn.dataset.vcat || null; renderVideos(); };
    });
    const vsInput = document.getElementById("videoSearchInput");
    if (vsInput) {
      vsInput.oninput = (e) => {
        videoFilterQuery = e.target.value;
        renderVideos();
        const ni = document.getElementById("videoSearchInput");
        if (ni) { ni.focus(); ni.setSelectionRange(ni.value.length, ni.value.length); }
      };
    }
  }

  function renderFavorites() {
    destroyAllPlayers();
    const favDocs = DATA.docs.filter(d => state.favs.has(d.id));
    mainEl.innerHTML = `
      <div class="section-title" style="margin-top:0"><h2>⭐ Kayıtlı Rehberler (${favDocs.length})</h2></div>
      ${favDocs.length
        ? `<div class="doc-grid">${favDocs.map(renderDocCard).join("")}</div>`
        : `<div class="empty-state">Henüz kayıtlı rehberiniz yok. Bir rehber açıp <strong>☆ Kaydet</strong> butonuna basarak sık kullandıklarınızı buraya sabitleyebilirsiniz.</div>`
      }
    `;
    mainEl.querySelectorAll("[data-open-doc]").forEach(el => {
      el.addEventListener("click", () => openDoc(el.dataset.openDoc, ""));
    });
  }

  function renderSearch(query) {
    destroyAllPlayers();
    const q = query.trim();
    const tokens = normTR(q).split(/\s+/).filter(Boolean);
    if (!tokens.length) { state.view = "home"; render(); return; }

    const docResults = [];
    for (const d of DATA.docs) {
      const allMatch = tokens.every(tk =>
        d._nTitle.includes(tk) || d._nTags.includes(tk) || d._nCat.includes(tk) || d._nText.includes(tk)
      );
      if (!allMatch) continue;
      let score = 0;
      for (const tk of tokens) {
        if (d._nTitle.includes(tk)) score += 30;
        if (d._nTags.includes(tk)) score += 15;
        if (d._nCat.includes(tk)) score += 10;
        if (d._nText.includes(tk)) score += 4;
      }
      docResults.push({ kind: "doc", item: d, score });
    }

    const vidResults = [];
    for (const v of DATA.videos) {
      const allMatch = tokens.every(tk =>
        v._nTitle.includes(tk) || v._nCat.includes(tk) || v._nTrans.includes(tk)
      );
      if (!allMatch) continue;
      let score = 0;
      for (const tk of tokens) {
        if (v._nTitle.includes(tk)) score += 22;
        if (v._nCat.includes(tk)) score += 8;
        if (v._nTrans.includes(tk)) score += 3;
      }
      vidResults.push({ kind: "vid", item: v, score });
    }

    docResults.sort((a, b) => b.score - a.score);
    vidResults.sort((a, b) => b.score - a.score);
    const total = docResults.length + vidResults.length;

    let html = `<div class="search-summary">
      <span>"<strong>${escapeHtml(q)}</strong>" için <strong>${total}</strong> sonuç (${docResults.length} rehber, ${vidResults.length} video/transkript)</span>
      <button class="btn" id="clearSearchSummary">Temizle</button>
    </div>`;

    if (!total) {
      html += `<div class="empty-state">Eşleşme bulunamadı. Daha kısa veya farklı bir anahtar kelime deneyin (Türkçe karakter fark etmez).</div>`;
    } else {
      for (const r of docResults) {
        const d = r.item;
        const cat = catMap[d.category];
        html += `<div class="result-card" data-sdoc="${d.id}">
          <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;margin-bottom:4px">
            <span class="result-kind kind-doc">Rehber</span>
            <strong>${escapeHtml(d.title)}</strong>
            <span style="font-size:12px;color:var(--text-soft)">${cat ? cat.icon + " " + escapeHtml(cat.name) : ""}</span>
          </div>
          <div class="result-snippet">${highlightSnippet(d.plainText, q)}</div>
        </div>`;
      }
      for (const r of vidResults) {
        const v = r.item;
        const cat = catMap[v.category];
        html += `<div class="result-card" data-svid="${v.id}">
          <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap;margin-bottom:4px">
            <span class="result-kind kind-vid">Video</span>
            <strong>${escapeHtml(v.title)}</strong>
            <span style="font-size:12px;color:var(--text-soft)">${cat ? cat.icon + " " + escapeHtml(cat.name) : ""}</span>
          </div>
          ${v._transcriptAll ? `<div class="result-snippet">${highlightSnippet(v._transcriptAll, q)}</div>` : `<div class="result-snippet">${v.youtubeId ? "YouTube videosu" : "Çevrimdışı video (YouTube eşleşmesi yok)"}</div>`}
        </div>`;
      }
    }

    mainEl.innerHTML = html;
    document.getElementById("clearSearchSummary").onclick = clearSearch;
    mainEl.querySelectorAll("[data-sdoc]").forEach(el => {
      el.onclick = () => openDoc(el.dataset.sdoc, q);
    });
    mainEl.querySelectorAll("[data-svid]").forEach(el => {
      el.onclick = () => {
        state.view = "videos";
        state.activeCategory = null;
        renderVideos();
        const card = document.getElementById(el.dataset.svid);
        if (card) {
          card.scrollIntoView({ behavior: "smooth", block: "center" });
          const det = card.querySelector("details");
          if (det) det.open = true;
        }
      };
    });
  }

  function openDoc(docId, highlightQ, anchorId) {
    state.view = "doc";
    state.activeDocId = docId;
    state.lastDocId = docId;
    state.highlightQuery = highlightQ || "";
    localStorage.setItem("saha_last_doc", docId);
    render();
    if (anchorId) {
      history.replaceState(null, "", "#" + anchorId);
      const targetEl = document.getElementById(anchorId);
      if (targetEl) {
        scrollElementBelowTopbar(targetEl, false);
      }
    } else if (!highlightQ) {
      history.replaceState(null, "", "#" + docId);
      window.scrollTo({ top: 0 });
    }
  }

  function routeFromLocationHash() {
    const raw = decodeURIComponent((location.hash || "").replace(/^#/, "")).trim();
    if (!raw) return false;
    if (docMap[raw]) {
      openDoc(raw, "");
      return true;
    }
    if (headingToDocId[raw]) {
      openDoc(headingToDocId[raw], "", raw);
      return true;
    }
    if (vidMap[raw]) {
      state.view = "videos";
      state.activeCategory = null;
      render();
      const card = document.getElementById(raw);
      if (card) scrollElementBelowTopbar(card, false);
      return true;
    }
    return false;
  }

  function syncNetworkStatusUI() {
    const badge = document.getElementById("netStatusBadge");
    const offline = isOffline();
    if (badge) badge.classList.toggle("show", offline);
    document.querySelectorAll(".video-card").forEach(card => {
      const vObj = vidMap[card.id];
      if (!vObj || !vObj.youtubeId) return;
      const wrap = document.getElementById("wrap-" + vObj.id);
      if (!wrap) return;
      if (offline) {
        if (wrap.dataset.playerState !== "offline") {
          destroyPlayer(vObj.id);
          wrap.innerHTML = renderOfflineVideoNoticeHtml();
          wrap.dataset.playerState = "offline";
          const btn = card.querySelector(`[data-toggle-player="${vObj.id}"]`);
          if (btn) btn.textContent = "▶ Sayfada Oynat";
        }
        autoExpandTurkishTranscript(card);
      } else if (wrap.dataset.playerState === "offline") {
        resetVideoToFacade(vObj);
      }
    });
  }

  function render() {
    if (typeof hideWikiCard === "function") hideWikiCard();
    renderSidebar();
    if (state.view === "home") renderHome();
    else if (state.view === "doc") renderDoc(state.activeDocId);
    else if (state.view === "videos") renderVideos();
    else if (state.view === "favorites") renderFavorites();
    else if (state.view === "search") renderSearch(state.searchQuery);
  }

  // Arama input olayları
  const searchInput = document.getElementById("searchInput");
  const clearSearchBtn = document.getElementById("clearSearchBtn");
  let searchTimer = null;

  function clearSearch() {
    searchInput.value = "";
    state.searchQuery = "";
    state.highlightQuery = "";
    clearSearchBtn.classList.remove("show");
    state.view = "home";
    render();
  }

  searchInput.addEventListener("input", () => {
    const val = searchInput.value;
    clearSearchBtn.classList.toggle("show", val.length > 0);
    clearTimeout(searchTimer);
    searchTimer = setTimeout(() => {
      state.searchQuery = val.trim();
      if (state.searchQuery) {
        state.view = "search";
        renderSearch(state.searchQuery);
      } else {
        state.view = "home";
        render();
      }
    }, 110);
  });
  clearSearchBtn.addEventListener("click", clearSearch);

  // Global kısayollar
  document.addEventListener("keydown", e => {
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "k") {
      e.preventDefault();
      searchInput.focus();
    } else if (e.key === "/" && document.activeElement !== searchInput) {
      e.preventDefault();
      searchInput.focus();
    } else if (e.key === "Escape") {
      document.getElementById("lightbox").classList.remove("show");
      closeDrawer();
    }
  });

  // UI butonları
  document.getElementById("menuBtn").onclick = () => {
    const willOpen = !sidebarEl.classList.contains("open");
    sidebarEl.classList.toggle("open", willOpen);
    backdropEl.classList.toggle("show", willOpen);
  };
  backdropEl.onclick = closeDrawer;
  document.getElementById("brandBtn").onclick = () => {
    state.view = "home"; state.activeCategory = null; state.activeTag = null; state.highlightQuery = "";
    if (location.hash) history.replaceState(null, "", location.pathname + location.search);
    closeDrawer(); render(); window.scrollTo({ top: 0 });
  };
  document.getElementById("themeBtn").onclick = () => {
    state.theme = state.theme === "dark" ? "light" : "dark";
    applyTheme();
  };
  document.getElementById("fontIncBtn").onclick = () => { state.fontSize += 1.5; applyFont(); };
  document.getElementById("fontDecBtn").onclick = () => { state.fontSize -= 1.5; applyFont(); };

  // Lightbox
  const lb = document.getElementById("lightbox");
  const lbImg = document.getElementById("lightboxImg");
  window.openLightbox = function (src) { lbImg.src = src; lb.classList.add("show"); };
  lb.onclick = () => lb.classList.remove("show");

  // Scroll & okuma ilerlemesi
  const fabTop = document.getElementById("fabTop");
  const prog = document.getElementById("readProgress");
  fabTop.onclick = () => window.scrollTo({ top: 0, behavior: "smooth" });
  window.addEventListener("scroll", () => {
    const sc = window.scrollY;
    fabTop.classList.toggle("show", sc > 360);
    const max = document.documentElement.scrollHeight - window.innerHeight;
    prog.style.width = (max > 0 ? Math.min(100, (sc / max) * 100) : 0) + "%";
  }, { passive: true });

  // Ağ durumu ve URL hash dinleyicileri
  window.addEventListener("offline", syncNetworkStatusUI);
  window.addEventListener("online", syncNetworkStatusUI);
  window.addEventListener("hashchange", () => {
    const raw = decodeURIComponent((location.hash || "").replace(/^#/, "")).trim();
    if (!raw) return;
    if (state.view === "doc" && headingToDocId[raw] === state.activeDocId) {
      const el = document.getElementById(raw);
      if (el) {
        scrollElementBelowTopbar(el, true);
        return;
      }
    }
    routeFromLocationHash();
  });

  // Yeni rehber bildirimi ve PWA rozeti
  function checkNewGuideNotification() {
    const SEEN_IDS_KEY = "saha_seen_doc_ids";
    const SEEN_VER_KEY = "saha_seen_version";
    const NOTIFIED_VER_KEY = "saha_notified_version";
    const banner = document.getElementById("newGuideBanner");
    if (!banner || !Array.isArray(DATA.docs) || !DATA.docs.length) return;

    const currentIds = DATA.docs.map(d => d.id);
    const currentVer = String(DATA.generatedAt || "") + "|" + currentIds.length;

    let seenIds = null;
    try {
      const raw = localStorage.getItem(SEEN_IDS_KEY);
      if (raw) {
        const parsed = JSON.parse(raw);
        if (Array.isArray(parsed)) seenIds = new Set(parsed);
      }
    } catch (_) {
      seenIds = null;
    }

    // İlk ziyarette mevcut rehberleri görülmüş olarak kaydet
    if (!seenIds) {
      localStorage.setItem(SEEN_IDS_KEY, JSON.stringify(currentIds));
      localStorage.setItem(SEEN_VER_KEY, currentVer);
      return;
    }

    const newDocs = DATA.docs.filter(d => !seenIds.has(d.id));
    if (!newDocs.length) {
      localStorage.setItem(SEEN_VER_KEY, currentVer);
      return;
    }

    const newest = newDocs[newDocs.length - 1];
    const markAllSeen = () => {
      localStorage.setItem(SEEN_IDS_KEY, JSON.stringify(currentIds));
      localStorage.setItem(SEEN_VER_KEY, currentVer);
      banner.hidden = true;
    };

    const label = newDocs.length === 1
      ? `Yeni rehber eklendi: ${newest.title}`
      : `${newDocs.length} yeni rehber eklendi: ${newest.title}`;

    const canAskNotif = typeof Notification !== "undefined" && Notification.permission === "default";
    banner.innerHTML = `
      <div class="new-guide-main" id="newGuideOpen" title="Rehberi aç">
        <span class="new-guide-badge">YENİ</span>
        <span class="new-guide-text">${escapeHtml(label)}</span>
      </div>
      <div class="new-guide-actions">
        ${canAskNotif ? `<button type="button" class="btn" id="newGuideNotifBtn" title="Tarayıcı bildirimlerini aç">🔔</button>` : ""}
        <button type="button" class="new-guide-close" id="newGuideClose" aria-label="Kapat">×</button>
      </div>
    `;
    banner.hidden = false;

    const openEl = document.getElementById("newGuideOpen");
    if (openEl) {
      openEl.onclick = () => {
        markAllSeen();
        openDoc(newest.id, "");
      };
    }
    const closeEl = document.getElementById("newGuideClose");
    if (closeEl) {
      closeEl.onclick = markAllSeen;
    }
    const notifBtn = document.getElementById("newGuideNotifBtn");
    if (notifBtn) {
      notifBtn.onclick = (e) => {
        e.stopPropagation();
        Notification.requestPermission().then(perm => {
          notifBtn.remove();
          if (perm === "granted") {
            try {
              const n = new Notification("Saha El Kitabı", {
                body: label,
                icon: "./icon-192.png",
              });
              n.onclick = () => {
                window.focus();
                markAllSeen();
                openDoc(newest.id, "");
                n.close();
              };
            } catch (_) {}
          }
        }).catch(() => {});
      };
    }

    // İzin zaten verilmişse her sürüm için bir kez sistem bildirimi göster
    if (typeof Notification !== "undefined" && Notification.permission === "granted") {
      if (localStorage.getItem(NOTIFIED_VER_KEY) !== currentVer) {
        localStorage.setItem(NOTIFIED_VER_KEY, currentVer);
        try {
          const n = new Notification("Saha El Kitabı", {
            body: label,
            icon: "./icon-192.png",
          });
          n.onclick = () => {
            window.focus();
            markAllSeen();
            openDoc(newest.id, "");
            n.close();
          };
        } catch (_) {}
      }
    }
  }

  // Wikipedia Önizleme Kartı (Çevrimdışı PWA uyumlu)
  const wikiCardEl = document.getElementById("wikiPreviewCard");
  const wikiMap = DATA.wikiPreviews || {};
  const wikiMapLower = {};
  Object.keys(wikiMap).forEach(k => { wikiMapLower[k.toLowerCase()] = wikiMap[k]; });

  let wikiShowTimer = null;
  let wikiHideTimer = null;
  let wikiActiveLink = null;
  let wikiLastPointerType = "mouse";

  function parseWikiKey(href) {
    if (!href) return null;
    const m = href.match(/^https?:\/\/([a-z]{2,3})(?:\.m)?\.wikipedia\.org\/wiki\/([^#?\s]+)/i);
    if (!m) return null;
    const lang = m[1].toLowerCase();
    let title = m[2];
    try { title = decodeURIComponent(title); } catch (_) {}
    title = title.replace(/_/g, " ").replace(/\s+/g, " ").trim();
    if (!title) return null;
    return `${lang}:${title}`;
  }

  function findWikiEntry(href) {
    const key = parseWikiKey(href);
    if (!key) return null;
    return wikiMap[key] || wikiMapLower[key.toLowerCase()] || null;
  }

  function trimWikiExtract(text, maxSentences = 4, maxChars = 390) {
    const clean = (text || "").replace(/\s+/g, " ").trim();
    if (!clean) return "";
    const parts = clean.match(/[^.!?]+[.!?]+(?:\s+|$)|[^.!?]+$/g) || [clean];
    let out = parts.slice(0, maxSentences).join("").trim();
    if (out.length > maxChars) {
      out = out.slice(0, maxChars).replace(/\s+\S*$/, "").trim() + "…";
    }
    return out;
  }

  function hideWikiCard() {
    clearTimeout(wikiShowTimer);
    clearTimeout(wikiHideTimer);
    if (!wikiCardEl) return;
    wikiCardEl.classList.remove("show");
    wikiCardEl.setAttribute("aria-hidden", "true");
    wikiActiveLink = null;
  }

  function positionWikiCard(anchorEl) {
    if (!wikiCardEl || !anchorEl) return;
    const vw = window.innerWidth;
    const vh = window.innerHeight;
    const pad = 12;
    const isNarrow = vw <= 640;

    if (isNarrow) {
      // Mobilde ekranın alt kısmında taşmadan ortalanmış kart
      wikiCardEl.style.left = pad + "px";
      wikiCardEl.style.right = pad + "px";
      wikiCardEl.style.width = "auto";
      wikiCardEl.style.top = "auto";
      wikiCardEl.style.bottom = "14px";
      return;
    }

    wikiCardEl.style.right = "auto";
    wikiCardEl.style.bottom = "auto";
    wikiCardEl.style.width = Math.min(350, vw - pad * 2) + "px";

    const rect = anchorEl.getBoundingClientRect();
    const cardW = wikiCardEl.offsetWidth || 340;
    const cardH = wikiCardEl.offsetHeight || 220;

    let left = rect.left;
    if (left + cardW > vw - pad) left = vw - cardW - pad;
    if (left < pad) left = pad;

    let top = rect.bottom + 8;
    const topSafe = (document.querySelector(".topbar")?.offsetHeight || 62) + 8;
    if (top + cardH > vh - pad) {
      const aboveTop = rect.top - cardH - 8;
      top = aboveTop >= topSafe ? aboveTop : Math.max(topSafe, vh - cardH - pad);
    }

    wikiCardEl.style.left = Math.round(left) + "px";
    wikiCardEl.style.top = Math.round(top) + "px";
  }

  function showWikiCard(anchorEl, entry, fallbackHref) {
    if (!wikiCardEl || !entry) return;
    clearTimeout(wikiHideTimer);
    wikiActiveLink = anchorEl;
    const openUrl = entry.url || fallbackHref;
    const langLabel = (entry.lang || "tr").toUpperCase();
    const snippet = trimWikiExtract(entry.extract, 4, 390);
    const thumbHtml = entry.thumbnail
      ? `<div class="wiki-preview-thumb-wrap"><img class="wiki-preview-thumb" src="${escapeHtml(entry.thumbnail)}" alt="" loading="lazy" onerror="this.parentElement.remove()"></div>`
      : "";

    wikiCardEl.innerHTML = `
      ${thumbHtml}
      <div class="wiki-preview-inner">
        <div class="wiki-preview-head">
          <div>
            <span class="wiki-preview-badge">Wikipedia • ${escapeHtml(langLabel)}</span>
            <h4 class="wiki-preview-title">${escapeHtml(entry.title || "")}</h4>
          </div>
          <button class="wiki-preview-close" type="button" aria-label="Kapat">×</button>
        </div>
        <p class="wiki-preview-extract">${escapeHtml(snippet)}</p>
        <div class="wiki-preview-footer">
          <a class="wiki-preview-open" href="${escapeHtml(openUrl)}" target="_blank" rel="noopener">↗ Wikipedia'da Aç</a>
          <span class="wiki-preview-note">Çevrimdışı özet</span>
        </div>
      </div>
    `;

    const closeBtn = wikiCardEl.querySelector(".wiki-preview-close");
    if (closeBtn) closeBtn.addEventListener("click", hideWikiCard);

    wikiCardEl.classList.add("show");
    wikiCardEl.setAttribute("aria-hidden", "false");
    positionWikiCard(anchorEl);
  }

  function bindWikiPreviews(docBodyEl) {
    if (!wikiCardEl || !docBodyEl) return;
    const links = docBodyEl.querySelectorAll('a[href*="wikipedia.org/wiki/"]');
    links.forEach(a => {
      const href = a.getAttribute("href") || "";
      const entry = findWikiEntry(href);
      if (!entry) return;
      a.classList.add("wiki-preview-link");

      a.addEventListener("touchstart", () => {
        wikiLastPointerType = "touch";
      }, { passive: true });

      a.addEventListener("pointerdown", e => {
        wikiLastPointerType = e.pointerType || "mouse";
      });

      // Masaüstü: fare 0,2 saniye link üzerinde kalınca aç (dokunmatik ekranlı laptoplarda da çalışır)
      a.addEventListener("pointerenter", e => {
        if (e.pointerType === "touch") return;
        wikiLastPointerType = e.pointerType || "mouse";
        clearTimeout(wikiHideTimer);
        clearTimeout(wikiShowTimer);
        if (wikiActiveLink === a && wikiCardEl.classList.contains("show")) return;
        wikiShowTimer = setTimeout(() => {
          showWikiCard(a, entry, href);
        }, 200);
      });

      a.addEventListener("pointerleave", e => {
        if (e.pointerType === "touch") return;
        clearTimeout(wikiShowTimer);
        wikiHideTimer = setTimeout(hideWikiCard, 280);
      });

      // Mobil / dokunmatik: ilk dokunuşta kartı aç, sayfadan çıkma
      a.addEventListener("click", e => {
        const isTouchLike = wikiLastPointerType === "touch" || wikiLastPointerType === "pen";
        if (isTouchLike) {
          e.preventDefault();
          clearTimeout(wikiShowTimer);
          showWikiCard(a, entry, href);
        }
      });
    });
  }

  if (wikiCardEl) {
    wikiCardEl.addEventListener("mouseenter", () => clearTimeout(wikiHideTimer));
    wikiCardEl.addEventListener("mouseleave", () => {
      wikiHideTimer = setTimeout(hideWikiCard, 280);
    });
    document.addEventListener("click", e => {
      if (!wikiCardEl.classList.contains("show")) return;
      if (wikiCardEl.contains(e.target)) return;
      if (wikiActiveLink && wikiActiveLink.contains(e.target)) return;
      hideWikiCard();
    });
    document.addEventListener("keydown", e => {
      if (e.key === "Escape") hideWikiCard();
    });
    window.addEventListener("resize", () => {
      if (wikiCardEl.classList.contains("show") && wikiActiveLink) positionWikiCard(wikiActiveLink);
    });
  }

  // Başlat
  applyTheme();
  applyFont();
  syncNetworkStatusUI();
  if (!routeFromLocationHash()) {
    render();
  }
  checkNewGuideNotification();

  // PWA Service Worker kaydı (yalnızca http/https üzerinde çalışır)
  if ("serviceWorker" in navigator && (location.protocol === "https:" || location.protocol === "http:")) {
    window.addEventListener("load", () => {
      navigator.serviceWorker.register("./sw.js").catch(() => {});
    });
  }
})();
</script>
</body>
</html>
"""

if __name__ == "__main__":
    build_handbook()
