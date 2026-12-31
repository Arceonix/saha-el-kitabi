#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Tam otonom saha el kitabı rehber üreticisi.
1. ayarlar.json dosyasını kontrol eder; aktif == false ise temizce çıkar.
2. GEMINI_API_KEY ortam değişkenini okur (koda gömülmez).
3. prompt_sablonu.txt sistem promptunu yükler.
4. Argüman verilmediyse konular.json içinden durumu "bekliyor" olan ilk konuyu seçer;
   tüm konular tamamlandıysa mevcut .docx listesine bakıp yeni bir konu belirler.
5. Gemini API ile teknik rehber üretir (503/429 hatalarında yedek modele geçer).
6. Vurgulu Saha Özet Kutusu, başlıklar, tablolar ve sıfırlanan listelerle
   Gun_XX_Konu_Adi.docx formatında kök dizine kaydeder.
7. konular.json içinde ilgili günü "tamamlandi" işaretler ve ayarlar.json'u günceller.
8. İsteğe bağlı olarak (--build / --push) build_handbook.py ve git push çalıştırır.
"""

from __future__ import annotations

import argparse
import json
import os
import re
import subprocess
import sys
from datetime import datetime, timedelta, timezone
from pathlib import Path

from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Pt, RGBColor
from google import genai
from google.genai import errors as genai_errors
from google.genai import types

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

ROOT = Path(__file__).resolve().parent.parent
GUIDES_DIR = ROOT / "rehberler"
DATA_DIR = ROOT / "veri"
TOPICS_FILE = DATA_DIR / "konular.txt"
COMPLETED_FILE = DATA_DIR / "tamamlanan_konular.txt"
SETTINGS_FILE = DATA_DIR / "ayarlar.json"
PROMPT_FILE = DATA_DIR / "prompt_sablonu.txt"

DEFAULT_MODEL = "gemini-4-neon"
DEFAULT_THINKING = "medium"
FALLBACK_MODELS = ["gemini-4-helium", "gemini-3.8-flash", "gemini-3.5-flash-lite"]

TR_SLUG_MAP = str.maketrans({
    "İ": "I", "I": "I", "ı": "i",
    "Ş": "S", "ş": "s",
    "Ğ": "G", "ğ": "g",
    "Ç": "C", "ç": "c",
    "Ö": "O", "ö": "o",
    "Ü": "U", "ü": "u",
    "Â": "A", "â": "a",
    "Î": "I", "î": "i",
    "Û": "U", "û": "u",
})


def load_json(path: Path, default):
    if not path.exists():
        return default
    return json.loads(path.read_text(encoding="utf-8"))


def save_json(path: Path, data) -> None:
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def load_system_prompt() -> str:
    if not PROMPT_FILE.exists():
        raise FileNotFoundError(f"Sistem prompt dosyası bulunamadı: {PROMPT_FILE}")
    return PROMPT_FILE.read_text(encoding="utf-8").strip()


def slug_for_filename(topic: str) -> str:
    """Gun_XX_Konu_Adi.docx biçimi için güvenli, okunaklı dosya adı parçası üretir."""
    ascii_topic = topic.translate(TR_SLUG_MAP)
    cleaned = re.sub(r"[^A-Za-z0-9]+", "_", ascii_topic).strip("_")
    cleaned = re.sub(r"_+", "_", cleaned)
    return cleaned[:70].strip("_") or "Yeni_Rehber"


def read_topic_queue() -> list[str]:
    if not TOPICS_FILE.exists():
        return []
    lines = TOPICS_FILE.read_text(encoding="utf-8-sig").splitlines()
    return [ln.strip() for ln in lines if ln.strip()]


def write_topic_queue(topics: list[str]) -> None:
    content = "\n".join(topics) + ("\n" if topics else "")
    TOPICS_FILE.write_text(content, encoding="utf-8")


def read_completed_lines() -> list[str]:
    if not COMPLETED_FILE.exists():
        return []
    lines = COMPLETED_FILE.read_text(encoding="utf-8-sig").splitlines()
    return [ln.strip() for ln in lines if ln.strip()]


def append_completed_topic(date_str: str, topic: str) -> None:
    existing = read_completed_lines()
    existing.append(f"{date_str} | {topic}")
    COMPLETED_FILE.write_text("\n".join(existing) + "\n", encoding="utf-8")


def next_day_number() -> int:
    return len(read_completed_lines()) + 1


def build_docx_filename(day_num: int, topic: str) -> str:
    return f"Gun_{day_num:02d}_{slug_for_filename(topic)}.docx"


def existing_docx_titles() -> list[str]:
    if not GUIDES_DIR.exists():
        return []
    return sorted(
        f.stem for f in GUIDES_DIR.glob("*.docx")
        if f.is_file() and not f.name.startswith("~$")
    )


def add_hyperlink(paragraph, url: str, text: str) -> None:
    """Word paragrafına tıklanabilir dış bağlantı (w:hyperlink) ekler."""
    part = paragraph.part
    r_id = part.relate_to(url, RT.HYPERLINK, is_external=True)

    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)

    new_run = OxmlElement("w:r")
    r_pr = OxmlElement("w:rPr")

    r_style = OxmlElement("w:rStyle")
    r_style.set(qn("w:val"), "Hyperlink")
    r_pr.append(r_style)

    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    r_pr.append(color)

    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    r_pr.append(underline)

    new_run.append(r_pr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)

    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_inline_runs(paragraph, text: str) -> None:
    """[metin](url), çıplak URL, **kalın**, *italik* ve `kod` parçalarını Word run/hyperlink'ine dönüştürür."""
    pattern = re.compile(
        r"(\[[^\]]+\]\(https?://[^\s)]+\)|https?://[^\s<>()]+|\*\*[^*]+\*\*|\*[^*]+\*|`[^`]+`)"
    )
    pos = 0
    for m in pattern.finditer(text):
        if m.start() > pos:
            paragraph.add_run(text[pos : m.start()])
        tok = m.group(0)
        if tok.startswith("[") and "](" in tok and tok.endswith(")"):
            lm = re.match(r"^\[([^\]]+)\]\((https?://[^\s)]+)\)$", tok)
            if lm:
                add_hyperlink(paragraph, lm.group(2), lm.group(1))
            else:
                paragraph.add_run(tok)
        elif tok.startswith("http://") or tok.startswith("https://"):
            trailing = ""
            url = tok
            while url and url[-1] in ".,;:!?)":
                trailing = url[-1] + trailing
                url = url[:-1]
            if url:
                add_hyperlink(paragraph, url, url)
            if trailing:
                paragraph.add_run(trailing)
        elif tok.startswith("**") and tok.endswith("**") and len(tok) > 4:
            run = paragraph.add_run(tok[2:-2])
            run.bold = True
        elif tok.startswith("*") and tok.endswith("*") and len(tok) > 2:
            run = paragraph.add_run(tok[1:-1])
            run.italic = True
        elif tok.startswith("`") and tok.endswith("`") and len(tok) > 2:
            run = paragraph.add_run(tok[1:-1])
            run.font.name = "Consolas"
        else:
            paragraph.add_run(tok)
        pos = m.end()
    if pos < len(text):
        paragraph.add_run(text[pos:])


def is_table_separator(line: str) -> bool:
    stripped = line.strip()
    if "|" not in stripped:
        return False
    cells = [c.strip() for c in stripped.strip("|").split("|")]
    return bool(cells) and all(re.fullmatch(r":?-{3,}:?", c) for c in cells)


def parse_table_row(line: str) -> list[str]:
    return [c.strip() for c in line.strip().strip("|").split("|")]


def create_restarted_num_id(doc: Document) -> int | None:
    """Word'de yeni bir numaralı listeyi 1'den başlatmak için yeni numId üretir."""
    try:
        numbering_part = doc.part.numbering_part
        numbering_elm = numbering_part.element
        nums = numbering_elm.findall(qn("w:num"))
        if not nums:
            return None

        target_abstract_id = None
        list_num_style = doc.styles["List Number"]
        style_num_pr = list_num_style.element.find(f".//{qn('w:numPr')}")
        if style_num_pr is not None:
            style_num_id_el = style_num_pr.find(qn("w:numId"))
            if style_num_id_el is not None:
                style_num_id = style_num_id_el.get(qn("w:val"))
                for num in nums:
                    if num.get(qn("w:numId")) == style_num_id:
                        abs_el = num.find(qn("w:abstractNumId"))
                        if abs_el is not None:
                            target_abstract_id = abs_el.get(qn("w:val"))
                        break

        if target_abstract_id is None:
            first_abs = nums[0].find(qn("w:abstractNumId"))
            if first_abs is None:
                return None
            target_abstract_id = first_abs.get(qn("w:val"))

        existing_ids = [
            int(n.get(qn("w:numId")))
            for n in nums
            if (n.get(qn("w:numId")) or "").isdigit()
        ]
        new_num_id = max(existing_ids, default=0) + 1

        new_num = OxmlElement("w:num")
        new_num.set(qn("w:numId"), str(new_num_id))

        abs_ref = OxmlElement("w:abstractNumId")
        abs_ref.set(qn("w:val"), str(target_abstract_id))
        new_num.append(abs_ref)

        lvl_override = OxmlElement("w:lvlOverride")
        lvl_override.set(qn("w:ilvl"), "0")
        start_override = OxmlElement("w:startOverride")
        start_override.set(qn("w:val"), "1")
        lvl_override.append(start_override)
        new_num.append(lvl_override)

        numbering_elm.append(new_num)
        return new_num_id
    except Exception:
        return None


def apply_num_id(paragraph, num_id: int) -> None:
    p_pr = paragraph._p.get_or_add_pPr()
    num_pr = p_pr.find(qn("w:numPr"))
    if num_pr is None:
        num_pr = OxmlElement("w:numPr")
        p_pr.append(num_pr)
    ilvl = num_pr.find(qn("w:ilvl"))
    if ilvl is None:
        ilvl = OxmlElement("w:ilvl")
        num_pr.append(ilvl)
    ilvl.set(qn("w:val"), "0")
    num_id_el = num_pr.find(qn("w:numId"))
    if num_id_el is None:
        num_id_el = OxmlElement("w:numId")
        num_pr.append(num_id_el)
    num_id_el.set(qn("w:val"), str(num_id))


def add_callout_box(doc: Document, title: str, lines: list[str]) -> None:
    """Word belgesinde vurgulu 'Saha Özet Kutusu' oluşturur."""
    tbl = doc.add_table(rows=1, cols=1)
    tbl.style = "Table Grid"
    cell = tbl.rows[0].cells[0]
    tc_pr = cell._tc.get_or_add_tcPr()

    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="FFF4E0"/>')
    tc_pr.append(shd)

    borders = parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        '<w:top w:val="single" w:sz="4" w:space="0" w:color="E09F3E"/>'
        '<w:left w:val="single" w:sz="24" w:space="0" w:color="C97B12"/>'
        '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="E09F3E"/>'
        '<w:right w:val="single" w:sz="4" w:space="0" w:color="E09F3E"/>'
        '</w:tcBorders>'
    )
    tc_pr.append(borders)

    margins = parse_xml(
        f'<w:tcMar {nsdecls("w")}>'
        '<w:top w:w="120" w:type="dxa"/>'
        '<w:left w:w="180" w:type="dxa"/>'
        '<w:bottom w:w="120" w:type="dxa"/>'
        '<w:right w:w="160" w:type="dxa"/>'
        '</w:tcMar>'
    )
    tc_pr.append(margins)

    p_title = cell.paragraphs[0]
    r_title = p_title.add_run(title)
    r_title.bold = True
    r_title.font.size = Pt(12)
    r_title.font.color.rgb = RGBColor(0x7A, 0x43, 0x00)

    for raw in lines:
        item = re.sub(r"^[-*+]\s+", "", raw.strip())
        if not item:
            continue
        p = cell.add_paragraph()
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(2)
        add_inline_runs(p, "• " + item)

    doc.add_paragraph()


def markdown_to_docx(md_text: str, out_path: Path, fallback_title: str) -> None:
    doc = Document()
    normal_style = doc.styles["Normal"]
    normal_style.font.name = "Calibri"
    normal_style.font.size = Pt(11)

    lines = md_text.splitlines()
    i = 0
    has_h1 = False
    in_ordered_list = False
    current_ol_num_id: int | None = None

    while i < len(lines):
        raw = lines[i]
        line = raw.strip()

        if not line:
            i += 1
            continue

        if re.fullmatch(r"[-*_]{3,}", line):
            in_ordered_list = False
            current_ol_num_id = None
            i += 1
            continue

        # Başlıklar
        h_match = re.match(r"^(#{1,4})\s+(.+)$", line)
        if h_match:
            in_ordered_list = False
            current_ol_num_id = None
            level = min(len(h_match.group(1)), 3)
            heading_text = h_match.group(2).strip()

            # Saha Özet Kutusu -> vurgulu kutu olarak ekle
            if level == 2 and "saha özet kutusu" in heading_text.lower():
                i += 1
                box_lines: list[str] = []
                while i < len(lines):
                    nxt = lines[i].strip()
                    if re.match(r"^#{1,4}\s+", nxt) or re.fullmatch(r"[-*_]{3,}", nxt):
                        break
                    if nxt:
                        box_lines.append(nxt)
                    i += 1
                if box_lines:
                    add_callout_box(doc, heading_text, box_lines)
                else:
                    doc.add_heading(heading_text, level=2)
                continue

            if level == 1:
                if not has_h1:
                    doc.add_heading(heading_text, level=1)
                    has_h1 = True
                else:
                    doc.add_heading(heading_text, level=2)
            else:
                doc.add_heading(heading_text, level=level)
            i += 1
            continue

        # Markdown tablosu
        if "|" in line and i + 1 < len(lines) and is_table_separator(lines[i + 1]):
            in_ordered_list = False
            current_ol_num_id = None
            headers = parse_table_row(line)
            i += 2
            rows_data: list[list[str]] = []
            while i < len(lines) and "|" in lines[i] and lines[i].strip():
                rows_data.append(parse_table_row(lines[i]))
                i += 1

            col_count = max(len(headers), max((len(r) for r in rows_data), default=0))
            if col_count > 0:
                table = doc.add_table(rows=1 + len(rows_data), cols=col_count)
                table.style = "Table Grid"
                for c_idx in range(col_count):
                    cell_p = table.rows[0].cells[c_idx].paragraphs[0]
                    val = headers[c_idx] if c_idx < len(headers) else ""
                    run = cell_p.add_run(re.sub(r"\*\*(.+?)\*\*", r"\1", val))
                    run.bold = True
                for r_idx, row_vals in enumerate(rows_data, start=1):
                    for c_idx in range(col_count):
                        cell_p = table.rows[r_idx].cells[c_idx].paragraphs[0]
                        val = row_vals[c_idx] if c_idx < len(row_vals) else ""
                        add_inline_runs(cell_p, val)
            continue

        # Madde listesi
        ul_match = re.match(r"^[-*+]\s+(.+)$", line)
        if ul_match:
            in_ordered_list = False
            current_ol_num_id = None
            p = doc.add_paragraph(style="List Bullet")
            add_inline_runs(p, ul_match.group(1))
            i += 1
            continue

        # Numaralı liste (her yeni blok 1'den başlar)
        ol_match = re.match(r"^\d+[\.\)]\s+(.+)$", line)
        if ol_match:
            if not in_ordered_list:
                current_ol_num_id = create_restarted_num_id(doc)
                in_ordered_list = True
            p = doc.add_paragraph(style="List Number")
            if current_ol_num_id is not None:
                apply_num_id(p, current_ol_num_id)
            add_inline_runs(p, ol_match.group(1))
            i += 1
            continue

        # Normal paragraf
        in_ordered_list = False
        current_ol_num_id = None
        p = doc.add_paragraph()
        add_inline_runs(p, line)
        i += 1

    if not has_h1:
        doc.paragraphs[0].insert_paragraph_before(fallback_title)

    doc.save(out_path)


def is_retryable_model_error(exc: Exception) -> bool:
    if isinstance(exc, genai_errors.APIError):
        code = getattr(exc, "code", None)
        if code in (429, 503):
            return True
    msg = str(exc).upper()
    return any(k in msg for k in ("503", "UNAVAILABLE", "429", "RESOURCE_EXHAUSTED", "RATE LIMIT", "QUOTA"))


def build_model_chain(primary_model: str) -> list[str]:
    chain = [primary_model]
    for fb in FALLBACK_MODELS:
        if fb not in chain:
            chain.append(fb)
    return chain


def get_finish_reason(response) -> str:
    try:
        candidates = getattr(response, "candidates", None) or []
        if candidates:
            fr = getattr(candidates[0], "finish_reason", None)
            if fr is not None:
                return str(fr).upper()
    except Exception:
        pass
    return ""


def call_gemini(
    client: genai.Client,
    prompt: str,
    system_instruction: str,
    model_name: str,
    thinking_level: str,
    max_output_tokens: int = 32768,
    temperature: float = 0.35,
) -> tuple[str, str]:
    models_to_try = build_model_chain(model_name)
    last_error: Exception | None = None

    for idx, candidate in enumerate(models_to_try):
        current_thinking = thinking_level
        for attempt in range(2):
            config = types.GenerateContentConfig(
                system_instruction=system_instruction,
                temperature=temperature,
                max_output_tokens=max_output_tokens,
                thinking_config=types.ThinkingConfig(thinking_level=current_thinking),
            )
            try:
                print(
                    f"{candidate} (thinking={current_thinking}, max_output_tokens={max_output_tokens}) "
                    f"ile üretim yapılıyor..."
                )
                response = client.models.generate_content(
                    model=candidate,
                    contents=prompt,
                    config=config,
                )
                text = (response.text or "").strip()
                if not text:
                    raise RuntimeError(f"{candidate} boş yanıt döndürdü.")

                finish_reason = get_finish_reason(response)
                if "MAX_TOKENS" in finish_reason:
                    print(
                        f"[UYARI] {candidate} yanıtı MAX_TOKENS nedeniyle kesildi "
                        f"(deneme {attempt + 1}/2, uzunluk={len(text.split())} kelime)."
                    )
                    if attempt == 0 and current_thinking != "low":
                        print("[BİLGİ] Düşünme bütçesi azaltılarak (thinking=low) tam metin için yeniden deneniyor...")
                        current_thinking = "low"
                        continue
                return text, candidate
            except Exception as exc:
                last_error = exc
                if is_retryable_model_error(exc) and idx + 1 < len(models_to_try):
                    next_model = models_to_try[idx + 1]
                    print(
                        f"[UYARI] {candidate} yoğunluk/kota hatası verdi ({exc.__class__.__name__}). "
                        f"Yedek modele geçiliyor: {next_model}"
                    )
                    break
                raise

    raise RuntimeError(f"Hiçbir model yanıt vermedi. Son hata: {last_error}")


def propose_new_topic(
    client: genai.Client,
    existing_titles: list[str],
    model_name: str,
) -> str:
    """Tüm planlı konular bittiğinde henüz işlenmemiş yeni bir konu başlığı önerir."""
    titles_str = "\n".join(f"- {t}" for t in existing_titles)
    prompt = (
        "Aşağıdaki mevcut saha el kitabı rehberleri listesinde YER ALMAYAN, "
        "ilkel teknoloji, ateş teknolojisi, termal sistemler veya uygulamalı doğa/malzeme kimyası "
        "alanında tek bir yeni, teknik, özgün Türkçe rehber başlığı öner.\n"
        "Refrakter kil, şamot, tüyer, körük ve çukur pişirimi konularını önerme.\n"
        "Yalnızca tek satırlık yalın konu başlığını yaz, başka hiçbir açıklama ekleme.\n\n"
        f"Mevcut rehberler:\n{titles_str}"
    )
    text, _ = call_gemini(
        client,
        prompt=prompt,
        system_instruction="Kıdemli ilkel teknoloji ve malzeme kimyası mühendisi olarak tek satırlık yeni konu başlığı üret.",
        model_name=model_name,
        thinking_level="low",
        max_output_tokens=128,
        temperature=0.7,
    )
    topic = text.splitlines()[0].strip().strip("#-*\"' ")
    return topic or "Ahşap Külü ve Silikat Esaslı Yüksek Sıcaklık Harçları"


def generate_guide(
    topic: str,
    api_key: str,
    system_prompt: str,
    model_name: str = DEFAULT_MODEL,
    thinking_level: str = DEFAULT_THINKING,
) -> tuple[str, str]:
    client = genai.Client(api_key=api_key)
    now_tsi = datetime.now(timezone(timedelta(hours=3)))
    tsi_str = now_tsi.strftime("%d.%m.%Y %H:%M TSİ")
    prompt = (
        f"Konu başlığı: {topic}\n"
        f"Güncel tarih ve saat: {tsi_str}\n\n"
        "Bu konu hakkında sistem kurallarına birebir uyarak sahada internetsiz ortamda uygulanabilecek, "
        "kapsamlı, teknik ve ölçülü bir Türkçe rehber hazırla. "
        f"Rehberin üst kısmına üretim tarih ve saatini tam olarak `{tsi_str}` şeklinde ekle. "
        "LaTeX, oMath ve $ işareti kesinlikle kullanma; tüm kimyasal formülleri Unicode alt/üst simgeyle yaz. "
        "En sonunda konuyla doğrudan ilgili en az 1 gerçek YouTube kaynağı ve yararlanılabilecek dış bağlantılar ekle."
    )
    return call_gemini(
        client,
        prompt=prompt,
        system_instruction=system_prompt,
        model_name=model_name,
        thinking_level=thinking_level,
        max_output_tokens=32768,
    )


def run_step(cmd: list[str], desc: str) -> None:
    print(f"\n--> {desc}: {' '.join(cmd)}")
    subprocess.run(cmd, cwd=ROOT, check=True)


def main() -> int:
    parser = argparse.ArgumentParser(description=f"{DEFAULT_MODEL} ile otomatik saha rehberi üretici")
    parser.add_argument("topic", nargs="*", help="Manuel konu başlığı (boş bırakılırsa konular.json kullanılır)")
    parser.add_argument(
        "--model",
        default=DEFAULT_MODEL,
        help=f"Kullanılacak Gemini model adı (varsayılan: {DEFAULT_MODEL})",
    )
    parser.add_argument(
        "--thinking",
        choices=["low", "medium", "high"],
        default=DEFAULT_THINKING,
        help=f"Düşünme düzeyi (varsayılan: {DEFAULT_THINKING})",
    )
    parser.add_argument("--force", action="store_true", help="ayarlar.json içinde aktif=false olsa bile çalıştır")
    parser.add_argument("--build", action="store_true", help="Üretimden sonra build_handbook.py çalıştır")
    parser.add_argument("--push", action="store_true", help="Üretimden sonra git commit & push yap")
    args = parser.parse_args()

    # 1. ayarlar.json kontrolü
    settings = load_json(SETTINGS_FILE, {"aktif": True, "saat_utc": "04:00", "son_uretilen_tarih": ""})
    if not args.force and not settings.get("aktif", True):
        print("[BİLGİ] ayarlar.json içinde 'aktif' false olarak ayarlanmış. Üretim yapılmadan çıkılıyor.")
        return 0

    # 2. API anahtarı sadece ortam değişkeninden okunur
    api_key = os.environ.get("GEMINI_API_KEY", "").strip()
    if not api_key:
        print(
            "[HATA] GEMINI_API_KEY ortam değişkeni tanımlı değil.\n"
            "GitHub Actions için repo Settings > Secrets and variables > Actions bölümüne ekleyin.\n"
            "Yerel PowerShell için:\n"
            '  $env:GEMINI_API_KEY = "API_ANAHTARINIZ"',
            file=sys.stderr,
        )
        return 1

    system_prompt = load_system_prompt()
    topic_queue = read_topic_queue()
    active_model = args.model.strip() or DEFAULT_MODEL

    manual_topic = " ".join(args.topic).strip()
    from_queue = False
    day_num = next_day_number()

    if manual_topic:
        topic = manual_topic
        print(f"Manuel konu seçildi (Gün {day_num:02d}): {topic}")
    elif topic_queue:
        topic = topic_queue[0]
        from_queue = True
        print(f"konular.txt kuyruğundan sıradaki konu seçildi (Gün {day_num:02d}): {topic}")
    else:
        print("[BİLGİ] konular.txt boş. Mevcut rehberlere göre yeni konu belirleniyor...")
        client = genai.Client(api_key=api_key)
        topic = propose_new_topic(client, existing_docx_titles(), active_model)
        print(f"Yeni otomatik konu belirlendi (Gün {day_num:02d}): {topic}")

    out_name = build_docx_filename(day_num, topic)
    GUIDES_DIR.mkdir(parents=True, exist_ok=True)
    out_docx = GUIDES_DIR / out_name

    md_content, used_model = generate_guide(
        topic,
        api_key,
        system_prompt=system_prompt,
        model_name=active_model,
        thinking_level=args.thinking,
    )
    print(f"Üretimi tamamlayan model: {used_model}")

    markdown_to_docx(md_content, out_docx, topic)
    print(f"Kaydedildi: {out_docx.name}")

    # konular.txt kuyruğunu, tamamlanan_konular.txt ve ayarlar.json dosyalarını güncelle
    today_iso = datetime.now(timezone.utc).strftime("%Y-%m-%d")
    if from_queue:
        remaining = topic_queue[1:]
        write_topic_queue(remaining)
        print(f"konular.txt güncellendi: işlenen ilk satır silindi ({len(remaining)} konu kaldı).")

    append_completed_topic(today_iso, topic)
    print(f"tamamlanan_konular.txt güncellendi: {today_iso} | {topic}")

    settings["son_uretilen_tarih"] = today_iso
    save_json(SETTINGS_FILE, settings)
    print(f"ayarlar.json güncellendi: son_uretilen_tarih = {today_iso}")

    if args.build:
        run_step([sys.executable, "scripts/build_handbook.py"], "El kitabı HTML derleniyor")

    if args.push:
        rel_docx = out_docx.relative_to(ROOT).as_posix()
        run_step(
            ["git", "add", "--", rel_docx, "index.html", "sw.js", "veri/konular.txt", "veri/tamamlanan_konular.txt", "veri/ayarlar.json"],
            "Değişiklikler Git'e ekleniyor",
        )
        status = subprocess.run(
            ["git", "status", "--porcelain"],
            cwd=ROOT,
            capture_output=True,
            text=True,
            check=True,
        )
        if not status.stdout.strip():
            print("Git'te gönderilecek yeni değişiklik yok.")
            return 0
        run_step(["git", "commit", "-m", f"Gün {day_num:02d}: {topic}"], "Commit alınıyor")
        run_step(["git", "push"], "GitHub'a gönderiliyor")
        print("\nTamamlandı! Yeni rehber GitHub'a gönderildi.")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
