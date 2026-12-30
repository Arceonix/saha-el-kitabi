#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Tam otonom saha el kitabı rehber üreticisi.
1. GEMINI_API_KEY ortam değişkenini okur.
2. Konu başlığını argüman veya kullanıcı girişi olarak alır.
3. gemini-4-neon (varsayılan, thinking_level=medium) ile teknik, detaylı ve saha
   kullanımına uygun Türkçe rehber üretir; 503/429 hatalarında sırasıyla
   gemini-3.8-flash ve gemini-3.5-flash-lite modellerine otomatik düşer.
4. Başlık, madde, tablolar ve sıfırlanan numaralı listeleri formatlayarak .docx kaydeder.
5. build_handbook.py çalıştırıp saha_el_kitabi.html ve index.html dosyalarını günceller.
6. Değişiklikleri GitHub Pages'e (git add . / commit / push) gönderir.
"""

from __future__ import annotations

import argparse
import os
import re
import subprocess
import sys
from pathlib import Path

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt
from google import genai
from google.genai import errors as genai_errors
from google.genai import types

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

ROOT = Path(__file__).resolve().parent
DEFAULT_MODEL = "gemini-4-neon"
DEFAULT_THINKING = "medium"
FALLBACK_MODELS = ["gemini-4-helium", "gemini-3.8-flash", "gemini-3.5-flash-lite"]

SYSTEM_PROMPT = """Sen kıdemli bir saha mühendisi, bushcraft/hayatta kalma uzmanı ve uygulamalı doğa kimyası yazarısın.
Görevin, internetin olmadığı saha koşullarında telefon ekranından doğrudan uygulanabilecek düzeyde net, derinlemesine teknik, ölçülü ve güvenli bir Türkçe saha el kitabı bölümü yazmaktır.

Yazım ve Biçim Kuralları:
- Yalnızca standart Markdown kullan:
  - Ana başlık için `# ...`, alt bölümler için `## ...`, detay başlıkları için `### ...`
  - Madde listeleri için `- ...`, sıralı adımlar için `1. ...`
  - Vurgular için `**kalın**`
  - En az 2 adet Markdown tablosu (`| Sütun 1 | Sütun 2 |` ve `| --- | --- |`) ekle (malzeme/alternatif karşılaştırması ve özet referans tablosu).
- KESİNLİKLE LaTeX (`\\frac`, `\\rightarrow`, `\\text` vb.) veya `$` / `$$` işareti KULLANMA.
- Kimyasal formülleri ve tepkimeleri yalnızca Unicode alt/üst simgelerle (ör. H₃PO₄, ZnCl₂, H₂SO₄, Ca(OH)₂, K₂CO₃, CO₂, H₂O, Fe₂O₃) veya düz metinle yaz; ok işareti için `→`, derece için `°C`, yaklaşık için `≈` kullan.
- Uzunluk ve Teknik Derinlik:
  - Rehber **en az 1200 kelime** uzunluğunda, yüzeysel geçmeyen, gerçek saha uygulaması için eksiksiz teknik ayrıntı sunan bir metin olmalıdır.
  - Kimyasal ve fiziksel mekanizmaları (neden öyle davrandığını) açıkla.
  - Hammadde ve malzeme alternatiflerini karşılaştır (ör. hangi ağaç türünün/hammaddenin neden daha verimli olduğu, kül/tanen/reçine/karbon oranı farkları, alternatif ikameler).
  - Sayısal oranları (ağırlıkça/hacimce yüzde, gram/litre), sıcaklık aralıklarını (°C), süreleri ve görsel/duyusal kontrol ipuçlarını (renk, koku, kıvam, ses, pH) mutlaka belirt.
  - Saha koşullarında en sık yapılan kritik hataları, bunların sonuçlarını ve nasıl önleneceğini adım adım açıkla.
- Yazım/dil bilgisi tutarlılığı yüksek, profesyonel, tekrarsız ve telefonda hızlı taranabilir bir Türkçe kullan.

Zorunlu Bölüm Sırası:
1. `# <Konu Başlığı>`
2. `## Saha Özet Kutusu` (tek bakışta: amaç, temel oran/sıcaklık, tahmini süre, ana hammaddeler, en kritik güvenlik uyarısı)
3. `## 1. Amaç ve Kimyasal / Fiziksel Mekanizma`
4. `## 2. Hammaddeler, Sayısal Oranlar ve Saha Alternatifleri` (karşılaştırma tablosu dahil)
5. `## 3. Adım Adım Saha Uygulama Protokolü`
6. `## 4. Saha Koşullarında Kritik Hatalar, Riskler ve Önleme Yöntemleri`
7. `## 5. Özet Saha Kontrol Listesi ve Referans Tablosu`
- Gereksiz giriş/çıkış sohbeti yazma; doğrudan `# <Konu Başlığı>` ile başla."""


def safe_filename(topic: str) -> str:
    cleaned = re.sub(r'[<>:"/\\|?*]+', "", topic).strip()
    cleaned = re.sub(r"\s+", " ", cleaned)
    return (cleaned[:90] or "Yeni Saha Rehberi") + ".docx"


def add_inline_runs(paragraph, text: str) -> None:
    """**kalın**, *italik* ve `kod` Markdown parçalarını Word run'larına dönüştürür."""
    tokens = re.split(r"(\*\*[^*]+\*\*|\*[^*]+\*|`[^`]+`)", text)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**") and len(tok) > 4:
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

        # List Number stilinin kullandığı abstractNumId değerini bulmaya çalış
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

        existing_ids = [int(n.get(qn("w:numId"))) for n in nums if (n.get(qn("w:numId")) or "").isdigit()]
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

        # Yatay çizgi (---) varsa atla ve numaralı listeyi sıfırla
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
    """503 (yoğunluk) veya 429 (kota/hız limiti) hatalarında yedek modele geçişe izin verir."""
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


def generate_guide(
    topic: str,
    api_key: str,
    model_name: str = DEFAULT_MODEL,
    thinking_level: str = DEFAULT_THINKING,
) -> tuple[str, str]:
    client = genai.Client(api_key=api_key)
    prompt = (
        f"Konu başlığı: {topic}\n\n"
        "Bu konu hakkında sahada internetsiz ortamda doğrudan uygulanabilecek, "
        "en az 1200 kelimelik, kimyasal/fiziksel mekanizmaları, hammadde alternatiflerini, "
        "sayısal ölçü/oranları ve kritik hata önlemlerini içeren kapsamlı bir Türkçe teknik rehber hazırla. "
        "LaTeX ve $ işareti kesinlikle kullanma; kimyasal formülleri Unicode alt simgeyle yaz."
    )

    config = types.GenerateContentConfig(
        system_instruction=SYSTEM_PROMPT,
        temperature=0.35,
        max_output_tokens=8192,
        thinking_config=types.ThinkingConfig(thinking_level=thinking_level),
    )

    last_error: Exception | None = None
    models_to_try = build_model_chain(model_name)

    for idx, candidate in enumerate(models_to_try):
        try:
            print(f"{candidate} (thinking={thinking_level}) ile rehber üretiliyor: {topic}")
            response = client.models.generate_content(
                model=candidate,
                contents=prompt,
                config=config,
            )
            text = (response.text or "").strip()
            if not text:
                raise RuntimeError(f"{candidate} boş yanıt döndürdü.")
            return text, candidate
        except Exception as exc:
            last_error = exc
            if is_retryable_model_error(exc) and idx + 1 < len(models_to_try):
                next_model = models_to_try[idx + 1]
                print(
                    f"[UYARI] {candidate} yoğunluk/kota hatası verdi ({exc.__class__.__name__}). "
                    f"Yedek modele geçiliyor: {next_model}"
                )
                continue
            raise

    raise RuntimeError(f"Hiçbir model yanıt vermedi. Son hata: {last_error}")


def run_step(cmd: list[str], desc: str) -> None:
    print(f"\n--> {desc}: {' '.join(cmd)}")
    subprocess.run(cmd, cwd=ROOT, check=True)


def main() -> int:
    parser = argparse.ArgumentParser(description=f"{DEFAULT_MODEL} ile otomatik saha rehberi üretici")
    parser.add_argument("topic", nargs="*", help="Üretilecek rehberin konu başlığı")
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
    parser.add_argument("--no-push", action="store_true", help="Git commit/push adımını atla")
    args = parser.parse_args()

    api_key = os.environ.get("GEMINI_API_KEY", "").strip()
    if not api_key:
        print(
            "[HATA] GEMINI_API_KEY ortam değişkeni tanımlı değil.\n"
            "Windows PowerShell'de geçici ayarlamak için:\n"
            '  $env:GEMINI_API_KEY = "API_ANAHTARINIZ"\n'
            "Kalıcı ayarlamak için (CMD / PowerShell):\n"
            '  setx GEMINI_API_KEY "API_ANAHTARINIZ"',
            file=sys.stderr,
        )
        return 1

    topic = " ".join(args.topic).strip()
    if not topic:
        topic = input("Rehber konu başlığını girin: ").strip()
    if not topic:
        print("[HATA] Konu başlığı boş olamaz.", file=sys.stderr)
        return 1

    active_model = args.model.strip() or DEFAULT_MODEL
    out_docx = ROOT / safe_filename(topic)
    md_content, used_model = generate_guide(
        topic,
        api_key,
        model_name=active_model,
        thinking_level=args.thinking,
    )
    print(f"Üretimi tamamlayan model: {used_model}")

    markdown_to_docx(md_content, out_docx, topic)
    print(f"Kaydedildi: {out_docx.name}")

    run_step([sys.executable, "build_handbook.py"], "El kitabı HTML derleniyor")

    if not args.no_push:
        run_step(["git", "add", "."], "Değişiklikler Git'e ekleniyor")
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
        run_step(["git", "commit", "-m", f"Yeni rehber eklendi: {topic}"], "Commit alınıyor")
        run_step(["git", "push"], "GitHub Pages'e gönderiliyor")
        print("\nTamamlandı! Yeni rehber el kitabına eklendi ve GitHub Pages'e gönderildi.")
    else:
        print("\nTamamlandı! (--no-push kullanıldığı için GitHub'a gönderilmedi)")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())