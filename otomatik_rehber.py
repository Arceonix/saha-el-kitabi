#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Tam otonom saha el kitabı rehber üreticisi.
1. GEMINI_API_KEY ortam değişkenini okur.
2. Konu başlığını argüman veya kullanıcı girişi olarak alır.
3. gemini-3.8-flash (varsayılan) ile teknik, detaylı ve saha kullanımına uygun Türkçe rehber üretsin.
4. Başlık, madde ve tabloları formatlayarak .docx olarak kaydeder.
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
from docx.shared import Pt
from google import genai
from google.genai import types

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

ROOT = Path(__file__).resolve().parent
DEFAULT_MODEL = "gemini-3.8-flash"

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
    """**kalın** ve *italik* Markdown parçalarını Word run'larına dönüştürür."""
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


def markdown_to_docx(md_text: str, out_path: Path, fallback_title: str) -> None:
    doc = Document()
    normal_style = doc.styles["Normal"]
    normal_style.font.name = "Calibri"
    normal_style.font.size = Pt(11)

    lines = md_text.splitlines()
    i = 0
    has_h1 = False

    while i < len(lines):
        raw = lines[i]
        line = raw.strip()

        if not line:
            i += 1
            continue

        # Başlıklar
        h_match = re.match(r"^(#{1,4})\s+(.+)$", line)
        if h_match:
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
            p = doc.add_paragraph(style="List Bullet")
            add_inline_runs(p, ul_match.group(1))
            i += 1
            continue

        # Numaralı liste
        ol_match = re.match(r"^\d+[\.\)]\s+(.+)$", line)
        if ol_match:
            p = doc.add_paragraph(style="List Number")
            add_inline_runs(p, ol_match.group(1))
            i += 1
            continue

        # Normal paragraf
        p = doc.add_paragraph()
        add_inline_runs(p, line)
        i += 1

    if not has_h1:
        doc.paragraphs[0].insert_paragraph_before(fallback_title)

    doc.save(out_path)


def generate_guide(topic: str, api_key: str, model_name: str = DEFAULT_MODEL) -> str:
    client = genai.Client(api_key=api_key)
    prompt = (
        f"Konu başlığı: {topic}\n\n"
        "Bu konu hakkında sahada internetsiz ortamda doğrudan uygulanabilecek, "
        "en az 1200 kelimelik, kimyasal/fiziksel mekanizmaları, hammadde alternatiflerini, "
        "sayısal ölçü/oranları ve kritik hata önlemlerini içeren kapsamlı bir Türkçe teknik rehber hazırla. "
        "LaTeX ve $ işareti kesinlikle kullanma; kimyasal formülleri Unicode alt simgeyle yaz."
    )
    response = client.models.generate_content(
        model=model_name,
        contents=prompt,
        config=types.GenerateContentConfig(
            system_instruction=SYSTEM_PROMPT,
            temperature=0.35,
            max_output_tokens=8192,
        ),
    )
    text = (response.text or "").strip()
    if not text:
        raise RuntimeError("Gemini API boş yanıt döndürdü.")
    return text


def run_step(cmd: list[str], desc: str) -> None:
    print(f"\n--> {desc}: {' '.join(cmd)}")
    subprocess.run(cmd, cwd=ROOT, check=True)


def main() -> int:
    parser = argparse.ArgumentParser(description=f"{DEFAULT_MODEL} ile otomatik saha rehberi üretici")
    parser.add_argument("topic", nargs="*", help="Üretilecek rehberin konu başlığı")
    parser.add_argument("--model", default=DEFAULT_MODEL, help=f"Kullanılacak Gemini model adı (varsayılan: {DEFAULT_MODEL})")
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
    print(f"{active_model} modeliyle rehber üretiliyor: {topic}")
    md_content = generate_guide(topic, api_key, model_name=active_model)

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
