#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Mevcut .docx rehberlerini görsellerini ve tablolarını bozmadan genişletir.

Kullanım:
  python zenginlestir.py "<dosya_adi.docx>" "<eklenecek/genişletilecek talimat>"
  python zenginlestir.py "<dosya_adi.docx>" "<talimat>" --build

Güvenlik:
- GEMINI_API_KEY yalnızca ortam değişkeninden (os.environ) okunur.
- Mevcut paragraflara, tablolara ve görsellere dokunulmaz; yalnızca yeni
  üretilen içerik ilgili başlığın bölüm sonuna (veya belge sonuna) eklenir.
- Yerel yedek klasörü oluşturulmaz; işlem öncesinde git durumu hakkında
  güvenlik uyarısı basılır.
"""

from __future__ import annotations

import argparse
import os
import re
import subprocess
import sys
from datetime import datetime, timedelta, timezone
from pathlib import Path

from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Pt, RGBColor
from docx.text.paragraph import Paragraph
from google import genai

# otomatik_rehber.py yardımcılarını yeniden kullan
from otomatik_rehber import (
    DEFAULT_MODEL,
    DEFAULT_THINKING,
    GUIDES_DIR,
    ROOT,
    add_inline_runs,
    apply_num_id,
    call_gemini,
    create_restarted_num_id,
    is_table_separator,
    parse_table_row,
)

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

ENRICH_SYSTEM_PROMPT = """Sen ilkel teknoloji, ateş teknolojisi, termal sistemler ve uygulamalı doğa/malzeme kimyası üzerine çalışan kıdemli bir teknik editörsün.
Görevin, sana verilen mevcut Türkçe `.docx` rehberinin yapısını ve içeriğini analiz edip YALNIZCA kullanıcının istediği eklemeyi/genişletmeyi üretmektir.

Kesin Kurallar:
- Mevcut bölümleri TEKRAR YAZMA, özetleme, değiştirme veya silme.
- Yalnızca istenen yeni teknik detayları, karşılaştırma/teşhis tablolarını, kimyasal/fiziksel açıklamaları, sayısal parametreleri (oran, sıcaklık, süre, ölçü) ve saha pratiği adımlarını üret.
- Sohbet cümlesi ("Elbette", "Aşağıda...", "İşte ekleme...") KULLANMA.
- Yalnızca standart Markdown kullan:
  - Alt başlıklar: `## ...` veya `### ...`
  - Madde listeleri: `- ...`, numaralı adımlar: `1. ...`
  - Vurgular: `**kalın**`, `*italik*`
  - Bağlantılar: `[Kaynak Adı](https://...)`
  - Vurgulu özet gerekiyorsa: `## Saha Özet Kutusu` (hemen altında maddeler)
  - Uygun yerlerde en az 1 Markdown tablosu (`| Sütun 1 | Sütun 2 |` ve `| --- | --- |`)
- KESİNLİKLE LaTeX (`\\frac`, `\\rightarrow`, `\\text` vb.), oMath veya `$` / `$$` işareti KULLANMA.
- Tüm kimyasal formülleri, tepkimeleri ve birimleri yalnızca Unicode alt/üst simgelerle yaz: CO₂, O₂, H₂O, CO, CH₄, KNO₃, K₂CO₃, CaCO₃, CaO, Fe₂O₃, Fe₃O₄, SiO₂, H₃PO₄, °C, →, ≈, ≥, ≤.

Yerleştirme Formatı (ÇOK ÖNEMLİ):
Her bağımsız ekleme bloğunun en başına mutlaka tek satırlık şu etiketten birini koy:
- Mevcut bir başlığın altına eklenecekse: `[[EKLEME_HEDEF: <mevcut başlığın birebir metni>]]`
- Uygun bir mevcut başlık yoksa veya yeni ana ek bölümse: `[[EKLEME_HEDEF: SON]]`

Örnek:
[[EKLEME_HEDEF: 2. Hammaddeler ve Oranlar]]
### Ek Teknik Parametreler
...

Birden fazla farklı başlığa ekleme gerekiyorsa birden fazla `[[EKLEME_HEDEF: ...]]` bloğu kullanabilirsin.
"""

TARGET_MARKER_RE = re.compile(r"^\[\[EKLEME_HEDEF:\s*(.+?)\s*\]\]$", re.IGNORECASE)

_LATEX_REPLACEMENTS: list[tuple[str, str]] = [
    (r"\rightarrow", "→"), (r"\to", "→"), (r"\leftarrow", "←"),
    (r"\leftrightarrow", "⇌"), (r"\approx", "≈"), (r"\leq", "≤"), (r"\le", "≤"),
    (r"\geq", "≥"), (r"\ge", "≥"), (r"\times", "×"), (r"\cdot", "·"),
    (r"\pm", "±"), (r"\degree", "°"), (r"\circ", "°"),
    (r"\alpha", "α"), (r"\beta", "β"), (r"\gamma", "γ"), (r"\Delta", "Δ"),
    (r"\epsilon", "ε"), (r"\varepsilon", "ε"), (r"\sigma", "σ"),
    (r"\lambda", "λ"), (r"\mu", "μ"), (r"\rho", "ρ"), (r"\theta", "θ"),
]
_SUP_MAP = str.maketrans("0123456789+-=()", "⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻⁼⁽⁾")
_SUB_MAP = str.maketrans("0123456789+-=()", "₀₁₂₃₄₅₆₇₈₉₊₋₌₍₎")


def _latex_expr_to_unicode(expr: str) -> str:
    """Tekil $...$ veya $$...$$ içindeki yaygın LaTeX ifadelerini Unicode metne çevirir."""
    s = expr.strip()
    s = re.sub(r"\\text\{([^}]*)\}", r"\1", s)
    s = re.sub(r"\\mathrm\{([^}]*)\}", r"\1", s)
    for cmd, uni in _LATEX_REPLACEMENTS:
        s = s.replace(cmd, uni)
    s = re.sub(r"\^\{([0-9+\-=()]+)\}", lambda m: m.group(1).translate(_SUP_MAP), s)
    s = re.sub(r"\^([0-9+\-])", lambda m: m.group(1).translate(_SUP_MAP), s)
    s = re.sub(r"_\{([0-9+\-=()]+)\}", lambda m: m.group(1).translate(_SUB_MAP), s)
    s = re.sub(r"_([0-9+\-])", lambda m: m.group(1).translate(_SUB_MAP), s)
    return s.replace("\\", "").strip()


def sanitize_latex_formulas(md_text: str) -> tuple[str, int]:
    """Model çıktısındaki $$...$$ ve tekil $...$ kalıplarını temizleyip Unicode'a çevirir."""
    count = 0

    def repl(match: re.Match) -> str:
        nonlocal count
        count += 1
        inner = match.group(1)
        return _latex_expr_to_unicode(inner)

    cleaned = re.sub(r"\$\$(.+?)\$\$", repl, md_text, flags=re.DOTALL)
    cleaned = re.sub(r"(?<!\$)\$(?!\s)([^$\n]{1,120}?)(?<!\s)\$(?!\$)", repl, cleaned)
    return cleaned, count


def heading_level_from_paragraph(p: Paragraph) -> int | None:
    """Paragrafın başlık seviyesini (1-6) döndürür; başlık değilse None."""
    style_name = (p.style.name if p.style is not None else "") or ""
    m = re.match(r"^(?:Heading|Başlık)\s+(\d+)$", style_name.strip(), re.IGNORECASE)
    if m:
        return int(m.group(1))
    if style_name.strip().lower() == "title":
        return 1
    return None


def extract_document_context(doc: Document) -> tuple[list[dict], str]:
    """
    Belgenin başlık ağacını ve tam metin bağlamını (tablolar dahil) çıkarır.
    Döndürür: (headings, context_text)
    headings öğesi: {"level": int, "text": str, "element": xml_el, "body_index": int}
    """
    headings: list[dict] = []
    context_lines: list[str] = []

    body_children = list(doc.element.body)
    for idx, child in enumerate(body_children):
        tag = child.tag
        if tag == qn("w:p"):
            p = Paragraph(child, doc)
            text = (p.text or "").strip()
            has_media = (
                child.find(f".//{qn('w:drawing')}") is not None
                or child.find(f".//{qn('w:pict')}") is not None
            )
            level = heading_level_from_paragraph(p)
            if level is not None and text:
                headings.append({
                    "level": level,
                    "text": text,
                    "element": child,
                    "body_index": idx,
                })
                prefix = "#" * min(level, 4)
                context_lines.append(f"{prefix} {text}")
            elif text:
                context_lines.append(text)
            if has_media:
                context_lines.append("[MEVCUT GÖRSEL — DOKUNMA]")
        elif tag == qn("w:tbl"):
            rows_preview: list[str] = []
            for tr in child.findall(qn("w:tr")):
                cells = []
                for tc in tr.findall(qn("w:tc")):
                    c_text = " ".join(
                        "".join(t.text or "" for t in p_el.findall(f".//{qn('w:t')}")).strip()
                        for p_el in tc.findall(qn("w:p"))
                    ).strip()
                    cells.append(c_text)
                if any(cells):
                    rows_preview.append("| " + " | ".join(cells) + " |")
            if rows_preview:
                context_lines.append("[MEVCUT TABLO — DOKUNMA]")
                context_lines.extend(rows_preview[:15])
                if len(rows_preview) > 15:
                    context_lines.append(f"... ({len(rows_preview) - 15} satır daha)")

    return headings, "\n".join(context_lines)


def normalize_heading_key(text: str) -> str:
    """Başlık eşleştirmesi için boşluk, markdown # ve noktalama farklarını yumuşatır."""
    cleaned = re.sub(r"^#+\s*", "", text.strip())
    cleaned = re.sub(r"\s+", " ", cleaned)
    return cleaned.casefold()


def find_matching_heading(target: str, headings: list[dict]) -> dict | None:
    """Hedef başlık metnini mevcut başlık listesinde önce birebir, sonra normalize arar."""
    if not target or target.strip().upper() == "SON":
        return None
    norm_target = normalize_heading_key(target)
    if not norm_target:
        return None

    # 1. Tam normalize eşleşme
    for h in headings:
        if normalize_heading_key(h["text"]) == norm_target:
            return h

    # 2. Kapsama eşleşmesi (model başlık numarasını kısaltmış olabilir)
    for h in headings:
        h_norm = normalize_heading_key(h["text"])
        if norm_target in h_norm or h_norm in norm_target:
            return h

    return None


def find_section_insert_anchor(doc: Document, heading_info: dict, headings: list[dict]):
    """
    Verilen başlığın bölüm sonunu (bir sonraki aynı veya daha üst seviyeli
    başlık elementini; yoksa <w:sectPr> elementini) döndürür.
    Yeni XML öğeleri bu anchor'ın HEMEN ÖNÜNE eklenir.
    """
    start_idx = heading_info["body_index"]
    target_level = heading_info["level"]

    for h in headings:
        if h["body_index"] > start_idx and h["level"] <= target_level:
            return h["element"]

    return doc.element.body.find(qn("w:sectPr"))


def parse_enrichment_blocks(md_text: str) -> list[tuple[str, str]]:
    """
    Gemini çıktısını (hedef_etiket, markdown_govde) çiftlerine ayırır.
    Hiç etiket yoksa tüm metin tek bir ("SON", md_text) bloğu olur.
    """
    blocks: list[tuple[str, str]] = []
    current_target = "SON"
    current_lines: list[str] = []
    saw_marker = False

    for raw in md_text.splitlines():
        m = TARGET_MARKER_RE.match(raw.strip())
        if m:
            content = "\n".join(current_lines).strip()
            if content:
                blocks.append((current_target, content))
            current_target = m.group(1).strip()
            current_lines = []
            saw_marker = True
        else:
            current_lines.append(raw)

    trailing = "\n".join(current_lines).strip()
    if trailing:
        blocks.append((current_target, trailing))

    if not saw_marker and md_text.strip():
        return [("SON", md_text.strip())]
    return blocks


def has_style(doc: Document, style_name: str) -> bool:
    """Belgede belirtilen Word stilinin tanımlı olup olmadığını kontrol eder."""
    try:
        _ = doc.styles[style_name]
        return True
    except KeyError:
        return False


def apply_default_table_borders(table) -> None:
    """'Table Grid' stili olmayan belgelerde tabloya ince gri kenarlık uygular."""
    tbl_pr = table._tbl.tblPr
    existing = tbl_pr.find(qn("w:tblBorders"))
    if existing is not None:
        tbl_pr.remove(existing)
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>'
        '<w:left w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>'
        '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>'
        '<w:right w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>'
        '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>'
        '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>'
        '</w:tblBorders>'
    )
    tbl_pr.append(borders)


def safe_add_callout_box(doc: Document, title: str, lines: list[str]) -> None:
    """'Table Grid' stili eksik belgelerde de çökmeden vurgulu Saha Özet Kutusu ekler."""
    tbl = doc.add_table(rows=1, cols=1)
    if has_style(doc, "Table Grid"):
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


def safe_add_heading(doc: Document, text: str, level: int) -> None:
    """'Heading N' stili eksikse kalın/büyük Normal paragraf ekler."""
    style_name = f"Heading {level}"
    if has_style(doc, style_name):
        doc.add_heading(text, level=level)
        return
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(4)
    r = p.add_run(text)
    r.bold = True
    r.font.size = Pt({1: 16, 2: 14, 3: 12}.get(level, 11))


def render_markdown_elements(doc: Document, md_text: str) -> list:
    """
    Markdown metnini otomatik_rehber.py yardımcılarını kullanarak doc üzerinde
    Word elementlerine (paragraf, tablo, callout-box, hyperlink, sıfırlanan liste)
    dönüştürür ve oluşturulan yeni XML elementlerini sırasıyla döndürür.
    Eksik stillere (Table Grid, List Bullet, List Number, Heading N) dayanıklıdır.
    """
    body = doc.element.body
    # before_els canlı referans tutar; böylece lxml proxy id() çakışması yaşanmaz
    before_els = list(body)
    before_set = set(before_els)
    use_table_grid = has_style(doc, "Table Grid")
    use_list_bullet = has_style(doc, "List Bullet")
    use_list_number = has_style(doc, "List Number")

    lines = md_text.splitlines()
    i = 0
    in_ordered_list = False
    current_ol_num_id: int | None = None
    ol_counter = 0

    while i < len(lines):
        raw = lines[i]
        line = raw.strip()

        if not line:
            i += 1
            continue

        if re.fullmatch(r"[-*_]{3,}", line):
            in_ordered_list = False
            current_ol_num_id = None
            ol_counter = 0
            i += 1
            continue

        # Başlıklar
        h_match = re.match(r"^(#{1,4})\s+(.+)$", line)
        if h_match:
            in_ordered_list = False
            current_ol_num_id = None
            ol_counter = 0
            level = min(len(h_match.group(1)), 3)
            heading_text = h_match.group(2).strip()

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
                    safe_add_callout_box(doc, heading_text, box_lines)
                else:
                    safe_add_heading(doc, heading_text, level=2)
                continue

            safe_add_heading(doc, heading_text, level=level)
            i += 1
            continue

        # Markdown tablosu
        if "|" in line and i + 1 < len(lines) and is_table_separator(lines[i + 1]):
            in_ordered_list = False
            current_ol_num_id = None
            ol_counter = 0
            headers = parse_table_row(line)
            i += 2
            rows_data: list[list[str]] = []
            while i < len(lines) and "|" in lines[i] and lines[i].strip():
                rows_data.append(parse_table_row(lines[i]))
                i += 1

            col_count = max(len(headers), max((len(r) for r in rows_data), default=0))
            if col_count > 0:
                table = doc.add_table(rows=1 + len(rows_data), cols=col_count)
                if use_table_grid:
                    table.style = "Table Grid"
                else:
                    apply_default_table_borders(table)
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
            ol_counter = 0
            if use_list_bullet:
                p = doc.add_paragraph(style="List Bullet")
                add_inline_runs(p, ul_match.group(1))
            else:
                p = doc.add_paragraph()
                p.paragraph_format.left_indent = Pt(18)
                p.paragraph_format.space_before = Pt(1)
                p.paragraph_format.space_after = Pt(2)
                add_inline_runs(p, "• " + ul_match.group(1))
            i += 1
            continue

        # Numaralı liste (her yeni blok 1'den başlar)
        ol_match = re.match(r"^\d+[\.\)]\s+(.+)$", line)
        if ol_match:
            if not in_ordered_list:
                current_ol_num_id = create_restarted_num_id(doc) if use_list_number else None
                in_ordered_list = True
                ol_counter = 0
            ol_counter += 1
            if use_list_number:
                p = doc.add_paragraph(style="List Number")
                if current_ol_num_id is not None:
                    apply_num_id(p, current_ol_num_id)
                add_inline_runs(p, ol_match.group(1))
            else:
                p = doc.add_paragraph()
                p.paragraph_format.left_indent = Pt(18)
                p.paragraph_format.space_before = Pt(1)
                p.paragraph_format.space_after = Pt(2)
                add_inline_runs(p, f"{ol_counter}. " + ol_match.group(1))
            i += 1
            continue

        # Normal paragraf
        in_ordered_list = False
        current_ol_num_id = None
        ol_counter = 0
        p = doc.add_paragraph()
        add_inline_runs(p, line)
        i += 1

    return [el for el in body if el not in before_set]


def insert_elements_before(anchor, elements: list) -> None:
    """Oluşturulan XML elementlerini anchor elementinin hemen önüne sırasıyla taşır."""
    if anchor is None or not elements:
        return
    for el in elements:
        anchor.addprevious(el)


def apply_enrichment_to_docx(doc: Document, md_text: str, date_label: str) -> list[str]:
    """
    Üretilen ekleme bloklarını ilgili başlığın bölüm sonuna, eşleşme yoksa
    belge sonuna temiz bir 'Ek / Genişletme' başlığıyla ekler.
    """
    headings, _ = extract_document_context(doc)
    blocks = parse_enrichment_blocks(md_text)
    placement_log: list[str] = []
    appended_any_end_block = False

    for target, body_md in blocks:
        matched = find_matching_heading(target, headings)
        if matched is not None:
            # Mevcut başlık altına eklenecek içerik (görsel/tablo bozulmaz)
            note_md = f"*[Ek / Genişletme — {date_label}]*\n\n{body_md}"
            new_els = render_markdown_elements(doc, note_md)
            anchor = find_section_insert_anchor(doc, matched, headings)
            insert_elements_before(anchor, new_els)
            placement_log.append(f"Başlık altına eklendi: '{matched['text']}' ({len(new_els)} öğe)")
            # Sonraki bloklar için body indekslerini tazele
            headings, _ = extract_document_context(doc)
        else:
            prefix_md = ""
            if not appended_any_end_block:
                prefix_md = f"## Ek / Genişletme ({date_label})\n\n"
                appended_any_end_block = True
            render_markdown_elements(doc, prefix_md + body_md)
            if target and target.upper() != "SON":
                placement_log.append(
                    f"Hedef başlık '{target}' bulunamadı -> Belge sonuna 'Ek / Genişletme' olarak eklendi."
                )
            else:
                placement_log.append("Belge sonuna 'Ek / Genişletme' olarak eklendi.")

    return placement_log


def print_git_safety_warning(target_path: Path) -> None:
    """Yerel yedek klasörü oluşturmadan git durumunu kontrol edip uyarı basar."""
    print(
        "\n[GÜVENLİK UYARISI] Yerel 'yedekler/' klasörü oluşturulmayacak; "
        "hedef dosya doğrudan güncellenecektir. Geri dönüş için git geçmişi kullanılır."
    )
    try:
        rel_path = target_path.relative_to(ROOT)
        status = subprocess.run(
            ["git", "status", "--short", "--", str(rel_path)],
            cwd=ROOT,
            capture_output=True,
            text=True,
            check=False,
        )
        out = (status.stdout or "").strip()
        if out:
            print(
                f"[UYARI] '{rel_path}' dosyasında commit edilmemiş değişiklikler görünüyor:\n"
                f"  {out}\n"
                "  Sorun olursa geri dönebilmek için önce git commit almanız önerilir."
            )
        else:
            print(f"[BİLGİ] '{rel_path}' git çalışma ağacında temiz (geri dönüş noktası hazır).")
    except Exception:
        print("[UYARI] Git durumu okunamadı. Devam etmeden önce dosyanızın git'te yedekli olduğundan emin olun.")


def resolve_target_docx(filename_arg: str) -> Path:
    """Dosya adını birebir (rehberler/ veya mutlak/göreli yol) çözümler; yoksa anlaşılır hata verir."""
    raw = Path(filename_arg)
    if raw.is_absolute():
        candidate = raw
    elif (GUIDES_DIR / raw).exists():
        candidate = GUIDES_DIR / raw
    else:
        candidate = ROOT / raw
    if not candidate.exists() or not candidate.is_file():
        raise FileNotFoundError(
            f"Hedef dosya bulunamadı: '{filename_arg}'. "
            "Dosya adını uzantısıyla (.docx) ve birebir yazın (rehberler/ klasöründe aranır)."
        )
    if candidate.suffix.lower() != ".docx":
        raise ValueError(f"Sadece .docx dosyaları desteklenir: '{candidate.name}'")
    if candidate.name.startswith("~$"):
        raise ValueError(f"Geçici Word kilit dosyası işlenemez: '{candidate.name}'")
    return candidate.resolve()


def run_step(cmd: list[str], desc: str) -> None:
    print(f"\n--> {desc}: {' '.join(cmd)}")
    subprocess.run(cmd, cwd=ROOT, check=True)


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Mevcut .docx rehberlerini görsellerini ve tablolarını bozmadan genişletir."
    )
    parser.add_argument("dosya_adi", help="Genişletilecek .docx dosya adı (birebir)")
    parser.add_argument("talimat", help="Eklenecek veya genişletilecek teknik içerik talimatı")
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
    parser.add_argument(
        "--build",
        action="store_true",
        help="İşlem sonrasında build_handbook.py çalıştır",
    )
    args = parser.parse_args()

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

    try:
        target_path = resolve_target_docx(args.dosya_adi)
    except (FileNotFoundError, ValueError) as exc:
        print(f"[HATA] {exc}", file=sys.stderr)
        return 1

    print_git_safety_warning(target_path)

    print(f"\nDosya okunuyor: {target_path.name}")
    doc = Document(target_path)
    headings, context_text = extract_document_context(doc)

    heading_tree_lines = (
        "\n".join(f"- {'  ' * max(h['level'] - 1, 0)}{h['text']}" for h in headings)
        if headings
        else "(Belgede resmi Word Heading stili bulunamadı; yeni içeriği [[EKLEME_HEDEF: SON]] ile sona ekle.)"
    )

    now_tsi = datetime.now(timezone(timedelta(hours=3)))
    tsi_str = now_tsi.strftime("%d.%m.%Y %H:%M TSİ")
    date_label = now_tsi.strftime("%d.%m.%Y")

    prompt = (
        f"Hedef belge: {target_path.name}\n"
        f"Tarih: {tsi_str}\n\n"
        f"Kullanıcının genişletme talimatı:\n{args.talimat.strip()}\n\n"
        f"Belgedeki mevcut başlık ağacı:\n{heading_tree_lines}\n\n"
        "Mevcut belge içeriği (bağlam amaçlı; bunları TEKRAR YAZMA veya SİLME):\n"
        "-----\n"
        f"{context_text}\n"
        "-----\n\n"
        "Yalnızca istenen yeni teknik detayları, tabloları, kimyasal/fiziksel açıklamaları ve saha pratiği adımlarını üret. "
        "Her ekleme bloğunun başına mutlaka `[[EKLEME_HEDEF: <mevcut başlık>]]` veya `[[EKLEME_HEDEF: SON]]` etiketi koy. "
        "LaTeX, oMath ve $ işareti kesinlikle kullanma; tüm kimyasal formülleri Unicode alt/üst simgeyle yaz."
    )

    client = genai.Client(api_key=api_key)
    md_addition, used_model = call_gemini(
        client,
        prompt=prompt,
        system_instruction=ENRICH_SYSTEM_PROMPT,
        model_name=(args.model.strip() or DEFAULT_MODEL),
        thinking_level=args.thinking,
        max_output_tokens=32768,
    )
    print(f"Üretimi tamamlayan model: {used_model}")

    md_addition, cleaned_count = sanitize_latex_formulas(md_addition)
    if cleaned_count:
        print(f"[UYARI] Model çıktısında {cleaned_count} adet $...$/LaTeX ifadesi yakalanıp Unicode/düz metne çevrildi.")

    placement_log = apply_enrichment_to_docx(doc, md_addition, date_label)
    doc.save(target_path)
    print(f"\nKaydedildi: {target_path.name}")
    for entry in placement_log:
        print(f"  - {entry}")

    if args.build:
        run_step([sys.executable, "scripts/build_handbook.py"], "El kitabı HTML derleniyor")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
