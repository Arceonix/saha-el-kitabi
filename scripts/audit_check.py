#!/usr/bin/env python3
"""Salt okunur proje denetim betiği (Saha El Kitabı).

Hiçbir dosyayı değiştirmez, geçici dosya veya __pycache__ üretmez.
"""

import ast
import json
import pathlib
import re
import subprocess
import sys
import zipfile

ROOT = pathlib.Path(__file__).resolve().parent.parent


def check_ayarlar() -> bool:
    path = ROOT / "veri" / "ayarlar.json"
    if not path.exists():
        print("[HATA] veri/ayarlar.json bulunamadı.")
        return False
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except json.JSONDecodeError as exc:
        print(f"[HATA] veri/ayarlar.json JSON parse hatası: {exc}")
        return False
    aktif = data.get("aktif")
    saat = data.get("saat_utc", "?")
    son_tarih = data.get("son_uretilen_tarih", "?")
    print(f"[OK] veri/ayarlar.json: aktif={aktif}, saat_utc={saat}, son_uretilen_tarih={son_tarih}")
    return True


def check_konular() -> None:
    veri_konular = ROOT / "veri" / "konular.txt"
    root_konular = ROOT / "konular.txt"
    if veri_konular.exists():
        lines = [l.strip() for l in veri_konular.read_text(encoding="utf-8").splitlines() if l.strip()]
        print(f"[OK] veri/konular.txt: {len(lines)} konu bulundu.")
    elif root_konular.exists():
        lines = [l.strip() for l in root_konular.read_text(encoding="utf-8").splitlines() if l.strip()]
        print(f"[OK] konular.txt: {len(lines)} konu bulundu.")
    else:
        print("[BİLGİ] konular.txt kök dizinde veya veri/ altında yok (hata sayılmadı).")


def check_index_and_pwa() -> bool:
    path = ROOT / "index.html"
    if not path.exists():
        print("[HATA] index.html bulunamadı.")
        return False
    size_bytes = path.stat().st_size
    size_mb = size_bytes / (1024 * 1024)
    in_range = 4.5 <= size_mb <= 7.0
    status = "OK" if in_range else "UYARI"
    print(f"[{status}] index.html boyutu: {size_mb:.2f} MB ({size_bytes} byte) [beklenen: 4.5–7.0 MB]")

    manifest_ok = True
    manifest_path = ROOT / "manifest.json"
    if not manifest_path.exists():
        print("[HATA] manifest.json bulunamadı.")
        manifest_ok = False
    else:
        try:
            json.loads(manifest_path.read_text(encoding="utf-8"))
            print("[OK] manifest.json: geçerli JSON.")
        except json.JSONDecodeError as exc:
            print(f"[HATA] manifest.json JSON parse hatası: {exc}")
            manifest_ok = False

    sw_ok = True
    sw_path = ROOT / "sw.js"
    if not sw_path.exists():
        print("[HATA] sw.js bulunamadı.")
        sw_ok = False
    else:
        sw_text = sw_path.read_text(encoding="utf-8")
        m = re.search(r'const\s+CACHE_NAME\s*=\s*"([^"]+)"', sw_text)
        if m:
            print(f"[OK] sw.js CACHE_NAME: {m.group(1)}")
        else:
            print("[UYARI] sw.js içinde CACHE_NAME tanımı bulunamadı.")
            sw_ok = False

    return in_range and manifest_ok and sw_ok


def check_rehberler() -> bool:
    rehber_dir = ROOT / "rehberler"
    if not rehber_dir.exists():
        print("[HATA] rehberler/ klasörü bulunamadı.")
        return False
    docx_files = sorted(rehber_dir.glob("*.docx"))
    small_files = [p for p in docx_files if p.stat().st_size < 10_000]
    ok = len(docx_files) == 19 and len(small_files) == 0
    status = "OK" if ok else "UYARI"
    print(f"[{status}] Rehber sayısı (rehberler/*.docx): {len(docx_files)} (beklenen: 19), küçük (<10 KB): {len(small_files)}")
    for p in small_files:
        print(f"  - Küçük/eksik olabilir: {p.relative_to(ROOT)} ({p.stat().st_size} byte)")
    return ok


def check_media_and_cards() -> bool:
    rehber_dir = ROOT / "rehberler"
    docx_files = sorted(rehber_dir.glob("*.docx")) if rehber_dir.exists() else []
    media_total = 0
    for fp in docx_files:
        try:
            with zipfile.ZipFile(fp) as zf:
                media_total += sum(1 for n in zf.namelist() if n.startswith("word/media/"))
        except Exception:
            pass
    img_ok = media_total >= 34
    img_status = "OK" if img_ok else "UYARI"
    print(f"[{img_status}] Gömülü görsel sayısı (word/media/*): {media_total} (beklenen: ≥34)")

    # sesler/*.mp3: sabit 19 zorlanmaz; sayı raporlanır ve her birinin <100 MB olduğu doğrulanır
    audio_dir = ROOT / "sesler"
    mp3_files = sorted(audio_dir.glob("*.mp3")) if audio_dir.exists() else []
    oversized = [p for p in mp3_files if p.stat().st_size >= 100 * 1024 * 1024]
    total_mb = sum(p.stat().st_size for p in mp3_files) / (1024 * 1024)
    audio_ok = len(oversized) == 0
    audio_status = "OK" if audio_ok else "UYARI"
    print(f"[{audio_status}] Sesli kitap MP3: {len(mp3_files)} dosya, toplam {total_mb:.2f} MB, ≥100 MB olan: {len(oversized)}")
    for p in oversized:
        print(f"  - Büyük MP3 (>100 MB): {p.relative_to(ROOT)} ({p.stat().st_size / (1024 * 1024):.2f} MB)")

    cards_path = ROOT / "veri" / "ozet_kartlar.json"
    cards_ok = False
    if not cards_path.exists():
        print("[HATA] veri/ozet_kartlar.json bulunamadı.")
    else:
        try:
            cards = json.loads(cards_path.read_text(encoding="utf-8"))
            cards_ok = isinstance(cards, dict) and len(cards) == 19
            status = "OK" if cards_ok else "UYARI"
            print(f"[{status}] veri/ozet_kartlar.json: {len(cards)} rehber kaydı (beklenen: 19)")
        except json.JSONDecodeError as exc:
            print(f"[HATA] veri/ozet_kartlar.json JSON parse hatası: {exc}")

    return img_ok and audio_ok and cards_ok


def check_docx_hygiene() -> bool:
    """Bilgilendirici .docx içerik hijyeni taraması (oMath, $, boş (), prompt notu)."""
    rehber_dir = ROOT / "rehberler"
    if not rehber_dir.exists():
        return True
    docx_files = sorted(rehber_dir.glob("*.docx"))
    prompt_re = re.compile(r"(?:\[görsel/prompt notu\]|görsel prompt|gorsel prompt|illüstrasyon prompt|prompt notu)", re.IGNORECASE)
    dollar_re = re.compile(r"(?<!\$)\$(?!\s)[^$\n]{1,80}?(?<!\s)\$(?!\$)")
    findings: list[str] = []

    for fp in docx_files:
        try:
            with zipfile.ZipFile(fp) as zf:
                xml_text = zf.read("word/document.xml").decode("utf-8", errors="ignore")
        except Exception as exc:
            findings.append(f"{fp.name}: ZIP okuma hatası ({exc})")
            continue
        omath_cnt = xml_text.count("<m:oMath")
        plain = re.sub(r"<[^>]+>", " ", xml_text)
        plain = re.sub(r"\s+", " ", plain)
        empty_paren_cnt = plain.count("()")
        dollar_cnt = len(dollar_re.findall(plain))
        prompt_cnt = len(prompt_re.findall(plain))
        parts = []
        if omath_cnt:
            parts.append(f"oMath={omath_cnt}")
        if empty_paren_cnt:
            parts.append(f"boş()={empty_paren_cnt}")
        if dollar_cnt:
            parts.append(f"$...$={dollar_cnt}")
        if prompt_cnt:
            parts.append(f"prompt_notu={prompt_cnt}")
        if parts:
            findings.append(f"{fp.name}: {', '.join(parts)}")

    if findings:
        print(f"[BİLGİ] .docx içerik hijyeni notları ({len(findings)} dosya):")
        for line in findings:
            print(f"  - {line}")
    else:
        print("[OK] .docx içerik hijyeni: oMath/$/boş()/prompt notu bulunmadı.")
    return True


def check_transkriptler_and_videos() -> bool:
    tr_dir = ROOT / "videolar" / "video transkriptleri"
    srt_dir = ROOT / "videolar" / "video srt dosyaları"
    if not tr_dir.exists():
        print("[HATA] videolar/video transkriptleri/ klasörü bulunamadı.")
        return False

    tr_files = sorted(p for p in tr_dir.iterdir() if p.is_file())
    tr_bases = {re.sub(r"[\s_]+(?:tr|en)$", "", p.stem, flags=re.IGNORECASE) for p in tr_files}
    srt_files = sorted(p for p in srt_dir.iterdir() if p.is_file()) if srt_dir.exists() else []
    srt_bases = {re.sub(r"[\s_]+(?:tr|en)$", "", p.stem, flags=re.IGNORECASE) for p in srt_files}

    tr_ok = len(tr_bases) >= 47
    srt_ok = len(srt_bases) >= 47
    print(f"[{'OK' if tr_ok else 'UYARI'}] Transkriptler: {len(tr_files)} dosya, {len(tr_bases)} benzersiz video (beklenen: ≥47)")
    print(f"[{'OK' if srt_ok else 'UYARI'}] SRT altyazılar: {len(srt_files)} dosya, {len(srt_bases)} benzersiz video (beklenen: ≥47)")

    yt_path = ROOT / "veri" / "youtube_videos.json"
    yt_ok = False
    if not yt_path.exists():
        print("[HATA] veri/youtube_videos.json bulunamadı.")
    else:
        try:
            yt = json.loads(yt_path.read_text(encoding="utf-8"))
            vids = yt.get("videos", {}) if isinstance(yt, dict) else {}
            ids = [v.get("youtubeId") for v in vids.values() if isinstance(v, dict) and v.get("youtubeId")]
            dup_count = len(ids) - len(set(ids))
            yt_ok = len(ids) >= 50 and dup_count == 0
            status = "OK" if yt_ok else "UYARI"
            print(f"[{status}] veri/youtube_videos.json: {len(ids)} benzersiz youtubeId, tekrar={dup_count} (beklenen: ≥50, tekrar=0)")
        except json.JSONDecodeError as exc:
            print(f"[HATA] veri/youtube_videos.json JSON parse hatası: {exc}")

    return tr_ok and srt_ok and yt_ok


def check_python_syntax() -> bool:
    py_files = sorted(ROOT.rglob("*.py"))
    errors = []
    for p in py_files:
        try:
            ast.parse(p.read_text(encoding="utf-8"), filename=str(p))
        except SyntaxError as exc:
            errors.append(f"{p.relative_to(ROOT)}: {exc}")
    ok = len(errors) == 0
    status = "OK" if ok else "HATA"
    print(f"[{status}] Python sözdizimi: {len(py_files)} dosya tarandı, {len(errors)} hata.")
    for err in errors:
        print(f"  - {err}")
    return ok


def check_git_and_lock_files() -> bool:
    locks = sorted(ROOT.rglob("~$*.docx"))
    lock_ok = len(locks) == 0
    print(f"[{'OK' if lock_ok else 'UYARI'}] Geçici kilit dosyası (~$*.docx): {len(locks)}")
    for p in locks:
        print(f"  - {p.relative_to(ROOT)}")

    bad_tracked = []
    try:
        out = subprocess.check_output(["git", "ls-files", "-z"], cwd=ROOT).decode("utf-8", errors="replace")
        for f in out.split("\0"):
            if not f:
                continue
            fl = f.lower()
            if "~$" in fl or fl.endswith((".mp4", ".webm", ".mkv", ".mov", ".env")):
                bad_tracked.append(f)
        git_ok = len(bad_tracked) == 0
        print(f"[{'OK' if git_ok else 'HATA'}] Git takip hijyeni: {len(bad_tracked)} istenmeyen dosya (mp4/webm/mkv/mov/env/~$).")
        for f in bad_tracked:
            print(f"  - {f}")
    except Exception as exc:
        print(f"[BİLGİ] git ls-files çalıştırılamadı: {exc}")
        git_ok = True

    return lock_ok and git_ok


def main() -> int:
    print("=== Saha El Kitabı Salt Okunur Denetim ===")
    results = [check_ayarlar()]
    check_konular()
    results.extend([
        check_index_and_pwa(),
        check_rehberler(),
        check_media_and_cards(),
    ])
    check_docx_hygiene()
    results.extend([
        check_transkriptler_and_videos(),
        check_python_syntax(),
        check_git_and_lock_files(),
    ])
    print("=========================================")
    return 0 if all(results) else 1


if __name__ == "__main__":
    sys.exit(main())
