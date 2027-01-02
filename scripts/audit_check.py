#!/usr/bin/env python3
"""Salt okunur proje denetim betiği (Saha El Kitabı).

Hiçbir dosyayı değiştirmez, geçici dosya veya __pycache__ üretmez.
"""

import ast
import json
import pathlib
import sys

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


def check_index_html() -> bool:
    path = ROOT / "index.html"
    if not path.exists():
        print("[HATA] index.html bulunamadı.")
        return False
    size_bytes = path.stat().st_size
    size_mb = size_bytes / (1024 * 1024)
    in_range = 4.0 <= size_mb <= 6.0
    status = "OK" if in_range else "UYARI"
    print(f"[{status}] index.html boyutu: {size_mb:.2f} MB ({size_bytes} byte) [beklenen: 4.0–6.0 MB]")
    return in_range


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


def check_transkriptler() -> bool:
    tr_dir = ROOT / "videolar" / "video transkriptleri"
    if not tr_dir.exists():
        print("[HATA] videolar/video transkriptleri/ klasörü bulunamadı.")
        return False
    files = sorted(p for p in tr_dir.iterdir() if p.is_file())
    # Benzersiz baz isimleri say (ör. EN/TR veya farklı uzantılar birlikteyse 47 çift = 94 dosya)
    base_names = {p.stem.replace("_tr", "").replace("_en", "") for p in files}
    count_info = len(base_names) if len(base_names) > 0 else len(files)
    ok = count_info >= 47
    status = "OK" if ok else "UYARI"
    print(f"[{status}] Transkriptler: {len(files)} dosya (~{count_info} benzersiz kayıt, beklenen: 47)")
    return ok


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


def check_lock_files() -> bool:
    locks = sorted(ROOT.rglob("~$*.docx"))
    ok = len(locks) == 0
    status = "OK" if ok else "UYARI"
    print(f"[{status}] Geçici kilit dosyası (~$*.docx): {len(locks)}")
    for p in locks:
        print(f"  - {p.relative_to(ROOT)}")
    return ok


def main() -> int:
    print("=== Saha El Kitabı Salt Okunur Denetim ===")
    results = [
        check_ayarlar(),
    ]
    check_konular()
    results.extend([
        check_index_html(),
        check_rehberler(),
        check_transkriptler(),
        check_python_syntax(),
        check_lock_files(),
    ])
    print("=========================================")
    return 0 if all(results) else 1


if __name__ == "__main__":
    sys.exit(main())
