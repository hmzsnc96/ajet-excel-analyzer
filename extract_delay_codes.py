#!/usr/bin/env python3
"""
Delay Code Dictionary Extractor
Excel dosyasından gecikme kodlarını ve açıklamalarını çıkartır.
"""

import pandas as pd
import json
import sys
from pathlib import Path

def extract_delay_codes(excel_path):
    """Excel'den tüm delay code ve açıklamalarını çıkart"""
    print(f"📖 Excel dosyası okunuyor: {excel_path}")

    # Excel'i oku
    df = pd.read_excel(excel_path)

    # Delay code sütunlarını bul
    code_columns = [
        'Delay Sub Code 1st',
        'Delay Sub Code 2nd',
        'Delay Sub Code 3rd',
        'Delay Sub Code 4th'
    ]

    delay_dict = {}
    total_codes = 0

    for i, code_col in enumerate(code_columns, 1):
        if code_col not in df.columns:
            print(f"⚠️  Sütun bulunamadı: {code_col}")
            continue

        # Açıklama sütunu (bir sonraki sütun)
        code_idx = df.columns.get_loc(code_col)
        desc_col = df.columns[code_idx + 1]

        print(f"🔍 İşleniyor: {code_col} -> {desc_col}")

        # Her satırı kontrol et
        for idx, row in df.iterrows():
            code = row[code_col]
            desc = row[desc_col]

            # Geçerli kod ve açıklama kontrolü
            if pd.notna(code) and pd.notna(desc):
                code_str = str(code).strip()
                desc_str = str(desc).strip()

                # Geçersiz değerleri filtrele
                if code_str and desc_str and code_str != 'N/A' and desc_str != '?':
                    # Daha uzun açıklama varsa güncelle
                    if code_str not in delay_dict or len(desc_str) > len(delay_dict[code_str]):
                        delay_dict[code_str] = desc_str
                        total_codes += 1

    print(f"\n✅ Toplam {len(delay_dict)} benzersiz gecikme kodu bulundu")
    print(f"📊 Toplam {total_codes} kod-açıklama eşleşmesi işlendi")

    return delay_dict

def save_to_json(delay_dict, output_path):
    """Sözlüğü JSON dosyasına kaydet"""
    # Kodları alfabetik sırala
    sorted_dict = dict(sorted(delay_dict.items()))

    with open(output_path, 'w', encoding='utf-8') as f:
        json.dump(sorted_dict, f, ensure_ascii=False, indent=2)

    print(f"💾 JSON dosyası kaydedildi: {output_path}")
    print(f"📦 Dosya boyutu: {Path(output_path).stat().st_size / 1024:.2f} KB")

def preview_codes(delay_dict, count=10):
    """İlk N kodu göster"""
    print(f"\n🔎 İlk {count} gecikme kodu:")
    print("-" * 80)

    for i, (code, desc) in enumerate(list(delay_dict.items())[:count], 1):
        desc_preview = desc[:60] + '...' if len(desc) > 60 else desc
        print(f"{i:2d}. {code:6s} -> {desc_preview}")

    if len(delay_dict) > count:
        print(f"... ve {len(delay_dict) - count} kod daha")

def main():
    """Ana fonksiyon"""
    print("🦀 AJET Delay Code Dictionary Extractor")
    print("=" * 80)

    # Excel dosyası yolunu al
    if len(sys.argv) > 1:
        excel_path = sys.argv[1]
    else:
        # Varsayılan: mevcut dizinde Excel dosyası ara
        excel_files = list(Path('.').glob('*.xlsx'))
        if not excel_files:
            print("❌ Hata: Excel dosyası bulunamadı!")
            print("Kullanım: python extract_delay_codes.py <excel_dosyasi.xlsx>")
            sys.exit(1)
        excel_path = excel_files[0]

    # Excel'den çıkart
    delay_dict = extract_delay_codes(excel_path)

    if not delay_dict:
        print("❌ Hiç gecikme kodu bulunamadı!")
        sys.exit(1)

    # Preview göster
    preview_codes(delay_dict, 15)

    # JSON'a kaydet
    output_path = 'delay_codes.json'
    save_to_json(delay_dict, output_path)

    print("\n✨ İşlem tamamlandı!")
    print(f"📝 Kullanım: JavaScript'te delay_codes.json dosyasını import edin")

if __name__ == '__main__':
    main()
