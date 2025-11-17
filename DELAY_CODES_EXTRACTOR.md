# 📖 Delay Code Dictionary Extractor

Excel dosyasından gecikme kodlarını ve açıklamalarını otomatik olarak çıkartıp JSON dosyasına kaydeder.

## 🚀 Kullanım

### 1. Python Script ile Çıkart

```bash
# Direkt çalıştır (mevcut dizindeki ilk .xlsx dosyasını kullanır)
python extract_delay_codes.py

# Veya belirli bir dosya belirt
python extract_delay_codes.py path/to/your/file.xlsx
```

### 2. Çıktı

Script `delay_codes.json` dosyası oluşturur:

```json
{
  "09C": "PAX CONNECTING FROM DELAYED FLIGHT",
  "51C": "AIRCRAFT DEFECT",
  "89K": "LATE DELIVERY LOADING/UNLOADING",
  "89Z": "REACTIONARY - PREVIOUS LATE DEPARTURE OR ARRIVAL OF AIRCRAFT",
  "93Z": "REACTIONARY - PREVIOUS LATE DEPARTURE OR LATE ARRIVAL OF AIRCRAFT",
  "96T": "AIRCRAFT ROTATION - OTHER"
}
```

## 💻 JavaScript'te Kullanım

### Rust WASM versiyonunda:

```javascript
// delay_codes.json'u import et
import delayCodesDict from './delay_codes.json' assert { type: 'json' };

// Kullan
const description = delayCodesDict[code] || `Açıklama bulunamadı (Kod: ${code})`;
```

### Standart JavaScript versiyonunda:

```javascript
// Fetch ile yükle
const response = await fetch('delay_codes.json');
const delayCodesDict = await response.json();

// Kullan
const description = delayCodesDict[code] || `Açıklama bulunamadı (Kod: ${code})`;
```

## ✨ Avantajlar

- ✅ **Hızlı**: Her seferinde Excel parse etmek yok
- ✅ **Hafif**: Sadece ~5-10 KB JSON dosyası
- ✅ **Kolay güncelleme**: JSON'u manuel düzenleyebilirsin
- ✅ **Performanslı**: O(1) lookup time
- ✅ **Portable**: JSON dosyasını istediğin yerde kullan

## 🔧 Gereksinimler

```bash
pip install pandas openpyxl
```

## 📊 Örnek Çıktı

```
🦀 AJET Delay Code Dictionary Extractor
================================================================================
📖 Excel dosyası okunuyor: data.xlsx
🔍 İşleniyor: Delay Sub Code 1st -> Unnamed: 9
🔍 İşleniyor: Delay Sub Code 2nd -> Unnamed: 11
🔍 İşleniyor: Delay Sub Code 3rd -> Unnamed: 13
🔍 İşleniyor: Delay Sub Code 4th -> Unnamed: 15

✅ Toplam 47 benzersiz gecikme kodu bulundu
📊 Toplam 23,451 kod-açıklama eşleşmesi işlendi

🔎 İlk 15 gecikme kodu:
--------------------------------------------------------------------------------
 1. 09C    -> PAX CONNECTING FROM DELAYED FLIGHT
 2. 51C    -> AIRCRAFT DEFECT
 3. 89K    -> LATE DELIVERY LOADING/UNLOADING
 4. 89Z    -> REACTIONARY - PREVIOUS LATE DEPARTURE OR ARRIVAL OF AIRCRAFT
 5. 93Z    -> REACTIONARY - PREVIOUS LATE DEPARTURE OR LATE ARRIVAL OF...
... ve 32 kod daha

💾 JSON dosyası kaydedildi: delay_codes.json
📦 Dosya boyutu: 8.45 KB

✨ İşlem tamamlandı!
```

## 🎯 Ne Zaman Yeniden Çıkart?

- Yeni Excel dosyası geldiğinde
- Yeni gecikme kodları eklendiğinde
- Açıklamalar güncellendiğinde

Script her zaman **en uzun açıklamayı** seçer, böylece en detaylı bilgi saklanır.
