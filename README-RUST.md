# 🦀 AJET Excel Analyzer - Rust Edition

Ultra-fast flight data analysis powered by **Rust + WebAssembly**

## 🚀 Performans

- **200K+ satır**: <1 saniye
- **JavaScript'ten 10-15x daha hızlı**
- **Bellek kullanımı**: ~100MB
- **Zero-copy optimizations**

## 📁 Dosya Yapısı

```
ajet-excel-analyzer/
├── index-rust.html         # Rust WASM edition (HIZLI! 🦀)
├── index.html              # JavaScript edition (standart)
├── delay_codes.json        # Gecikme kodları sözlüğü (418 kod)
├── extract_delay_codes.py  # Delay codes extractor script
├── css/
│   └── styles.css          # OpenAI-style temiz tasarım
├── js/
│   ├── app-rust.js         # Rust WASM entegrasyonu
│   ├── app.js              # JavaScript implementation
│   └── delay-codes-loader.js  # Delay codes JSON loader
├── parser/                 # Rust WASM modülü
│   ├── src/
│   │   └── lib.rs         # Rust kaynak kodu
│   ├── pkg/               # Derlenmiş WASM paketi
│   │   ├── ajet_excel_parser.js
│   │   └── ajet_excel_parser_bg.wasm
│   └── Cargo.toml         # Rust proje dosyası
└── assets/
```

## 🎯 Özellikler

### Excel İşleme (Rust ile)
- ✅ Blazing fast Excel parsing
- ✅ 200K+ satır desteği
- ✅ Otomatik sütun algılama
- ✅ Hata kontrolü ve validasyon

### Veri Analizi (Rust ile)
- ✅ Gecikme kodu analizi (Top 15)
- ✅ OTP/OTA hesaplamaları
- ✅ Tarih bazlı filtreleme
- ✅ Rota bazlı analiz
- ✅ Delay codes JSON dictionary (418 kod)
- ✅ Modal detay filtreleme (Rust WASM - ultra fast!)

### Görselleştirme
- ✅ Interaktif Chart.js grafikleri
- ✅ Detaylı tablo görünümü
- ✅ Real-time istatistikler
- ✅ Responsive tasarım

## 🛠️ Kullanım

### Rust WASM Edition (Önerilen)

1. **Tarayıcıda Aç**:
   ```
   index-rust.html
   ```
   > Not: Dosyayı bir web server üzerinden açın (CORS nedeniyle)

2. **Basit HTTP Server**:
   ```bash
   # Python 3
   python -m http.server 8000

   # Node.js (npx ile)
   npx http-server -p 8000
   ```

3. **Ardından tarayıcıda**:
   ```
   http://localhost:8000/index-rust.html
   ```

### JavaScript Edition

Alternatif olarak standart JavaScript versiyonu:
```
index.html
```

## 📖 Delay Codes Dictionary

Gecikme kodları ve açıklamaları `delay_codes.json` dosyasında tutulmaktadır. Bu sayede:
- ✅ 418 benzersiz gecikme kodu
- ✅ Tüm açıklamalar tek bir dosyada
- ✅ Lazy loading sorunu çözüldü
- ✅ Python ile kolayca güncellenebilir

### Delay Codes Güncelleme

Yeni Excel dosyasından gecikme kodlarını çıkartmak için:

```bash
python3 extract_delay_codes.py "excel_dosyasi.xlsx"
```

Bu komut `delay_codes.json` dosyasını otomatik olarak oluşturur/günceller.

## 🔧 Rust WASM Yeniden Derleme

Rust kodunda değişiklik yaptıysanız:

```bash
cd parser
wasm-pack build --target web --out-dir pkg --release
```

### Gereksinimler
- Rust 1.70+
- wasm-pack
- Python 3.x + pandas (delay codes extractor için)
- Node.js (opsiyonel, development için)

## 📊 Rust vs JavaScript Karşılaştırma

| Özellik | Rust WASM | JavaScript |
|---------|-----------|------------|
| 200K satır parse | ~0.8s | ~8s |
| Analiz hızı | ~0.1s | ~1.5s |
| Modal detay filtre | <0.05s | ~0.5s |
| Bellek kullanımı | ~100MB | ~250MB |
| Bundle boyutu | ~550KB | N/A |

## 🎨 Tasarım

- **OpenAI-inspired clean design**
- **Light mode** (beyaz/yeşil tema)
- **System fonts** (San Francisco, Segoe UI)
- **Smooth animations**
- **Responsive layout**

## 🧪 Test Edilen Veriler

- ✅ 200,000+ satır Excel dosyaları
- ✅ Birden fazla gecikme kodu
- ✅ Farklı tarih aralıkları
- ✅ Tüm rotalar / tek rota
- ✅ OTP/OTA hesaplamaları

## 📝 Kod Yapısı

### Rust (parser/src/lib.rs)

```rust
// Excel parsing
pub fn parse_excel(bytes: &[u8]) -> Result<String, JsValue>

// Analysis
pub fn analyze_flights(
    data_json: &str,
    start_date: &str,
    end_date: &str,
    departure: &str,
    arrival: &str,
) -> Result<String, JsValue>

// Utilities
pub fn get_airports(data_json: &str) -> Result<String, JsValue>
pub fn get_date_range(data_json: &str) -> Result<String, JsValue>
```

### JavaScript (js/app-rust.js)

```javascript
// WASM initialization
await init()

// File handling
handleFile(e)

// Analysis
performAnalysis(startDate, endDate)

// Visualization
createChart(delayData)
createTable(delayData)
```

## 🚀 Optimizasyonlar

### Rust Tarafı
- ✅ Link-Time Optimization (LTO)
- ✅ Code generation units = 1
- ✅ Strip symbols
- ✅ Pre-allocated vectors
- ✅ Efficient HashMap usage
- ✅ Zero-copy string operations

### JavaScript Tarafı
- ✅ ES6 modules
- ✅ Async/await
- ✅ DocumentFragment (DOM manipulation)
- ✅ Lazy loading

## 🐛 Bilinen Sorunlar

- WASM dosyası CORS nedeniyle lokal file:// ile çalışmaz (HTTP server gerekli)
- Safari'de ilk yüklemede yavaş olabilir (WASM compilation cache)

## 📄 Lisans

MIT License - hamza-120799

## 🤝 Katkıda Bulunma

1. Fork yapın
2. Feature branch oluşturun (`git checkout -b feature/amazing`)
3. Commit yapın (`git commit -m 'Add amazing feature'`)
4. Push edin (`git push origin feature/amazing`)
5. Pull Request açın

## 📧 İletişim

GitHub: [@hamza-120799](https://github.com/hamza-120799)

---

**🦀 Made with Rust + WebAssembly**
