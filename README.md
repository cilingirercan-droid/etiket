# Etiket Oluşturucu

Excel listesindeki isimleri, Word etiket şablonundaki (64x34mm vb.) tabloya
otomatik olarak **"Önek AD SOYAD"** formatında yerleştiren masaüstü uygulaması.

- Excel'de hangi sekme / hangi sütun kullanılacağını sen seçersin (önizlemeli).
- Word şablonundaki tabloyu otomatik analiz eder: hangi hücrelerin gerçek
  etiket, hangilerinin boşluk/ayraç sütunu olduğunu genişliklerinden anlar.
- Metni her etiket hücresinde hem yatayda hem dikeyde ortalar.
- Şablonun font, kenar boşlukları, sayfa ayarları gibi her şeyi olduğu gibi korur.
- Önek metnini ("Sayın" vb.) ve yazı boyutunu arayüzden değiştirebilirsin.

---

## 1) Bilgisayarında deneme (geliştirme modu)

Node.js (18+) kurulu olmalı: https://nodejs.org

```bash
cd etiket-olusturucu
npm install
npm start
```

Uygulama açılınca:
1. Excel dosyanı sürükle-bırak yap veya "gözat" ile seç.
2. Açılan sekme/sütun listesinden isimlerin olduğu sütunu seç (önizleme
   tablosunda hangi sütunun ne içerdiğini görürsün).
3. Word etiket şablonunu (.docx) seç.
4. Gerekirse önek metnini ve yazı boyutunu değiştir.
5. **"Etiketleri Oluştur"** butonuna bas, kayıt yerini seç. Hazır!

---

## 2) .dmg dosyası nasıl elde edilir?

### Yöntem A — GitHub Actions ile bulutta derleme (Mac'in yoksa)

1. Bu klasörü GitHub'da boş bir repoya yükle:
   ```bash
   cd etiket-olusturucu
   git init
   git add .
   git commit -m "İlk sürüm"
   git branch -M main
   git remote add origin https://github.com/KULLANICI_ADIN/REPO_ADIN.git
   git push -u origin main
   ```
2. GitHub'da **Actions** sekmesine git, "Build" iş akışının otomatik
   başladığını göreceksin (birkaç dakika sürer).
3. Tamamlanınca **Artifacts** bölümünden `etiket-olusturucu-macos-latest`
   dosyasını indir. İçinden **iki** `.dmg` çıkacak:
   - `Etiket Oluşturucu-1.1.0-arm64.dmg` → **Apple Silicon** Mac'ler için
     (M1 / M2 / M3 / M4 çipli)
   - `Etiket Oluşturucu-1.1.0-x64.dmg` → **Intel** Mac'ler için

   Hangisini kullanacağını bilmiyorsan: **Elma menüsü → Bu Mac Hakkında**'ya
   bak. "Çip" veya "İşlemci" satırında Apple M... yazıyorsa arm64, Intel
   yazıyorsa x64 sürümünü kullan.

### Yöntem B — Bir Mac'in varsa: yerel derleme

```bash
cd etiket-olusturucu
npm install
npm run dist:mac
```

`release/` klasöründe hem `arm64` hem `x64` `.dmg` dosyaları oluşur.

---

## 3) Kurulum ve "kötü amaçlı yazılım" uyarısı hakkında ÖNEMLİ NOT

Bu uygulama Apple'ın **resmi onayından (notarizasyon)** geçmemiştir, çünkü bu
işlem ücretli bir Apple Developer üyeliği ($99/yıl) gerektirir. Bu yüzden
macOS, özellikle **çok yeni sürümlerde (Sequoia / macOS 26 ve üzeri)**,
uygulamayı ilk açılışta engelleyebilir veya "kötü amaçlı yazılım" uyarısı
gösterebilir.

**Bunu aşmak için, `.dmg`'den kurduktan sonra:**

1. Uygulamayı **çift tıklama**, önce **sağ tık** (veya iki parmakla tık)
2. Açılan menüden **"Aç"** seç
3. Çıkan uyarı penceresinde tekrar **"Aç"** butonuna bas

Bu adım sadece **ilk açılışta** gereklidir; sonrasında normal çift tıklayarak
açabilirsin.

**Hâlâ "taşındı / silindi" şeklinde engelleniyorsa**, sırayla dene:

- **Sistem Ayarları → Gizlilik ve Güvenlik** sayfasının en altında
  uygulamanın engellendiğine dair bir satır ve **"Yine de Aç"** butonu olur.
- Terminal'den karantina etiketini temizle:
  ```bash
  xattr -cr "/Applications/Etiket Oluşturucu.app"
  ```
- **En kesin çözüm — kendi Mac'inde derle (Yöntem B):** İnternetten
  *indirilen* dosyalara macOS ekstra bir "karantina" etiketi ekliyor ve asıl
  sert engellemeler bu etikete bakıyor. Kendi Mac'inde `npm run dist:mac` ile
  ürettiğin dosyada bu etiket hiç oluşmadığı için genelde hiç uyarı çıkmadan
  açılır.
- Bunlar da yetmezse, gerçek ve kalıcı çözüm bir **Apple Developer Program**
  üyeliği alıp uygulamayı **notarize etmektir** — bu noktadan sonra hiçbir
  Mac'te hiçbir uyarı çıkmaz. İstersen bu adımı da birlikte kurabiliriz.

---

## Proje yapısı

```
etiket-olusturucu/
├── main/              Electron ana süreç (pencere, dosya diyalogları)
├── renderer/           Arayüz (HTML/CSS/JS)
├── lib/processor.js    Çekirdek mantık: Excel okuma + Word şablonuna yerleştirme
├── build/icon.png              Uygulama ikonu
├── build/entitlements.mac.plist  macOS imzalama izinleri (JIT vb. için gerekli)
└── .github/workflows/build.yml   Otomatik .dmg/.exe/.AppImage üretimi
```

## Farklı bir etiket şablonu kullanmak istersen

Uygulama şablon bağımsızdır: herhangi bir tablo içeren `.docx` dosyasını
yükleyebilirsin. Tablodaki en geniş sütunları otomatik olarak "gerçek etiket
hücresi" kabul eder, dar sütunları (varsa ayraç/boşluk sütunları) değiştirmeden
bırakır.
