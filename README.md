# Araçlar

Araç tanımlama uygulaması (Markalar uygulamasının aynısı, araçlar için).

- Web: https://deenizacar.github.io/Araclar/
- Android APK: https://deenizacar.github.io/Araclar/apk/

## Özellikler
- **Araç Ekle** / satıra çift dokunma: **Plaka**, **Marka**, **Sevkiyat Aracı** tiki. Aynı plaka ikinci kez eklenemez (boşluklar yok sayılır: `34ABC123` = `34 ABC 123`). Plaka otomatik büyük harfe çevrilir.
- **Marka önerisi:** Marka sahası, Markalar uygulamasındaki aktif markaları (web'de aynı sitede olduğundan) ve araçlarda kullanılmış markaları önerir.
- **Tablo:** Plaka, Marka. Seçili satırda **yukarı / aşağı taşı**, **düzenle**, **sil** simgeleri. Sevkiyat araçları plakanın altında `SEVKİYAT` etiketiyle görünür.
- **Sıralama:** *Kayıt Sırasına Göre* (taşınabilir) / *Plakaya Göre* (taşıma yapılamaz).
- **Arama:** Yazılan her kelime boşluk/Enter ile etikete dönüşür; plaka veya markada geçen araçlar listelenir.
- **Basılı tutma:** `Kaydı Sil` / `Sevkiyat Aracı Yap`–`Sevkiyat Aracı Değil` / `Vazgeç`. Silinen araç **Silinen Araç Arşivi**'ne gider (Silme Zamanı, Plaka, Marka).
- **Dışa / İçe Aktar:** `.xlsx` (sayfa `Araçlar`: Plaka, Marka, Sevkiyat Aracı = Evet/Hayır). İçe aktarma sadece yeni plakaları ekler.
- **Kapat** (sadece Android) ve geri tuşu çıkış onayı sorar.

## Veri (diğer programlarda kullanmak için)
Veriler cihazda `localStorage`'da tutulur:

| Anahtar | Biçim |
|---|---|
| `ar_arac` | `[{id, plaka, marka, sevkiyat}]` — `sevkiyat` true/false, dizinin sırası = kayıt sırası |
| `ar_silinen` | `[{id, zaman, plaka, marka, sevkiyat}]` — `zaman` ISO tarih |

**Web'de:** Diğer programlar da `deenizacar.github.io` altında yayınlandığı için aynı tarayıcıda `localStorage.getItem('ar_arac')` ile doğrudan okuyabilir.

**Android'de:** `www/paylas.js` `ar_arac` verisini Capacitor Preferences'a da yazar; CI'da `native/kur.mjs` Android projesine `VeriPaylasim` sağlayıcısını ekler.
Okumak için: authority `com.deenizacar.araclar.paylasim`, `call("oku")` → Bundle içinde `veri` (JSON metni).
Sadece paket adı `com.deenizacar.` ile başlayan **ve** aynı anahtarla imzalanmış uygulamalar okuyabilir (Sipariş Hazırlama ve ileride yapılacaklar). Okuyan uygulamanın manifest'ine `<queries><package android:name="com.deenizacar.araclar" /></queries>` eklenmelidir.

## Teknik
Saf HTML/CSS/JS (`www/`), Capacitor 7 ile Android'e paketlenir.
`main` dalına her push'ta `.github/workflows/deploy.yml` APK'yı derler ve siteyle birlikte GitHub Pages'e yayınlar.
İmza için repo'da `DEBUG_KEYSTORE_B64` secret'ı gerekir (Markalar ile aynı anahtar; paket kimliği: `com.deenizacar.araclar`).

Yerelde: `npm run serve` → http://localhost:5173
