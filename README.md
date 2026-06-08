# GSC Link Tarama Botu

Google Search Console URL Inspection API kullanarak sitemap'teki tüm URL'lerin indeks durumunu toplu olarak kontrol eden araç.

## Özellikler

- Sitemap index + alt sitemapları otomatik okur
- Her URL için indeks durumu, tarama tarihi ve canonical bilgisini çeker
- Günlük 1900 istek limitini yönetir — kaldığı yerden devam eder
- Sonuçları renkli Excel dosyasına (`.xlsx`) aktarır
- Streamlit dashboard ile taramayı görsel olarak izler

## Kurulum

### Gereksinimler

Python 3.9+

```bash
pip install google-auth google-auth-oauthlib google-auth-httplib2 google-api-python-client openpyxl requests streamlit pandas
```

### Google Cloud Console Ayarları (bir kez yapılır)

1. [console.cloud.google.com](https://console.cloud.google.com) → Yeni proje oluştur
2. **APIs & Services → Library → "Google Search Console API"** → Etkinleştir
3. **APIs & Services → Credentials → Create Credentials → OAuth 2.0 Client ID**
   - Application type: **Desktop App**
   - JSON olarak indir → dosyayı `credentials.json` adıyla projeye koy

## Kullanım

### 1. Ayarları Düzenle

`gsc_index_checker.py` dosyasının üstündeki sabitleri kendi sitenize göre güncelleyin:

```python
SITEMAP_URL = "https://www.siteniz.com/sitemap.xml"
SITE_URL    = "https://www.siteniz.com/"   # GSC'deki mülk adresi
```

### 2. Terminal ile Çalıştır

```bash
python gsc_index_checker.py
```

İlk çalıştırmada tarayıcıda Google hesabı onay ekranı açılır. Onaylandıktan sonra tarama başlar.

### 3. Dashboard ile Çalıştır (önerilen)

```bash
streamlit run dashboard.py
```

Tarayıcıda `http://localhost:8501` adresini açın. **▶ Taramayı Başlat** butonuna tıklayın.

## Çıktı

| Dosya | İçerik |
|---|---|
| `indeks_durumu.xlsx` | Tüm URL'lerin durumu, renk kodlu |
| `progress.json` | İlerleme kaydı (kaldığı yerden devam için) |

### Excel Renk Kodları

| Renk | Anlam |
|---|---|
| Yeşil | İndekste |
| Kırmızı | İndeks dışı |
| Sarı | Belirsiz / kısmi |

## Günlük Limit

Google Search Console API günde **2000 istek** limitine sahiptir. Script limit dolduğunda durur ve ertesi gün kaldığı yerden devam eder.

## Lisans

MIT
