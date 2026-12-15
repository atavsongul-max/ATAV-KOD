# ATAV-KOD

Koordinatlara göre çevresel ve jeofizik veri çeken Python araçları.

## isin_verisi_cek_secmeli.py

Excel'deki koordinatlar (UTM veya enlem/boylam) için şunları çeker ve
`<dosya adı>_sonuc.xlsx` dosyasına yazar:

- Rakım (Open-Meteo)
- UV indeksi (anlık ve günlük maksimum; poligon merkezleri için aylık NASA POWER)
- Güneş ışınımı, yıllık ve aylık (PVGIS)
- Yaklaşık kozmik ışın dozu (rakım formülü)
- Poligon merkezi ve alan hesabı

### Çalıştırma

```bash
python -m pip install --user openpyxl
python isin_verisi_cek_secmeli.py
```

Çift tıklayarak da çalıştırabilirsiniz: Excel dosyasını seçtiğiniz bir pencere açılır.

### EMIT uydu verisi (isteğe bağlı)

Çalıştırma sırasında "EMIT uydu verisi indirilsin mi?" sorusuna **e** derseniz,
noktalarınızın üzerinden geçen en yeni NASA EMIT sahnesini bulur ve indirir
ürün menüsünden seçtiğiniz ürün için (L2A Yansıma / L2B Mineraloji / L1B Radyans).

Bu, NASA Earthdata hesabı gerektirir. Hesabınızı script ile **aynı klasöre**
`EARTH DATA.txt` (veya `earthdata.txt`) olarak kaydedin:

```
kullanici_adi
sifre
```

- 1. satır: Earthdata kullanıcı adınız, 2. satır: şifreniz
- Hesap yoksa ücretsiz açın: https://urs.earthdata.nasa.gov
- Şifreniz ekrana yazdırılmaz, yalnızca NASA'ya giriş için kullanılır
- Sahne dosyaları 1–2 GB olabilir; "yalnızca bağlantılar listelensin mi?" sorusuna
  **e** derseniz dosya indirilmez, indirme bağlantıları Excel'e yazılır

Komut satırından: `python isin_verisi_cek_secmeli.py --emit-urun 1 --emit-liste`

## gravite_anomali_cek.py

Excel'deki koordinatlar için **EGM2008 gravite anomalisi** çeker (BGI'nin
"EGM2008 anomaly maps visualization" aracının kullandığı modelin aynısı;
veriler ICGEM – GFZ Potsdam hesaplama servisinden alınır):

- Serbest hava anomalisi (mGal) — ICGEM servisi, model menülü (EGM2008, EIGEN-6C4, XGM2019e, GECO)
- Rakım (Open-Meteo) ve bununla yaklaşık **Bouguer anomalisi** (düzlem levha, 2.67 g/cm³)
- Sonuçlar Excel'in yanındaki `<excel adı>_gravite` KLASÖRÜNE yazılır:
  `gravite_sonuc.xlsx`, `gravite_sonuc.csv`, `icgem_ham_yanit.txt`,
  `icgem_gonderilen_noktalar.txt`

```bash
python gravite_anomali_cek.py
```

Girdi biçimi `isin_verisi_cek_secmeli.py` ile aynıdır (UTM Doğu/Kuzey veya
Enlem/Boylam sütunları; sistem ve zon menüden seçilir veya dosyadan okunur).

Not: ICGEM servisi ücretsizdir, hesap gerektirmez. Servis adresi veya form
alanları değişirse scriptin başındaki `ICGEM_URLLERI` listesini güncelleyin;
hata durumunda script tarayıcıda açılacak adresi de yazar.
