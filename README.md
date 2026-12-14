# ATAV-KOD

Koordinatlara göre çevresel veri çeken Python araçları.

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
`EARTH DATA.txt` (veya `earthdata.txt`) olarak kaydedin. Üç biçim de kabul edilir:

INI biçimi (önerilen):
```
[earthdata]
kullanici_adi = sizin_adiniz
sifre = sizin_sifreniz
```

veya düz iki satır (1. satır kullanıcı adı, 2. satır şifre):
```
kullanici_adi
sifre
```

veya `anahtar = değer` satırları:
```
kullanici_adi = sizin_adiniz
sifre = sizin_sifreniz
```

- Hesap yoksa ücretsiz açın: https://urs.earthdata.nasa.gov
- Şifreniz ekrana yazdırılmaz, yalnızca NASA'ya giriş için kullanılır
- Sahne dosyaları 1–2 GB olabilir; "yalnızca bağlantılar listelensin mi?" sorusuna
  **e** derseniz dosya indirilmez, indirme bağlantıları Excel'e yazılır

Komut satırından: `python isin_verisi_cek_secmeli.py --emit-urun 1 --emit-liste`
