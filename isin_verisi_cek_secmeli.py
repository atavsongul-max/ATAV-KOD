#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
SEÇMELİ SÜRÜM (saf Python: pandas/numpy/pyproj/requests GEREKTİRMEZ).
Çift tıklayarak veya "python isin_verisi_cek_secmeli.py" ile çalıştırın:
  1) Excel seçme penceresi açılır, istediğiniz dosyayı seçersiniz,
  2) koordinat sistemini ve zonu menüden seçersiniz,
  3) sonuç, seçtiğiniz dosyanın yanına "<dosya adı>_sonuc.xlsx" olarak yazılır,
  4) isterseniz noktalarınızın üzerinden geçen NASA EMIT uydu sahnesini indirir:
     giriş için script ile AYNI KLASÖRDE "EARTH DATA.txt" (veya earthdata.txt)
     olmalıdır; 1. satır: kullanıcı adı, 2. satır: şifre.

Kurulum (bir kez):  python -m pip install --user openpyxl

Excel sütunları: Ad (isteğe bağlı) | Doğu | Kuzey (UTM, metre)
            veya Ad (isteğe bağlı) | Enlem | Boylam (derece)
Türkiye'de Y = Doğu, X = Kuzey'dir; sütunları "Doğu" ve "Kuzey" diye adlandırın.
"""
import argparse
import base64
import json
import math
import os
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
from collections import defaultdict

from openpyxl import Workbook, load_workbook

from pathlib import Path
from configparser import ConfigParser, Error as ConfigError

HESAP_DOSYASI = Path(__file__).resolve().parent / "EARTH DATA.TXT"
HESAPLAR = ConfigParser(interpolation=None)


def hesap_dosyasi_bul():
    """Script ile aynı klasörde EARTH DATA.TXT / earthdata.txt gibi dosyayı arar."""
    klasor = Path(__file__).resolve().parent
    for ad in ("EARTH DATA.TXT", "EARTH DATA.txt", "earthdata.txt", "earth_data.txt"):
        y = klasor / ad
        if y.is_file():
            return y
    try:
        for y in sorted(klasor.glob("earthdata*.txt")):
            return y
    except OSError:
        pass
    return HESAP_DOSYASI


def hesaplari_oku(yol=None):
    """Hesap dosyasını okur. INI bölümü yoksa düz biçimi de kabul eder:
    1. satır kullanıcı adı, 2. satır şifre; ya da 'kullanici_adi=...' / 'sifre=...' satırları."""
    yol = Path(yol) if yol else hesap_dosyasi_bul()
    HESAPLAR.clear()
    try:
        with yol.open(encoding="utf-8-sig") as f:
            HESAPLAR.read_file(f)
    except ConfigError:
        with yol.open(encoding="utf-8-sig") as f:
            satirlar = [s.strip().strip('"').strip("'")
                        for s in f.read().splitlines() if s.strip()]
        anahtarlar = {"kullaniciadi": "kullanici_adi", "kullanici": "kullanici_adi",
                      "username": "kullanici_adi", "user": "kullanici_adi",
                      "sifre": "sifre", "password": "sifre", "pass": "sifre", "parola": "sifre"}
        degerler = {}
        for sat in satirlar:
            ayrac = "=" if "=" in sat else (":" if ":" in sat else None)
            if ayrac:
                anahtar, deger = sat.split(ayrac, 1)
                t = norm(anahtar)
                if t in anahtarlar and anahtarlar[t] not in degerler:
                    degerler[anahtarlar[t]] = deger.strip().strip('"').strip("'")
                continue
            if "kullanici_adi" not in degerler:
                degerler["kullanici_adi"] = sat
            elif "sifre" not in degerler:
                degerler["sifre"] = sat
        if degerler:
            HESAPLAR["earthdata"] = degerler
    return HESAPLAR


def hesap_al(site):
    return dict(HESAPLAR[site]) if HESAPLAR.has_section(site) else {}


def _kimlik_parola(d):
    u = next((d[k] for k in ("kullanici_adi", "kullanici", "username", "user")
              if d.get(k)), None)
    p = next((d[k] for k in ("sifre", "password", "pass", "parola") if d.get(k)), None)
    return u, p

ZAMAN_ASIMI = 60
BEKLEME = 0.3
HEADERS = {"User-Agent": "isin-verisi-cek/1.0"}

# ----------------------------------------------------------------------
# 1) KOORDİNAT DÖNÜŞÜMÜ (saf Python)
# ----------------------------------------------------------------------
WGS84 = (6378137.0, 1 / 298.257223563)
INTL = (6378388.0, 1 / 297.0)                 # Uluslararası 1924 (ED50)
ED50_WGS84_KAYMA = (-87.0, -98.0, -121.0)     # ED50 -> WGS84 (dx, dy, dz), yaklaşık


def tm_ters(E, N, elips, lon0_deg, k0, E0=500000.0, N0=0.0):
    """Transverse Mercator (Krüger serisi) ters dönüşüm: (E,N) -> (enlem, boylam) derece."""
    a, f = elips
    n = f / (2 - f)
    A = a / (1 + n) * (1 + n**2 / 4 + n**4 / 64)
    beta = [n / 2 - 2 * n**2 / 3 + 37 * n**3 / 96,
            n**2 / 48 + n**3 / 15,
            17 * n**3 / 480]
    delta = [2 * n - 2 * n**2 / 3 - 2 * n**3,
             7 * n**2 / 3 - 8 * n**3 / 5,
             56 * n**3 / 15]
    xi_p = (N - N0) / (k0 * A)
    eta_p = (E - E0) / (k0 * A)
    xi, eta = xi_p, eta_p
    for j, b in enumerate(beta, 1):
        xi -= b * math.sin(2 * j * xi_p) * math.cosh(2 * j * eta_p)
        eta -= b * math.cos(2 * j * xi_p) * math.sinh(2 * j * eta_p)
    chi = math.asin(math.sin(xi) / math.cosh(eta))
    phi = chi
    for j, d in enumerate(delta, 1):
        phi += d * math.sin(2 * j * chi)
    lam = math.radians(lon0_deg) + math.atan2(math.sinh(eta), math.cos(xi))
    return math.degrees(phi), math.degrees(lam)


def geodetik_xyz(lat, lon, elips, h=0.0):
    a, f = elips
    e2 = f * (2 - f)
    p, l = math.radians(lat), math.radians(lon)
    N = a / math.sqrt(1 - e2 * math.sin(p) ** 2)
    return ((N + h) * math.cos(p) * math.cos(l),
            (N + h) * math.cos(p) * math.sin(l),
            (N * (1 - e2) + h) * math.sin(p))


def xyz_geodetik(X, Y, Z, elips):
    a, f = elips
    e2 = f * (2 - f)
    lon = math.atan2(Y, X)
    p = math.hypot(X, Y)
    lat = math.atan2(Z, p * (1 - e2))
    for _ in range(10):
        N = a / math.sqrt(1 - e2 * math.sin(lat) ** 2)
        lat = math.atan2(Z + e2 * N * math.sin(lat), p)
    return math.degrees(lat), math.degrees(lon)


def ed50_to_wgs84(lat, lon):
    X, Y, Z = geodetik_xyz(lat, lon, INTL)
    dx, dy, dz = ED50_WGS84_KAYMA
    return xyz_geodetik(X + dx, Y + dy, Z + dz, WGS84)


def enlem_boylam(sistem, zon, orta_meridyen, dogu, kuzey):
    if sistem == "WGS84":
        return tm_ters(dogu, kuzey, WGS84, (zon - 1) * 6 - 180 + 3, 0.9996)
    if sistem == "ED50":
        la, lo = tm_ters(dogu, kuzey, INTL, (zon - 1) * 6 - 180 + 3, 0.9996)
        return ed50_to_wgs84(la, lo)
    if sistem == "ED50_3":
        la, lo = tm_ters(dogu, kuzey, INTL, orta_meridyen, 1.0)
        return ed50_to_wgs84(la, lo)
    sys.exit(f"Bilinmeyen sistem: {sistem}")


# ----------------------------------------------------------------------
# 2) VERİ KAYNAKLARI
# ----------------------------------------------------------------------
def get_json(url, params=None, deneme=3):
    if params:
        url = url + "?" + urllib.parse.urlencode(params)
    son = None
    for i in range(deneme):
        try:
            istek = urllib.request.Request(url, headers=HEADERS)
            with urllib.request.urlopen(istek, timeout=ZAMAN_ASIMI) as r:
                return json.loads(r.read().decode("utf-8"))
        except Exception as e:  # noqa: BLE001
            son = e
            time.sleep(1.5 * (i + 1))
    raise RuntimeError(str(son))


def rakim_al(lat, lon):
    j = get_json("https://api.open-meteo.com/v1/elevation",
                 {"latitude": f"{lat:.5f}", "longitude": f"{lon:.5f}"})
    return float(j["elevation"][0])


def uv_anlik(lat, lon):
    j = get_json("https://currentuvindex.com/api/v1/uvi",
                 {"latitude": f"{lat:.5f}", "longitude": f"{lon:.5f}"})
    return float(j["now"]["uvi"])


def uv_gun_maks(lat, lon):
    j = get_json("https://api.open-meteo.com/v1/forecast", {
        "latitude": f"{lat:.5f}", "longitude": f"{lon:.5f}",
        "daily": "uv_index_max,uv_index_clear_sky_max",
        "timezone": "auto", "forecast_days": 1})
    d = j["daily"]
    return float(d["uv_index_max"][0]), float(d["uv_index_clear_sky_max"][0])


def pvgis_isinim(lat, lon):
    j = get_json("https://re.jrc.ec.europa.eu/api/v5_3/MRcalc", {
        "lat": f"{lat:.5f}", "lon": f"{lon:.5f}", "horirrad": 1, "outputformat": "json"})
    toplam = defaultdict(list)
    for k in j["outputs"]["monthly"]:
        toplam[int(k["month"])].append(float(k["H(h)_m"]))
    ort = {ay: sum(v) / len(v) for ay, v in toplam.items()}
    return sum(ort.values()), ort


def guvenli(fonk, *args):
    try:
        return fonk(*args)
    except Exception as e:  # noqa: BLE001
        return f"HATA: {str(e)[:80]}"


# ----------------------------------------------------------------------
# 2b) NASA EARTHDATA GİRİŞİ VE EMIT İNDİRME
# ----------------------------------------------------------------------
EARTHDATA_MAKINE = "urs.earthdata.nasa.gov"

EMIT_URUNLER = [
    ("EMITL2ARFL", "L2A Yansıma (Reflectance), .nc"),
    ("EMITL2BMIN", "L2B Mineraloji, .nc"),
    ("EMITL1BRAD", "L1B Radyans, .nc"),
]


def earthdata_giris():
    """HESAPLAR'dan Earthdata kullanıcı adı ve şifresini bulur.
    Önce [earthdata] bölümüne, yoksa kullanıcı adı + şifre içeren ilk bölüme bakar.
    Döner: (kullanıcı, şifre, dosya yolu) veya (None, None, dosya yolu)."""
    yol = str(hesap_dosyasi_bul())
    try:
        hesaplari_oku()
    except (OSError, UnicodeError):
        return None, None, None
    adaylar = [hesap_al("earthdata")]
    for site in HESAPLAR.sections():
        if site != "earthdata":
            adaylar.append(hesap_al(site))
    for d in adaylar:
        u, p = _kimlik_parola(d)
        if u and p:
            return u, p, yol
    return None, None, yol


def netrc_yaz(kullanici, sifre):
    """NASA araçlarının otomatik girişi için ev klasörüne .netrc/_netrc yazar."""
    netrc_yol = os.path.join(os.path.expanduser("~"),
                             "_netrc" if os.name == "nt" else ".netrc")
    try:
        mevcut = ""
        if os.path.isfile(netrc_yol):
            with open(netrc_yol, "r", encoding="utf-8") as f:
                mevcut = f.read()
        if EARTHDATA_MAKINE not in mevcut:
            with open(netrc_yol, "a", encoding="utf-8") as f:
                f.write(f"machine {EARTHDATA_MAKINE} login {kullanici} password {sifre}\n")
            if os.name != "nt":
                os.chmod(netrc_yol, 0o600)
    except OSError:
        pass
    return netrc_yol


def emit_granul_ara(lat, lon, urun, adet=5):
    """Noktanın bulunduğu bölgedeki en yeni EMIT granüllerini CMR'dan arar.
    Döner: [(granül adı, indirme bağlantısı), ...]"""
    kutu = f"{lon - 0.05:.4f},{lat - 0.05:.4f},{lon + 0.05:.4f},{lat + 0.05:.4f}"
    j = get_json("https://cmr.earthdata.nasa.gov/search/granules.json", {
        "short_name": urun, "bounding_box": kutu,
        "sort_key": "-start_date", "page_size": adet})
    sonuc = []
    for g in j.get("feed", {}).get("entry", []):
        linkler = [l.get("href", "") for l in g.get("links", [])
                   if str(l.get("rel", "")).endswith("data#")]
        nc = [u for u in linkler if u.startswith("https://data.") and u.endswith(".nc")]
        if nc or linkler:
            sonuc.append((g.get("title", "EMIT sahnesi"), nc[0] if nc else linkler[0]))
    return sonuc


def dosya_indir(url, hedef, kimlik):
    """Bağlantıyı parça parça indirir; indirilen bayt sayısını döndürür."""
    istek = urllib.request.Request(url, headers=HEADERS)
    if kimlik:
        istek.add_header("Authorization", "Basic " + kimlik)
    with urllib.request.urlopen(istek, timeout=ZAMAN_ASIMI) as r, open(hedef, "wb") as f:
        toplam = int(r.headers.get("Content-Length") or 0)
        indirilen = 0
        while True:
            parca = r.read(262144)
            if not parca:
                break
            f.write(parca)
            indirilen += len(parca)
            if toplam:
                print(f"\r    indiriliyor: {indirilen / 1048576:.0f} / {toplam / 1048576:.0f} MB",
                      end="", flush=True)
    print()
    return indirilen


def emit_adimi(k, lat, lon, a, kimlik, klasor, gorulen):
    """Nokta için en yeni EMIT granülünü bulur; istenirse dosyasını indirir."""
    urun, aciklama = EMIT_URUNLER[a.emit_urun - 1]
    k["EMIT ürün"] = f"{urun} ({aciklama})"
    granuller = guvenli(emit_granul_ara, lat, lon, urun)
    if not isinstance(granuller, list) or not granuller:
        k["EMIT sahne"] = "Bulunamadı" if isinstance(granuller, list) else str(granuller)
        return
    ad, url = granuller[0]
    k["EMIT sahne"] = ad
    k["EMIT indirme bağlantısı"] = url
    if a.emit_sadece_liste:
        k["EMIT dosya"] = "yalnızca bağlantı listelendi"
        return
    if ad in gorulen:
        k["EMIT dosya"] = f"aynı sahne zaten indirildi: {gorulen[ad]}"
        return
    if kimlik is None:
        k["EMIT dosya"] = "indirilmedi (Earthdata girişi okunamadı)"
        return
    hedef = os.path.join(klasor, ad.replace(" ", "_") + ".nc")
    print(f"    EMIT sahnesi indiriliyor: {ad}")
    try:
        boyut = dosya_indir(url, hedef, kimlik)
        gorulen[ad] = k.get("Ad", "nokta")
        k["EMIT dosya"] = f"{hedef} ({boyut / 1048576:.0f} MB)"
    except Exception as e:  # noqa: BLE001
        if os.path.isfile(hedef) and os.path.getsize(hedef) == 0:
            try:
                os.remove(hedef)
            except OSError:
                pass
        k["EMIT dosya"] = f"HATA: {str(e)[:100]}"


# ----------------------------------------------------------------------
# 3) EXCEL OKU / YAZ
# ----------------------------------------------------------------------
AYLAR = ["Oca", "Şub", "Mar", "Nis", "May", "Haz", "Tem", "Ağu", "Eyl", "Eki", "Kas", "Ara"]


def sayi(v):
    try:
        return float(str(v).replace(",", ".").strip())
    except (TypeError, ValueError):
        return None


def norm(t):
    """Başlığı karşılaştırma için sadeleştirir (Türkçe harfler, boşluk, noktalama)."""
    t = str(t).strip().replace("İ", "i").replace("I", "ı").lower()
    for k, v in {"ı": "i", "ğ": "g", "ş": "s", "ç": "c", "ö": "o", "ü": "u"}.items():
        t = t.replace(k, v)
    return "".join(ch for ch in t if ch.isalnum())


def baslik_turu(h):
    n = norm(h)
    if not n:
        return None
    if "dogu" in n or "easting" in n or n in ("e", "east"):
        return "dogu"
    if "kuzey" in n or "northing" in n or n in ("n", "north"):
        return "kuzey"
    if "poligon" in n or "polygon" in n or n in ("parsel", "ruhsatno"):
        return "poligon"
    if "enlem" in n or n in ("lat", "latitude"):
        return "enlem"
    if "boylam" in n or n in ("lon", "lng", "long", "longitude"):
        return "boylam"
    if n in ("ad", "isim", "nokta", "no", "name", "noktaadi", "noktano", "id", "adi", "ruhsatalani", "poligon"):
        return "ad"
    return None


def sutun_harfi(i):
    from openpyxl.utils import get_column_letter
    return get_column_letter(i + 1)


def topla(satirlar, kolon, gerekli):
    """Seçilen sütunlardan (ad, x, y, poligon) kayıtları üretir."""
    a_i, b_i = kolon[gerekli[0]], kolon[gerekli[1]]
    ad_i, pol_i = kolon.get("ad"), kolon.get("poligon")
    kayit = []
    for s in satirlar:
        if s is None or all(c is None for c in s):
            continue
        x = sayi(s[a_i]) if a_i < len(s) else None
        y = sayi(s[b_i]) if b_i < len(s) else None
        if x is None and y is None:
            continue  # tamamen sayısal olmayan satır (başlık, not vb.)
        ad = s[ad_i] if ad_i is not None and ad_i < len(s) and s[ad_i] not in (None, "") \
            else f"Nokta {len(kayit) + 1}"
        pol = str(s[pol_i]).strip() if pol_i is not None and pol_i < len(s) \
            and s[pol_i] not in (None, "") else ""
        kayit.append((ad, x, y, pol))
    return kayit


def baslikli_ad_poligon(satirlar):
    """İlk 15 satırdaki başlıklardan 'ad' ve 'poligon' sütunlarını bulur."""
    bulunan = {}
    for s in satirlar[:15]:
        for ci, h in enumerate(s):
            t = baslik_turu(h) if h is not None else None
            if t in ("ad", "poligon") and t not in bulunan:
                bulunan[t] = ci
        if bulunan:
            break
    return bulunan


def deger_tahmin(satirlar, sistem):
    """Başlık bulunamazsa sütunları değer aralığından tahmin eder."""
    ncol = max((len(s) for s in satirlar if s), default=0)
    sayisal_sutunlar = []
    for ci in range(ncol):
        vals = [sayi(s[ci]) for s in satirlar if s and ci < len(s) and s[ci] is not None]
        vals = [v for v in vals if v is not None]
        if vals:
            sayisal_sutunlar.append((ci, vals))
    kolon = {}
    if sistem == "LATLON":
        if len(sayisal_sutunlar) < 2:
            return None
        (c1, v1), (c2, v2) = sayisal_sutunlar[0], sayisal_sutunlar[1]
        if all(-90 <= v <= 90 for v in v1) and all(-180 <= v <= 180 for v in v2):
            kolon = {"enlem": c1, "boylam": c2}
        else:
            return None
    else:
        araliklar = {"dogu": (100_000, 900_000), "kuzey": (3_500_000, 5_000_000)}
        for ad, (lo, hi) in araliklar.items():
            adaylar = [(sum(lo <= v <= hi for v in vals), ci) for ci, vals in sayisal_sutunlar
                       if sum(lo <= v <= hi for v in vals) / len(vals) >= 0.8]
            if not adaylar:
                return None
            kolon[ad] = max(adaylar)[1]
        if kolon["dogu"] == kolon["kuzey"]:
            return None
    # ad sütunu: sayısal olmayan ilk sütun
    for ci in range(ncol):
        if ci in kolon.values():
            continue
        metinler = [s[ci] for s in satirlar if s and ci < len(s) and isinstance(s[ci], str)
                    and sayi(s[ci]) is None]
        if len(metinler) >= max(1, len(satirlar) // 2):
            kolon["ad"] = ci
            break
    return kolon


def oku(yol, sistem):
    """Döner: (kayıtlar, hata, bilgi). Başlıkları esnek tanır; bulamazsa değerlerden tahmin eder."""
    wb = load_workbook(yol, data_only=True, read_only=True)
    gerekli = ("enlem", "boylam") if sistem == "LATLON" else ("dogu", "kuzey")
    gorulen = []
    for ws in wb.worksheets:
        satirlar = [s for s in ws.iter_rows(values_only=True)]
        if not satirlar:
            continue
        # 1) Başlık satırını ilk 15 satırda ara
        for ri, s in enumerate(satirlar[:15]):
            kolon = {}
            for ci, h in enumerate(s):
                t = baslik_turu(h) if h is not None else None
                if t and t not in kolon:
                    kolon[t] = ci
            if all(g in kolon for g in gerekli):
                kayit = topla(satirlar[ri + 1:], kolon, gerekli)
                if kayit:
                    bilgi = (f"Sayfa '{ws.title}', başlık satırı {ri + 1}: "
                             f"{gerekli[0]}={sutun_harfi(kolon[gerekli[0]])}, "
                             f"{gerekli[1]}={sutun_harfi(kolon[gerekli[1]])} sütunu")
                    return kayit, None, bilgi
        # 2) Başlık yoksa değerlerden tahmin et
        kolon = deger_tahmin(satirlar, sistem)
        if kolon:
            hdr = baslikli_ad_poligon(satirlar)
            if "ad" in hdr:
                kolon["ad"] = hdr["ad"]
            elif "ad" in kolon and kolon["ad"] == hdr.get("poligon"):
                del kolon["ad"]
            if "poligon" in hdr:
                kolon["poligon"] = hdr["poligon"]
            kayit = topla(satirlar, kolon, gerekli)
            if kayit:
                bilgi = (f"Sayfa '{ws.title}': başlık bulunamadı, değerlerden tahmin edildi: "
                         f"{gerekli[0]}={sutun_harfi(kolon[gerekli[0]])}, "
                         f"{gerekli[1]}={sutun_harfi(kolon[gerekli[1]])} sütunu")
                return kayit, None, bilgi
        gorulen.append(f"Sayfa '{ws.title}' ilk satırlar: " +
                       " | ".join(str([c for c in s if c is not None][:6]) for s in satirlar[:3]))
    hata = ("Koordinat sütunları bulunamadı. " + " ; ".join(gorulen)
            + "  -> Başlıkları 'Doğu' ve 'Kuzey' (veya 'Enlem' ve 'Boylam') yapın.")
    return None, hata, None


UV_BAS, UV_BIT = 2019, 2023   # NASA POWER günlük UV indeksi için yıl aralığı


def kozmik_iyonlastirici(rakim_m, E0=32.0):
    """Yer seviyesinde kozmik ışının doğrudan iyonlaştırıcı + foton bileşeni (nGy/h), yaklaşık.
    Bouville & Lowder (1988) rakım düzeltmesi: E(z) = E0 (0,21 e^-1,649z + 0,79 e^0,4528z), z km.
    E0 = 32 nGy/h (deniz seviyesi, UNSCEAR 2000). Enlem etkisi ve nötron bileşeni YOKTUR."""
    z = rakim_m / 1000.0
    return E0 * (0.21 * math.exp(-1.649 * z) + 0.79 * math.exp(0.4528 * z))


def nasa_uv_aylik(lat, lon):
    """NASA POWER günlük ALLSKY_SFC_UV_INDEX -> ay bazında ortalama ve maksimum."""
    j = get_json("https://power.larc.nasa.gov/api/temporal/daily/point", {
        "parameters": "ALLSKY_SFC_UV_INDEX", "community": "RE",
        "longitude": f"{lon:.4f}", "latitude": f"{lat:.4f}",
        "start": f"{UV_BAS}0101", "end": f"{UV_BIT}1231", "format": "JSON"})
    gun = j["properties"]["parameter"]["ALLSKY_SFC_UV_INDEX"]
    ay_deger = defaultdict(list)
    for tarih, v in gun.items():
        if v is None or float(v) <= -900:
            continue
        ay_deger[int(str(tarih)[4:6])].append(float(v))
    if not ay_deger:
        raise RuntimeError("NASA POWER UV verisi boş döndü")
    ort = {ay: sum(v) / len(v) for ay, v in ay_deger.items()}
    mx = {ay: max(v) for ay, v in ay_deger.items()}
    return ort, mx


def merkez_hesapla(xy):
    """Çokgenin alan-ağırlıklı merkezi ve alanı. xy: [(x, y), ...] düzlem koordinatları (m).
    Noktalar çokgenin çevre sırasında olmalıdır. Döner: (cx, cy, alan_m2)."""
    n = len(xy)
    x0, y0 = xy[0]
    p = [(x - x0, y - y0) for x, y in xy]
    ortalama = (sum(q[0] for q in p) / n + x0, sum(q[1] for q in p) / n + y0)
    if n < 3:
        return ortalama[0], ortalama[1], 0.0
    A = cx = cy = 0.0
    for i in range(n):
        xa, ya = p[i]
        xb, yb = p[(i + 1) % n]
        c = xa * yb - xb * ya
        A += c
        cx += (xa + xb) * c
        cy += (ya + yb) * c
    A *= 0.5
    if abs(A) < 1e-6:
        return ortalama[0], ortalama[1], 0.0
    return cx / (6 * A) + x0, cy / (6 * A) + y0, abs(A)


def sayisal(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def basliklar_topla(satirlar):
    b = []
    for k in satirlar:
        for s in k:
            if s not in b:
                b.append(s)
    return b


def yaz_sayfa(ws, satirlar):
    basliklar = basliklar_topla(satirlar)
    ws.append(basliklar)
    for k in satirlar:
        ws.append([k.get(b) for b in basliklar])
    for sut in ws.columns:
        uzun = max(len(str(c.value)) if c.value is not None else 0 for c in sut)
        ws.column_dimensions[sut[0].column_letter].width = min(max(12, uzun + 2), 60)
    ws.freeze_panes = "A2"


def veri_cek(k, lat, lon):
    """Bir nokta için rakım, UV, güneş ışınımı ve yaklaşık kozmik ışın değerlerini k'ya yazar."""
    k["Rakım (m)"] = guvenli(rakim_al, lat, lon); time.sleep(BEKLEME)
    k["UV anlık"] = guvenli(uv_anlik, lat, lon); time.sleep(BEKLEME)
    uv = guvenli(uv_gun_maks, lat, lon); time.sleep(BEKLEME)
    if isinstance(uv, tuple):
        k["UV gün maks. (bulutlu tahmin)"], k["UV gün maks. (bulutsuz)"] = uv
    else:
        k["UV gün maks. (bulutlu tahmin)"] = k["UV gün maks. (bulutsuz)"] = uv
    pv = guvenli(pvgis_isinim, lat, lon); time.sleep(BEKLEME)
    if isinstance(pv, tuple):
        k["Güneş ışınımı yıllık (kWh/m²)"] = round(pv[0], 1)
        for no, ay in enumerate(AYLAR, 1):
            k[f"{ay} (kWh/m²)"] = round(pv[1][no], 1) if no in pv[1] else None
    else:
        k["Güneş ışınımı yıllık (kWh/m²)"] = pv
    if sayisal(k["Rakım (m)"]):
        nGy = kozmik_iyonlastirici(k["Rakım (m)"])
        k["Kozmik ışın iyonlaştırıcı bileşen (nGy/h, yaklaşık)"] = round(nGy, 1)
        k["Kozmik ışın yıllık (µGy/yıl, yaklaşık)"] = round(nGy * 8.76)
    k["Kozmik ışın (EXPACS girişi)"] = f"enlem={lat:.4f}; boylam={lon:.4f}; rakım={k['Rakım (m)']}"


def isle(girdi, cikti, a, emit_kimlik=None, emit_klasor=None):
    kayit, hata, bilgi = oku(girdi, a.sistem)
    if hata:
        print(f"  ATLANDI: {hata}")
        return
    print(f"  {bilgi}")

    # ---- 1) Noktalar ----
    satirlar, gecerli = [], []
    emit_gorulen = {}
    n = len(kayit)
    for i, (ad, x, y, pol) in enumerate(kayit, 1):
        k = {"Ad": f"{pol} / {ad}" if pol else ad}
        if pol:
            k["Poligon"] = pol
        if x is None or y is None:
            k["Not"] = "Koordinat okunamadı"
            satirlar.append(k)
            continue
        if a.sistem == "LATLON":
            lat, lon = x, y
            px, py = x, y
        else:
            dogu, kuzey = x, y
            if dogu > 2_000_000 and kuzey < 1_000_000:
                print("  UYARI: Doğu/Kuzey yer değiştirmiş görünüyor, düzeltildi:", ad)
                dogu, kuzey = kuzey, dogu
            lat, lon = enlem_boylam(a.sistem, a.zon, a.orta_meridyen, dogu, kuzey)
            k["Doğu"], k["Kuzey"] = dogu, kuzey
            px, py = dogu, kuzey
        print(f"[{i}/{n}] {k['Ad']}  ({lat:.5f}, {lon:.5f})")
        k["Enlem (WGS84)"], k["Boylam (WGS84)"] = round(lat, 6), round(lon, 6)
        veri_cek(k, lat, lon)
        if a.emit_urun:
            emit_adimi(k, lat, lon, a, emit_kimlik, emit_klasor, emit_gorulen)
        satirlar.append(k)
        gecerli.append({"pol": pol or "Tümü", "px": px, "py": py, "lat": lat, "lon": lon,
                        "rakim": k["Rakım (m)"]})

    # ---- 2) Poligon merkezleri ----
    ozet, uv_aylik = [], []
    gruplar = {}
    for g in gecerli:
        gruplar.setdefault(g["pol"], []).append(g)
    for pol, gs in gruplar.items():
        print(f"\nPoligon merkezi hesaplanıyor: {pol} ({len(gs)} nokta)")
        if a.sistem == "LATLON":
            lat0, lon0 = gs[0]["lat"], gs[0]["lon"]
            kx, ky = 111320 * math.cos(math.radians(lat0)), 110540
            cx, cy, alan = merkez_hesapla([((g["lon"] - lon0) * kx, (g["lat"] - lat0) * ky) for g in gs])
            mlat, mlon, mdogu, mkuzey = lat0 + cy / ky, lon0 + cx / kx, None, None
        else:
            mdogu, mkuzey, alan = merkez_hesapla([(g["px"], g["py"]) for g in gs])
            mlat, mlon = enlem_boylam(a.sistem, a.zon, a.orta_meridyen, mdogu, mkuzey)
        o = {"Poligon": pol, "Nokta sayısı": len(gs),
             "Alan (hektar, yaklaşık)": round(alan / 10000, 2) if len(gs) >= 3 else None}
        if mdogu is not None:
            o["Merkez Doğu"], o["Merkez Kuzey"] = round(mdogu, 1), round(mkuzey, 1)
        o["Merkez Enlem (WGS84)"], o["Merkez Boylam (WGS84)"] = round(mlat, 6), round(mlon, 6)
        rk = [g["rakim"] for g in gs if sayisal(g["rakim"])]
        veri_cek(o, mlat, mlon)
        if rk:
            o["Noktalarda rakım min (m)"], o["Noktalarda rakım maks (m)"] = min(rk), max(rk)
        ozet.append(o)

        uv = guvenli(nasa_uv_aylik, mlat, mlon); time.sleep(BEKLEME)
        if isinstance(uv, tuple):
            ort, mx = uv
            for metrik, d, fn in (("UV indeksi ortalama", ort, lambda v: sum(v) / len(v)),
                                  ("UV indeksi en yüksek gün", mx, max)):
                r = {"Poligon": pol, "Metrik": metrik}
                for no, ay in enumerate(AYLAR, 1):
                    r[ay] = round(d[no], 2) if no in d else None
                r["Yıl geneli"] = round(fn(list(d.values())), 2)
                uv_aylik.append(r)
        else:
            uv_aylik.append({"Poligon": pol, "Metrik": uv})

    # ---- 3) Excel'e yaz ----
    wb = Workbook()
    ws = wb.active
    ws.title = "Sonuçlar"
    yaz_sayfa(ws, satirlar)
    if ozet:
        yaz_sayfa(wb.create_sheet("Ruhsat Özeti"), ozet)
    if uv_aylik:
        yaz_sayfa(wb.create_sheet("UV Aylık"), uv_aylik)
    ks = wb.create_sheet("Kaynaklar")
    ks.append(["Veri", "Kaynak", "Not"])
    for r in [
        ("Rakım", "Open-Meteo Elevation API", "Sayısal yüzey modeli, birkaç metre sapma olabilir"),
        ("UV anlık", "currentuvindex.com API", "Çalıştırdığınız andaki UV indeksi"),
        ("UV gün maks.", "Open-Meteo Forecast API", "Tek günlük tahmin; bulutsuz değer üst sınırdır"),
        ("UV aylık (sayfa 'UV Aylık')", f"NASA POWER günlük ALLSKY_SFC_UV_INDEX, {UV_BAS}-{UV_BIT}",
         "Günlük değerlerin ay bazında ortalaması ve en yüksek günü; ızgara yaklaşık 50-100 km"),
        ("Güneş ışınımı", "PVGIS MRcalc (Avrupa Komisyonu JRC)", "Yatay düzlem, uzun yıllar aylık ortalaması"),
        ("EMIT uydu sahnesi", "NASA EMIT (CMR arama + LP DAAC doğrudan indirme)",
         "Giriş earthdata.txt'ten okunur; sahne dosyası 1-2 GB olabilir"),
        ("Kozmik ışın (yaklaşık)", "Bouville & Lowder (1988) rakım formülü, E0 = 32 nGy/h (UNSCEAR 2000)",
         "Yalnızca doğrudan iyonlaştırıcı + foton bileşeni; nötron bileşeni ve enlem etkisi YOK. "
         "Tam doz için EXPACS (phits.jaea.go.jp/expacs) kullanın"),
        ("Poligon merkezi ve alan", "Çevre sırasındaki noktalardan alan-ağırlıklı merkez (düzlem koordinat)",
         "Noktalar çokgenin çevre sırasında olmalı; alan yaklaşık"),
        ("Koordinat dönüşümü", "Saf Python (Krüger serisi + 3 parametreli datum kayması)",
         "ED50->WGS84 kayması yaklaşık (dx=-87, dy=-98, dz=-121 m); birkaç metre hata payı"),
    ]:
        ks.append(list(r))
    for sut, w in zip("ABC", (28, 60, 80)):
        ks.column_dimensions[sut].width = w
    wb.save(cikti)
    print(f"Tamamlandı -> {cikti}")


def dosya_sec():
    """Excel seçme penceresi açar; pencere açılamazsa yolu yazdırır (sürükle-bırak çalışır)."""
    try:
        import tkinter as tk
        from tkinter import filedialog
        kok = tk.Tk()
        kok.withdraw()
        kok.attributes("-topmost", True)
        yol = filedialog.askopenfilename(
            title="Koordinat Excel dosyasını seçin",
            filetypes=[("Excel dosyaları", "*.xlsx *.xlsm"), ("Tüm dosyalar", "*.*")])
        kok.destroy()
        return yol
    except Exception as e:  # noqa: BLE001
        print(f"Dosya seçme penceresi açılamadı ({e}).")
        return input("Excel dosyasının yolunu yazın (dosyayı pencereye sürükleyip "
                     "bırakabilirsiniz) ve Enter'a basın: ").strip().strip('"')


def menu_sec(baslik, secenekler, varsayilan=1):
    print(f"\n{baslik}")
    for i, (_, metin) in enumerate(secenekler, 1):
        print(f"  {i}) {metin}")
    while True:
        c = input(f"Seçiminiz [{varsayilan}]: ").strip() or str(varsayilan)
        if c.isdigit() and 1 <= int(c) <= len(secenekler):
            return secenekler[int(c) - 1][0]
        print("Geçersiz seçim, tekrar deneyin.")


def sayi_sor(soru, varsayilan):
    c = input(f"{soru} [{varsayilan}]: ").strip().replace(",", ".")
    try:
        return type(varsayilan)(float(c)) if c else varsayilan
    except ValueError:
        return varsayilan


def dosya_sistemi(yol):
    """Excel'de SİSTEM / ZONE sütunları varsa değerlerini döndürür: (sistem, zon) veya (None, None)."""
    try:
        wb = load_workbook(yol, data_only=True, read_only=True)
        for ws in wb.worksheets:
            satirlar = list(ws.iter_rows(values_only=True))[:15]
            for ri, s in enumerate(satirlar):
                kol = {}
                for ci, h in enumerate(s):
                    n = norm(h) if h is not None else ""
                    if n in ("sistem", "koordinatsistemi", "datum") and "sistem" not in kol:
                        kol["sistem"] = ci
                    if n in ("zone", "zon", "dilim", "utmzone") and "zon" not in kol:
                        kol["zon"] = ci
                if "sistem" in kol and ri + 1 < len(satirlar):
                    deger = satirlar[ri + 1]
                    ham = norm(deger[kol["sistem"]]) if kol["sistem"] < len(deger) and deger[kol["sistem"]] else ""
                    sistem = "ED50" if "ed50" in ham or ham == "ed" else ("WGS84" if "wgs" in ham else None)
                    zon = None
                    if "zon" in kol and kol["zon"] < len(deger):
                        z = sayi(deger[kol["zon"]])
                        zon = int(z) if z else None
                    if sistem:
                        return sistem, zon
    except Exception:  # noqa: BLE001
        pass
    return None, None


def main():
    ap = argparse.ArgumentParser(description="Koordinata göre ışın verisi çek (seçmeli)")
    ap.add_argument("girdi", nargs="?", help="İsteğe bağlı: Excel yolu (verilmezse pencere açılır)")
    ap.add_argument("--sistem", choices=["ED50", "WGS84", "ED50_3", "LATLON"])
    ap.add_argument("--zon", type=int)
    ap.add_argument("--orta-meridyen", type=float, dest="orta_meridyen")
    ap.add_argument("--emit-urun", type=int, default=0, choices=range(0, len(EMIT_URUNLER) + 1),
                    help="EMIT ürünü: 0 = istemiyorum, 1-3 = ürün sırası")
    ap.add_argument("--emit-liste", action="store_true",
                    help="EMIT dosyalarını indirmeden yalnızca bağlantıları listele")
    a = ap.parse_args()

    try:
        hesaplari_oku()
        print(f"Hesap dosyası okundu: {len(HESAPLAR.sections())} kaynak.")
    except FileNotFoundError:
        print("EARTH DATA.TXT bulunamadı; açık API verileriyle devam ediliyor.")
    except (OSError, UnicodeError, ConfigError):
        HESAPLAR.clear()
        print("Hesap dosyası okunamadı; biçimini kontrol edin.")

    girdi = a.girdi or dosya_sec()
    if not girdi or not os.path.isfile(girdi):
        print("Dosya seçilmedi veya bulunamadı. Çıkılıyor.")
        input("Kapatmak için Enter'a basın...")
        return
    print(f"Seçilen dosya: {girdi}")

    if a.sistem is None:
        d_sistem, d_zon = dosya_sistemi(girdi)
        if d_sistem:
            soru = f"\nDosyada sistem = {d_sistem}" + (f", zon = {d_zon}" if d_zon else "") + \
                   " yazıyor. Bunu kullanayım mı? [E/h]: "
            if input(soru).strip().lower() not in ("h", "hayır", "hayir", "n"):
                a.sistem = d_sistem
                if d_zon:
                    a.zon = d_zon
    if a.sistem is None:
        a.sistem = menu_sec("Koordinat sistemi nedir?", [
            ("ED50", "UTM ED50 (6 derecelik dilim)"),
            ("WGS84", "UTM WGS84"),
            ("LATLON", "Enlem / Boylam (ondalık derece, WGS84)"),
            ("ED50_3", "ED50 3 derecelik dilim")], varsayilan=1)
    if a.sistem in ("ED50", "WGS84") and a.zon is None:
        a.zon = sayi_sor("UTM zonu (Türkiye: 35, 36 veya 37)", 36)
    if a.sistem == "ED50_3" and a.orta_meridyen is None:
        a.orta_meridyen = sayi_sor("Orta meridyen (27, 30, 33, 36, 39, 42, 45)", 33.0)
    a.zon = a.zon or 36
    a.orta_meridyen = a.orta_meridyen or 33.0

    if a.emit_urun == 0:
        secim = input("\nEMIT uydu verisi (NASA Earthdata girişi gerekir) de indirilsin mi? [e/H]: ").strip().lower()
        if secim in ("e", "evet", "y", "yes"):
            a.emit_urun = menu_sec("Hangi EMIT ürünü indirilsin?",
                                   [(i + 1, f"{kod} — {metin}") for i, (kod, metin) in enumerate(EMIT_URUNLER)],
                                   varsayilan=1)
            a.emit_sadece_liste = input(
                "Sahne dosyaları 1-2 GB olabilir; yalnızca indirme bağlantıları listelensin mi? [e/H]: "
            ).strip().lower() in ("e", "evet", "y", "yes")
    a.emit_sadece_liste = getattr(a, "emit_sadece_liste", False) or a.emit_liste

    emit_kimlik, emit_klasor = None, None
    if a.emit_urun:
        ek, ep, ed = earthdata_giris()
        if ek and ep:
            print(f"Earthdata girişi okundu: {ed} (kullanıcı: {ek})")
            netrc_yaz(ek, ep)
            emit_kimlik = base64.b64encode(f"{ek}:{ep}".encode()).decode()
        else:
            print("\nUYARI: Earthdata giriş dosyası okunamadı; yalnızca bağlantılar listelenecek.")
            print("  Script ile aynı klasöre 'EARTH DATA.txt' oluşturun:")
            print("  1. satır: kullanıcı adınız, 2. satır: şifreniz.")
            a.emit_sadece_liste = True

    klasor, dosya = os.path.split(os.path.abspath(girdi))
    cikti = os.path.join(klasor, os.path.splitext(dosya)[0] + "_sonuc.xlsx")
    if a.emit_urun and not a.emit_sadece_liste:
        emit_klasor = os.path.join(klasor, os.path.splitext(dosya)[0] + "_EMIT")
        os.makedirs(emit_klasor, exist_ok=True)
    print("\nVeriler çekiliyor, lütfen bekleyin...\n")
    isle(girdi, cikti, a, emit_kimlik, emit_klasor)

    if os.path.isfile(cikti):
        print(f"\nSonuç dosyası: {cikti}")
        try:
            os.startfile(cikti)  # Windows: Excel'de açar
        except Exception:  # noqa: BLE001
            pass
    input("\nKapatmak için Enter'a basın...")


if __name__ == "__main__":
    main()
