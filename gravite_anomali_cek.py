#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
EGM2008 GRAVİTE ANOMALİ ÇEKİCİ (BGI/ICGEM servisi üzerinden, saf Python:
pandas/numpy/pyproj/requests GEREKTİRMEZ).

Çift tıklayarak veya "python gravite_anomali_cek.py" ile çalıştırın:
  1) Excel seçme penceresi açılır, koordinat dosyanızı seçersiniz,
  2) koordinat sistemini ve zonu menüden seçersiniz,
  3) her nokta için EGM2008 serbest hava anomalisi (ICGEM hesaplama servisi),
     rakım (Open-Meteo) ve bunlardan yaklaşık Bouguer anomalisi hesaplanır,
  4) sonuçlar "<excel adı>_gravite" KLASÖRÜNE yazılır:
     - <excel adı>_gravite_sonuc.xlsx (Sonuçlar + Kaynaklar sayfaları)
     - gravite_sonuc.csv
     - icgem_ham_yanit.txt (servisin ham yanıtı)
     - icgem_gonderilen_noktalar.txt (gönderilen nokta listesi)

BGI'nin "EGM2008 anomaly maps visualization" aracı da aynı modeli (EGM2008)
kullanır; veriler ICGEM (GFZ Potsdam) hesaplama servisinden alınır.

Kurulum (bir kez):  python -m pip install --user openpyxl

Excel sütunları: Ad (isteğe bağlı) | Doğu | Kuzey (UTM, metre)
            veya Ad (isteğe bağlı) | Enlem | Boylam (derece)
Türkiye'de Y = Doğu, X = Kuzey'dir; sütunları "Doğu" ve "Kuzey" diye adlandırın.
"""
import argparse
import json
import math
import os
import re
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
from collections import defaultdict

from openpyxl import Workbook, load_workbook

ZAMAN_ASIMI = 120
BEKLEME = 0.3
HEADERS = {"User-Agent": "gravite-anomali-cek/1.0"}

# ICGEM hesaplama servisi. Sunucu adresi değişirse bu listeyi güncelleyin.
ICGEM_URLLERI = [
    "https://icgem.gfz-potsdam.de/calcpoints",
    "https://icgem.gfz.de/calcpoints",
]

MODELLER = [
    ("EGM2008", "EGM2008 (NGA, 2190 derece)"),
    ("EIGEN-6C4", "EIGEN-6C4 (GFZ/GRGS)"),
    ("XGM2019e", "XGM2019e (GFZ)"),
    ("GECO", "GECO (GFZ)"),
]

# Yerçekimi fonksiyonelleri (ICGEM fonksiyonel adları)
FONKSİYONELLER = [
    ("gravity_anomaly_fa", "Serbest hava anomalisi (FA)"),
    ("gravity_anomaly", "Yerçekimi anomalisi"),
    ("gravity_disturbance", "Yerçekimi bozunumu (disturbance)"),
    ("geoid_height", "Jeoit yüksekliği"),
]

# Bouguer düzeltmesi: dg = 0.04193 * rho(g/cm3) * h(m)  [mGal]
BOUGUER_YOĞUNLUK = 2.67   # g/cm3, standart kabuk yoğunluğu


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
# 2) YARDIMCI AĞ / JSON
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


def guvenli(fonk, *args):
    try:
        return fonk(*args)
    except Exception as e:  # noqa: BLE001
        return f"HATA: {str(e)[:80]}"


# ----------------------------------------------------------------------
# 3) ICGEM HESAPLAMA SERVİSİ (EGM2008 vb.)
# ----------------------------------------------------------------------
def multipart_govde(alanlar, dosya_adi, dosya_icerik):
    """Saf Python multipart/form-data gövdesi üretir."""
    sinir = "----ICGEM" + str(int(time.time() * 1000))
    parcalar = []
    for anahtar, deger in alanlar.items():
        parcalar.append((f"--{sinir}\r\nContent-Disposition: form-data; "
                         f"name=\"{anahtar}\"\r\n\r\n{deger}\r\n").encode("utf-8"))
    parcalar.append((f"--{sinir}\r\nContent-Disposition: form-data; "
                     f"name=\"points\"; filename=\"{dosya_adi}\"\r\n"
                     "Content-Type: text/plain\r\n\r\n").encode("utf-8"))
    parcalar.append(dosya_icerik.encode("utf-8") + b"\r\n")
    parcalar.append(f"--{sinir}--\r\n".encode("utf-8"))
    govde = b"".join(parcalar)
    basliklar = dict(HEADERS)
    basliklar["Content-Type"] = f"multipart/form-data; boundary={sinir}"
    return govde, basliklar


def icgem_nokta_listesi(noktalar):
    """Noktaları ICGEM giriş biçimine çevirir: 'ID enlem boylam h' satırları."""
    satirlar = []
    for i, (ad, lat, lon) in enumerate(noktalar, 1):
        satirlar.append(f"{i} {lat:.6f} {lon:.6f} 0.0  # {ad}")
    return "\n".join(satirlar) + "\n"


def _farkli_govdeler(model, functional, nokta_metni):
    """Bilinen alan adı varyasyonlarıyla gövdeler üretir."""
    varyasyonlar = [
        {"modelname": model, "functional": functional, "format": "text"},
        {"model": model, "functional": functional},
        {"modelname": model, "functionals": functional},
    ]
    return [(alanlar,) + multipart_govde(alanlar, "points.txt", nokta_metni)
            for alanlar in varyasyonlar]


def icgem_sorgu(noktalar, model, functional):
    """Tüm noktaları tek istekte gönderir. Döner: (ham yanıt metni, kullanılan url)."""
    nokta_metni = icgem_nokta_listesi(noktalar)
    son_hata = None
    for url in ICGEM_URLLERI:
        for alanlar, govde, basliklar in _farkli_govdeler(model, functional, nokta_metni):
            try:
                istek = urllib.request.Request(url, data=govde, headers=basliklar)
                with urllib.request.urlopen(istek, timeout=ZAMAN_ASIMI) as r:
                    metin = r.read().decode("utf-8", "replace")
                if "begin_of_head" in metin or _veri_satirlari(metin):
                    return metin, url
                son_hata = RuntimeError(
                    f"Yanıt beklenen biçimde değil (alanlar: {list(alanlar)}). "
                    f"İlk 300 karakter: {metin[:300]!r}")
            except Exception as e:  # noqa: BLE001
                son_hata = e
                time.sleep(1.0)
    raise RuntimeError(f"ICGEM servisine ulaşılamadı veya yanıt anlaşılamadı: {son_hata}")


def _veri_satirlari(metin):
    govde = metin.split("end_of_head", 1)[1] if "end_of_head" in metin else metin
    adet = 0
    for sat in govde.splitlines():
        if re.search(r"[-+]?\d+\.\d+", sat):
            adet += 1
            if adet >= 1:
                return True
    return False


def icgem_coz(metin, noktalar):
    """ICGEM yanıtını ayrıştırır; her nokta için değer bulur.
    Döner: {nokta_indeksi: float} — eşleşme önce enlem/boylam yakınlığı, olmazsa sıra ile."""
    govde = metin.split("end_of_head", 1)[1] if "end_of_head" in metin else metin
    sayi_deseni = re.compile(r"[-+]?\d*\.?\d+(?:[eE][-+]?\d+)?")
    degerler = {}
    kullanilan = set()
    for sat in govde.splitlines():
        nums = [float(x) for x in sayi_deseni.findall(sat)]
        if not nums:
            continue
        deger = nums[-1]
        aday = None
        if len(nums) >= 3 and abs(nums[0]) <= 90 and abs(nums[1]) <= 180:
            best, bi = 1e9, None
            for i, (_, lat, lon) in enumerate(noktalar):
                if i in kullanilan:
                    continue
                d = abs(nums[0] - lat) + abs(nums[1] - lon)
                if d < best:
                    best, bi = d, i
            if bi is not None and best < 0.5:
                aday = bi
        if aday is None:
            for i in range(len(noktalar)):
                if i not in kullanilan:
                    aday = i
                    break
        if aday is None:
            break
        degerler[aday] = deger
        kullanilan.add(aday)
    return degerler


def bouguer_duzeltmesi(h_m, yogunluk=BOUGUER_YOĞUNLUK):
    """Düzlem levha Bouguer düzeltmesi (mGal): 0.04193 * rho * h."""
    return 0.04193 * yogunluk * h_m


# ----------------------------------------------------------------------
# 4) EXCEL OKU / YAZ
# ----------------------------------------------------------------------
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
            continue
        ad = s[ad_i] if ad_i is not None and ad_i < len(s) and s[ad_i] not in (None, "") \
            else f"Nokta {len(kayit) + 1}"
        pol = str(s[pol_i]).strip() if pol_i is not None and pol_i < len(s) \
            and s[pol_i] not in (None, "") else ""
        kayit.append((ad, x, y, pol))
    return kayit


def baslikli_ad_poligon(satirlar):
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
    """Döner: (kayıtlar, hata, bilgi)."""
    wb = load_workbook(yol, data_only=True, read_only=True)
    gerekli = ("enlem", "boylam") if sistem == "LATLON" else ("dogu", "kuzey")
    gorulen = []
    for ws in wb.worksheets:
        satirlar = [s for s in ws.iter_rows(values_only=True)]
        if not satirlar:
            continue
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


# ----------------------------------------------------------------------
# 5) ANA İŞLE
# ----------------------------------------------------------------------
def isle(girdi, cikti_klasoru, a):
    kayit, hata, bilgi = oku(girdi, a.sistem)
    if hata:
        print(f"  HATA: {hata}")
        return False
    print(f"  {bilgi}")

    # ---- 1) Noktaları hazırla ----
    noktalar = []
    n = len(kayit)
    for i, (ad, x, y, pol) in enumerate(kayit, 1):
        tam_ad = f"{pol} / {ad}" if pol else ad
        dogu = kuzey = None
        if x is None or y is None:
            print(f"[{i}/{n}] {tam_ad}: koordinat okunamadı, atlandı")
            continue
        if a.sistem == "LATLON":
            lat, lon = x, y
        else:
            dogu, kuzey = x, y
            if dogu > 2_000_000 and kuzey < 1_000_000:
                print("  UYARI: Doğu/Kuzey yer değiştirmiş görünüyor, düzeltildi:", ad)
                dogu, kuzey = kuzey, dogu
            lat, lon = enlem_boylam(a.sistem, a.zon, a.orta_meridyen, dogu, kuzey)
        noktalar.append((tam_ad, lat, lon, dogu, kuzey, pol))
    if not noktalar:
        print("  HATA: geçerli nokta bulunamadı.")
        return False

    # ---- 2) Rakımlar (Bouguer düzeltmesi için) ----
    print(f"\n{len(noktalar)} nokta için rakım çekiliyor (Open-Meteo)...")
    rakimlar = []
    for i, (ad, lat, lon, *_rest) in enumerate(noktalar, 1):
        rk = guvenli(rakim_al, lat, lon)
        rakimlar.append(rk if sayisal_(rk) else None)
        print(f"[{i}/{len(noktalar)}] {ad}: rakım = {rk}")
        time.sleep(BEKLEME)

    # ---- 3) ICGEM sorgusu (tek istekte tüm noktalar) ----
    print(f"\nICGEM servisine sorgu gönderiliyor: model={a.model}, "
          f"fonksiyonel={a.functional} ...")
    try:
        ham, kullanilan_url = icgem_sorgu([(ad, lat, lon) for ad, lat, lon, *_ in noktalar],
                                          a.model, a.functional)
    except RuntimeError as e:
        print(f"\n  HATA: {e}")
        print("\n  ICGEM servisi adresi veya form alanları değişmiş olabilir.")
        print("  Tarayıcıda https://icgem.gfz-potsdam.de/calcpoints adresini açıp")
        print("  scriptin başındaki ICGEM_URLLERI listesini güncelleyin.")
        print("  Rakım verileri yine de klasöre yazılacak.")
        ham = None
        kullanilan_url = None
    if ham is not None:
        os.makedirs(cikti_klasoru, exist_ok=True)
        with open(os.path.join(cikti_klasoru, "icgem_ham_yanit.txt"), "w",
                  encoding="utf-8") as f:
            f.write(ham)
        with open(os.path.join(cikti_klasoru, "icgem_gonderilen_noktalar.txt"), "w",
                  encoding="utf-8") as f:
            f.write(icgem_nokta_listesi([(ad, lat, lon) for ad, lat, lon, *_ in noktalar]))
        degerler = icgem_coz(ham, [(ad, lat, lon) for ad, lat, lon, *_ in noktalar])
        print(f"  ICGEM yanıtı ayrıştırıldı: {len(degerler)}/{len(noktalar)} nokta eşleşti "
              f"({kullanilan_url})")
    else:
        degerler = {}

    # ---- 4) Sonuç satırları ----
    satirlar = []
    for i, (ad, lat, lon, dogu, kuzey, pol) in enumerate(noktalar):
        k = {"Ad": ad}
        if pol:
            k["Poligon"] = pol
        if dogu is not None:
            k["Doğu"], k["Kuzey"] = dogu, kuzey
        k["Enlem (WGS84)"], k["Boylam (WGS84)"] = round(lat, 6), round(lon, 6)
        rk = rakimlar[i]
        k["Rakım (m)"] = round(rk, 1) if sayisal_(rk) else rk
        deger = degerler.get(i)
        k[f"{a.functional}"] = round(deger, 3) if sayisal_(deger) else \
            (deger if deger is not None else "ICGEM yanıtı yok")
        if sayisal_(deger) and sayisal_(rk) and a.bouguer:
            bc = bouguer_duzeltmesi(rk)
            k["Bouguer düzeltmesi (mGal, 2.67 g/cm³)"] = round(bc, 2)
            k["Bouguer anomalisi (mGal, yaklaşık)"] = round(deger - bc, 3)
        elif a.bouguer:
            k["Bouguer anomalisi (mGal, yaklaşık)"] = "Rakım veya ICGEM değeri yok"
        satirlar.append(k)

    # ---- 5) Klasöre yaz ----
    os.makedirs(cikti_klasoru, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "Sonuçlar"
    yaz_sayfa(ws, satirlar)
    ks = wb.create_sheet("Kaynaklar")
    ks.append(["Veri", "Kaynak", "Not"])
    for r in [
        (a.functional, f"ICGEM hesaplama servisi, model {a.model} (GFZ Potsdam)",
         "Değerler jeoit üzerinde (h=0) hesaplanır; mGal biriminde"),
        ("Rakım", "Open-Meteo Elevation API", "Sayısal yüzey modeli, birkaç metre sapma olabilir"),
        ("Bouguer anomalisi", "FA - 0.04193 * 2.67 * h (düzlem levha, mGal)",
         "Yaklaşık; arazi düzeltmesi ve gerçek yoğunluk kullanılmaz"),
        ("Koordinat dönüşümü", "Saf Python (Krüger serisi + 3 parametreli datum kayması)",
         "ED50->WGS84 kayması yaklaşık (dx=-87, dy=-98, dz=-121 m)"),
    ]:
        ks.append(list(r))
    for sut, w in zip("ABC", (28, 60, 80)):
        ks.column_dimensions[sut].width = w
    xlsx_yol = os.path.join(cikti_klasoru, "gravite_sonuc.xlsx")
    wb.save(xlsx_yol)

    csv_yol = os.path.join(cikti_klasoru, "gravite_sonuc.csv")
    basliklar = basliklar_topla(satirlar)
    with open(csv_yol, "w", encoding="utf-8-sig") as f:
        f.write(";".join(str(b) for b in basliklar) + "\n")
        for k in satirlar:
            f.write(";".join("" if k.get(b) is None else str(k.get(b)).replace(";", ",")
                             for b in basliklar) + "\n")

    print(f"\nSonuç klasörü: {cikti_klasoru}")
    print(f"  {xlsx_yol}")
    print(f"  {csv_yol}")
    if ham is not None:
        print("  icgem_ham_yanit.txt, icgem_gonderilen_noktalar.txt")
    return True


def sayisal_(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


# ----------------------------------------------------------------------
# 6) MENÜ / GİRİŞ
# ----------------------------------------------------------------------
def dosya_sec():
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
    """Excel'de SİSTEM / ZONE sütunları varsa değerlerini döndürür."""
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
    ap = argparse.ArgumentParser(description="EGM2008 gravite anomali çek (BGI/ICGEM)")
    ap.add_argument("girdi", nargs="?", help="İsteğe bağlı: Excel yolu (verilmezse pencere açılır)")
    ap.add_argument("--sistem", choices=["ED50", "WGS84", "ED50_3", "LATLON"])
    ap.add_argument("--zon", type=int)
    ap.add_argument("--orta-meridyen", type=float, dest="orta_meridyen")
    ap.add_argument("--model", default="EGM2008")
    ap.add_argument("--functional", default="gravity_anomaly_fa")
    ap.add_argument("--bouguer", action="store_true", default=True)
    ap.add_argument("--bouguer-kapali", dest="bouguer", action="store_false")
    a = ap.parse_args()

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
    if "--model" not in sys.argv:
        a.model = menu_sec("Hangi gravite modeli kullanılsın?", MODELLER, varsayilan=1)
    if "--functional" not in sys.argv:
        a.functional = menu_sec("Hangi büyüklük hesaplansın?", FONKSİYONELLER, varsayilan=1)
    a.zon = a.zon or 36
    a.orta_meridyen = a.orta_meridyen or 33.0

    klasor, dosya = os.path.split(os.path.abspath(girdi))
    cikti_klasoru = os.path.join(klasor, os.path.splitext(dosya)[0] + "_gravite")
    print("\nVeriler çekiliyor, lütfen bekleyin...\n")
    isle(girdi, cikti_klasoru, a)
    input("\nKapatmak için Enter'a basın...")


if __name__ == "__main__":
    main()
