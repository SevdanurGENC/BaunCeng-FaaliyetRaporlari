"""1. adım: Bölümdeki akademisyenlerin YÖK Akademik + AKBİS ham verisini (tüm yıllar) indirir.

Kullanım:  python veri_cek.py [cikti_klasoru]
Çıktı:     <cikti_klasoru>/ham_veri.json

Yıla göre ayıklama ve rapor üretimi rapor_uret.py'dedir; böylece siteler bir kez
taranır, farklı yıllar için rapor tekrar indirme yapmadan üretilir.
"""
import json
import sys
import time
import urllib.parse
import urllib.request
from datetime import datetime

BOLUM_POZISYON = "BALIKESİR ÜNİVERSİTESİ/MÜHENDİSLİK FAKÜLTESİ/BİLGİSAYAR MÜHENDİSLİĞİ BÖLÜMÜ/"
BOLUM_ADI = "Bilgisayar Mühendisliği Bölümü"

AKBIS_API = "https://akbis-api.balikesir.edu.tr/api/v1"
YOK_API = "https://akademik.yok.gov.tr/api"
UA = "Mozilla/5.0 (bolum-faaliyet-raporu)"

YAYIN_TURLERI = {
    "makale": "ERHPKDHbqM5i1EYxHY4s5g",
    "bildiri": "x9U2-9eK-WwFtmCRs0tMxw",
    "editorluk": "Y96WFeEgd0LXOC3ZOZ1mFg",
    "hakemlik": "WrrAa5-v0KddN3r7y345og",
    "kitap": "_KRj0TRoK0Feg8J5119PkQ",
}


def get_json(url, referer, timeout=30, deneme_sayisi=3):
    req = urllib.request.Request(url, headers={"User-Agent": UA, "Referer": referer, "Accept": "application/json"})
    for deneme in range(deneme_sayisi):
        try:
            with urllib.request.urlopen(req, timeout=timeout) as r:
                return json.loads(r.read().decode("utf-8"))
        except Exception:
            if deneme == deneme_sayisi - 1:
                raise
            time.sleep(2)


def erisim_testi():
    """İki siteye birer kısa istek atar; erişilemeyen varsa hemen anlaşılır bir mesajla çıkar."""
    testler = [("AKBİS", f"{AKBIS_API}/filter-context", "https://akbis.balikesir.edu.tr/"),
               ("YÖK Akademik", f"{YOK_API}/yayin/ana/tur/list", "https://akademik.yok.gov.tr/")]
    sorun = False
    for ad, url, ref in testler:
        bas = time.time()
        try:
            get_json(url, ref, timeout=20, deneme_sayisi=1)
            print(f"Erişim testi: {ad:<13} ERİŞİLEBİLİR ({time.time() - bas:.1f} sn)")
        except Exception as e:
            sorun = True
            print(f"Erişim testi: {ad:<13} ERİŞİLEMİYOR ({time.time() - bas:.1f} sn) -> {type(e).__name__}: {e}")
    if sorun:
        print("Bu bilgisayardan kaynak sitelere erişilemiyor (GitHub sunucularında genelde yurt dışı engeli). Rapor güncellenmedi.")
        sys.exit(1)


def yok_rows(path, guid=""):
    j = get_json(f"{YOK_API}/{path}", f"https://akademik.yok.gov.tr/academician-details?authorGuidId={guid}")
    d = j.get("data")
    return (d.get("data") if isinstance(d, dict) else d) or []


def bolum_listesi():
    q = urllib.parse.quote(BOLUM_POZISYON)
    out, p = [], 1
    while True:
        d = get_json(f"{AKBIS_API}/search?page={p}&type=academicians&position={q}", "https://akbis.balikesir.edu.tr/")
        xs = (d.get("data") or {}).get("academicians") or []
        if not xs:
            break
        out += xs
        p += 1
    return [x for x in out if not x.get("is_departed")]


def yok_guid(ak):
    """AKBİS'teki YÖK bağlantısı YÖKSİS araştırmacı no'sudur; YÖK aramasında arastirmaciId ile eşleştirilir."""
    arastirmaci = next((l["link"] for l in ak.get("links", []) if l.get("type") == "yok"), None)
    q = urllib.parse.quote(ak["full_name"])
    for c in yok_rows(f"akademisyen/list?page=1&length=100&globalSearch={q}"):
        if arastirmaci and str(c.get("arastirmaciId")) == str(arastirmaci):
            return c["authorGuidId"]
    return None


def kisi_ham(slug):
    ak = get_json(f"{AKBIS_API}/academicians/{slug}", "https://akbis.balikesir.edu.tr/")["data"]
    guid = yok_guid(ak)
    yok = {}
    if guid:
        for k, v in YAYIN_TURLERI.items():
            yok[k] = yok_rows(f"yayin/list?page=1&length=1000&yayinAnaTurId={v}&authorGuidId={guid}", guid)
        yok["proje"] = yok_rows(f"proje/list?page=1&length=1000&authorGuidId={guid}", guid)
        yok["tez"] = yok_rows(f"tez/yurt/ici/yonetilen/{guid}", guid)
        for path, ad in [("odul", "odul"), ("patent", "patent"), ("uyelik", "uyelik"), ("sanatsal/faaliyet", "sanatsal")]:
            yok[ad] = yok_rows(f"{path}/list?page=1&length=1000&authorGuidId={guid}", guid)
        yok["idari"] = yok_rows(f"deneyim/idari/gorev?authorGuidId={guid}&page=1&length=1000", guid)
        yok["universite_disi"] = yok_rows(f"deneyim/universite/disi?authorGuidId={guid}&page=1&length=1000", guid)
        yok["ders"] = yok_rows(f"ders/list?page=1&length=1000&authorGuidId={guid}", guid)
    return {"slug": slug, "guid": guid, "akbis": ak, "yok": yok}


def simdi():
    try:
        from zoneinfo import ZoneInfo
        return datetime.now(ZoneInfo("Europe/Istanbul"))
    except Exception:  # Windows'ta tzdata yoksa yerel saat
        return datetime.now()


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    out_dir = sys.argv[1] if len(sys.argv) > 1 else "."
    erisim_testi()
    kisiler, hatalar = [], []
    liste = bolum_listesi()
    print(f"Bölümde {len(liste)} kişi bulundu.")
    for x in liste:
        print(f"-> {x['full_name']} ...", flush=True)
        try:
            k = kisi_ham(x["slug"])
            kisiler.append(k)
            n = sum(len(v) for v in k["yok"].values())
            print(f"{x['full_name']:<35} YÖK kayıt: {n:>4}{'' if k['guid'] else '  (YÖK profili eşleşmedi)'}")
        except Exception as e:
            hatalar.append(x["slug"])
            print(f"HATA {x['slug']}: {e}")
        time.sleep(0.5)
    # Eksik veriyle yayındaki raporun üzerine yazılmasın: sorun varsa hata koduyla çık.
    if not liste or hatalar:
        print(f"Veri çekme tamamlanamadı (kişi: {len(liste)}, hata: {len(hatalar)} {hatalar}). Rapor güncellenmedi.")
        sys.exit(1)
    with open(f"{out_dir}/ham_veri.json", "w", encoding="utf-8") as f:
        json.dump({"bolum": BOLUM_ADI, "tarih": simdi().strftime("%d.%m.%Y %H:%M"), "kisiler": kisiler}, f, ensure_ascii=False)
    print(f"-> {out_dir}/ham_veri.json")
