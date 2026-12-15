"""1. adım (GitHub'da): Google betiğinin topladığı ham veriyi indirir ve denetler.

Kullanım:  python veri_indir.py [cikti_klasoru]
Adres:     veri_kaynagi.txt dosyasındaki Google web uygulaması adresi (…/exec)
Çıktı:     <cikti_klasoru>/ham_veri.json

YÖK Akademik yurt dışındaki GitHub sunucularına kapalı olduğu için veriyi Google betiği (google/Kod.gs) çeker.
Veri eksik ya da eskiyse hata koduyla çıkar; yayındaki site değişmez.
"""
import json
import os
import sys
import time
import urllib.request
from datetime import datetime, timedelta

EN_FAZLA_GUN = 7  # Google betiği haftada 3 kez çalışır; veri bundan eskiyse orada sorun vardır


def dur(mesaj):
    print("HATA:", mesaj, "Rapor güncellenmedi.")
    sys.exit(1)


def adres_oku():
    yol = os.path.join(os.path.dirname(os.path.abspath(__file__)), "veri_kaynagi.txt")
    satirlar = [s.strip() for s in open(yol, encoding="utf-8-sig")] if os.path.exists(yol) else []
    adres = next((s for s in satirlar if s.startswith("https://script.google.com/")), None)
    if not adres or not adres.endswith("/exec"):
        dur("veri_kaynagi.txt içinde https://script.google.com/… ile başlayıp /exec ile biten adres yok.")
    return adres


def indir(adres):
    for deneme in range(3):
        try:
            with urllib.request.urlopen(adres, timeout=90) as r:
                return r.read().decode("utf-8")
        except Exception as e:
            print(f"Deneme {deneme + 1}: {type(e).__name__}: {e}")
            time.sleep(10)
    dur("Google adresine ulaşılamadı.")


def denetle(metin):
    try:
        ham = json.loads(metin)
    except ValueError:
        dur("Google adresi veri yerine bir sayfa döndürdü. Dağıtımda erişim 'Herkes' olmalı.")
    if "hata" in ham:
        dur(ham["hata"])
    kisiler = ham.get("kisiler") or []
    dolu = [k for k in kisiler if any(k["yok"].values())]
    if len(dolu) < max(1, len(kisiler) / 2):
        dur(f"Veri eksik görünüyor ({len(kisiler)} kişiden {len(dolu)} kişide YÖK kaydı var).")
    yas = datetime.now() - datetime.strptime(ham["tarih"], "%d.%m.%Y %H:%M")
    if yas > timedelta(days=EN_FAZLA_GUN):
        dur(f"Veri {yas.days} gün önceye ait ({ham['tarih']}). Google betiğinin zamanlayıcısını kontrol edin.")
    print(f"Veri alındı: {len(kisiler)} kişi, {sum(len(v) for k in kisiler for v in k['yok'].values())} YÖK kaydı, {ham['tarih']}")
    return ham


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    out_dir = sys.argv[1] if len(sys.argv) > 1 else "."
    ham = denetle(indir(adres_oku()))
    with open(f"{out_dir}/ham_veri.json", "w", encoding="utf-8") as f:
        json.dump(ham, f, ensure_ascii=False)
