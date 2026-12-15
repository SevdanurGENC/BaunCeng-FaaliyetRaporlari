"""2. adım: ham_veri.json'dan birim faaliyet raporu bölümlerini (C-1 … C-16) üretir.

Kullanım:  python rapor_uret.py <ham_veri.json> <cikti_klasoru> <yil> [<yil> ...]
Çıktılar:  index.html                      (tüm yıllar, bölüm + kişi görünümü, veri gömülü)
           Birim_Faaliyet_Raporu_<yil>.docx (2025 BAUN CENG şablonundaki başlık ve sütunlarla)

Sınıflandırma kuralları (kaynak verinin sınırları nedeniyle):
- Proje durumu tarihlerden çıkarılır (YÖK her projeyi "Tamamlandı" gösteriyor):
  bitiş yılı = rapor yılı -> tamamlanan; başlangıç <= yıl ve bitiş yok/sonra -> devam eden.
  Bitiş tarihi girilmemiş projeler başlangıçtan itibaren 3 yıl devam ediyor sayılır.
- BAP: proje türü "Yükseköğretim Kurumları tarafından destekli bilimsel araştırma projesi".
- Yürütücü BAUN'da mı: proje ekibindeki "Yürütücü"nün kurumu.
- Makale: SCI/SCI-Expanded/SSCI/AHCI -> C-6, TR DİZİN -> C-8, diğerleri -> C-7.
- Kitap / bildiri: YÖK "kapsam" alanı (ulusal / uluslararası).
- C-14 / C-16: YÖK "üniversite dışı deneyim" kayıtlarından tahmin; doğrulanmalı.
"""
import base64
import difflib
import html
import json
import os
import re
import sys

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.shared import Pt, Cm, RGBColor

BAUN = "BALIKESİR ÜNİVERSİTESİ"


# ---------------------------------------------------------------- yardımcılar
def t(s):
    return re.sub(r"\s+", " ", html.unescape(html.unescape(str(s)))).strip() if s not in (None, "") else ""


def norm(s):
    return re.sub(r"[^a-z0-9]", "", t(s).lower())


def benzer_mi(a, b):
    if not a or not b:
        return False
    if difflib.SequenceMatcher(None, a, b).ratio() > 0.85:
        return True
    kisa, uzun = sorted((a, b), key=len)
    return len(kisa) >= 30 and kisa[:60] in uzun


def yil_of(s):
    m = re.search(r"(19|20)\d{2}", str(s or ""))
    return int(m.group(0)) if m else None


def tr_lower(s):
    return s.replace("I", "ı").replace("İ", "i").lower()


def tr_title(s):
    return " ".join(w[:1].replace("i", "İ").replace("ı", "I").upper() + tr_lower(w[1:]) for w in s.split())


def tr_upper(s):
    return s.replace("i", "İ").replace("ı", "I").upper()


UNVAN = {"Prof.Dr.": "Prof. Dr.", "Doç.Dr.": "Doç. Dr.", "Dr.Öğ.Üyesi": "Dr. Öğr. Üyesi", "Arş.Gör.": "Arş. Gör.",
         "Öğr.Gör.": "Öğr. Gör.", "Arş.Gör.Dr.": "Arş. Gör. Dr.", "Öğr.Gör.Dr.": "Öğr. Gör. Dr."}


def butce(s):
    s = t(s)
    return re.sub(r"\s*TRY$", "", s)


def yazarlar(s):
    return ", ".join(p.strip() for p in t(s).split(",") if p.strip())


# ---------------------------------------------------------------- bölüm tanımları
def tanimlar(Y):
    P = ["Proje No", "Projenin Adı", "Proje Ekibinin Soyadı, Adı, Görevi (Yürütücü, Araştırıcı, Danışman)"]
    return [
        ("C-1", f"Fakültemizde {Y} yılında Balıkesir Üniversitesi BAP Koordinatörlüğü tarafından desteklenip devam eden projeler aşağıda verilmiştir:",
         P + ["Başlangıç Tarihi", "Bütçesi (TL)"]),
        ("C-2", f"Fakültemizde Balıkesir Üniversitesi BAP Koordinatörlüğü tarafından desteklenip {Y} yılında tamamlanan proje bilgileri aşağıdadır:",
         P + ["Başlangıç / Bitiş Tarihi", "Bütçesi (TL)"]),
        ("C-3", f"Fakültemizde BAP Koordinatörlüğü dışında diğer ulusal kurumlar tarafından desteklenip {Y} yılında devam eden ve proje yürütücüsünün Balıkesir Üniversitesi’nde olduğu proje bilgileri aşağıdadır:",
         P + ["Başlangıç Tarihi", "Bütçesi (TL)"]),
        ("C-4", f"Fakültemizde BAP Koordinatörlüğü dışında diğer ulusal kurumlar tarafından desteklenip {Y} yılında tamamlanan ve proje yürütücüsünün Balıkesir Üniversitesi’nde olduğu proje bilgileri aşağıdadır:",
         P + ["Başlangıç Tarihi / Bitiş Tarihi", "Bütçesi (TL)"]),
        ("C-5", f"Fakültemizde {Y} yılında devam eden ve proje yürütücüsünün Balıkesir Üniversitesi dışındaki kurumlarda olduğu proje bilgileri.",
         ["Destekleyen kuruluş", "Program", "Projenin Adı", "Proje Ekibinin Soyadı- Adı, Görevi (Yürütücü, Araştırıcı, Danışman)", "Başlangıç Tarihi / Bitiş Tarihi", "Bütçesi (TL)"]),
        ("C-6", f"Fakültemizde {Y} yılında SCI, SCI-Expanded, SSCI ve AHCI kapsamındaki indekslerde yayımlanan makale bilgileri aşağıdadır:", None),
        ("C-7", f"Fakültemizde {Y} yılında SCI, SCI-Expanded, SSCI ve AHCI kapsamı dışındaki diğer uluslararası indekslerde (Alan indeksi vb.) yayımlanan makale bilgileri aşağıdadır:", None),
        ("C-8", f"Fakültemizde {Y} yılında Ulakbim TR dizin kapsamında yayımlanan makale bilgileri aşağıdadır:", None),
        ("C-9", f"Fakültemiz öğretim elamanları tarafından {Y} yılında gerçekleştirilen ulusal kitap editörlüğü ve / veya bölüm yazarlığı bilgileri aşağıdadır:", None),
        ("C-10", f"Biriminiz öğretim elamanları tarafından {Y} yılında gerçekleştirilen uluslararası kitap editörlüğü ve / veya bölüm yazarlığı bilgileri aşağıdadır:", None),
        ("C-11", f"Fakültemizde {Y} yılında ulusal bilimsel kongrelerde sunulan (Sözlü veya poster) bildiri bilgileri aşağıdadır:", None),
        ("C-12", f"Fakültemizde {Y} yılında uluslararası bilimsel kongrelerde sunulan (Sözlü veya poster) bildiri bilgileri aşağıdadır:", None),
        ("C-13", f"Fakültemizdeki {Y} yılındaki patent bilgileri aşağıdadır", None),
        ("C-14", f"Fakültemizde {Y} Yılında Teknokent / Teknokent dışındaki şirketlerde görev alan öğretim elemanı bilgileri aşağıdadır:",
         ["Öğretim Üyesinin Soyadı, Adı", "Şirketin İsmi", "Ar-Ge Projesi İle Desteklendiyse Destekleyen Kurum", "Görevi (Danışman, Yürütücü, Teknik Personel vb.)", "Sektör Adı"]),
        ("C-16", f"Fakültemiz öğretim elemanları tarafından {Y} yılında devam eden danışmanlık bilgileri (kamu / özel sektör vb. danışmanlıkları) aşağıdadır:",
         ["Öğretim Üyesinin Soyadı, Adı", "Danışmanlık Verilen Kurum (Kamu/Özel Sektör)"]),
        ("Ek-1", f"{Y} yılında yönetilen lisansüstü tezler (şablonda yok, ek bilgi):", ["Tez", "Öğrenci", "Tür", "Durum", "Danışman"]),
        ("Ek-2", f"{Y} yılında yürütülen dergi editörlükleri ve hakemlikler (şablonda yok, ek bilgi):", ["Dergi / Yayın", "Görev", "Kişi", "Ayrıntı"]),
        ("Ek-3", f"{Y} yılında süren idari görevler (kişi görünümü):", ["Görev", "Birim", "Başlangıç", "Bitiş"]),
        ("Ek-4", f"{Y - 1}-{Y} ve {Y}-{Y + 1} akademik yıllarında verilen dersler (kişi görünümü):", ["Ders", "Dönem", "Düzey", "Dil", "Saat"]),
    ]


KISI_GORUNUMU = {"Ek-3", "Ek-4"}  # bölüm raporunda listelenmez


# AKBİS'in isim benzerliği yüzünden yanlış kişiye bağladığı makaleler: (kişi, DOI).
# AKBİS'te düzeltildiğinde satır silinebilir.
HARIC_MAKALELER = {
    ("ceylan-mustafa-furkan", "10.1177/20414196261504025"),   # yazar: M. Ceylan, Doğuş Üniversitesi
    ("ceylan-mustafa-furkan", "10.1038/s41467-026-78440-w"),  # yazar: Mustafa Ceylan, Atatürk Üniversitesi Tıp Fak.
}


def tam_doi(metin):
    """Metindeki makaleye özgü DOI. Yalnızca dergiyi gösteren eksik DOI'ler (ör. 10.30855/gmbd) sayılmaz."""
    m = re.search(r"https://doi\.org/(10\.\d+/\S+)", metin)
    d = m.group(1).lower().rstrip(".") if m else ""
    return d if re.search(r"\d", d.partition("/")[2]) else ""


# ---------------------------------------------------------------- sınıflandırma
class Toplayici:
    """Bölüm genelinde satırları toplar; aynı kayıt birden çok kişide varsa birleştirir."""

    def __init__(self, Y):
        self.Y = Y
        self.bolumler = {kod: {"kod": kod, "baslik": b, "cols": cols, "liste": cols is None, "rows": []}
                         for kod, b, cols in tanimlar(Y)}

    # Bu bölümlerde anahtar başlık değil kimliktir; bulanık eşleştirme yapılmaz
    KESIN = {"Ek-2", "Ek-3", "Ek-4", "C-14", "C-16"}

    def ekle(self, kod, anahtar, cells, slug, kaynak, not_="", ek_ekip=None):
        """ek_ekip=(sütun, metin): ekip bilgisi kaynakta yoksa, birleşen her kişi o sütuna eklenir."""
        rows = self.bolumler[kod]["rows"]
        bulanik = kod not in self.KESIN
        # Aynı makale Türkçe ve İngilizce başlıkla iki kez girilmiş olabilir: DOI aynıysa tek kayıttır
        doi = tam_doi(cells[0]) if kod in ("C-6", "C-7", "C-8") else ""
        for r in rows:
            if r["_k"] == anahtar or (bulanik and benzer_mi(r["_k"], anahtar)) or (doi and doi == tam_doi(r["cells"][0])):
                if slug not in r["kisiler"]:
                    r["kisiler"].append(slug)
                    if ek_ekip and ek_ekip[1] not in r["cells"][ek_ekip[0]]:
                        r["cells"][ek_ekip[0]] += ", " + ek_ekip[1]
                if kaynak != r["kaynak"] and "AKBİS" in (kaynak + r["kaynak"]) and "YÖK" in (kaynak + r["kaynak"]):
                    r["kaynak"] = "YÖK + AKBİS"
                return
        rows.append({"_k": anahtar, "cells": cells, "kisiler": [slug], "kaynak": kaynak, "not": not_})


def kisi_isle(T, kisi, unvanlar):
    Y = T.Y
    slug, ak, yok = kisi["slug"], kisi["akbis"], kisi["yok"]
    guid = kisi["guid"]

    # AKBİS başlıkları (kaynak işareti ve AKBİS'e özgü kayıtlar için)
    ak_art = [x for x in ak.get("articles", []) if yil_of(x.get("year")) == Y
              and (slug, t(x.get("doi")).lower()) not in HARIC_MAKALELER]
    ak_pap = [x for x in ak.get("papers", []) if yil_of(x.get("publication_date")) == Y]
    ak_book = [x for x in ak.get("books", []) if yil_of(x.get("year")) == Y]
    ak_prj = ak.get("projects", [])
    ak_tez = [x for x in ak.get("student_theses", []) if yil_of(x.get("year")) == Y]
    ak_norm = [norm(x.get("title")) for x in ak_art + ak_pap + ak_tez] + \
              [norm(x.get("section_name") or x.get("book_name")) for x in ak_book] + [norm(x.get("name")) for x in ak_prj]

    def kaynak(baslik):
        n = norm(baslik)
        return "YÖK + AKBİS" if any(benzer_mi(n, a) for a in ak_norm) else "YÖK"

    # YÖK'teki tüm başlıklar (AKBİS'e özgü kayıtları ayırt etmek için; tür fark etmeksizin)
    yok_norm = [norm(x.get("bolumAdi") or x.get("yayinAdi")) for tur in ("makale", "bildiri", "kitap", "editorluk", "hakemlik")
                for x in yok.get(tur, [])] + [norm(x.get("projeAdi")) for x in yok.get("proje", [])]

    def yokta_var(baslik):
        n = norm(baslik)
        return any(benzer_mi(n, a) for a in yok_norm)

    # ---- Projeler
    def ekip_metni(ekip):
        parcalar = []
        for e in sorted(ekip, key=lambda e: 0 if e.get("projedekiGoreviAd") == "Yürütücü" else 1):
            ad = f"{tr_title(t(e.get('yazarad')))} {tr_upper(t(e.get('yazarsoyad')))}".strip()
            un = unvanlar.get(e.get("authorGuidId"), "")
            parcalar.append(f"{un + ' ' if un else ''}{ad} ({t(e.get('projedekiGoreviAd'))})")
        return ", ".join(parcalar)

    def proje_yerlestir(ad, tur, bas, bit, butce_, ekip, kaynak_, rol_kendi):
        b, e = yil_of(bas), yil_of(bit)
        if b is None or b > Y:
            return
        if e is None:
            if Y - b > 3:
                return
            durum, not_ = "devam", "Bitiş tarihi girilmemiş."
        elif e == Y:
            durum, not_ = "tamam", ""
        elif e > Y:
            durum, not_ = "devam", ""
        else:
            return
        # Proje hakemliği / panelistlik bir proje değil, değerlendirme görevidir -> Ek-2
        if re.search(r"hakem|panelist|değerlendir", tr_lower(rol_kendi or "")):
            T.ekle("Ek-2", norm("proje" + ad + slug), [ad, rol_kendi, f"{unvanlar.get(guid, '')} {kisi['ad']}".strip(),
                                                     ", ".join(p for p in [tur, f"{bas} / {bit}" if bit else bas] if p)], slug, kaynak_)
            return
        bap = "Yükseköğretim Kurumları" in tur or tr_upper(tur).strip() == "ARAŞTIRMA PROJESİ"
        yurutuculer = [x for x in ekip if x.get("projedekiGoreviAd") == "Yürütücü"]
        bilinen = [x for x in yurutuculer if t(x.get("birimAdi"))]
        if bilinen:
            baun_yurutucu = any(BAUN in t(x.get("birimAdi")) for x in bilinen)
        elif yurutuculer:
            # yürütücü YÖKSİS dışı biri (ör. 2209'da öğrenci); kurumu kayıtlı değil
            baun_yurutucu = True
            not_ = (not_ + " " if not_ else "") + "Yürütücünün kurumu kaynakta yok; BAUN varsayıldı."
        else:
            baun_yurutucu = True  # ekip bilgisi yoksa BAUN varsayılır, not düşülür
            not_ = (not_ + " " if not_ else "") + "Yürütücü bilgisi kaynakta yok; yürütücünün kurumu doğrulanmalı."
        ekip_s = ekip_metni(ekip) if ekip else f"{unvanlar.get(guid, '')} {kisi['ad']} ({rol_kendi or 'görevi belirtilmemiş'})".strip()
        tarih = bas if durum == "devam" else f"{bas} / {bit}"
        if "2209" in tur:
            not_ = (not_ + " " if not_ else "") + "TÜBİTAK 2209 öğrenci projesi."
        if bap and baun_yurutucu:
            kod = "C-1" if durum == "devam" else "C-2"
        elif bap:
            kod = "C-5"
        elif baun_yurutucu:
            kod = "C-3" if durum == "devam" else "C-4"
        else:
            kod = "C-5"
        if kod == "C-5":
            m = re.search(r"\(([^)]*)\)", tur)
            kurum = "Yükseköğretim Kurumu (BAP)" if bap else re.sub(r"\s*\(.*\)", "", tur).replace(" PROJESİ", "")
            program = (m.group(1).replace("Tübitak", "").strip() if m else "")
            cells = [kurum, program, ad, ekip_s, f"{bas} / {bit or '-'}", butce_]
        else:
            cells = ["", ad, ekip_s, tarih, butce_]
            if not bap:
                not_ = f"Destekleyen: {tur}." + (" " + not_ if not_ else "")
        ek = None if ekip else (cells.index(ekip_s), ekip_s)
        T.ekle(kod, norm(ad), cells, slug, kaynak_, not_, ek_ekip=ek)

    for x in yok.get("proje", []):
        ekip = x.get("projeEkip") or []
        rol = next((e.get("projedekiGoreviAd") for e in ekip if e.get("authorGuidId") == guid), "")
        yok_norm.append(norm(x["projeAdi"]))
        proje_yerlestir(t(x["projeAdi"]), t(x.get("projeTuruAd")), t(x.get("baslangicTarihi")), t(x.get("bitisTarihi")),
                        butce(x.get("butcesi")), ekip, kaynak(x["projeAdi"]), rol)
    for x in ak_prj:
        if x.get("status") == "Beklemede" or yokta_var(x.get("name")):
            continue
        bas = "-".join(reversed(t(x.get("start_date")).split("-"))).replace("-", ".") if x.get("start_date") else ""
        bit = "-".join(reversed(t(x.get("end_date")).split("-"))).replace("-", ".") if x.get("end_date") else ""
        proje_yerlestir(t(x["name"]), t(x.get("type")).lstrip("-"), bas, bit, "", [], "AKBİS", "")

    # ---- Makaleler
    def makale_kunye(yz, yil, baslik, dergi, cilt, sayi, ilk, son, doi, endeks):
        s = f"{yz} ({yil}). {baslik}. {dergi}"
        if cilt:
            s += f", {cilt}"
            if sayi:
                s += f"({sayi})"
        if ilk and son:
            s += f", {ilk}-{son}"
        s += "."
        if doi:
            doi = re.sub(r"^https?://(dx\.)?doi\.org/", "", doi)
            s += f" https://doi.org/{doi}"
        if endeks:
            s += f" [{endeks}]"
        return s

    def makale_kod(endeks):
        e = tr_upper(endeks or "")
        if re.search(r"\b(SCI|SCI-EXPANDED|SSCI|AHCI)\b", e) and "ESCI" not in e.replace("SCI-EXPANDED", ""):
            return "C-6"
        if "TR D" in e:
            return "C-8"
        return "C-7"

    yok_mak = [x for x in yok.get("makale", []) if yil_of(x.get("yil")) == Y]
    for x in yok_mak:
        yok_norm.append(norm(x["yayinAdi"]))
        endeks = t(x.get("yayinTuruAdi"))
        k = makale_kunye(yazarlar(x.get("yazarAdi")), Y, t(x["yayinAdi"]), t(x.get("yayinYeri")), t(x.get("cilt")),
                         t(x.get("sayi")), t(x.get("ilkSayfa")), t(x.get("sonSayfa")), t(x.get("doi")), endeks)
        T.ekle(makale_kod(endeks), norm(x["yayinAdi"]), [k], slug, kaynak(x["yayinAdi"]))
    for x in ak_art:
        if yokta_var(x.get("title")):
            continue
        dergi = t(x.get("journal_name"))
        if re.search(r"conference|proceedings|symposium|congress|kongre|sempozyum", dergi, re.I):
            # Scopus'ta "makale" görünen kongre bildirisi
            k = f'{t(x.get("authors"))}, "{t(x["title"])}", {dergi}, {Y}. (Scopus kaydı)'
            T.ekle("C-12", norm(x["title"]), [k], slug, "AKBİS", "AKBİS'te makale olarak görünen kongre bildirisi; doğrulanmalı.")
            continue
        endeks = t(x.get("index_type"))
        not_ = ""
        if not endeks and x.get("jcr_quartile"):
            endeks = f"WoS JCR {x['jcr_quartile']}"
            not_ = "AKBİS (WoS/Scopus) kaydı; endeks türü (SCIE/ESCI) doğrulanmalı."
        elif not endeks:
            not_ = "AKBİS kaydı; endeks bilgisi yok, doğrulanmalı."
        kod = "C-6" if (endeks.startswith("WoS JCR")) else makale_kod(endeks)
        k = makale_kunye(t(x.get("authors")), Y, t(x["title"]), dergi, "", "", "", "", t(x.get("doi")), endeks)
        T.ekle(kod, norm(x["title"]), [k], slug, "AKBİS", not_)

    # ---- Kitaplar
    for x in [x for x in yok.get("kitap", []) if yil_of(x.get("yil")) == Y]:
        bolum = t(x.get("bolumAdi"))
        yok_norm.append(norm(bolum or x["yayinAdi"]))
        parca = []
        if bolum:
            parca.append(f"Bölüm Adı: {bolum}")
        parca.append(yazarlar(x.get("yazarAdi")))
        for et, alan in [("Yayın Yeri", "yayinYeri"), ("Editör", "editorAdi"), ("Sayfa sayısı", "sayfaSayisi"), ("ISBN", "isbn")]:
            if x.get(alan):
                parca.append(f"{et}: {t(x[alan])}")
        if x.get("ilkSayfa") and x.get("sonSayfa"):
            parca.append(f"Bölüm Sayfaları: {x['ilkSayfa']}-{x['sonSayfa']}")
        k = f"{t(x['yayinAdi'])}\n" + ", ".join(parca)
        kod = "C-10" if str(x.get("kapsam")) == "1" else "C-9"
        T.ekle(kod, norm(bolum or x["yayinAdi"]), [k], slug, kaynak(bolum or x["yayinAdi"]))
    for x in ak_book:
        bolum = t(x.get("section_name"))
        if yokta_var(bolum or x.get("book_name")):
            continue
        k = f"{t(x['book_name'])}\n" + ", ".join(p for p in [f"Bölüm Adı: {bolum}" if bolum else "", yazarlar(x.get("authors")),
                                                          f"Yayın Yeri: {t(x.get('publisher'))}" if x.get("publisher") else "",
                                                          f"ISBN: {t(x.get('isbn'))}" if x.get("isbn") else ""] if p)
        T.ekle("C-10", norm(bolum or x["book_name"]), [k], slug, "AKBİS", "Kapsam (ulusal/uluslararası) AKBİS'te yok; doğrulanmalı.")

    # ---- Bildiriler
    for x in [x for x in yok.get("bildiri", []) if yil_of(x.get("yil")) == Y]:
        yok_norm.append(norm(x["yayinAdi"]))
        yer = ", ".join(p for p in [t(x.get("basTarih")), t(x.get("sehir")), t(x.get("ulkeAdi"))] if p)
        k = f'{yazarlar(x.get("yazarAdi"))}, "{t(x["yayinAdi"])}", {t(x.get("yayinYeri"))}'
        if yer:
            k += f", {yer}"
        if x.get("ilkSayfa") and x.get("sonSayfa"):
            k += f", {x['ilkSayfa']}-{x['sonSayfa']}"
        k += f". ({t(x.get('yayinTuruAdi'))})"
        kod = "C-12" if str(x.get("kapsam")) == "1" else "C-11"
        T.ekle(kod, norm(x["yayinAdi"]), [k], slug, kaynak(x["yayinAdi"]))
    for x in ak_pap:
        if yokta_var(x.get("title")):
            continue
        k = f'{yazarlar(x.get("authors"))}, "{t(x["title"])}", {t(x.get("event_name"))}, {t(x.get("publication_date"))}. ({t(x.get("type"))})'
        kod = "C-12" if "Uluslararası" in t(x.get("scope")) else "C-11"
        T.ekle(kod, norm(x["title"]), [k], slug, "AKBİS")

    # ---- Patent
    for x in yok.get("patent", []):
        if yil_of(x.get("patentTarih")) != Y:
            continue
        k = ", ".join(p for p in [t(x.get("patentBaslik")), t(x.get("patentNo")), f"Buluş sahipleri: {t(x.get('patentBulusSahip'))}",
                                  f"Başvuru sahibi: {t(x.get('patentBasvuruSahip'))}", t(x.get("patentDosyaTipi")), t(x.get("patentTarih"))] if p)
        T.ekle("C-13", norm(x.get("patentBaslik")), [k], slug, "YÖK")

    # ---- C-14 / C-16: üniversite dışı deneyim (tahmini)
    ad_soyad = f"{unvanlar.get(guid, '')} {kisi['ad']}".strip()
    for x in yok.get("universite_disi", []):
        b, e = yil_of(x.get("baslangicTarihi")), yil_of(x.get("bitisTarihi"))
        if b is None or b > Y or (e is not None and e < Y):
            continue
        kurum = t(x.get("kurulusAdi") or x.get("kurumAdi"))
        gorev = t(x.get("gorevAdi"))
        not_ = "YÖK 'üniversite dışı deneyim' kaydından alındı; doğrulanmalı."
        if "danışman" in tr_lower(gorev):
            T.ekle("C-16", norm(ad_soyad + kurum), [ad_soyad, f"{kurum} ({t(x.get('isyeriTuruAdi'))})"], slug, "YÖK", not_)
        else:
            T.ekle("C-14", norm(ad_soyad + kurum), [ad_soyad, kurum, "", gorev, t(x.get("isTanimi"))], slug, "YÖK", not_)

    # ---- Ek-1 tezler
    yok_tez = []
    for x in yok.get("tez", []):
        if yil_of(x.get("yil")) != Y:
            continue
        yok_tez.append(norm(x["tezAdi"]))
        T.ekle("Ek-1", norm(x["tezAdi"]), [t(x["tezAdi"]), f"{tr_title(t(x.get('hazAd')))} {tr_upper(t(x.get('hazSoyad')))}".strip(),
                                          t(x.get("tezTurAd")), t(x.get("durumAdi")), ad_soyad], slug, kaynak(x["tezAdi"]))
    for x in ak_tez:
        if not any(benzer_mi(norm(x.get("title")), n) for n in yok_tez):
            T.ekle("Ek-1", norm(x["title"]), [t(x["title"]), t(x.get("author")), t(x.get("type")), t(x.get("status")), ad_soyad], slug, "AKBİS")

    # ---- Ek-2 editörlük / hakemlik
    for tur, gorev in [("editorluk", "Editörlük"), ("hakemlik", "Hakemlik")]:
        for x in yok.get(tur, []):
            if yil_of(x.get("yil")) != Y:
                continue
            T.ekle("Ek-2", norm(gorev + x["yayinAdi"] + slug), [t(x["yayinAdi"]), gorev, ad_soyad,
                                                               ", ".join(p for p in [t(x.get("yayinTuruAdi")), t(x.get("yayinYeri")), t(x.get("basTarih"))] if p)],
                   slug, "YÖK")

    # ---- Ek-3 idari, Ek-4 dersler (kişi görünümü)
    for x in yok.get("idari", []):
        b, e = yil_of(x.get("baslangicTarihi")) or 0, yil_of(x.get("bitisTarihi")) or 9999
        if b <= Y <= e:
            T.ekle("Ek-3", norm(x.get("gorevAdi")) + slug + str(x.get("idariGorevId")),
                   [t(x["gorevAdi"]), " / ".join(p for p in [t(x.get("unvBirimAdi")), t(x.get("fakulteBilgisi")), t(x.get("bolumBilgisi"))] if p),
                    t(x.get("baslangicTarihi")), t(x.get("bitisTarihi")) or "devam ediyor"], slug, "YÖK")
    donem = (f"{Y - 1}-{Y}", f"{Y}-{Y + 1}")
    for x in sorted((x for x in yok.get("ders", []) if x.get("yil") in donem), key=lambda x: (x["yil"], x["dersAdi"])):
        T.ekle("Ek-4", f"{slug}{x.get('dersId')}", [t(x["dersAdi"]), x["yil"], t(x.get("ogrenimAdi")), t(x.get("dilAdi")), t(x.get("dersSaati"))], slug, "YÖK")


AKBIS_KAYITLARI = ("articles", "papers", "books", "projects", "student_theses")


def yalniz_yoksis(ham):
    """AKBİS kayıtları çıkarılmış kopya: isim ve unvan AKBİS'ten, faaliyetlerin tamamı YÖKSİS'ten gelir."""
    return {**ham, "kisiler": [{**k, "akbis": {a: ([] if a in AKBIS_KAYITLARI else b) for a, b in k["akbis"].items()}}
                               for k in ham["kisiler"]]}


def yil_raporu(ham, Y):
    T = Toplayici(Y)
    unvanlar = {k["guid"]: UNVAN.get(t(k["akbis"].get("title")), t(k["akbis"].get("title"))) for k in ham["kisiler"] if k["guid"]}
    for k in ham["kisiler"]:
        parca = t(k["akbis"]["full_name"]).split()  # son kelime soyad kabul edilir
        k["ad"] = f"{tr_title(' '.join(parca[:-1]))} {tr_upper(parca[-1])}".strip() if len(parca) > 1 else t(k["akbis"]["full_name"])
        kisi_isle(T, k, unvanlar)
    for b in T.bolumler.values():
        for r in b["rows"]:
            r.pop("_k", None)
    return list(T.bolumler.values())


# ---------------------------------------------------------------- Word çıktısı
def logo_yolu():
    """Üniversite logosu (baun_logo.png): betiğin yanında ya da çalışma klasöründe aranır; yoksa logosuz devam edilir."""
    adaylar = ["baun_logo.png"]
    if os.path.isfile(globals().get("__file__", "")):
        adaylar.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "baun_logo.png"))
    return next((a for a in adaylar if os.path.isfile(a)), None)


def kapak_yaz(doc, bolum, Y):
    """Kapak sayfası: logo + 2024 raporundaki başlık düzeni."""
    logo = logo_yolu()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(36)
    p.paragraph_format.space_after = Pt(60)
    if logo:
        p.add_run().add_picture(logo, width=Cm(9))
    ust = ["BALIKESİR ÜNİVERSİTESİ", "MÜHENDİSLİK FAKÜLTESİ"]
    alt = [tr_upper(re.sub(r"\s*Bölümü$", "", bolum)), f"{Y} YILI FAALİYET RAPORU"]
    for grup, boy, bosluk in ((ust, 20, 0), (alt, 16, 48)):
        for i, satir in enumerate(grup):
            q = doc.add_paragraph()
            q.alignment = WD_ALIGN_PARAGRAPH.CENTER
            q.paragraph_format.space_before = Pt(bosluk if i == 0 else 0)
            q.paragraph_format.space_after = Pt(10)
            r = q.add_run(satir)
            r.bold = True
            r.font.size = Pt(boy)
    doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)


def docx_yaz(ham, Y, bolumler, kaynak, yol):
    doc = Document()
    sec = doc.sections[0]
    sec.orientation = WD_ORIENT.PORTRAIT
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)  # A4
    sec.left_margin = sec.right_margin = Cm(2)
    st = doc.styles["Normal"]
    st.font.name = "Times New Roman"
    st.font.size = Pt(11)

    kapak_yaz(doc, ham["bolum"], Y)
    doc.add_heading(f"{Y} Yılı Birim Faaliyet Raporu – {ham['bolum']}", level=1)
    p = doc.add_paragraph()
    r = p.add_run(f"Taslak: {kaynak} verilerinden otomatik üretildi (veri tarihi {ham['tarih']}). "
                  "Sarı vurgulu notlar doğrulanması gereken kayıtları gösterir. Proje No alanları kaynaklarda bulunmadığından boştur.")
    r.italic = True
    r.font.size = Pt(9)
    doc.add_paragraph().add_run("A- Performans Bilgileri").bold = True

    for b in bolumler:
        if b["kod"] in KISI_GORUNUMU:
            continue
        para = doc.add_paragraph()
        para.paragraph_format.space_before = Pt(10)
        para.add_run(f"{b['kod']}. ").bold = True
        para.add_run(b["baslik"]).bold = True
        cols = b["cols"] or ["Künye"]
        tbl = doc.add_table(rows=0 if b["liste"] else 1, cols=len(cols))
        tbl.style = "Table Grid"
        if not b["liste"]:
            for i, c in enumerate(cols):
                cell = tbl.rows[0].cells[i]
                cell.text = ""
                cell.paragraphs[0].add_run(c).bold = True
        for row in b["rows"]:
            cells = tbl.add_row().cells
            for i, v in enumerate(row["cells"]):
                cells[i].text = v
            if row["not"]:
                nr = cells[-1 if not b["liste"] else 0].add_paragraph().add_run(f"Not: {row['not']}")
                nr.italic = True
                nr.font.size = Pt(8)
                nr.font.highlight_color = 7  # sarı
        if not b["rows"]:
            tbl.add_row()
        for row in tbl.rows:
            for c in row.cells:
                for pp in c.paragraphs:
                    for rr in pp.runs:
                        if rr.font.size is None:
                            rr.font.size = Pt(10)
        if b["kod"] in ("C-14", "C-16"):
            n = doc.add_paragraph().add_run("Bu bölüm YÖK/AKBİS'te doğrudan bulunmayan bilgiler içerir; öğretim elemanlarından teyit edilmelidir.")
            n.italic = True
            n.font.size = Pt(8.5)
            n.font.color.rgb = RGBColor(0x99, 0x55, 0x00)
    doc.save(yol)


# ---------------------------------------------------------------- HTML çıktısı
HTML = r"""<!DOCTYPE html>
<html lang="tr">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>__BASLIK__</title>
<script>
  // Kayıtlı tema seçimi (yoksa sistem ayarı kullanılır). Gömülü/sandbox iframe'de localStorage olmayabilir.
  try { const t = localStorage.getItem('faaliyet-tema'); if (t) document.documentElement.dataset.tema = t; } catch (e) {}
</script>
<style>
  :root { color-scheme:light; --bg:#f6f7f9; --panel:#fff; --line:#e3e6ea; --text:#1f2933; --muted:#667085; --accent:#1d4ed8; --accent-bg:#eef3ff;
          --on-accent:#fff; --th:#fafbfc; --input:#fff; --warn:#8a5a00; --warn-bg:#fff6dd; }
  /* Koyu tema: kullanıcı seçtiyse data-tema="koyu", seçmediyse sistem ayarı */
  :root[data-tema="koyu"] { color-scheme:dark; --bg:#0f1115; --panel:#171a21; --line:#2a2f3a; --text:#e6e8ec; --muted:#9aa3b2; --accent:#7aa2ff;
          --accent-bg:#1e2a47; --on-accent:#0f1115; --th:#1c2029; --input:#11141a; --warn:#f2c46b; --warn-bg:#3a2f14; }
  @media (prefers-color-scheme: dark) {
    :root:not([data-tema="acik"]) { color-scheme:dark; --bg:#0f1115; --panel:#171a21; --line:#2a2f3a; --text:#e6e8ec; --muted:#9aa3b2; --accent:#7aa2ff;
          --accent-bg:#1e2a47; --on-accent:#0f1115; --th:#1c2029; --input:#11141a; --warn:#f2c46b; --warn-bg:#3a2f14; }
  }
  .ust { display:flex; justify-content:space-between; align-items:flex-start; gap:8px; }
  .tema { background:none; border:1px solid var(--line); color:var(--text); border-radius:6px; width:30px; height:30px; cursor:pointer; font-size:15px; line-height:1; flex-shrink:0; }
  .tema:hover { background:var(--bg); }
  .kaynak { display:flex; gap:7px; align-items:center; margin-top:10px; font-size:13px; cursor:pointer; }
  .guncel { display:flex; flex-wrap:wrap; gap:2px 8px; align-items:baseline; margin-bottom:18px; padding:10px 14px; border-radius:8px;
            background:var(--accent-bg); border-left:4px solid var(--accent); font-size:15px; }
  .guncel b { font-size:16px; }
  .guncel span { color:var(--muted); font-size:13px; }
  .guncel.eski { background:var(--warn-bg); border-left-color:var(--warn); }
  * { box-sizing:border-box; }
  body { margin:0; font:14px/1.45 system-ui,-apple-system,"Segoe UI",Roboto,sans-serif; color:var(--text); background:var(--bg); }
  .wrap { display:flex; min-height:100vh; }
  aside { width:290px; flex-shrink:0; background:var(--panel); border-right:1px solid var(--line); display:flex; flex-direction:column; position:sticky; top:0; height:100vh; }
  aside header { padding:16px; border-bottom:1px solid var(--line); }
  aside h1 { font-size:15px; margin:0 0 2px; }
  .kimlik { display:flex; gap:10px; align-items:center; }
  .kimlik a { flex-shrink:0; border-radius:50%; }
  .kimlik a:hover { opacity:.8; }
  .kimlik img { width:44px; height:44px; display:block; }
  aside .sub { color:var(--muted); font-size:12px; }
  .ctl { display:flex; gap:6px; margin-top:10px; }
  .ctl select, .ctl input { padding:6px 8px; border:1px solid var(--line); border-radius:6px; font:inherit; background:var(--input); color:var(--text); }
  .ctl input { flex:1; min-width:0; }
  aside ul { list-style:none; margin:0; padding:6px; overflow-y:auto; flex:1; }
  aside li button { width:100%; text-align:left; background:none; border:0; padding:7px 10px; border-radius:6px; cursor:pointer; font:inherit; color:inherit; display:flex; justify-content:space-between; gap:8px; align-items:center; }
  aside li button:hover { background:var(--bg); }
  aside li button.on { background:var(--accent-bg); color:var(--accent); font-weight:600; }
  aside li.ayrac { border-top:1px solid var(--line); margin:6px 4px; }
  aside .unv { display:block; font-size:11px; color:var(--muted); font-weight:400; }
  .badge { font-size:11px; background:var(--bg); border:1px solid var(--line); border-radius:10px; padding:0 7px; color:var(--muted); font-variant-numeric:tabular-nums; }
  main { flex:1; min-width:0; padding:24px 28px 48px; }
  h2 { margin:0; font-size:20px; }
  .birim { color:var(--muted); margin:2px 0 8px; }
  .links a { color:var(--accent); text-decoration:none; margin-right:14px; font-size:13px; }
  .bas { display:flex; justify-content:space-between; align-items:flex-start; gap:16px; flex-wrap:wrap; }
  .aktar { display:flex; gap:6px; flex-wrap:wrap; }
  .btn { font:inherit; font-size:13px; padding:6px 12px; border-radius:6px; border:1px solid var(--accent); background:var(--accent); color:var(--on-accent); cursor:pointer; white-space:nowrap; }
  .btn.ikincil { background:var(--panel); color:var(--accent); }
  .btn:hover { filter:brightness(1.08); }
  aside .btn { width:100%; margin-top:8px; }
  .ozet { display:flex; flex-wrap:wrap; gap:6px; margin:16px 0 4px; }
  .ozet a { text-decoration:none; color:inherit; background:var(--panel); border:1px solid var(--line); border-radius:6px; padding:4px 9px; font-size:12.5px; }
  .ozet a b { font-variant-numeric:tabular-nums; margin-left:4px; }
  .ozet a.bos { color:var(--muted); opacity:.55; }
  section { margin-top:22px; scroll-margin-top:12px; }
  section h3 { font-size:14px; margin:0 0 8px; font-weight:600; }
  section h3 .kod { display:inline-block; min-width:42px; color:var(--accent); }
  section h3 .say { color:var(--muted); font-weight:400; }
  .tw { overflow-x:auto; background:var(--panel); border:1px solid var(--line); border-radius:8px; }
  table { border-collapse:collapse; width:100%; font-size:13px; }
  th, td { text-align:left; padding:7px 10px; border-bottom:1px solid var(--line); vertical-align:top; }
  th { background:var(--th); font-weight:600; }
  tr:last-child td { border-bottom:0; }
  td.n { color:var(--muted); width:1%; font-variant-numeric:tabular-nums; }
  td.src, td.kisi { font-size:11.5px; color:var(--muted); }
  td.src { white-space:nowrap; }
  td .not { display:inline-block; margin-top:4px; font-size:11.5px; color:var(--warn); background:var(--warn-bg); border-radius:4px; padding:1px 6px; }
  td.bosh { color:var(--muted); font-style:italic; }
  td a { color:var(--accent); word-break:break-all; }
  .kunye { white-space:pre-line; }
  footer { color:var(--muted); font-size:12px; margin-top:32px; border-top:1px solid var(--line); padding-top:10px; }
  @media (max-width:760px) {
    .wrap { flex-direction:column; }
    aside { width:auto; height:auto; position:static; border-right:0; border-bottom:1px solid var(--line); }
    aside ul { max-height:220px; }
    main { padding:16px; }
  }
</style>
</head>
<body>
<div class="wrap">
  <aside>
    <header>
      <div class="ust">
        <div class="kimlik"><a id="anaSayfa" href="./" title="Ana sayfaya dön" aria-label="Ana sayfaya dön"><img id="logo" src="__LOGO__" alt="Balıkesir Üniversitesi logosu"></a><div><h1 id="baslik"></h1><div class="sub" id="altbaslik"></div></div></div>
        <button type="button" class="tema" id="tema" aria-label="Temayı değiştir" title="Açık / koyu tema"></button>
      </div>
      <div class="ctl">
        <select id="yil" aria-label="Yıl"></select>
        <input id="ara" type="search" placeholder="Akademisyen ara…" aria-label="Akademisyen ara">
      </div>
      <label class="kaynak"><input type="checkbox" id="akbis"> AKBİS kayıtlarını da göster</label>
      <button type="button" class="btn" id="topluWord" title="Tüm bölüm, şablondaki C-1 … C-16 başlıklarıyla">Toplu Word raporu (.docx)</button>
    </header>
    <ul id="liste"></ul>
  </aside>
  <main>
    <div class="guncel" id="guncel" role="status"></div>
    <div id="icerik"></div>
  </main>
</div>
<script id="veri" type="application/json">__DATA__</script>
<script>
(function () {
  const V = JSON.parse(document.getElementById('veri').textContent);
  const $ = (s) => document.querySelector(s);
  const el = (tag, attrs, ...kids) => {
    const e = document.createElement(tag);
    for (const [k, v] of Object.entries(attrs || {})) {
      if (k === 'class') e.className = v; else if (k === 'text') e.textContent = v; else e.setAttribute(k, v);
    }
    kids.flat().forEach((c) => c != null && c !== '' && e.append(c));
    return e;
  };
  const KISI_GORUNUMU = ['Ek-3', 'Ek-4'];
  const kisiMap = Object.fromEntries(V.kisiler.map((k) => [k.slug, k]));
  const yillar = Object.keys(V.yillar).sort().reverse();
  let yil = yillar[0], secili = '__bolum__';

  $('#baslik').textContent = V.bolum;
  yillar.forEach((y) => $('#yil').append(el('option', { value: y, text: y })));

  let akbis = false;  // false: yalnızca YÖKSİS
  const bolumler = () => (akbis ? V.yillar_akbis : V.yillar)[yil];
  const kaynakAdi = () => akbis ? 'YÖK Akademik ve BAUN AKBİS' : 'YÖKSİS (YÖK Akademik)';
  const kisiSatirlari = (b, slug) => slug === '__bolum__' ? (KISI_GORUNUMU.includes(b.kod) ? [] : b.rows) : b.rows.filter((r) => r.kisiler.includes(slug));
  const toplam = (slug) => bolumler().filter((b) => !b.kod.startsWith('Ek') || slug !== '__bolum__')
    .reduce((a, b) => a + (b.kod.startsWith('C') ? kisiSatirlari(b, slug).length : 0), 0);

  function liste() {
    const ul = $('#liste'); ul.textContent = '';
    $('#altbaslik').textContent = yil + ' faaliyetleri · ' + V.kisiler.length + ' akademisyen';
    const f = $('#ara').value.toLocaleLowerCase('tr');
    const btn = (slug, ad, unv) => {
      const b = el('button', { type: 'button', 'data-s': slug, class: slug === secili ? 'on' : '' },
        el('span', {}, ad, unv ? el('span', { class: 'unv', text: unv }) : null),
        el('span', { class: 'badge', title: 'C-1…C-16 kayıt sayısı', text: String(toplam(slug)) }));
      b.addEventListener('click', () => { secili = slug; goster(); });
      return el('li', {}, b);
    };
    if (!f) { ul.append(btn('__bolum__', 'Bölüm Raporu (tümü)', 'C-1 … C-16, birleştirilmiş')); ul.append(el('li', { class: 'ayrac' })); }
    V.kisiler.forEach((k) => { if (!f || k.ad.toLocaleLowerCase('tr').includes(f)) ul.append(btn(k.slug, k.ad, k.unvan)); });
  }

  function hucre(v, liste_) {
    const td = el('td', { class: liste_ ? 'kunye' : '' });
    // DOI bağlantılarını tıklanabilir yap
    const parcalar = String(v || '').split(/(https?:\/\/\S+)/);
    parcalar.forEach((p) => {
      if (/^https?:\/\//.test(p)) td.append(el('a', { href: p, target: '_blank', rel: 'noopener', text: p }));
      else if (p) td.append(document.createTextNode(p));
    });
    return td;
  }

  function goster() {
    liste();
    const m = $('#icerik'); m.textContent = '';
    if (history.replaceState) history.replaceState(null, '', '#' + yil + '/' + secili + (akbis ? '/akbis' : ''));
    const bolumMu = secili === '__bolum__';
    const k = kisiMap[secili];
    const aktar = el('div', { class: 'aktar' });
    const wbtn = (yazi, slug, cls) => {
      const b = el('button', { type: 'button', class: 'btn ' + (cls || ''), text: yazi });
      b.addEventListener('click', () => wordIndir(slug));
      return b;
    };
    if (bolumMu) {
      aktar.append(wbtn('Word’e aktar (toplu)', '__bolum__'));
      m.append(el('div', { class: 'bas' },
        el('div', {}, el('h2', { text: yil + ' Yılı Birim Faaliyet Raporu' }), el('div', { class: 'birim', text: V.bolum + ' · ' + kaynakAdi() })),
        aktar));
    } else {
      const links = el('div', { class: 'links' });
      if (k.yok) links.append(el('a', { href: k.yok, target: '_blank', rel: 'noopener', text: 'YÖK Akademik ↗' }));
      links.append(el('a', { href: k.akbis, target: '_blank', rel: 'noopener', text: 'AKBİS ↗' }));
      aktar.append(wbtn('Word’e aktar (kişisel)', secili), wbtn('Toplu rapor', '__bolum__', 'ikincil'));
      m.append(el('div', { class: 'bas' },
        el('div', {}, el('h2', { text: (k.unvan ? k.unvan + ' ' : '') + k.ad }), el('div', { class: 'birim', text: k.birim }), links),
        aktar));
    }
    const ozet = el('div', { class: 'ozet' });
    m.append(ozet);
    bolumler().forEach((b) => {
      if (bolumMu && KISI_GORUNUMU.includes(b.kod)) return;
      const rows = kisiSatirlari(b, secili);
      ozet.append(el('a', { href: '#' + b.kod, class: rows.length ? '' : 'bos', title: b.baslik }, b.kod, el('b', { text: String(rows.length) })));
      const cols = b.cols || ['Künye'];
      const head = el('tr', {}, el('th', { text: '#' }), cols.map((c) => el('th', { text: c })),
        bolumMu ? el('th', { text: 'Kişi(ler)' }) : null, el('th', { text: 'Kaynak' }));
      const body = rows.length ? rows.map((r, i) => {
        const tds = r.cells.map((v) => hucre(v, b.liste));
        if (r.not) tds[tds.length - 1].append(el('br'), el('span', { class: 'not', text: r.not }));
        return el('tr', {}, el('td', { class: 'n', text: String(i + 1) }), tds,
          bolumMu ? el('td', { class: 'kisi', text: r.kisiler.map((s) => kisiMap[s] ? kisiMap[s].ad : s).join(', ') }) : null,
          el('td', { class: 'src', text: r.kaynak }));
      }) : [el('tr', {}, el('td', { class: 'bosh', colspan: String(cols.length + (bolumMu ? 3 : 2)), text: 'Kayıt bulunamadı.' }))];
      m.append(el('section', { id: b.kod },
        el('h3', {}, el('span', { class: 'kod', text: b.kod }), b.baslik + ' ', el('span', { class: 'say', text: '(' + rows.length + ')' })),
        el('div', { class: 'tw' }, el('table', {}, el('thead', {}, head), el('tbody', {}, body)))));
    });
    ozet.addEventListener('click', (e) => {
      const a = e.target.closest('a'); if (!a) return;
      e.preventDefault(); const s = document.getElementById(a.getAttribute('href').slice(1)); if (s) s.scrollIntoView({ behavior: 'smooth' });
    });
    m.append(el('footer', { text: (akbis ? 'Kaynaklar: YÖK Akademik ve BAUN AKBİS. "YÖK + AKBİS": kayıt iki sistemde de var; "AKBİS": yalnızca AKBİS\'te var. '
      : 'Kaynak: YÖKSİS (YÖK Akademik). Yalnızca AKBİS\'te bulunan kayıtlar listelenmez. ') +
      'Proje durumu tarihlerden çıkarılmıştır. Sarı notlu kayıtlar doğrulanmalıdır.' }));
    window.scrollTo(0, 0);
  }

  $('#akbis').addEventListener('change', (e) => { akbis = e.target.checked; goster(); });
  $('#yil').addEventListener('change', (e) => { yil = e.target.value; goster(); });
  // ------------------------------------------------------------ Word (.docx) üretimi
  // Kütüphane kullanmadan: WordprocessingML belgesi + sıkıştırmasız ZIP.
  // Yalnızca şablondaki C-… bölümleri aktarılır (Ek bölümleri şablonda yok).
  const CRC = (() => { const t = new Uint32Array(256); for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
  const crc32 = (b) => { let c = 0xFFFFFFFF; for (let i = 0; i < b.length; i++) c = CRC[(c ^ b[i]) & 0xFF] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; };

  function zip(dosyalar) {  // [{ad, veri: string}] -> Blob (STORE)
    const enc = new TextEncoder(), parcalar = [], merkez = [];
    let ofs = 0;
    const d = new Date(), saat = (d.getHours() << 11) | (d.getMinutes() << 5) | (d.getSeconds() >> 1),
      tarih = ((d.getFullYear() - 1980) << 9) | ((d.getMonth() + 1) << 5) | d.getDate();
    for (const f of dosyalar) {
      const ad = enc.encode(f.ad), veri = typeof f.veri === 'string' ? enc.encode(f.veri) : f.veri, crc = crc32(veri);
      const lh = new DataView(new ArrayBuffer(30));
      lh.setUint32(0, 0x04034b50, true); lh.setUint16(4, 20, true); lh.setUint16(6, 0x0800, true); lh.setUint16(8, 0, true);
      lh.setUint16(10, saat, true); lh.setUint16(12, tarih, true); lh.setUint32(14, crc, true);
      lh.setUint32(18, veri.length, true); lh.setUint32(22, veri.length, true); lh.setUint16(26, ad.length, true); lh.setUint16(28, 0, true);
      parcalar.push(lh, ad, veri);
      const ch = new DataView(new ArrayBuffer(46));
      ch.setUint32(0, 0x02014b50, true); ch.setUint16(4, 20, true); ch.setUint16(6, 20, true); ch.setUint16(8, 0x0800, true); ch.setUint16(10, 0, true);
      ch.setUint16(12, saat, true); ch.setUint16(14, tarih, true); ch.setUint32(16, crc, true);
      ch.setUint32(20, veri.length, true); ch.setUint32(24, veri.length, true); ch.setUint16(28, ad.length, true);
      ch.setUint32(42, ofs, true);
      merkez.push(ch, ad);
      ofs += 30 + ad.length + veri.length;
    }
    const mBoy = merkez.reduce((a, x) => a + x.byteLength, 0);
    const son = new DataView(new ArrayBuffer(22));
    son.setUint32(0, 0x06054b50, true); son.setUint16(8, dosyalar.length, true); son.setUint16(10, dosyalar.length, true);
    son.setUint32(12, mBoy, true); son.setUint32(16, ofs, true);
    return new Blob([...parcalar, ...merkez, son], { type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
  }

  const xe = (s) => String(s == null ? '' : s).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]))
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '');
  function run(metin, o) {
    o = o || {};
    const rpr = '<w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>' +
      (o.b ? '<w:b/>' : '') + (o.i ? '<w:i/>' : '') + (o.renk ? '<w:color w:val="' + o.renk + '"/>' : '') +
      '<w:sz w:val="' + (o.sz || 22) + '"/><w:szCs w:val="' + (o.sz || 22) + '"/>' + (o.vurgu ? '<w:highlight w:val="yellow"/>' : '') + '</w:rPr>';
    return String(metin == null ? '' : metin).split('\n').map((s, i) => '<w:r>' + rpr + (i ? '<w:br/>' : '') + '<w:t xml:space="preserve">' + xe(s) + '</w:t></w:r>').join('');
  }
  const par = (runs, o) => '<w:p><w:pPr>' + ((o && o.keep) ? '<w:keepNext/>' : '') +
    '<w:spacing w:before="' + ((o && o.once) || 0) + '" w:after="' + ((o && o.sonra) != null ? o.sonra : 60) + '"/>' +
    ((o && o.jc) ? '<w:jc w:val="' + o.jc + '"/>' : '') + '</w:pPr>' + runs + '</w:p>';
  // Kapak: logo + 2024 raporundaki başlık düzeni
  const LOGO = (() => { const s = $('#logo').getAttribute('src') || ''; if (!s.startsWith('data:image/png;base64,')) return null;
    const b = atob(s.split(',')[1]), u = new Uint8Array(b.length); for (let i = 0; i < b.length; i++) u[i] = b.charCodeAt(i); return u; })();
  function kapak(altSatir) {
    const E = 9 * 360000;  // 9 cm (EMU)
    const resim = LOGO ? '<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="' + E + '" cy="' + E + '"/><wp:docPr id="1" name="Logo"/>' +
      '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
      '<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="1" name="logo.png"/><pic:cNvPicPr/></pic:nvPicPr>' +
      '<pic:blipFill><a:blip r:embed="rIdLogo"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
      '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="' + E + '" cy="' + E + '"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>' +
      '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>' : '';
    const bolumAdi = V.bolum.replace(/\s*Bölümü$/, '').toLocaleUpperCase('tr-TR');
    let x = par(resim, { jc: 'center', once: 720, sonra: 1200 });
    x += par(run('BALIKESİR ÜNİVERSİTESİ', { b: true, sz: 40 }), { jc: 'center', sonra: 200 });
    x += par(run('MÜHENDİSLİK FAKÜLTESİ', { b: true, sz: 40 }), { jc: 'center', sonra: 200 });
    x += par(run(bolumAdi, { b: true, sz: 32 }), { jc: 'center', once: 960, sonra: 200 });
    x += par(run(yil + ' YILI FAALİYET RAPORU', { b: true, sz: 32 }), { jc: 'center', sonra: 200 });
    if (altSatir) x += par(run(altSatir, { b: true, sz: 28 }), { jc: 'center', once: 600 });
    return x + '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
  }
  function tablo(cols, satirlar) {
    const n = cols.length, gen = Math.floor(9638 / n);
    const kenar = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((k) => '<w:' + k + ' w:val="single" w:sz="4" w:space="0" w:color="000000"/>').join('');
    let x = '<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/><w:tblBorders>' + kenar + '</w:tblBorders><w:tblLayout w:type="autofit"/>' +
      '<w:tblCellMar><w:left w:w="80" w:type="dxa"/><w:right w:w="80" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>' +
      cols.map(() => '<w:gridCol w:w="' + gen + '"/>').join('') + '</w:tblGrid>';
    const tc = (icerik) => '<w:tc><w:tcPr><w:tcW w:w="' + gen + '" w:type="dxa"/></w:tcPr>' + icerik + '</w:tc>';
    for (const s of satirlar) {
      x += '<w:tr>' + (s.baslik ? '<w:trPr><w:tblHeader/></w:trPr>' : '') + s.hucreler.map((h) => tc(h)).join('') + '</w:tr>';
    }
    return x + '</w:tbl>';
  }

  function wordOlustur(slug) {
    const bolumMu = slug === '__bolum__', k = kisiMap[slug];
    const baslik = yil + ' Yılı Birim Faaliyet Raporu – ' + V.bolum + (bolumMu ? '' : ' – ' + (k.unvan ? k.unvan + ' ' : '') + k.ad);
    let g = kapak(bolumMu ? '' : (k.unvan ? k.unvan + ' ' : '') + k.ad);
    g += par(run(baslik, { b: true, sz: 28 }), { sonra: 120 });
    g += par(run('Taslak: ' + kaynakAdi() + ' verilerinden otomatik üretildi (veri tarihi ' + V.tarih + '). ' +
      'Sarı vurgulu notlar doğrulanması gereken kayıtları gösterir. Proje No alanları kaynaklarda bulunmadığından boştur.', { i: true, sz: 18 }));
    g += par(run('A- Performans Bilgileri', { b: true }), { once: 120 });
    bolumler().filter((b) => b.kod.startsWith('C-')).forEach((b) => {
      const rows = kisiSatirlari(b, slug);
      g += par(run(b.kod + '. ', { b: true }) + run(b.baslik, { b: true }), { once: 200, keep: true });
      const cols = b.cols || ['Künye'];
      const satirlar = [];
      if (!b.liste) satirlar.push({ baslik: true, hucreler: cols.map((c) => par(run(c, { b: true, sz: 20 }), { sonra: 0 })) });
      rows.forEach((r) => {
        const h = r.cells.map((v) => par(run(v, { sz: 20 }), { sonra: 0 }));
        if (r.not) h[h.length - 1] += par(run('Not: ' + r.not, { i: true, sz: 16, vurgu: true }), { sonra: 0 });
        satirlar.push({ hucreler: h });
      });
      if (!rows.length) satirlar.push({ hucreler: cols.map(() => par('', { sonra: 0 })) });
      g += tablo(cols, satirlar);
      if (b.kod === 'C-14' || b.kod === 'C-16')
        g += par(run('Bu bölüm YÖK/AKBİS’te doğrudan bulunmayan bilgiler içerir; öğretim elemanlarından teyit edilmelidir.', { i: true, sz: 17, renk: '995500' }));
    });
    g += par('');
    const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
    const doc = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="' + W + '" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><w:body>' + g +
      '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:body></w:document>';
    const blob = zip([
      { ad: '[Content_Types].xml', veri: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>' +
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>' },
      { ad: '_rels/.rels', veri: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>' },
      { ad: 'word/_rels/document.xml.rels', veri: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        (LOGO ? '<Relationship Id="rIdLogo" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/logo.png"/>' : '') + '</Relationships>' },
      { ad: 'word/document.xml', veri: doc },
    ].concat(LOGO ? [{ ad: 'word/media/logo.png', veri: LOGO }] : []));
    const dosyaAdi = (bolumMu ? 'Birim_Faaliyet_Raporu_' + yil : (k.ad + '_' + yil + '_Faaliyet')).concat(akbis ? '_AKBIS_dahil' : '').replace(/[^\p{L}\p{N}_-]+/gu, '_') + '.docx';
    return { blob, dosyaAdi };
  }

  function wordIndir(slug) {
    const { blob, dosyaAdi } = wordOlustur(slug);
    const a = el('a', { href: URL.createObjectURL(blob), download: dosyaAdi });
    document.body.append(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 4000);
  }
  window.wordOlustur = wordOlustur;  // geliştirici konsolundan test için

  // ------------------------------------------------------------ tema
  const koyuMu = () => {
    const d = document.documentElement.dataset.tema;
    return d ? d === 'koyu' : window.matchMedia('(prefers-color-scheme: dark)').matches;
  };
  const temaDugme = () => { $('#tema').textContent = koyuMu() ? '☀' : '☾'; $('#tema').title = koyuMu() ? 'Açık temaya geç' : 'Koyu temaya geç'; };
  $('#tema').addEventListener('click', () => {
    const yeni = koyuMu() ? 'acik' : 'koyu';
    document.documentElement.dataset.tema = yeni;
    try { localStorage.setItem('faaliyet-tema', yeni); } catch (e) {}
    temaDugme();
  });
  window.matchMedia('(prefers-color-scheme: dark)').addEventListener('change', temaDugme);
  temaDugme();
  // Verinin kaynaklardan çekildiği an (Türkiye saati); 4 günden eskiyse şerit sarıya döner
  (() => {
    const [g, a, y, sa, dk] = V.tarih.split(/\D/).map(Number), iki = (n) => String(n).padStart(2, '0');
    const gun = new Date(Date.UTC(y, a - 1, g));
    const bugun = new Date(Date.now() + 3 * 3600e3);
    const fark = Math.round((Date.UTC(bugun.getUTCFullYear(), bugun.getUTCMonth(), bugun.getUTCDate()) - gun) / 864e5);
    const tarih = gun.toLocaleDateString('tr-TR', { day: 'numeric', month: 'long', year: 'numeric', weekday: 'long', timeZone: 'UTC' });
    $('#guncel').append('Son güncelleme: ', el('b', { text: tarih + ', saat ' + iki(sa) + ':' + iki(dk) }),
      el('span', { text: '(' + (fark <= 0 ? 'bugün' : fark === 1 ? 'dün' : fark + ' gün önce') + ')' }));
    $('#guncel').classList.toggle('eski', fark > 4);
  })();
  $('#anaSayfa').href = location.pathname;  // yıl, kişi ve AKBİS seçimi sıfırlanır

  $('#topluWord').addEventListener('click', () => wordIndir('__bolum__'));
  $('#ara').addEventListener('input', liste);
  const h = decodeURIComponent(location.hash.slice(1)).split('/');
  if (V.yillar[h[0]]) { yil = h[0]; $('#yil').value = yil; }
  if (h[2] === 'akbis') { akbis = true; $('#akbis').checked = true; }
  if (h[1] && (h[1] === '__bolum__' || kisiMap[h[1]])) secili = h[1];
  goster();
})();
</script>
</body>
</html>
"""


def html_yaz(veri, yol):
    js = json.dumps(veri, ensure_ascii=False).replace("</", "<\\/")
    logo = logo_yolu()
    logo_uri = "data:image/png;base64," + base64.b64encode(open(logo, "rb").read()).decode() if logo else ""
    with open(yol, "w", encoding="utf-8") as f:
        f.write(HTML.replace("__LOGO__", logo_uri).replace("__DATA__", js).replace("__BASLIK__", html.escape(f"{veri['bolum']} – Faaliyet Raporu")))


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    ham_yol, out_dir, yillar = sys.argv[1], sys.argv[2], [int(y) for y in sys.argv[3:]]
    ham = json.load(open(ham_yol, encoding="utf-8"))
    veri = {"bolum": ham["bolum"], "tarih": ham["tarih"], "yillar": {}, "yillar_akbis": {}, "kisiler": []}
    yoksis = yalniz_yoksis(ham)
    for Y in yillar:
        # Varsayılan görünüm yalnızca YÖKSİS; AKBİS dahil olan sayfadaki düğmeyle açılır
        for alan, kaynak_veri, kaynak, ek in (("yillar", yoksis, "YÖKSİS (YÖK Akademik)", ""),
                                              ("yillar_akbis", ham, "YÖK Akademik ve BAUN AKBİS", "_AKBIS_dahil")):
            bolumler = yil_raporu(kaynak_veri, Y)
            if alan == "yillar":
                for b in bolumler:
                    for r in b["rows"]:
                        r["kaynak"] = r["kaynak"].replace("YÖK", "YÖKSİS")
            veri[alan][str(Y)] = bolumler
            docx_yaz(ham, Y, bolumler, kaynak, f"{out_dir}/Birim_Faaliyet_Raporu_{Y}{ek}.docx")
            print(Y, alan, " ".join(f"{b['kod']}:{len(b['rows'])}" for b in bolumler))
    for k in ham["kisiler"]:
        ak = k["akbis"]
        veri["kisiler"].append({
            "slug": k["slug"], "ad": k["ad"], "unvan": UNVAN.get(t(ak.get("title")), t(ak.get("title"))),
            "birim": t(ak.get("position")).replace("/", " / ").strip(" /"),
            "yok": f"https://akademik.yok.gov.tr/academician-details?authorGuidId={k['guid']}" if k["guid"] else "",
            "akbis": f"https://akbis.balikesir.edu.tr/profil.php?id={k['slug']}",
        })
    html_yaz(veri, f"{out_dir}/index.html")
    # Okunabilir rapor verisi: depoda saklanınca günden güne neyin değiştiği git geçmişinden görülür
    with open(f"{out_dir}/rapor_veri.json", "w", encoding="utf-8") as f:
        json.dump(veri, f, ensure_ascii=False, indent=1)
    print("->", out_dir)
