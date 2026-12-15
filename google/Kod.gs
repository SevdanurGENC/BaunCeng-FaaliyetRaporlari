/**
 * Bölüm faaliyet raporu: YÖK Akademik + AKBİS verisini çeker (Google Apps Script).
 *
 *  kur()         : bir kez elle çalıştırılır; Pzt/Çar/Cum sabahı için zamanlayıcı kurar ve ilk veriyi çeker
 *  veriCek()     : veriyi çeker, sıkıştırıp bu betiğin kendi deposunda saklar (Drive dosyalarına erişmez)
 *  doGet()       : saklanan veriyi web uygulaması adresinden JSON olarak verir; GitHub buradan alır
 *
 * Çekim yarım kalırsa hata verir, önceki veri olduğu gibi kalır.
 */
const BOLUM_POZISYON = "BALIKESİR ÜNİVERSİTESİ/MÜHENDİSLİK FAKÜLTESİ/BİLGİSAYAR MÜHENDİSLİĞİ BÖLÜMÜ/";
const BOLUM_ADI = "Bilgisayar Mühendisliği Bölümü";
const AKBIS = "https://akbis-api.balikesir.edu.tr/api/v1";
const YOK = "https://akademik.yok.gov.tr/api";
const YAYIN_TURLERI = {
  makale: "ERHPKDHbqM5i1EYxHY4s5g",
  bildiri: "x9U2-9eK-WwFtmCRs0tMxw",
  editorluk: "Y96WFeEgd0LXOC3ZOZ1mFg",
  hakemlik: "WrrAa5-v0KddN3r7y345og",
  kitap: "_KRj0TRoK0Feg8J5119PkQ",
};
// Raporda kullanılan AKBİS alanları; e-posta gibi diğer bilgiler saklanmaz ve yayınlanmaz
const AKBIS_ALANLARI = ["title", "full_name", "position", "articles", "papers", "books", "projects", "student_theses"];

function kur() {
  ScriptApp.getProjectTriggers().forEach((t) => {
    if (t.getHandlerFunction() === "veriCek") ScriptApp.deleteTrigger(t);
  });
  [ScriptApp.WeekDay.MONDAY, ScriptApp.WeekDay.WEDNESDAY, ScriptApp.WeekDay.FRIDAY].forEach((g) =>
    ScriptApp.newTrigger("veriCek").timeBased().onWeekDay(g).atHour(6).inTimezone("Europe/Istanbul").create());
  Logger.log("Zamanlayıcı kuruldu: Pazartesi, Çarşamba, Cuma 06:00-07:00.");
  veriCek();
}

function veriCek() {
  const kisiler = bolumListesi_().map((x) => ({ slug: x.slug, guid: null, akbis: null, yok: {} }));
  if (!kisiler.length) throw new Error("AKBİS'ten bölüm listesi alınamadı.");

  // 1) AKBİS profilleri
  const profiller = cokluAl_(kisiler.map((k) => AKBIS + "/academicians/" + k.slug));
  // 2) YÖK kimlikleri: AKBİS'teki YÖK araştırmacı numarasıyla eşleştirilir
  const aramalar = cokluAl_(profiller.map((p) => YOK + "/akademisyen/list?page=1&length=100&globalSearch=" + encodeURIComponent(p.data.full_name)));
  kisiler.forEach((k, i) => {
    const ak = profiller[i].data;
    const no = ((ak.links || []).find((l) => l.type === "yok") || {}).link;
    const c = satirlar_(aramalar[i]).find((x) => no && String(x.arastirmaciId) === String(no));
    k.guid = c ? c.authorGuidId : null;
    k.akbis = {};
    AKBIS_ALANLARI.forEach((a) => { if (ak[a] !== undefined) k.akbis[a] = ak[a]; });
  });

  // 3) YÖK kayıtları
  const isler = [];
  kisiler.filter((k) => k.guid).forEach((k) => {
    const g = k.guid, s = "page=1&length=1000&authorGuidId=" + g;
    Object.keys(YAYIN_TURLERI).forEach((t) => isler.push([k, t, "yayin/list?yayinAnaTurId=" + YAYIN_TURLERI[t] + "&" + s]));
    isler.push([k, "proje", "proje/list?" + s], [k, "tez", "tez/yurt/ici/yonetilen/" + g], [k, "odul", "odul/list?" + s],
      [k, "patent", "patent/list?" + s], [k, "uyelik", "uyelik/list?" + s], [k, "sanatsal", "sanatsal/faaliyet/list?" + s],
      [k, "idari", "deneyim/idari/gorev?" + s], [k, "universite_disi", "deneyim/universite/disi?" + s], [k, "ders", "ders/list?" + s]);
  });
  const yanit = cokluAl_(isler.map((i) => YOK + "/" + i[2]));
  isler.forEach((i, n) => { i[0].yok[i[1]] = satirlar_(yanit[n]); });

  const toplam = kisiler.reduce((a, k) => a + Object.keys(k.yok).reduce((b, t) => b + k.yok[t].length, 0), 0);
  if (!toplam) throw new Error("YÖK'ten hiç kayıt gelmedi; önceki veri korundu.");
  // Raporda yalnızca son iki yılın dersleri kullanılıyor; yer kazanmak için eskileri atılır
  const esik = new Date().getFullYear() - 2;
  kisiler.forEach((k) => { if (k.yok.ders) k.yok.ders = k.yok.ders.filter((d) => parseInt(d.yil, 10) >= esik); });

  const tarih = Utilities.formatDate(new Date(), "Europe/Istanbul", "dd.MM.yyyy HH:mm");
  sakla_(JSON.stringify({ bolum: BOLUM_ADI, tarih: tarih, kisiler: kisiler }));
  Logger.log("Tamam: " + kisiler.length + " kişi, " + toplam + " YÖK kaydı, " + tarih);
  kisiler.filter((k) => !k.guid).forEach((k) => Logger.log("Not: YÖK profili eşleşmedi: " + k.slug));
}

function doGet() {
  return ContentService.createTextOutput(oku_()).setMimeType(ContentService.MimeType.JSON);
}

// ---------------------------------------------------------------- yardımcılar
function bolumListesi_() {
  const out = [];
  for (let p = 1; p < 50; p++) {
    const d = cokluAl_([AKBIS + "/search?page=" + p + "&type=academicians&position=" + encodeURIComponent(BOLUM_POZISYON)])[0];
    const xs = (d.data || {}).academicians || [];
    if (!xs.length) break;
    xs.forEach((x) => { if (!x.is_departed) out.push(x); });
  }
  return out;
}

function satirlar_(j) {
  const d = j.data;
  return (d && !Array.isArray(d) ? d.data : d) || [];
}

/** Adresleri 8'erli gruplar halinde çeker; hata olursa grubu 3 kez dener, yine olmazsa durur. */
function cokluAl_(adresler) {
  const out = [];
  for (let i = 0; i < adresler.length; i += 8) {
    const grup = adresler.slice(i, i + 8).map((u) => ({
      url: u, muteHttpExceptions: true,
      headers: { Accept: "application/json", Referer: u.startsWith(YOK) ? "https://akademik.yok.gov.tr/" : "https://akbis.balikesir.edu.tr/" },
    }));
    for (let deneme = 1; ; deneme++) {
      try {
        const r = UrlFetchApp.fetchAll(grup).map((x, n) => {
          if (x.getResponseCode() !== 200) throw new Error("HTTP " + x.getResponseCode() + " " + grup[n].url);
          return JSON.parse(x.getContentText("UTF-8"));
        });
        out.push.apply(out, r);
        break;
      } catch (e) {
        if (deneme === 3) throw e;
        Utilities.sleep(3000 * deneme);
      }
    }
    Utilities.sleep(300);
  }
  return out;
}

function sakla_(metin) {
  const b64 = Utilities.base64Encode(Utilities.gzip(Utilities.newBlob(metin, "application/json")).getBytes());
  if (b64.length > 480000) throw new Error("Veri betik deposuna sığmıyor (" + b64.length + "); önceki veri korundu.");
  const p = {};
  let n = 0;
  for (let i = 0; i < b64.length; i += 8000) p["p" + n++] = b64.substr(i, 8000);
  p.n = String(n);
  PropertiesService.getScriptProperties().setProperties(p, true);
}

function oku_() {
  const p = PropertiesService.getScriptProperties().getProperties();
  if (!p.n) return JSON.stringify({ hata: "Henüz veri yok; önce kur() çalıştırılmalı." });
  let b64 = "";
  for (let i = 0; i < Number(p.n); i++) b64 += p["p" + i];
  return Utilities.ungzip(Utilities.newBlob(Utilities.base64Decode(b64), "application/x-gzip")).getDataAsString("UTF-8");
}
