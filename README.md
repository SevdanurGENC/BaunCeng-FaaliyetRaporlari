# Bilgisayar Mühendisliği – Birim Faaliyet Raporu

YÖK Akademik ve BAUN AKBİS'teki herkese açık verilerden bölüm öğretim elemanlarının yıllık
faaliyetlerini toplar; 2025 Birim Faaliyet Raporu şablonundaki **C-1 … C-16** başlıklarına göre
tablolar halinde gösteren tek dosyalık bir web sayfası (`index.html`) ve Word raporları üretir.

- Sol panelde hocalar, sağda seçilen kişinin (ya da tüm bölümün) tabloları
- Yıl seçimi (geçen yıl ve bu yıl), arama, açık/koyu tema
- **Word'e aktar**: toplu (bölüm) ve kişisel, yalnızca şablondaki C bölümleri
- Sarı notlu kayıtlar otomatik çıkarım içerir ve doğrulanmalıdır

## Nasıl çalışır

| Adım | Dosya | Ne yapar |
|---|---|---|
| 1 | `veri_cek.py` | Bölümdeki kişileri AKBİS'ten bulur, her biri için YÖK Akademik + AKBİS ham verisini indirir |
| 2 | `rapor_uret.py` | Ham veriden yıl bazında C-1 … C-16 bölümlerini oluşturur; `index.html`, Word raporları ve `rapor_veri.json` yazar |
| 3 | `degisiklik.py` | Önceki günün `rapor_veri.json`'u ile karşılaştırıp eklenen/kaldırılan kayıtları listeler |

Bölüm `veri_cek.py` içindeki `BOLUM_POZISYON` ile seçilir. Kapakta ve sayfada kullanılan üniversite logosu `baun_logo.png` dosyasıdır (betiklerin yanında durmalı; yoksa logosuz üretilir).

## GitHub Pages'te günlük otomatik güncelleme (token gerekmez)

`.github/workflows/guncelle.yml` her gün 06:00'da (Türkiye) çalışır:
verileri çeker → raporu üretir → değişiklik özetini yazar → `veri/rapor_veri.json`'u depoya kaydeder → siteyi yayınlar.

Kişisel erişim anahtarı (PAT) ya da secret **oluşturmanız gerekmez**: kaynak siteler giriş istemiyor;
depoya yazma ve Pages'e yayınlama için GitHub'ın her çalıştırmaya kendiliğinden verdiği geçici izinler kullanılır.

### Kurulum (bir kez)

1. GitHub'da yeni bir depo açın (ör. `ceng-faaliyet`). Ücretsiz hesapta Pages için depo **public** olmalıdır.
2. Bu klasördeki dosyaları depoya yükleyin (`.github` klasörü dahil).
3. Depoda **Settings → Pages → Build and deployment → Source: GitHub Actions** seçin.
4. **Actions** sekmesinde "Verileri güncelle ve yayınla" iş akışını açıp **Run workflow** ile ilk kez çalıştırın.
5. Bittiğinde site adresi iş akışının özetinde görünür: `https://<kullanıcı-adı>.github.io/<depo-adı>/`

### Kontrol

- Her çalıştırmanın **Summary** sayfasında o gün eklenen/kaldırılan kayıtlar ve bölüm bazında sayılar yer alır.
- `veri/rapor_veri.json` dosyasının geçmişi (History) günden güne değişiklikleri gösterir.
- Veri çekme yarım kalırsa iş akışı hata verir, yayındaki site **değişmez** ve GitHub size e-posta ile bildirir.

### Bilinmesi gerekenler

- Site herkese açık olur (veriler zaten YÖK/AKBİS'te açık olsa da).
- GitHub, 60 gün boyunca depoda hiç etkinlik olmazsa zamanlanmış iş akışlarını durdurur. Veri değiştikçe
  iş akışı kendi kaydını yaptığı için bu genelde sorun olmaz; durursa Actions sekmesinden yeniden etkinleştirin.
- GitHub sunucuları yurt dışındadır. YÖK/AKBİS yurt dışı erişimi engellerse ilk çalıştırma "veri çekme" adımında
  hata verir; o durumda iş akışı bölümdeki bir bilgisayarda (self-hosted runner) çalıştırılabilir.

## Yerelde çalıştırma

```bash
pip install -r requirements.txt
python veri_cek.py cikti
python rapor_uret.py cikti/ham_veri.json cikti 2025 2026
```
