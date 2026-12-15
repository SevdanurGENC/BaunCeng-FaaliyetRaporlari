# Bilgisayar Mühendisliği – Birim Faaliyet Raporu

Bölüm öğretim elemanlarının YÖKSİS'teki (YÖK Akademik) herkese açık kayıtlarından yıllık faaliyet raporu üretir:
tek dosyalık bir web sayfası ve **C-1 … C-16** başlıklarıyla Word raporları.

Varsayılan görünüm yalnızca YÖKSİS'tir. Sayfadaki **AKBİS kayıtlarını da göster** kutusu, yalnızca AKBİS'te bulunan
kayıtları da ekler. Hocaların adı ve unvanı her iki durumda AKBİS'ten gelir.

## Nasıl çalışır

| Gün | Nerede | Ne olur |
|---|---|---|
| Pzt, Çar, Cum 06:00–07:00 | Google Apps Script (`google/Kod.gs`) | Veriyi çeker ve kendi deposunda saklar |
| Aynı gün 08:17'den sonra | GitHub Actions | Veriyi Google adresinden alır, raporu üretir, siteyi yayınlar |

YÖK Akademik, GitHub'ın yurt dışındaki sunucularına kapalı olduğu için veriyi Google betiği çeker.
Token ya da secret gerekmez, ücretli bir hizmet kullanılmaz.

## Kurulum

### A. Google

1. [script.google.com](https://script.google.com) → projenizi açın, içindekileri silip `google/Kod.gs` içeriğini yapıştırın, kaydedin.
2. Üstteki işlev listesinden **kur**'u seçip **Çalıştır**'a basın. Kayıtta "Tamam: … kişi" yazmalı.
3. **Dağıt → Yeni dağıtım** → dişli simgesi → **Web uygulaması**. Yürüten: **Ben**, erişimi olan: **Herkes** → **Dağıt**.
4. `/exec` ile biten web uygulaması adresini kopyalayın.

### B. GitHub

1. **Public** bir depoya bu klasördeki dosyaları yükleyin (`.github` klasörü dahil).
2. **Settings → Pages → Source: GitHub Actions** seçin.
3. `veri_kaynagi.txt` dosyasını düzenleyip içine yalnızca Google adresini yazın, kaydedin. İş akışı kendiliğinden başlar.

## Kontrol

- Her çalıştırmanın **Summary** sayfasında eklenen ve kaldırılan kayıtlar görünür (YÖKSİS görünümü).
- Veri eksikse ya da 7 günden eskiyse iş akışı hata verir, yayındaki site değişmez.
- Yalnızca `Kod.gs` içindeki veri çekme kısmı değişirse kaydetmek yeterlidir; `doGet` değişirse yeni sürüm dağıtılmalıdır.

## Yerelde çalıştırma (Türkiye'den)

```bash
pip install -r requirements.txt
mkdir cikti
python veri_cek.py cikti
python rapor_uret.py cikti/ham_veri.json cikti 2025 2026
```
