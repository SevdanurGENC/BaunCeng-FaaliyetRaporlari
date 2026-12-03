"""3. adım: Önceki ve yeni rapor_veri.json'u karşılaştırıp Markdown bir özet yazar.

Kullanım:  python degisiklik.py <eski.json> <yeni.json>
GitHub Actions'ta çıktı iş özetine (GITHUB_STEP_SUMMARY) eklenir; böylece her
günkü çalıştırmada hangi kayıtların eklendiği / kaldırıldığı görülür.
"""
import json
import os
import sys


def kayitlar(veri):
    """(yıl, bölüm kodu) -> {ilk hücre: kişiler} sözlüğü."""
    out = {}
    adlar = {k["slug"]: k["ad"] for k in veri.get("kisiler", [])}
    for yil, bolumler in veri.get("yillar", {}).items():
        for b in bolumler:
            out[(yil, b["kod"])] = {
                (r["cells"][1] if b["kod"] in ("C-1", "C-2", "C-3", "C-4") else
                 r["cells"][2] if b["kod"] == "C-5" else r["cells"][0]).split("\n")[0][:140]:
                ", ".join(adlar.get(s, s) for s in r["kisiler"])
                for r in b["rows"]
            }
    return out


def main():
    sys.stdout.reconfigure(encoding="utf-8")
    eski_yol, yeni_yol = sys.argv[1], sys.argv[2]
    yeni = json.load(open(yeni_yol, encoding="utf-8"))
    eski = json.load(open(eski_yol, encoding="utf-8")) if os.path.exists(eski_yol) else None

    satirlar = [f"## Faaliyet raporu güncellemesi – {yeni['tarih']}", ""]
    if eski is None:
        satirlar.append("İlk çalıştırma: karşılaştırılacak önceki veri yok.")
    else:
        e, y = kayitlar(eski), kayitlar(yeni)
        degisen = False
        for anahtar in sorted(set(e) | set(y)):
            once, sonra = e.get(anahtar, {}), y.get(anahtar, {})
            eklenen = [k for k in sonra if k not in once]
            silinen = [k for k in once if k not in sonra]
            if not eklenen and not silinen:
                continue
            degisen = True
            yil, kod = anahtar
            satirlar.append(f"### {yil} · {kod}  ({len(once)} → {len(sonra)})")
            satirlar += [f"- ➕ {k} — _{sonra[k]}_" for k in eklenen]
            satirlar += [f"- ➖ {k} — _{once[k]}_" for k in silinen]
            satirlar.append("")
        if not degisen:
            satirlar.append("Önceki çalıştırmaya göre kayıt değişikliği yok.")

    satirlar += ["", "| Yıl | " + " | ".join(b["kod"] for b in next(iter(yeni["yillar"].values()))) + " |",
                 "|---|" + "---|" * len(next(iter(yeni["yillar"].values())))]
    for yil, bolumler in sorted(yeni["yillar"].items()):
        satirlar.append(f"| {yil} | " + " | ".join(str(len(b["rows"])) for b in bolumler) + " |")
    print("\n".join(satirlar))


if __name__ == "__main__":
    main()
