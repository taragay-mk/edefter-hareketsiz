# edefter-hareketsiz

GİB e-Defter **Yevmiye (`-Y-`) XML** ve iç içe **ZIP** arşivlerini tarayarak son 12 ayda (varsayılan 365 gün) açılış/kapanış/devir dışında hareket görmeyen hesapları tespit eden, risk kategorilerine ayıran ve 2 ayrı Excel denetim raporu üreten çevrimdışı CLI aracı.

### Öne Çıkan Özellikler
* **Doğrudan XML + ZIP Desteği:** Klasör ve alt dizinlerdeki hem doğrudan `-Y-` Yevmiye `.xml` dosyalarını hem de (iç içe olanlar dahil) `.zip` arşivlerini okur (`-YB-` / berat dosyalarını otomatik hariç tutar).
* **Güncellik (Bayat Defter) Uyarısı:** Yüklenen XML'lerdeki en güncel dönem/tarih bugünden belirtilen ay sınırından (`--max-age-months`, varsayılan `4` ay) daha eskiyse tarama başında belirgin uyarı verir.
* **Dinamik Referans Tarih & 12 Ay Penceresi:** Sabit tarih yerine varsayılan olarak XML'lerdeki en son kayıt tarihini referans alır (isteğe bağlı `--ref-date YYYY-MM-DD` ile sabitlenebilir) ve en fazla `--days` (varsayılan `365`) günlük pencereyi inceler.
* **İki Ayrı Denetim Raporu:**
  1. `Hareketsiz_Hesaplar_Denetim_Raporu.xlsx`: **Pivot Görünüm** (bakiyeye göre azalan sıralı, formüllü toplam satırlı) + **Bakiyeli Hareketsizler** detay sekmesi.
  2. `Sifir_Bakiyeli_Atil_Cariler_Raporu.xlsx`: `12x`, `13x`, `15x`, `32x`, `33x`, `34x` gruplarında bakiyesi sıfır olan atıl hesap kartları.

---

## Kurulum

### Linux (CachyOS / Arch)
```bash
sudo pacman -S git uv
uv tool install git+https://github.com/taragay-mk/edefter-hareketsiz.git
```

### Windows 11 (PowerShell)
```powershell
winget install --id=Git.Git -e
winget install --id=astral-sh.uv -e
uv tool install git+https://github.com/taragay-mk/edefter-hareketsiz.git
```

---

## Kullanım

```bash
# Mevcut klasör ve alt dizinlerdeki tüm Yevmiye XML ve ZIP'leri tara
edefter-hareketsiz

# Farklı klasör, özel referans tarih ve daha sıkı güncellik uyarısı (örn. 3 ay)
edefter-hareketsiz --input-dir ./edefter_2026 --ref-date 2026-09-30 --max-age-months 3

# Çıktı klasörü ve hareketsizlik eşiğini değiştirerek
edefter-hareketsiz --output-dir ./raporlar --days 365
```

---

## Geliştirme & Yerel Kontroller

```bash
uv sync --dev
uv run ruff format src tests
uv run ruff check src tests
uv run ruff format --check src tests
uv run pytest -v
```

## Lisans

MIT
