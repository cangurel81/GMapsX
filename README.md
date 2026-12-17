# GMapsX

![Platform](https://img.shields.io/badge/platform-Windows-lightgrey?style=flat&logo=windows)
![Python](https://img.shields.io/badge/python-3.10+-blue?style=flat&logo=python)
![License](https://img.shields.io/badge/license-MIT-green?style=flat)

**Google Maps işletme verilerini toplayın, seçin ve dışa aktarın.**

<img width="619" height="747" alt="Ekran Resmi 2026-12-18 01 06 21" src="https://github.com/user-attachments/assets/0ba979bd-1ff1-4d7d-ad2e-435eddad6f90" />

## English (summary)

GMapsX is a Windows desktop app that searches Google Maps for businesses by location and keyword and exports the results to Excel, CSV, PDF, or TXT. It supports multiple locations/keywords (`;` separated) in a single grouped export, selectable data fields (phone, e-mail, address, website, hours, and more), 1-20 concurrent threads, 27 UI/search languages, and up to 100,000 results per run.

**[Download GMapsX.exe](https://github.com/cangurel81/GMapsX/releases/latest/download/GMapsX.exe)** · Requires Python 3.10+ and Google Chrome when run from source (`pip install -r requirements.txt`, `python main.py`). MIT licensed. For educational and research use only — respect Google's Terms of Service.

---

GMapsX, Google Maps'te arama yaparak işletme bilgilerini toplar; hangi alanların alınacağını seçtirir ve sonuçları Excel, CSV, PDF veya TXT olarak dışa aktarır.

> **Sorumluluk Reddi:** Bu araç yalnızca eğitim ve araştırma amaçlıdır. Kullanımı tamamen kullanıcının sorumluluğundadır. Google Maps kullanım şartlarını inceleyiniz. Ticari amaçla veya Google'ın hizmet şartlarını ihlal edecek şekilde kullanılması önerilmez.

## İndir

[![Windows için indir](https://img.shields.io/badge/%C4%B0ndir-GMapsX.exe-2ea44f?style=for-the-badge&logo=windows)](https://github.com/cangurel81/GMapsX/releases/latest/download/GMapsX.exe)

Taşınabilir `.exe` — kurulum gerektirmez. İmzasız olduğu için Windows SmartScreen uyarısı gösterebilir: **More info → Run anyway**.

---

## Özellikler

- **Çoklu arama** — birden fazla konumu ve/veya işletme türünü `;` ile ayırarak tek seferde arayın (örn. `ataşehir; arnavutköy` / `restoran; yazılım`)
- **Gruplu çıktı** — çoklu aramalarda sonuçlar tek dosyada `Aranan Terim` / `Aranan Konum` bazında düzenli gruplar halinde kaydedilir
- **Seçilebilir veri alanları** — hangi bilgilerin çekileceğini checkbox ile seçin; export yalnızca seçili alanları içerir
- **Zengin veri alanları** — telefon, e-posta, adres, website, çalışma saatleri, fiyat seviyesi, işletme durumu, Google Maps URL, Place ID, Plus Code ve daha fazlası
- **Çoklu export formatı** — Excel (`.xlsx`), CSV, PDF ve TXT (TSV)
- **Çoklu thread** — 1-20 arası eş zamanlı thread ile daha hızlı toplama
- **27 dil desteği** — Türkçe, İngilizce, Almanca, Fransızca, Arapça, Çince, Japonca ve daha fazlası
- **Headless mod** — Chrome'u arka planda, görünmeden çalıştırma
- **Geniş sonuç limiti** — arama başına 1 ile 100.000 arası sonuç hedefi
- **Tekrarsız kayıtlar** — URL/Place ID/kayıt anahtarına göre yinelenen sonuçlar ayıklanır
- **Modern koyu arayüz** — CustomTkinter ile sade koyu tema

## Alınabilecek Veriler

| Alan | Açıklama |
|------|----------|
| İsim | İşletme adı |
| Kategori | İşletme kategorisi (restoran, kafe, otel vb.) |
| Puan | Google puanı (1-5) |
| Yorum Sayısı | Toplam değerlendirme sayısı |
| Adres | Açık adres bilgisi |
| Telefon | İletişim numarası |
| E-posta | İşletmenin e-posta adresi (varsa) |
| Website | Web sitesi URL'si |
| Google Maps URL | Google Maps profil bağlantısı |
| Çalışma Saatleri | Haftalık çalışma saatleri (varsa) |
| Bugün Açık mı | Güncel açık/kapalı bilgisi (varsa) |
| Fiyat Seviyesi | Fiyat seviyesi bilgisi (varsa) |
| İşletme Durumu | İşletme durum bilgisi (varsa) |
| Place Kimliği | Google Place ID |
| Plus Code | Plus Code (varsa) |

> Not: `E-posta` gibi bazı alanlar Google Haritalar işletme panelinde yer almıyorsa boş dönebilir.

## Gereksinimler

- **Python** 3.10+
- **Google Chrome** (güncel sürüm)
- İnternet bağlantısı

## Kurulum

```bash
# 1. Repoyu klonlayın
git clone https://github.com/cangurel81/GMapsX.git
cd GMapsX

# 2. Bağımlılıkları yükleyin
pip install -r requirements.txt

# 3. Çalıştırın
python main.py
```

## Kullanım

1. **İşletme türü / anahtar kelime** — örn. `restoran` veya birden fazla: `restoran; yazılım`
2. **Konum(lar)** — örn. `Ataşehir` veya birden fazla: `ataşehir; arnavutköy` (`;` ile ayırın)
3. **Maksimum sonuç** — toplanacak hedef sonuç sayısı (1-100.000)
4. **Eş zamanlı thread** — aynı anda çalışacak thread sayısı (1-20)
5. **Arama dili** — Google Maps arama dili
6. **ALINACAK VERİLER** bölümünden dışa aktarılacak alanları seçin
7. **Aramayı Başlat** ile toplamayı başlatın
8. İşlem bitince **Excel / PDF / TXT / CSV** olarak dışa aktarın

## Mimari

```text
main.py          → CustomTkinter arayüz, alan seçimi, export işlemleri
scraper.py       → Selenium tabanlı Google Maps scraping motoru
maps.ico / .png  → Uygulama ikonu
requirements.txt → Python bağımlılıkları
```

## Teknolojiler

- **Arayüz:** CustomTkinter
- **Scraping:** Selenium + ChromeDriver (Selenium Manager / webdriver-manager fallback)
- **Export:** openpyxl (Excel), fpdf2 (PDF), CSV/TXT
- **Thread Yönetimi:** Python threading
- **Tema:** Koyu gri CustomTkinter arayüzü

## Geliştirmeye Açık

Katkıda bulunmak, hata bildirmek veya öneri paylaşmak için **Issues** ve **Pull Requests** açık. Projeyi forklayıp geliştirebilirsiniz.

---

**[WebAdHere Software](https://webadhere.com/)** &nbsp;·&nbsp; [GitHub @cangurel81](https://github.com/cangurel81)
