# GMapsX

![Platform](https://img.shields.io/badge/platform-Windows-lightgrey?style=flat&logo=windows)
![Python](https://img.shields.io/badge/python-3.10+-blue?style=flat&logo=python)
![License](https://img.shields.io/badge/license-MIT-green?style=flat)

**Google Maps i?letme verilerini toplay?n, se?in ve d??a aktar?n.**

<img width="619" height="747" alt="Ekran Resmi 2026-12-18 01 06 21" src="https://github.com/user-attachments/assets/0ba979bd-1ff1-4d7d-ad2e-435eddad6f90" />

## English (summary)

GMapsX is a Windows desktop app that searches Google Maps for businesses by location and keyword and exports the results to Excel, CSV, PDF, or TXT. It supports multiple locations/keywords (`;` separated) in a single grouped export, selectable data fields (phone, e-mail, address, website, hours, and more), 1-20 concurrent threads, 27 UI/search languages, and up to 100,000 results per run.

**[Download GMapsX.exe](https://github.com/cangurel81/GMapsX/releases/latest/download/GMapsX.exe)** ? Requires Python 3.10+ and Google Chrome when run from source (`pip install -r requirements.txt`, `python main.py`). MIT licensed. For educational and research use only ? respect Google's Terms of Service.

---

GMapsX, Google Maps'te arama yaparak i?letme bilgilerini toplar; hangi alanlar?n al?naca??n? se?tirir ve sonu?lar? Excel, CSV, PDF veya TXT olarak d??a aktar?r.

> **Sorumluluk Reddi:** Bu ara? yaln?zca e?itim ve ara?t?rma ama?l?d?r. Kullan?m? tamamen kullan?c?n?n sorumlulu?undad?r. Google Maps kullan?m ?artlar?n? inceleyiniz. Ticari ama?la veya Google'?n hizmet ?artlar?n? ihlal edecek ?ekilde kullan?lmas? ?nerilmez.

## ?ndir

[![Windows i?in indir](https://img.shields.io/badge/%C4%B0ndir-GMapsX.exe-2ea44f?style=for-the-badge&logo=windows)](https://github.com/cangurel81/GMapsX/releases/latest/download/GMapsX.exe)

Ta??nabilir `.exe` ? kurulum gerektirmez. ?mzas?z oldu?u i?in Windows SmartScreen uyar?s? g?sterebilir: **More info ? Run anyway**.

---

## ?zellikler

- **?oklu arama** ? birden fazla konumu ve/veya i?letme t?r?n? `;` ile ay?rarak tek seferde aray?n (?rn. `ata?ehir; arnavutk?y` / `restoran; yaz?l?m`)
- **Gruplu ??kt?** ? ?oklu aramalarda sonu?lar tek dosyada `Aranan Terim` / `Aranan Konum` baz?nda d?zenli gruplar halinde kaydedilir
- **Se?ilebilir veri alanlar?** ? hangi bilgilerin ?ekilece?ini checkbox ile se?in; export yaln?zca se?ili alanlar? i?erir
- **Zengin veri alanlar?** ? telefon, e-posta, adres, website, ?al??ma saatleri, fiyat seviyesi, i?letme durumu, Google Maps URL, Place ID, Plus Code ve daha fazlas?
- **?oklu export format?** ? Excel (`.xlsx`), CSV, PDF ve TXT (TSV)
- **?oklu thread** ? 1-20 aras? e? zamanl? thread ile daha h?zl? toplama
- **27 dil deste?i** ? T?rk?e, ?ngilizce, Almanca, Frans?zca, Arap?a, ?ince, Japonca ve daha fazlas?
- **Headless mod** ? Chrome'u arka planda, g?r?nmeden ?al??t?rma
- **Geni? sonu? limiti** ? arama ba??na 1 ile 100.000 aras? sonu? hedefi
- **Tekrars?z kay?tlar** ? URL/Place ID/kay?t anahtar?na g?re yinelenen sonu?lar ay?klan?r
- **Modern koyu aray?z** ? CustomTkinter ile sade koyu tema

## Al?nabilecek Veriler

| Alan | A??klama |
|------|----------|
| ?sim | ??letme ad? |
| Kategori | ??letme kategorisi (restoran, kafe, otel vb.) |
| Puan | Google puan? (1-5) |
| Yorum Say?s? | Toplam de?erlendirme say?s? |
| Adres | A??k adres bilgisi |
| Telefon | ?leti?im numaras? |
| E-posta | ??letmenin e-posta adresi (varsa) |
| Website | Web sitesi URL'si |
| Google Maps URL | Google Maps profil ba?lant?s? |
| ?al??ma Saatleri | Haftal?k ?al??ma saatleri (varsa) |
| Bug?n A??k m? | G?ncel a??k/kapal? bilgisi (varsa) |
| Fiyat Seviyesi | Fiyat seviyesi bilgisi (varsa) |
| ??letme Durumu | ??letme durum bilgisi (varsa) |
| Place Kimli?i | Google Place ID |
| Plus Code | Plus Code (varsa) |

> Not: `E-posta` gibi baz? alanlar Google Haritalar i?letme panelinde yer alm?yorsa bo? d?nebilir.

## Gereksinimler

- **Python** 3.10+
- **Google Chrome** (g?ncel s?r?m)
- ?nternet ba?lant?s?

## Kurulum

```bash
# 1. Repoyu klonlay?n
git clone https://github.com/cangurel81/GMapsX.git
cd GMapsX

# 2. Ba??ml?l?klar? y?kleyin
pip install -r requirements.txt

# 3. ?al??t?r?n
python main.py
```

## Kullan?m

1. **??letme t?r? / anahtar kelime** ? ?rn. `restoran` veya birden fazla: `restoran; yaz?l?m`
2. **Konum(lar)** ? ?rn. `Ata?ehir` veya birden fazla: `ata?ehir; arnavutk?y` (`;` ile ay?r?n)
3. **Maksimum sonu?** ? toplanacak hedef sonu? say?s? (1-100.000)
4. **E? zamanl? thread** ? ayn? anda ?al??acak thread say?s? (1-20)
5. **Arama dili** ? Google Maps arama dili
6. **ALINACAK VER?LER** b?l?m?nden d??a aktar?lacak alanlar? se?in
7. **Aramay? Ba?lat** ile toplamay? ba?lat?n
8. ??lem bitince **Excel / PDF / TXT / CSV** olarak d??a aktar?n

## Mimari

```text
main.py          ? CustomTkinter aray?z, alan se?imi, export i?lemleri
scraper.py       ? Selenium tabanl? Google Maps scraping motoru
maps.ico / .png  ? Uygulama ikonu
requirements.txt ? Python ba??ml?l?klar?
```

## Teknolojiler

- **Aray?z:** CustomTkinter
- **Scraping:** Selenium + ChromeDriver (Selenium Manager / webdriver-manager fallback)
- **Export:** openpyxl (Excel), fpdf2 (PDF), CSV/TXT
- **Thread Y?netimi:** Python threading
- **Tema:** Koyu gri CustomTkinter aray?z?

## Geli?tirmeye A??k

Katk?da bulunmak, hata bildirmek veya ?neri payla?mak i?in **Issues** ve **Pull Requests** a??k. Projeyi forklay?p geli?tirebilirsiniz.

---

**[WebAdHere Software](https://webadhere.com/)** &nbsp;?&nbsp; [GitHub @cangurel81](https://github.com/cangurel81)
