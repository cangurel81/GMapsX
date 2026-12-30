import os
import time
import random
import re
import urllib.parse
import threading

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.service import Service
from selenium.common.exceptions import (
    TimeoutException, StaleElementReferenceException, WebDriverException
)
from webdriver_manager.chrome import ChromeDriverManager


class GoogleMapsScraper:

    # Çıkarılabilecek alanlar (UI checkbox'ları bunlardan üretilir).
    # key: sonuç sözlüğündeki anahtar, default: varsayılan seçim.
    FIELD_DEFS = [
        ("İsim", False),
        ("Kategori", False),
        ("Puan", False),
        ("Yorum Sayısı", False),
        ("Adres", True),
        ("Telefon", True),
        ("E-posta", True),
        ("Website", True),
        ("Google Maps URL", False),
        ("Çalışma Saatleri", False),
        ("Bugün Açık mı", False),
        ("Fiyat Seviyesi", False),
        ("İşletme Durumu", False),
        ("Place Kimliği", False),
        ("Plus Code", False),
        ("Aranan Terim", False),
        ("Aranan Konum", False),
    ]
    ALL_FIELDS = [k for k, _ in FIELD_DEFS]
    DEFAULT_FIELDS = [k for k, d in FIELD_DEFS if d]

    SEL = {
        "feed": [
            "div[role='feed']",
            "#QA0Szd > div > div > div.w6VYqd > div:nth-child(2)",
        ],
        "place_links": [
            "div[role='feed'] a[href*='/maps/place/']",
            "div.Nv2PK a[href*='/maps/place/']",
            "a[href*='/maps/place/']",
        ],
        "name": [
            "h1.DUwDvf",
            "h1[class*='fontHeadline']",
            "h1",
        ],
        "category": [
            "button.DkEaL",
            "span.mgr77e button",
            "div.LBgpqf button.DkEaL",
            "button[aria-label*='kategori']",
        ],
        "rating": [
            "div.F7nice > span:first-child",
            "span.ceNzKf",
            "div.F7nice span[aria-hidden='true']",
            "span[aria-label*='yıldız']",
        ],
        "review_count": [
            "div.F7nice span[aria-label*='yorum']",
            "div.F7nice span[aria-label*='review']",
            "div.F7nice span[aria-label*='Review']",
            "div.F7nice > span:nth-child(2) span",
            "span[aria-label*='değerlendirme']",
        ],
        "address": [
            "button[data-item-id='address'] div.Io6YTe",
            "button[data-item-id='address']",
            "button[aria-label*='Adres']",
            "button[aria-label*='Address']",
            "div.TrHaRc button",
        ],
        "phone": [
            "button[data-item-id*='phone']",
            "button[aria-label*='Telefon']",
            "button[aria-label*='Phone']",
            "a[href^='tel:']",
            "button[aria-label*='Ara']",
        ],
        "website": [
            "a[data-item-id='authority']",
            "a[aria-label*='Web sitesi']",
            "a[aria-label*='website']",
            "a[aria-label*='Website']",
        ],
        "plus_code": [
            "button[data-item-id='oloc'] div.Io6YTe",
            "button[data-item-id='oloc']",
            "button[aria-label*='Plus code']",
            "button[aria-label*='Artı kodu']",
            "button[aria-label*='Plus Code']",
        ],
        "hours_button": [
            "button[data-item-id*='oh']",
            "button[aria-label*='saat']",
            "button[aria-label*='Hours']",
            "button[aria-label*='hours']",
            "span[aria-label*='Açık']",
            "span[aria-label*='Kapalı']",
            "span[aria-label*='Open']",
            "span[aria-label*='Closed']",
        ],
    }

    def __init__(self, headless: bool = False,
                 on_result=None, on_log=None):
        self.headless = headless
        self.on_result = on_result
        self.on_log = on_log
        self.driver = None
        self._worker_drivers: list = []
        self.running = False
        self.results: list[dict] = []

    def _log(self, msg: str):
        if self.on_log:
            self.on_log(msg)

    def _get_text(self, selectors: list[str], parent=None, driver=None) -> str:
        d = driver or self.driver
        ctx = parent or d
        for sel in selectors:
            try:
                el = ctx.find_element(By.CSS_SELECTOR, sel)
                txt = el.text.strip()
                if txt:
                    return txt
            except Exception:
                continue
        return ""

    def _get_attr(self, selectors: list[str], attr: str, parent=None, driver=None) -> str:
        d = driver or self.driver
        ctx = parent or d
        for sel in selectors:
            try:
                el = ctx.find_element(By.CSS_SELECTOR, sel)
                val = el.get_attribute(attr)
                if val:
                    return val.strip()
            except Exception:
                continue
        return ""

    def _resolve_chromedriver(self):
        """webdriver-manager bazı ortamlarda yanlış dosya döndürebiliyor; exe'yi doğrula."""
        try:
            path = ChromeDriverManager().install()
        except Exception as e:
            self._log(f"ChromeDriver indirilemedi ({e}); Selenium Manager denenecek.")
            return None
        if not path:
            return None
        path = os.path.abspath(path)
        if os.path.isfile(path) and path.lower().endswith('.exe'):
            return path
        base = path if os.path.isdir(path) else os.path.dirname(path)
        for root, _, files in os.walk(base):
            for name in files:
                if name.lower() == 'chromedriver.exe':
                    return os.path.join(root, name)
        self._log("ChromeDriver exe bulunamadı; Selenium Manager denenecek.")
        return None

    def _build_driver(self):
        opts = webdriver.ChromeOptions()
        if self.headless:
            opts.add_argument("--headless=new")
        opts.add_argument("--no-sandbox")
        opts.add_argument("--disable-dev-shm-usage")
        opts.add_argument("--disable-blink-features=AutomationControlled")
        opts.add_argument("--window-size=1440,900")
        opts.add_argument("--disable-gpu")
        opts.add_argument("--lang=tr-TR,tr;q=0.9,en;q=0.8")
        opts.add_argument(
            "user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/124.0.0.0 Safari/537.36"
        )
        opts.add_experimental_option("excludeSwitches", ["enable-automation"])
        opts.add_experimental_option("useAutomationExtension", False)
        opts.add_experimental_option("prefs", {
            "profile.default_content_setting_values.notifications": 2
        })

        driver_path = self._resolve_chromedriver()
        try:
            if driver_path:
                service = Service(driver_path)
                driver = webdriver.Chrome(service=service, options=opts)
            else:
                driver = webdriver.Chrome(options=opts)
        except OSError as e:
            # WinError 193: webdriver-manager yanlış dosya döndürdüyse Selenium Manager'a düş.
            if driver_path:
                self._log(f"ChromeDriver başlatılamadı ({e}); Selenium Manager denenecek.")
                driver = webdriver.Chrome(options=opts)
            else:
                raise

        driver.execute_cdp_cmd("Page.addScriptToEvaluateOnNewDocument", {
            "source": "Object.defineProperty(navigator,'webdriver',{get:()=>undefined})"
        })
        return driver

    def setup_driver(self):
        self.driver = self._build_driver()

    def _safe_get(self, url: str, driver=None):
        """Bağlantı koptuğunda (RemoteDisconnected vb.) tarayıcıyı yeniden başlatıp tekrar dener."""
        for attempt in range(3):
            d = driver or self.driver
            try:
                d.get(url)
                return d
            except Exception as e:
                if driver is not None or attempt == 2:
                    raise
                self._log(f"  ! Bağlantı koptu, tarayıcı yeniden başlatılıyor ({str(e)[:60]})")
                try:
                    self.driver.quit()
                except Exception:
                    pass
                self.driver = self._build_driver()
        return self.driver

    def close(self):
        self.running = False
        drivers = [self.driver] + list(self._worker_drivers)
        self.driver = None
        self._worker_drivers = []
        for d in drivers:
            if d:
                try:
                    d.quit()
                except Exception:
                    pass

    def _handle_consent(self, driver=None):
        d = driver or self.driver
        patterns = [
            "button#L2AGLb",
            "button[aria-label*='Kabul']",
            "button[aria-label*='Accept all']",
            "button[aria-label*='Tümünü kabul']",
            "form:nth-child(2) button",
        ]
        for sel in patterns:
            try:
                btn = WebDriverWait(d, 4).until(
                    EC.element_to_be_clickable((By.CSS_SELECTOR, sel))
                )
                btn.click()
                time.sleep(1.2)
                return
            except Exception:
                continue

    def _collect_urls(self, max_count: int) -> list[str]:
        urls: list[str] = []
        seen: set[str] = set()

        def harvest() -> None:
            for sel in self.SEL["place_links"]:
                try:
                    links = self.driver.find_elements(By.CSS_SELECTOR, sel)
                    for a in links:
                        href = a.get_attribute("href") or ""
                        if "/maps/place/" in href and href not in seen:
                            seen.add(href)
                            clean = href.split("?")[0]
                            urls.append(clean)
                    if links:
                        return
                except StaleElementReferenceException:
                    continue

        def reached_end() -> bool:
            try:
                body_text = (self.driver.find_element(By.TAG_NAME, "body").text or "").lower()
            except Exception:
                body_text = ""
            markers = [
                "listenin sonuna ulaştınız",
                "listenin sonuna ulastiniz",
                "you've reached the end of the list",
                "you’ve reached the end of the list",
                "reached the end of the list",
                "başka sonuç yok",
                "baska sonuc yok",
                "no more results",
                "can't find any more results",
            ]
            return any(m in body_text for m in markers)

        self._log("Sonuç paneli bekleniyor…")

        feed = None
        for sel in self.SEL["feed"]:
            try:
                feed = WebDriverWait(self.driver, 12).until(
                    EC.presence_of_element_located((By.CSS_SELECTOR, sel))
                )
                break
            except Exception:
                continue

        if not feed:
            self._log("Sonuç paneli bulunamadı.")
            return urls

        no_new_streak = 0
        last_count = 0

        while self.running and len(urls) < max_count:
            harvest()
            self._log(f"Toplanan URL: {len(urls)} / kaydırılıyor…")

            if len(urls) >= max_count:
                break

            if reached_end():
                harvest()
                self._log("Liste sonuna ulaşıldı.")
                break

            if len(urls) == last_count:
                no_new_streak += 1
            else:
                no_new_streak = 0
            last_count = len(urls)

            if no_new_streak >= 8:
                harvest()
                self._log("Daha fazla yeni sonuç gelmedi.")
                break

            try:
                self.driver.execute_script("arguments[0].scrollTop = arguments[0].scrollHeight", feed)
                self.driver.execute_script("arguments[0].scrollBy(0, 3000)", feed)
            except Exception:
                pass

            try:
                items = self.driver.find_elements(By.CSS_SELECTOR, "div[role='feed'] > div")
                if items:
                    self.driver.execute_script("arguments[0].scrollIntoView()", items[-1])
            except Exception:
                pass

            try:
                feed.send_keys(Keys.END)
            except Exception:
                pass

            time.sleep(random.uniform(1.8, 3.0) if no_new_streak < 3 else random.uniform(2.5, 4.0))

        harvest()
        return urls[:max_count]

    def _extract_place(self, url: str, driver=None) -> dict | None:
        d = driver or self.driver
        try:
            d.get(url)
            time.sleep(random.uniform(2.0, 3.2))

            try:
                WebDriverWait(d, 10).until(
                    EC.presence_of_element_located((By.CSS_SELECTOR, "h1"))
                )
            except TimeoutException:
                return None

            time.sleep(1.5)

            data: dict[str, str] = {}

            data["İsim"] = self._get_text(self.SEL["name"], driver=d)
            if not data["İsim"]:
                return None

            data["Kategori"] = self._get_text(self.SEL["category"], driver=d)
            if not data["Kategori"]:
                data["Kategori"] = self._get_attr_from_label(
                    r"^[^,]*(cafe|restoran|otel|doktor|avukat|dişçi|market|barber)", driver=d
                )

            raw_rating = self._get_text(self.SEL["rating"], driver=d)
            data["Puan"] = re.sub(r"[^\d.,]", "", raw_rating)[:4]

            raw_reviews = self._get_text(self.SEL["review_count"], driver=d)
            data["Yorum Sayısı"] = re.sub(r"[^\d]", "", raw_reviews)

            data["Adres"] = self._extract_field("address", self.SEL["address"], driver=d)
            data["Telefon"] = self._extract_field("phone", self.SEL["phone"], driver=d)
            data["Website"] = self._extract_field("website", self.SEL["website"], driver=d)

            current_url = d.current_url
            data["Google Maps URL"] = current_url

            # --- Kolay ek alanlar (koordinat hariç) ---
            data["Plus Code"] = self._extract_field("plus_code", self.SEL["plus_code"], driver=d)
            if not data["Plus Code"]:
                data["Plus Code"] = self._extract_plus_code(driver=d)

            hours, open_now = self._extract_hours(driver=d)
            data["Çalışma Saatleri"] = hours
            data["Bugün Açık mı"] = open_now

            data["Fiyat Seviyesi"] = self._extract_price_level(driver=d)
            data["İşletme Durumu"] = self._extract_business_status(driver=d)
            data["Place Kimliği"] = self._extract_place_id(current_url or url, driver=d)
            data["E-posta"] = self._extract_email(driver=d)

            return data

        except Exception as e:
            self._log(f"  ! Hata: {str(e)[:80]}")
            return None

    def _get_attr_from_label(self, pattern: str, driver=None) -> str:
        d = driver or self.driver
        try:
            script = """
            let labels = Array.from(document.querySelectorAll('[aria-label]'))
                .map(el => el.getAttribute('aria-label'))
                .filter(label => label && label.length > 0);
            return labels;
            """
            labels = d.execute_script(script)
            for label in labels:
                if re.search(pattern, label, re.IGNORECASE):
                    return label[:100]
            return ""
        except Exception:
            return ""

    def _extract_field(self, field_type: str, selectors: list[str],
                       driver=None) -> str:
        d = driver or self.driver
        value = ""

        if field_type != "phone":
            value = self._get_text(selectors, driver=d)
            if value:
                return value

        for sel in selectors:
            try:
                el = d.find_element(By.CSS_SELECTOR, sel)
                label = el.get_attribute("aria-label") or ""
                text = el.text.strip() or ""

                if field_type == "phone" and (label or text):
                    raw = label or text
                    raw = re.sub(r"(telefon|phone|aç|call|ara|dial).*?:", "",
                                raw, flags=re.IGNORECASE).strip()
                    phone = re.sub(r"[^\d+\-() ]", "", raw).strip()
                    if phone and len(phone) > 5 and re.search(r"\d", phone):
                        return phone

                if field_type == "address" and label:
                    addr = label.replace("Adresi kopyala", "") \
                                .replace("Copy address", "") \
                                .replace("Address", "").strip()
                    if len(addr) > 5 and not addr.startswith("http"):
                        return addr

                if field_type == "website" and label:
                    if "http" not in label and len(label) > 3:
                        return label[:100]
            except Exception:
                continue

        if field_type == "phone":
            try:
                tel_el = d.find_element(By.CSS_SELECTOR, "a[href^='tel:']")
                value = tel_el.get_attribute("href").replace("tel:", "").strip()
                if value and re.search(r"\d", value):
                    return value
            except Exception:
                pass

        if field_type == "website":
            for sel in selectors:
                try:
                    el = d.find_element(By.CSS_SELECTOR, sel)
                    href = el.get_attribute("href") or ""
                    if href.startswith("http") and "google.com" not in href:
                        return href
                except Exception:
                    continue

        return value

    def _extract_plus_code(self, driver=None) -> str:
        d = driver or self.driver
        # Aria-label içinde Plus Code / Artı kodu geçebilir
        try:
            btns = d.find_elements(By.CSS_SELECTOR, "button[aria-label]")
            for b in btns:
                label = (b.get_attribute("aria-label") or "").strip()
                low = label.lower()
                if "plus code" in low or "artı kodu" in low or "arti kodu" in low:
                    val = label.split(":", 1)[-1].strip()
                    val = re.sub(r"^(plus code|artı kodu|arti kodu)\s*", "", val, flags=re.I).strip()
                    return val[:80]
        except Exception:
            pass
        # Metin içinde plus code paterni (ör. "X4QH+9R İstanbul")
        try:
            body = d.find_element(By.TAG_NAME, "body").text or ""
            m = re.search(r"\b([23456789CFGHJMPQRVWX]{4,8}\+[23456789CFGHJMPQRVWX]{2,3}(?:\s+[^\n,]+)?)\b", body)
            if m:
                return m.group(1).strip()[:80]
        except Exception:
            pass
        return ""

    def _extract_hours(self, driver=None) -> tuple[str, str]:
        d = driver or self.driver
        hours = ""
        open_now = ""
        # data-item-id='oh' butonu/genelde saat bilgisi taşır
        try:
            candidates = []
            for sel in self.SEL["hours_button"]:
                try:
                    candidates.extend(d.find_elements(By.CSS_SELECTOR, sel))
                except Exception:
                    continue
            seen = set()
            for el in candidates:
                try:
                    label = (el.get_attribute("aria-label") or "").strip()
                    text = (el.text or "").strip()
                    key = (label, text)
                    if key in seen:
                        continue
                    seen.add(key)
                    blob = " ".join([x for x in [label, text] if x]).strip()
                    if not blob:
                        continue
                    low = blob.lower()
                    # açık/kapalı durumu
                    if not open_now:
                        if any(k in low for k in ["şu anda açık", "su anda acik", "açık", "acik", "open now", "open"]):
                            # "açık" çok genel olmasın diye saat/kapanış bağlamı ara
                            if any(k in low for k in ["açık", "acik", "open", "kapan", "close", "saat", "hour"]):
                                open_now = "Açık"
                        if any(k in low for k in ["şu anda kapalı", "su anda kapali", "kapalı", "kapali", "closed now", "closed"]):
                            open_now = "Kapalı"
                        if "geçici olarak kapalı" in low or "temporarily closed" in low:
                            open_now = "Geçici olarak kapalı"
                        if "kalıcı olarak kapalı" in low or "permanently closed" in low:
                            open_now = "Kalıcı olarak kapalı"
                    # saat detayı
                    if not hours and ("saat" in low or "hour" in low or re.search(r"\b\d{1,2}[:.]\d{2}\b", blob)):
                        hours = blob.replace("\n", " | ").strip()
                except Exception:
                    continue
        except Exception:
            pass
        # sayfa metninden açık/kapalı yedeği
        if not open_now:
            try:
                body = (d.find_element(By.TAG_NAME, "body").text or "").lower()
                if "geçici olarak kapalı" in body or "temporarily closed" in body:
                    open_now = "Geçici olarak kapalı"
                elif "kalıcı olarak kapalı" in body or "permanently closed" in body:
                    open_now = "Kalıcı olarak kapalı"
                elif "şu anda açık" in body or "open now" in body:
                    open_now = "Açık"
                elif "şu anda kapalı" in body or "closed now" in body:
                    open_now = "Kapalı"
            except Exception:
                pass
        # saatleri fazla uzatma
        hours = re.sub(r"\s+", " ", hours).strip()[:220]
        return hours, open_now

    def _extract_price_level(self, driver=None) -> str:
        d = driver or self.driver
        # aria-label veya görünen fiyat seviyesi (₺₺, $$, €€€ gibi)
        try:
            # aria-label öncelikli
            for el in d.find_elements(By.CSS_SELECTOR, "[aria-label]"):
                label = (el.get_attribute("aria-label") or "").strip()
                if not label:
                    continue
                m = re.search(r"(fiyat|price)[^\w$₺€£]*([₺$€£]{1,4})", label, flags=re.I)
                if m:
                    return m.group(2)
                if re.fullmatch(r"[₺$€£]{1,4}", label):
                    return label
            # kısa metinlerde sembol
            for el in d.find_elements(By.CSS_SELECTOR, "span, div"):
                try:
                    txt = (el.text or "").strip()
                except Exception:
                    continue
                if not txt or len(txt) > 20:
                    continue
                if re.fullmatch(r"[₺$€£]{1,4}(\s*[-–]\s*[₺$€£]{1,4})?", txt):
                    # tek sembol çok genel olabilir; bağlamı kontrol et
                    parent_txt = ""
                    try:
                        parent_txt = (el.find_element(By.XPATH, "..").text or "")
                    except Exception:
                        pass
                    if len(txt) >= 2 or "fiyat" in parent_txt.lower() or "price" in parent_txt.lower():
                        return txt
        except Exception:
            pass
        return ""

    def _extract_business_status(self, driver=None) -> str:
        d = driver or self.driver
        patterns = [
            (r"geçici olarak kapalı|temporarily closed", "Geçici olarak kapalı"),
            (r"kalıcı olarak kapalı|permanently closed", "Kalıcı olarak kapalı"),
            (r"yeni sahibi tarafından işletiliyor|under new ownership", "Yeni sahibi tarafından işletiliyor"),
        ]
        try:
            body = (d.find_element(By.TAG_NAME, "body").text or "")
            low = body.lower()
            for pat, label in patterns:
                if re.search(pat, low):
                    return label
            # "Açık" / "Kapalı" saat durumu işletme durumu değil; onu ayrıca döndürüyoruz.
        except Exception:
            pass
        return ""

    def _extract_place_id(self, url: str, driver=None) -> str:
        d = driver or self.driver
        candidates = []
        if url:
            candidates.append(url)
        try:
            cur = d.current_url or ""
            if cur:
                candidates.append(cur)
        except Exception:
            pass
        # sayfa kaynağında da Place ID/CID geçebilir
        page = ""
        try:
            page = d.page_source or ""
        except Exception:
            pass
        # 1) ChIJ place id / !1s...
        for src in candidates + ([page[:200000]] if page else []):
            m = re.search(r"!1s(ChI[A-Za-z0-9_\-]+)", src)
            if m:
                return m.group(1)
            m = re.search(r"(ChI[A-Za-z0-9_\-]{10,})", src)
            if m:
                return m.group(1)
        # 2) CID (0x...:0x...)
        for src in candidates + ([page[:200000]] if page else []):
            m = re.search(r"!1s(0x[0-9a-fA-F]+:0x[0-9a-fA-F]+)", src)
            if m:
                return m.group(1)
            m = re.search(r"(0x[0-9a-fA-F]+:0x[0-9a-fA-F]+)", src)
            if m:
                return m.group(1)
        # 3) URL'den ftid/ludocid parametresi
        for src in candidates:
            try:
                q = urllib.parse.urlparse(src)
                params = urllib.parse.parse_qs(q.query)
                for key in ("ftid", "ludocid", "cid"):
                    if key in params and params[key]:
                        return str(params[key][0])
            except Exception:
                continue
        return ""

    def _extract_email(self, driver=None) -> str:
        """Panel metni/baglantilarindan e-posta bulur (varsa). Google Maps'te cogu isletmede bulunmaz."""
        d = driver or self.driver
        try:
            emails = d.execute_script(r"""
                const out = [];
                const re = /[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}/ig;
                const skip = /(example\.com|sentry|google|gstatic|googleapis|schema\.org|w3\.org)/i;
                for (const a of Array.from(document.querySelectorAll('a[href^="mailto:"]'))) {
                    const href = (a.getAttribute('href') || '').replace(/^mailto:/i,'').split('?')[0].trim();
                    if (href && !skip.test(href)) out.push(href);
                }
                const nodes = Array.from(document.querySelectorAll('[aria-label], button, a, div'));
                for (const el of nodes.slice(0, 350)) {
                    const txt = ((el.getAttribute && (el.getAttribute('aria-label')||el.getAttribute('href')||el.getAttribute('data-item-id')||'')) + ' ' + (el.innerText||el.textContent||'')).trim();
                    if (!txt || txt.length > 350) continue;
                    const m = txt.match(re);
                    if (m) for (const x of m) if (!skip.test(x)) out.push(x);
                }
                return Array.from(new Set(out));
            """)
            for e in (emails or []):
                e = str(e).strip()
                if e and "@" in e and "." in e.split("@")[-1]:
                    return e
        except Exception:
            pass
        return ""

    def _extract_place_details(self, url: str) -> dict:
        result = {"Website": "", "Telefon": "", "Adres": "", "E-posta": ""}
        try:
            resp = requests.get(
                url,
                headers={"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"},
                timeout=10,
            )
            html = resp.text
            patterns = {
                "Website": [r'"website"\s*:\s*"([^"]+)"', r'data-url="(https?://[^"]+)"'],
                "Telefon": [r'"phone"\s*:\s*"([^"]+)"', r'"formatted_phone_number"\s*:\s*"([^"]+)"'],
                "Adres":   [r'"address"\s*:\s*"([^"]+)"', r'"formatted_address"\s*:\s*"([^"]+)"'],
                "E-posta": [r'"email"\s*:\s*"([^"@]+@[^"]+)"', r'mailto:([A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,})'],
            }
            for field, pats in patterns.items():
                for pat in pats:
                    m = re.search(pat, html, re.IGNORECASE)
                    if m:
                        val = m.group(1).replace("\\u0026", "&").replace("\\/", "/")
                        result[field] = val.strip()
                        break
        except Exception:
            pass
        return result

    def search(self, query: str = "", location: str = "", locations: list[str] | None = None,
               queries: list[str] | None = None,
               max_results: int = 20, language: str = "tr",
               threads: int = 1) -> list[dict]:
        if self.driver is None:
            self.setup_driver()
        self.running = True
        self.results = []
        seen_urls: set[str] = set()
        seen_places: set[str] = set()

        loc_list = [x.strip() for x in (locations or []) if str(x).strip()]
        if not loc_list and str(location or "").strip():
            loc_list = [str(location).strip()]
        if not loc_list:
            loc_list = [""]

        query_list = [x.strip() for x in (queries or []) if str(x).strip()]
        if not query_list and str(query or "").strip():
            query_list = [str(query).strip()]
        if not query_list:
            query_list = [""]

        tasks = []
        for q in query_list:
            for loc in loc_list:
                tasks.append((q, loc))
        # aynı aramayı tekrar etme
        deduped = []
        seen_tasks = set()
        for q, loc in tasks:
            k = (q.lower(), loc.lower())
            if k in seen_tasks:
                continue
            seen_tasks.add(k)
            deduped.append((q, loc))
        tasks = deduped

        # Çoklu konum/terimde kontenjanı ilçelere eşit böl: ilk ilçeler tümünü tüketmesin.
        per_task = max(1, max_results // len(tasks)) if len(tasks) > 1 else max_results

        for task_idx, (q, loc) in enumerate(tasks, 1):
            if not self.running:
                break

            remaining = min(max_results - len(self.results), per_task)
            if remaining <= 0:
                break
            task_cap = len(self.results) + remaining

            search_query = f"{q} {loc}".strip()
            encoded = urllib.parse.quote(search_query)
            maps_url = f"https://www.google.com/maps/search/{encoded}/?hl={language}"

            self._log(f"[{task_idx}/{len(tasks)}] Google Maps'e bağlanılıyor: {search_query}")
            self._safe_get(maps_url)
            time.sleep(3)
            self._handle_consent()
            time.sleep(1.5)

            place_urls = self._collect_urls(remaining)
            # global dedupe
            filtered_urls = []
            for u in place_urls:
                if u in seen_urls:
                    continue
                seen_urls.add(u)
                filtered_urls.append(u)
            place_urls = filtered_urls

            total = len(place_urls)
            self._log(f"{total} yeni yer bulundu ({q or 'arama'} / {loc or 'konumsuz'}). Detaylar çekiliyor…")

            def accept_record(record: dict) -> bool:
                # kaynak bilgisi
                if "Aranan Terim" in self.ALL_FIELDS:
                    record.setdefault("Aranan Terim", q)
                if "Aranan Konum" in self.ALL_FIELDS:
                    record.setdefault("Aranan Konum", loc)

                key = (record.get("Place Kimliği") or "").strip().lower() or (record.get("Google Maps URL") or "").strip().lower()
                if not key:
                    key = "|".join([
                        (record.get("İsim") or "").strip().lower(),
                        (record.get("Adres") or "").strip().lower(),
                        (record.get("Telefon") or "").strip().lower(),
                    ])
                if key in seen_places:
                    return False
                seen_places.add(key)
                self.results.append(record)
                if self.on_result:
                    self.on_result(record, len(self.results))
                return True

            if threads <= 1 or total <= 1:
                for idx, purl in enumerate(place_urls, 1):
                    if not self.running or len(self.results) >= task_cap:
                        break
                    self._log(f"[{len(self.results) + 1}/{max_results}] İşleniyor… ({q} / {loc})")
                    record = self._extract_place(purl)
                    if record and len(self.results) < task_cap:
                        accept_record(record)
                    time.sleep(random.uniform(0.8, 1.8))
            else:
                self._search_multi(place_urls, threads, max_results=task_cap, accept_record=accept_record)

        self._log(f"Tamamlandı ✓  {len(self.results)} kayıt")
        return self.results

    def _get_worker_driver(self, slot: int):
        """Worker tarayıcılarını tüm arama boyunca yeniden kullan; her ilçede yeni Chrome açma."""
        while len(self._worker_drivers) <= slot:
            self._worker_drivers.append(None)
        d = self._worker_drivers[slot]
        if d is not None:
            try:
                _ = d.current_url  # bağlantı hâlâ canlı mı?
            except Exception:
                try:
                    d.quit()
                except Exception:
                    pass
                d = None
        if d is None:
            d = self._build_driver()
            d.get("https://www.google.com/maps")
            time.sleep(2)
            self._handle_consent(driver=d)
            self._worker_drivers[slot] = d
        return d

    def _search_multi(self, urls: list[str], max_workers: int, max_results: int | None = None, accept_record=None):
        total = len(urls)
        lock = threading.Lock()
        idx = [0]

        def worker_thread(slot: int):
            local_driver = None
            err_streak = 0
            while self.running:
                with lock:
                    if idx[0] >= total:
                        break
                    if max_results is not None and len(self.results) >= max_results:
                        break
                    url = urls[idx[0]]
                    idx[0] += 1
                try:
                    local_driver = self._get_worker_driver(slot)
                    record = self._extract_place(url, driver=local_driver)
                    err_streak = 0
                    if record:
                        with lock:
                            if max_results is not None and len(self.results) >= max_results:
                                break
                            if accept_record:
                                accept_record(record)
                            else:
                                self.results.append(record)
                                done = len(self.results)
                                if self.on_result:
                                    self.on_result(record, done)
                        done = len(self.results)
                        self._log(f"[{done}/{max_results or total}] İşleniyor… ({max_workers} thread)")
                except Exception as e:
                    err_streak += 1
                    self._log(f"  ! Hata: {str(e)[:60]}")
                    if local_driver is not None:
                        try:
                            local_driver.quit()
                        except Exception:
                            pass
                        self._worker_drivers[slot] = None
                        local_driver = None
                    if err_streak >= 3:
                        self._log("  ! Üst üste bağlantı hatası; worker durduruldu.")
                        break

        threads = []
        for slot in range(min(max_workers, total)):
            t = threading.Thread(target=worker_thread, args=(slot,), daemon=True)
            t.start()
            threads.append(t)
        for t in threads:
            t.join()
