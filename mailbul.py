#!/usr/bin/env python3
"""
firmalar.xlsx içindeki WEB adreslerine girer, e-posta arar,
aynı satır sırasıyla Excel çıktı üretir.

Kullanım:
    python3 -m venv venv
    source venv/bin/activate
    pip install -r requirements.txt
    python mailbul.py
    python mailbul.py --limit 10          # deneme
    python mailbul.py -i firmalar.xlsx -o firmalar_mail.xlsx
    python mailbul.py --workers 8

Kesilirse aynı komutu tekrar çalıştırın; işlenmiş satırlar atlanır,
sıra yine girdiyle aynı kalır.
"""

from __future__ import annotations

import argparse
import json
import random
import re
import threading
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from urllib.parse import unquote, urljoin, urlparse

import pandas as pd
import requests
import urllib3
from bs4 import BeautifulSoup
from tqdm import tqdm

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

# ---------------------------------------------------------------------------
# Sabitler
# ---------------------------------------------------------------------------

EMAIL_REGEX = re.compile(
    r"(?<![A-Za-z0-9._%+-])"
    r"[A-Za-z0-9._%+-]{1,64}"
    r"@"
    r"[A-Za-z0-9.-]{1,253}"
    r"\."
    r"[A-Za-z]{2,24}"
    r"(?![A-Za-z0-9._%+-])"
)

OBFUSCATED_PATTERNS = [
    (
        re.compile(
            r"[\w._%+-]{1,64}\s*\[\s*at\s*\]\s*[\w.-]{1,253}\s*\[\s*dot\s*\]\s*[\w]{2,24}",
            re.IGNORECASE,
        ),
        lambda m: (
            m.group(0)
            .replace("[ at ]", "@")
            .replace("[at]", "@")
            .replace(" [at] ", "@")
            .replace("[at] ", "@")
            .replace(" [at]", "@")
            .replace("[ dot ]", ".")
            .replace("[dot]", ".")
            .replace(" [dot] ", ".")
            .replace("[dot] ", ".")
            .replace(" [dot]", ".")
            .replace(" ", "")
        ),
    ),
    (
        re.compile(
            r"[\w._%+-]{1,64}\s*\(\s*at\s*\)\s*[\w.-]{1,253}\s*\(\s*dot\s*\)\s*[\w]{2,24}",
            re.IGNORECASE,
        ),
        lambda m: (
            m.group(0)
            .replace("( at )", "@")
            .replace("(at)", "@")
            .replace(" (at) ", "@")
            .replace("(at) ", "@")
            .replace(" (at)", "@")
            .replace("( dot )", ".")
            .replace("(dot)", ".")
            .replace(" (dot) ", ".")
            .replace("(dot) ", ".")
            .replace(" (dot)", ".")
            .replace(" ", "")
        ),
    ),
    (
        re.compile(
            r"[\w._%+-]{1,64}\s+at\s+[\w.-]{1,253}\s+dot\s+[\w]{2,24}",
            re.IGNORECASE,
        ),
        lambda m: m.group(0).replace(" at ", "@").replace(" dot ", ".").replace(" ", ""),
    ),
]

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/120.0.0.0 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "tr-TR,tr;q=0.9,en-US;q=0.8,en;q=0.7",
}

ONCELIK = [
    "info@",
    "iletisim@",
    "contact@",
    "mail@",
    "kurumsal@",
    "sales@",
    "destek@",
    "satis@",
    "musteri@",
    "service@",
    "office@",
    "hello@",
    "general@",
]

RED = [
    "noreply",
    "no-reply",
    "no_reply",
    "donotreply",
    "do-not-reply",
    "webmaster",
    "career",
    "kariyer",
    "ik@",
    "hr@",
    "humanresources",
    "muhasebe",
    "accounting",
    "teklif",
    "example",
    "ornek@",
    "örnek@",
    "test",
    "demo@",
    "sample@",
    "admin@",
    "wordpress",
    "example.com",
    "@firma.com",
    "@sirket.com",
    "@email.com",
    "@domain.com",
    "@ornek.com",
    "name@domain",
    "user@domain",
    "email@domain",
    "yourmail",
    "youremail",
    "yourname",
    "isim@",
    "adiniz",
    "soyadiniz",
    "adsoyad",
    "sentry",
    "wix",
    "squarespace",
    "godaddy",
    "hostgator",
    "bluehost",
    "newsletter",
    "abuse@",
    "postmaster",
    "security@",
    "ssl@",
    "cert@",
    "domain@",
    "hosting",
    "billing@",
    "payment@",
    "invoice@",
    "spam@",
    "marketing@",
    "analytics@",
    "pixel@",
    "tracking@",
    "notification@",
    "alert@",
    "monitor@",
    "github",
    "sentry.io",
    "cloudflare",
    "wixpress",
    "schema.org",
    "w3.org",
    "googleapis",
    "gstatic",
    "facebook.com",
    "google.com",
    "apple.com",
]

ASSET_EMAIL_EXT = (
    ".png",
    ".jpg",
    ".jpeg",
    ".gif",
    ".webp",
    ".svg",
    ".ico",
    ".css",
    ".js",
    ".mjs",
    ".map",
    ".woff",
    ".woff2",
    ".ttf",
    ".eot",
    ".mp4",
    ".webm",
    ".mp3",
    ".pdf",
    ".zip",
    ".rar",
)

PLACEHOLDER_LOCAL = {
    "name",
    "ornek",
    "örnek",
    "example",
    "sample",
    "demo",
    "test",
    "user",
    "username",
    "yourname",
    "youremail",
    "isim",
    "adsoyad",
    "adiniz",
    "soyadiniz",
    "email",
    "mail",
}

ILETISIM_KEYWORDS = [
    "iletisim",
    "iletişim",
    "contact",
    "contact-us",
    "contact_us",
    "kurumsal",
    "about",
    "hakkimizda",
    "hakkımızda",
    "bize-ulasin",
    "bize-ulas",
    "bize_yazin",
    "bize-yazin",
    "reach-us",
    "get-in-touch",
    "destek",
    "musteri-hizmetleri",
    "customer-service",
    "satis",
    "sales",
    "bayi",
]

_DNS_ISARETLERI = (
    "nodename nor servname",
    "name or service not known",
    "getaddrinfo failed",
    "nameresolutionerror",
    "temporary failure in name resolution",
    "no address associated with hostname",
)

CFEMAIL_RE = re.compile(r"data-cfemail=[\"']([0-9a-fA-F]+)[\"']")

_thread_local = threading.local()
_site_email_cache: dict[str, tuple[str, list[str]]] = {}
_site_cache_lock = threading.Lock()
_write_lock = threading.Lock()

TIMEOUT = 12
RETRIES = 1
MAX_ILETISIM = 4
MAX_SITEMAP = 4
MIN_BEKLEME = 0.3
MAX_BEKLEME = 0.8
KAYIT_ADIMI = 15


# ---------------------------------------------------------------------------
# Yardımcılar
# ---------------------------------------------------------------------------

def _hucre(val) -> str:
    if val is None:
        return ""
    s = str(val).strip()
    if s.lower() in ("nan", "none", "nat", "-"):
        return ""
    return s


def _katla(s: str) -> str:
    s = str(s).strip().lower()
    for src, dst in (("ı", "i"), ("İ", "i"), ("ş", "s"), ("ğ", "g"), ("ü", "u"), ("ö", "o"), ("ç", "c")):
        s = s.replace(src, dst)
    return s.replace(" ", "").replace("_", "").replace("-", "")


def sutun_bul(df: pd.DataFrame, adaylar: list[str]) -> str | None:
    norm = {_katla(c): c for c in df.columns}
    for aday in adaylar:
        key = _katla(aday)
        if key in norm:
            return norm[key]
    return None


def site_domain(site: str) -> str:
    if not site.startswith(("http://", "https://")):
        site = "https://" + site
    net = urlparse(site).netloc.lower()
    if net.startswith("www."):
        net = net[4:]
    return net


def ayni_domain(mail: str, sdomain: str) -> bool:
    if "@" not in mail or not sdomain:
        return False
    mdom = mail.split("@", 1)[1].lower()
    return mdom == sdomain or mdom.endswith("." + sdomain) or sdomain.endswith("." + mdom)


def temizle(mailler) -> list[str]:
    sonuc = []
    for mail in mailler:
        mail = unquote(mail).lower().strip().rstrip(".,;:>)]}")
        if mail.startswith("mailto:"):
            mail = mail[7:]
        if not EMAIL_REGEX.match(mail):
            continue
        if any(mail.endswith(ext) for ext in ASSET_EMAIL_EXT):
            continue
        if any(x in mail for x in RED):
            continue
        local = mail.split("@", 1)[0]
        if local in PLACEHOLDER_LOCAL:
            continue
        if len(mail) < 6 or len(mail) > 100:
            continue
        if mail not in sonuc:
            sonuc.append(mail)
    return sonuc


def obfuscation_coz(text: str) -> set[str]:
    mailler = set()
    for pattern, replacer in OBFUSCATED_PATTERNS:
        for m in pattern.finditer(text):
            try:
                cozulmus = replacer(m).lower().strip()
                if EMAIL_REGEX.match(cozulmus):
                    mailler.add(cozulmus)
            except Exception:
                pass
    return mailler


def decode_cfemail(hexstr: str) -> str:
    r = int(hexstr[:2], 16)
    chars = [chr(int(hexstr[i : i + 2], 16) ^ r) for i in range(2, len(hexstr), 2)]
    return "".join(chars)


def en_iyi_mail_sec(mailler, sdomain: str = "") -> str:
    mailler = temizle(mailler)
    if sdomain:
        ayni = [m for m in mailler if ayni_domain(m, sdomain)]
        if ayni:
            mailler = ayni
    if not mailler:
        return ""
    for tercih in ONCELIK:
        for mail in mailler:
            if mail.startswith(tercih):
                return mail
    return mailler[0]


def url_denemeleri(site: str) -> list[str]:
    site = site.strip()
    if site.startswith(("http://", "https://")):
        return [site]
    site = site.lstrip("/")
    return [
        f"https://www.{site}",
        f"https://{site}",
        f"http://www.{site}",
        f"http://{site}",
    ]


def get_session() -> requests.Session:
    s = getattr(_thread_local, "session", None)
    if s is None:
        s = requests.Session()
        s.headers.update(HEADERS)
        _thread_local.session = s
    return s


def _dns_hatasi(exc: Exception) -> bool:
    return any(x in str(exc).lower() for x in _DNS_ISARETLERI)


def safe_get(url: str, timeout: int | None = None) -> requests.Response | None:
    timeout = TIMEOUT if timeout is None else timeout
    for attempt in range(RETRIES + 1):
        try:
            return get_session().get(
                url,
                timeout=timeout,
                allow_redirects=True,
                verify=False,
            )
        except Exception as e:
            if _dns_hatasi(e):
                return None
            if attempt < RETRIES:
                time.sleep(random.uniform(0.4, 1.2))
            else:
                return None
    return None


# ---------------------------------------------------------------------------
# Sayfa tarama
# ---------------------------------------------------------------------------

def sayfa_tara(url: str, mailler: set[str], ziyaret_edilen: set[str]) -> tuple[list[str], bool]:
    if url in ziyaret_edilen:
        return [], False
    ziyaret_edilen.add(url)

    response = safe_get(url)
    if not response or response.status_code != 200:
        return [], False

    html = response.text
    html_tara = html if len(html) <= 1_500_000 else html[:1_500_000]
    mailler.update(EMAIL_REGEX.findall(html_tara))
    mailler.update(decode_cfemail(m) for m in CFEMAIL_RE.findall(html_tara))

    try:
        soup = BeautifulSoup(html, "lxml")
    except Exception:
        soup = BeautifulSoup(html, "html.parser")

    try:
        mailler.update(obfuscation_coz(soup.get_text(" ", strip=True)[:500_000]))
    except Exception:
        mailler.update(obfuscation_coz(html_tara[:500_000]))

    iletisim_linkleri: list[str] = []
    for a in soup.find_all("a", href=True):
        href = a["href"]
        if href.lower().startswith("mailto:"):
            mail = href.split(":", 1)[1].split("?")[0].strip()
            if mail:
                mailler.add(unquote(mail))
        href_l = href.lower()
        if any(k in href_l for k in ILETISIM_KEYWORDS):
            full = urljoin(url, href)
            if full not in ziyaret_edilen:
                iletisim_linkleri.append(full)

    for script in soup.find_all("script", type="application/ld+json"):
        try:
            data = json.loads(script.string or "")
            mailler.update(EMAIL_REGEX.findall(json.dumps(data)))
        except Exception:
            pass

    for meta in soup.find_all("meta"):
        content = meta.get("content") or ""
        if content:
            mailler.update(EMAIL_REGEX.findall(content))

    return iletisim_linkleri, True


def sitemap_tara(base_url: str) -> list[str]:
    response = safe_get(base_url.rstrip("/") + "/sitemap.xml", timeout=8)
    if not response or response.status_code != 200:
        return []
    soup = BeautifulSoup(response.text, "xml")
    urls = [loc.text for loc in soup.find_all("loc") if loc.text]
    return [u for u in urls if any(k in u.lower() for k in ILETISIM_KEYWORDS)][:MAX_SITEMAP]


def mail_bul(site: str) -> list[str]:
    mailler: set[str] = set()
    ziyaret_edilen: set[str] = set()
    calisan_base = None

    for url in url_denemeleri(site):
        iletisim_linkleri, ok = sayfa_tara(url, mailler, ziyaret_edilen)
        if not ok:
            continue
        parsed = urlparse(url)
        calisan_base = f"{parsed.scheme}://{parsed.netloc}"
        for link in iletisim_linkleri[:MAX_ILETISIM]:
            sayfa_tara(link, mailler, ziyaret_edilen)
            time.sleep(random.uniform(MIN_BEKLEME, MAX_BEKLEME))
        break

    if calisan_base:
        try:
            for sm_url in sitemap_tara(calisan_base):
                if sm_url in ziyaret_edilen:
                    continue
                sayfa_tara(sm_url, mailler, ziyaret_edilen)
                time.sleep(random.uniform(MIN_BEKLEME, MAX_BEKLEME))
        except Exception:
            pass

    return list(mailler)


def firma_isle(idx: int, sicil: str, unvan: str, site: str) -> tuple[int, dict]:
    if not site:
        return idx, {
            "SİCİL": sicil,
            "UNVAN": unvan,
            "WEB": "",
            "EMAIL": "",
            "EMAIL_TUMU": "",
            "DURUM": "web yok",
        }

    try:
        with _site_cache_lock:
            cached = _site_email_cache.get(site)
        if cached is not None:
            secilen, tumu = cached
        else:
            bulunan = mail_bul(site)
            secilen = en_iyi_mail_sec(bulunan, site_domain(site))
            tumu = temizle(bulunan)
            if site_domain(site):
                ayni = [m for m in tumu if ayni_domain(m, site_domain(site))]
                if ayni:
                    tumu = ayni
            with _site_cache_lock:
                _site_email_cache[site] = (secilen, tumu)
    except Exception:
        secilen, tumu = "", []

    return idx, {
        "SİCİL": sicil,
        "UNVAN": unvan,
        "WEB": site,
        "EMAIL": secilen,
        "EMAIL_TUMU": "; ".join(tumu),
        "DURUM": "bulundu" if secilen else "bulunamadı",
    }


# ---------------------------------------------------------------------------
# Excel yazma — satır sırası girdiyle birebir aynı
# ---------------------------------------------------------------------------

def cikti_yaz(cikti_df: pd.DataFrame, path: str) -> None:
    with _write_lock:
        cikti_df.to_excel(path, index=False)


# ---------------------------------------------------------------------------
# Ana akış
# ---------------------------------------------------------------------------

def main() -> None:
    parser = argparse.ArgumentParser(description="Firma sitelerinden e-posta bulur, satır sırasını korur.")
    parser.add_argument("-i", "--input", default="firmalar.xlsx", help="Girdi Excel")
    parser.add_argument("-o", "--output", default="firmalar_mail.xlsx", help="Çıktı Excel")
    parser.add_argument("--workers", type=int, default=8, help="Paralel işçi sayısı")
    parser.add_argument("--limit", type=int, default=0, help="Sadece ilk N satır (deneme)")
    args = parser.parse_args()

    df = pd.read_excel(args.input, dtype=str)
    col_sicil = sutun_bul(df, ["sicil", "sİcİl", "sicil no", "sicilno"])
    col_unvan = sutun_bul(df, ["unvan", "ünvan", "firma", "firma adi", "firma adı", "unvan"])
    col_web = sutun_bul(df, ["web", "website", "site", "url", "www"])

    if not col_unvan or not col_web:
        raise SystemExit(
            f"Gerekli sütun bulunamadı. Mevcut sütunlar: {list(df.columns)}\n"
            "UNVAN ve WEB (veya eşdeğerleri) olmalı."
        )

    if args.limit and args.limit > 0:
        df = df.iloc[: args.limit].copy()

    n = len(df)
    cikti = pd.DataFrame(
        {
            "SİCİL": [_hucre(df.iloc[i][col_sicil]) if col_sicil else "" for i in range(n)],
            "UNVAN": [_hucre(df.iloc[i][col_unvan]) for i in range(n)],
            "WEB": [_hucre(df.iloc[i][col_web]) for i in range(n)],
            "EMAIL": [""] * n,
            "EMAIL_TUMU": [""] * n,
            "DURUM": [""] * n,
        }
    )

    # Önceki çıktı varsa satır hizasını bozmadan yükle (resume)
    islenmis: set[int] = set()
    try:
        eski = pd.read_excel(args.output, dtype=str)
        if len(eski) == n and "DURUM" in eski.columns:
            for i in range(n):
                durum = _hucre(eski.iloc[i].get("DURUM"))
                if durum:
                    for col in ("EMAIL", "EMAIL_TUMU", "DURUM"):
                        if col in eski.columns:
                            cikti.at[i, col] = _hucre(eski.iloc[i][col])
                    islenmis.add(i)
            if islenmis:
                print(f"{len(islenmis)} satır zaten işlenmiş, kaldığı yerden devam.")
    except FileNotFoundError:
        pass
    except Exception as e:
        print(f"Önceki çıktı okunamadı ({e}), sıfırdan başlanıyor.")

    gorevler = []
    for i in range(n):
        if i in islenmis:
            continue
        gorevler.append(
            (
                i,
                cikti.at[i, "SİCİL"],
                cikti.at[i, "UNVAN"],
                cikti.at[i, "WEB"],
            )
        )

    print(f"Girdi: {args.input}  ({n} satır, sıra korunacak)")
    print(f"Çıktı: {args.output}")
    print(f"Taranacak: {len(gorevler)}  |  işçiler: {args.workers}")

    if not gorevler:
        cikti_yaz(cikti, args.output)
        print("İşlenecek satır kalmadı.")
        return

    biten = 0
    workers = max(1, args.workers)
    try:
        with ThreadPoolExecutor(max_workers=workers) as ex:
            futures = {
                ex.submit(firma_isle, i, sicil, unvan, site): i
                for i, sicil, unvan, site in gorevler
            }
            for fut in tqdm(as_completed(futures), total=len(futures), desc="Siteler taranıyor", unit="firma"):
                idx, kayit = fut.result()
                cikti.at[idx, "EMAIL"] = kayit["EMAIL"]
                cikti.at[idx, "EMAIL_TUMU"] = kayit["EMAIL_TUMU"]
                cikti.at[idx, "DURUM"] = kayit["DURUM"]
                biten += 1
                if biten % KAYIT_ADIMI == 0:
                    cikti_yaz(cikti, args.output)
    except KeyboardInterrupt:
        print("\nDurduruldu. İşlenen satırlar kaydediliyor...")
    finally:
        cikti_yaz(cikti, args.output)

    bulunan = (cikti["EMAIL"].astype(str).str.strip() != "").sum()
    web_yok = (cikti["DURUM"] == "web yok").sum()
    bulunamadi = (cikti["DURUM"] == "bulunamadı").sum()
    print("\nBitti.")
    print(f"Toplam satır: {n}  (girdi ile aynı sıra)")
    print(f"Email bulunan: {bulunan}")
    print(f"Email bulunamayan: {bulunamadi}")
    print(f"Web yok: {web_yok}")
    print(f"Dosya: {args.output}")


if __name__ == "__main__":
    main()
