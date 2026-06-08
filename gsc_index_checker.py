"""
GSC URL Inspection API - Otomatik Sitemap + Toplu Index Kontrol
===============================================================
Kurulum:
    pip install google-auth google-auth-oauthlib google-auth-httplib2 google-api-python-client openpyxl requests

Google Cloud Console (bir kez):
    1. console.cloud.google.com → Proje oluştur
    2. APIs & Services → Enable → "Google Search Console API"
    3. Credentials → OAuth 2.0 Client ID → Desktop App → JSON indir → credentials.json yap
"""

import json, time, os, pickle, re
from datetime import datetime
from urllib.parse import urlparse
import xml.etree.ElementTree as ET
import requests
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment
from google_auth_oauthlib.flow import InstalledAppFlow
from google.auth.transport.requests import Request

# ─── AYARLAR ────────────────────────────────────────────────────────────────
SITEMAP_URL   = "https://www.apc.com.tr/sitemap.xml"
SITE_URL      = "https://www.apc.com.tr/"   # GSC'deki mülk adresi
OUTPUT_FILE   = "indeks_durumu.xlsx"
PROGRESS_FILE = "progress.json"
DAILY_LIMIT   = 1900
DELAY         = 0.5
# ────────────────────────────────────────────────────────────────────────────

SCOPES = ["https://www.googleapis.com/auth/webmasters.readonly"]

NS = {"sm": "http://www.sitemaps.org/schemas/sitemap/0.9"}

def fetch_sitemap_urls(sitemap_url, depth=0):
    """Sitemap index ve alt sitemapları özyinelemeli olarak çeker."""
    urls = []
    try:
        r = requests.get(sitemap_url, timeout=15,
                         headers={"User-Agent": "Mozilla/5.0"})
        r.raise_for_status()
        root = ET.fromstring(r.content)
        tag = root.tag.split("}")[-1] if "}" in root.tag else root.tag

        if tag == "sitemapindex":
            locs = [el.text.strip() for el in root.findall(".//sm:loc", NS) if el.text]
            print(f"  Sitemap index: {len(locs)} alt sitemap bulundu")
            for loc in locs:
                print(f"    → {loc}")
                urls.extend(fetch_sitemap_urls(loc, depth + 1))
        elif tag == "urlset":
            locs = [el.text.strip() for el in root.findall(".//sm:loc", NS) if el.text]
            print(f"  {sitemap_url.split('/')[-1]}: {len(locs)} URL")
            urls.extend(locs)
    except Exception as e:
        print(f"  UYARI: {sitemap_url} okunamadı → {e}")
    return urls

def normalize_url(url):
    """non-www → www dönüşümü (GSC mülkü www ise)."""
    if url.startswith("https://apc.com.tr"):
        url = url.replace("https://apc.com.tr", "https://www.apc.com.tr", 1)
    elif url.startswith("http://apc.com.tr"):
        url = url.replace("http://apc.com.tr", "https://www.apc.com.tr", 1)
    return url

def authenticate():
    creds = None
    if os.path.exists("token.pickle"):
        with open("token.pickle", "rb") as f:
            creds = pickle.load(f)
    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            creds.refresh(Request())
        else:
            if not os.path.exists("credentials.json"):
                raise FileNotFoundError(
                    "credentials.json bulunamadı!\n"
                    "Google Cloud Console → Credentials → OAuth 2.0 → Desktop App → JSON indir"
                )
            flow = InstalledAppFlow.from_client_secrets_file("credentials.json", SCOPES)
            creds = flow.run_local_server(port=8085, open_browser=True)
        with open("token.pickle", "wb") as f:
            pickle.dump(creds, f)
    return creds

def check_url(session, creds, url):
    endpoint = "https://searchconsole.googleapis.com/v1/urlInspection/index:inspect"
    headers  = {"Authorization": f"Bearer {creds.token}", "Content-Type": "application/json"}
    payload  = {"inspectionUrl": url, "siteUrl": SITE_URL}

    for attempt in range(3):
        try:
            r = session.post(endpoint, headers=headers, json=payload, timeout=15)
            if r.status_code == 401:
                creds.refresh(Request())
                headers["Authorization"] = f"Bearer {creds.token}"
                continue
            if r.status_code == 429:
                print("  Rate limit — 60 sn bekleniyor...")
                time.sleep(60)
                continue
            if r.status_code == 200:
                data    = r.json().get("inspectionResult", {})
                idx     = data.get("indexStatusResult", {})
                verdict = idx.get("verdict", "VERDICT_UNSPECIFIED")
                state   = idx.get("indexingState", "")
                robots  = idx.get("robotsTxtState", "")
                canon_g = idx.get("googleCanonical", "")
                canon_u = idx.get("userCanonical", "")
                crawled = idx.get("lastCrawlTime", "")[:10] if idx.get("lastCrawlTime") else ""

                durum_map = {
                    "PASS":                "✅ İndekste",
                    "FAIL":                "❌ İndeks Dışı",
                    "NEUTRAL":             "⚠️  Belirsiz",
                    "PARTIAL":             "⚠️  Kısmi",
                    "VERDICT_UNSPECIFIED": "❓ Bilinmiyor",
                    "INDEXED":             "✅ İndekste",
                    "NOT_INDEXED":         "❌ İndeks Dışı",
                }
                detay_map = {
                    "CRAWLED_CURRENTLY_NOT_INDEXED":      "Tarandı ama indekslenmedi",
                    "NOT_CRAWLED":                         "Hiç taranmadı",
                    "DISCOVERED_CURRENTLY_NOT_INDEXED":   "Keşfedildi, indekslenmedi",
                    "PAGE_WITH_REDIRECT":                  "Yönlendirme var",
                    "EXCLUDED_FROM_CRAWL":                 "Taramadan hariç",
                    "BLOCKED_BY_ROBOTS_TXT":               "robots.txt engeli",
                    "BLOCKED_BY_X_ROBOTS_TAG":             "X-Robots-Tag engeli",
                    "NOINDEX":                             "noindex etiketi",
                    "CANONICALIZED":                       "Canonical başka URL'e işaret ediyor",
                    "DUPLICATE_WITHOUT_CANONICAL":         "Canonical olmayan duplicate",
                    "PAGE_NOT_FOUND":                      "404 – Sayfa yok",
                    "SOFT_404":                            "Soft 404",
                    "SERVER_ERROR":                        "Sunucu hatası (5xx)",
                    "INDEXED":                             "İndekste",
                }
                detay = detay_map.get(state, state) or detay_map.get(robots, robots)
                return {
                    "durum":     durum_map.get(verdict, verdict),
                    "detay":     detay,
                    "canonical": canon_g,
                    "user_can":  canon_u,
                    "tarama":    crawled,
                    "hata":      "",
                }
            # URL GSC mülkü dışında
            if r.status_code == 400:
                return {"durum": "⛔ Mülk dışı URL", "detay": r.json().get("error",{}).get("message",""),
                        "canonical":"","user_can":"","tarama":"","hata":""}
            return {"durum": f"HTTP {r.status_code}", "detay": r.text[:80],
                    "canonical":"","user_can":"","tarama":"","hata":r.text[:80]}
        except Exception as e:
            time.sleep(2)
    return {"durum":"HATA","detay":str(e),"canonical":"","user_can":"","tarama":"","hata":str(e)}

def load_progress():
    if os.path.exists(PROGRESS_FILE):
        with open(PROGRESS_FILE) as f:
            return json.load(f)
    return {"results": {}, "daily_count": 0, "day": str(datetime.now().date())}

def save_progress(prog):
    with open(PROGRESS_FILE, "w") as f:
        json.dump(prog, f, ensure_ascii=False, indent=2)

def write_excel(results):
    wb  = openpyxl.Workbook()
    ws  = wb.active
    ws.title = "İndeks Durumu"

    hdrs = ["URL","Dil","Durum","Detay / Sebep","Google Canonical","Son Tarama","Hata"]
    ws.append(hdrs)

    hfill = PatternFill("solid", fgColor="1F3864")
    hfont = Font(name="Arial", bold=True, color="FFFFFF", size=10)
    for i in range(1, len(hdrs)+1):
        c = ws.cell(1, i)
        c.fill = hfill; c.font = hfont
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 32

    fills = {
        "✅": PatternFill("solid", fgColor="D9EAD3"),
        "❌": PatternFill("solid", fgColor="FCE4E4"),
        "⚠":  PatternFill("solid", fgColor="FFF2CC"),
        "⛔": PatternFill("solid", fgColor="F4CCCC"),
        "❓": PatternFill("solid", fgColor="F3F3F3"),
    }

    lang_re = re.compile(r"/(tr|en|ar|ru|es|fr)/|sitemap-(tr|en|ar|ru|es|fr)")

    for url, r in results.items():
        m    = lang_re.search(url)
        lang = (m.group(1) or m.group(2)).upper() if m else "TR"
        row  = [url, lang, r["durum"], r["detay"], r["canonical"], r["tarama"], r["hata"]]
        ws.append(row)
        ri   = ws.max_row
        key  = r["durum"][0] if r["durum"] else "❓"
        fill = fills.get(key, fills["❓"])
        for ci in range(1, len(hdrs)+1):
            cell = ws.cell(ri, ci)
            cell.font = Font(name="Arial", size=9)
            cell.fill = fill
            if ci > 1: cell.alignment = Alignment(horizontal="center")

    ws.column_dimensions["A"].width = 62
    ws.column_dimensions["B"].width = 8
    ws.column_dimensions["C"].width = 22
    ws.column_dimensions["D"].width = 32
    ws.column_dimensions["E"].width = 44
    ws.column_dimensions["F"].width = 14
    ws.column_dimensions["G"].width = 20
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:G{ws.max_row}"

    # Özet
    from collections import Counter
    ws2 = wb.create_sheet("Özet")
    ws2.append(["Durum", "URL Sayısı", "%"])
    total = len(results)
    for durum, cnt in sorted(Counter(r["durum"] for r in results.values()).items()):
        ws2.append([durum, cnt, f"%{cnt/total*100:.1f}" if total else ""])
    ws2.column_dimensions["A"].width = 30
    ws2.column_dimensions["B"].width = 14
    ws2.column_dimensions["C"].width = 10

    wb.save(OUTPUT_FILE)
    print(f"\n✅ Kaydedildi → {OUTPUT_FILE}  ({total} URL)")

def main():
    print("=" * 55)
    print("GSC Index Checker — Sitemap otomatik tarama")
    print("=" * 55)

    # 1. Sitemap'ten URL'leri çek
    print(f"\n🔍 Sitemap çekiliyor: {SITEMAP_URL}")
    raw_urls = fetch_sitemap_urls(SITEMAP_URL)
    urls = list(dict.fromkeys(normalize_url(u) for u in raw_urls if u.startswith("http")))
    print(f"\nToplam benzersiz URL: {len(urls)}")

    if not urls:
        print("URL bulunamadı — sitemap adresini kontrol edin.")
        return

    # 2. GSC auth
    print("\n🔐 Google kimlik doğrulama...")
    creds   = authenticate()
    session = requests.Session()
    prog    = load_progress()

    today = str(datetime.now().date())
    if prog["day"] != today:
        prog["daily_count"] = 0
        prog["day"] = today

    done    = set(prog["results"].keys())
    pending = [u for u in urls if u not in done]
    print(f"Kalan: {len(pending)} | Bugünkü kota: {prog['daily_count']}/{DAILY_LIMIT}\n")

    # 3. Kontrol et
    for i, url in enumerate(pending, 1):
        if prog["daily_count"] >= DAILY_LIMIT:
            print(f"\n⏸  Günlük limit doldu. Yarın scripti tekrar çalıştırın — kaldığı yerden devam eder.")
            break

        result = check_url(session, creds, url)
        prog["results"][url] = result
        prog["daily_count"] += 1

        icon = result["durum"][:2]
        print(f"[{i:5}/{len(pending)}] {icon}  {url[:70]}")

        if i % 5 == 0:
            save_progress(prog)

        time.sleep(DELAY)

    save_progress(prog)
    write_excel(prog["results"])
    done_total = len(prog["results"])
    print(f"\nTamamlanan: {done_total}/{len(urls)}")

if __name__ == "__main__":
    main()