import streamlit as st
import json, os, time, subprocess, sys
import pandas as pd

DIR           = os.path.dirname(os.path.abspath(__file__))
PROGRESS_FILE = os.path.join(DIR, "progress.json")
SCRIPT        = os.path.join(DIR, "gsc_index_checker.py")
TOKEN_FILE    = os.path.join(DIR, "token.pickle")

st.set_page_config(page_title="GSC Index Checker", layout="wide", page_icon="🔍")
st.markdown("<style>#MainMenu,footer,header{visibility:hidden}</style>", unsafe_allow_html=True)
st.title("🔍 GSC Index Checker")

# ── Process yönetimi ─────────────────────────────────────────────────────────
if "proc" not in st.session_state:
    st.session_state.proc = None

def running():
    p = st.session_state.proc
    return p is not None and p.poll() is None

# ── Butonlar ─────────────────────────────────────────────────────────────────
b1, b2, b3 = st.columns(3)
with b1:
    if st.button("▶ Taramayı Başlat", type="primary", disabled=running(), use_container_width=True):
        env = os.environ.copy()
        env["PYTHONUNBUFFERED"] = "1"
        st.session_state.proc = subprocess.Popen(
            [sys.executable, "-X", "utf8", "-u", SCRIPT],
            cwd=DIR, env=env
        )
        st.toast("Tarama başladı!", icon="✅")

with b2:
    if st.button("⏹ Durdur", disabled=not running(), use_container_width=True):
        st.session_state.proc.terminate()
        st.toast("Tarama durduruldu.", icon="⏹")

with b3:
    if st.button("🗑 Sıfırla", disabled=running(), use_container_width=True):
        for f in [PROGRESS_FILE, TOKEN_FILE, os.path.join(DIR, "indeks_durumu.xlsx")]:
            if os.path.exists(f): os.remove(f)
        st.session_state.proc = None
        st.rerun()

# ── Durum ────────────────────────────────────────────────────────────────────
if running():
    if not os.path.exists(TOKEN_FILE):
        st.warning("⏳ Tarayıcıda Google hesabınıza giriş yapın, ardından tarama otomatik başlar.")
    else:
        st.info("⏳ Tarama devam ediyor — sonuçlar birkaç saniyede bir güncellenir.")

st.divider()

# ── Sonuçlar ─────────────────────────────────────────────────────────────────
if not os.path.exists(PROGRESS_FILE):
    st.info("Henüz veri yok. '▶ Taramayı Başlat' butonuna tıklayın.")
else:
    try:
        with open(PROGRESS_FILE, encoding="utf-8") as f:
            prog = json.load(f)
    except Exception:
        time.sleep(1); st.rerun()

    results     = prog.get("results", {})
    daily_count = prog.get("daily_count", 0)
    total       = len(results)

    if total == 0:
        st.info("⏳ İlk sonuçlar birkaç saniye içinde görünecek...")
    else:
        rows = [
            {
                "URL":        url,
                "Durum":      r["durum"],
                "Detay":      r["detay"],
                "Son Tarama": r["tarama"],
            }
            for url, r in results.items()
        ]
        df = pd.DataFrame(rows)

        indexed     = df[df["Durum"].str.contains("✅", na=False)]
        not_indexed = df[df["Durum"].str.contains("❌", na=False)]
        other       = df[~df["Durum"].str.contains("✅|❌", na=False)]

        # Özet
        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Toplam Taranan",  total)
        m2.metric("✅ İndekste",      len(indexed))
        m3.metric("❌ İndeks Dışı",   len(not_indexed))
        m4.metric("Günlük Kota",      f"{daily_count} / 1900")

        # Filtre
        secim = st.radio(
            "Göster:",
            ["Tümü", "✅ Sadece İndekste", "❌ Sadece İndeks Dışı", "⚠️ Diğer / Hatalı"],
            horizontal=True,
        )

        if secim == "✅ Sadece İndekste":
            goster = indexed
        elif secim == "❌ Sadece İndeks Dışı":
            goster = not_indexed
        elif secim == "⚠️ Diğer / Hatalı":
            goster = other
        else:
            goster = df

        def renk(val):
            s = str(val)
            if "✅" in s: return "background-color:#d9ead3;color:#1a5c1a"
            if "❌" in s: return "background-color:#fce4e4;color:#7a0000"
            if "⚠"  in s: return "background-color:#fff2cc;color:#7a5c00"
            if "⛔" in s: return "background-color:#f4cccc;color:#7a0000"
            return "background-color:#f3f3f3;color:#555"

        st.dataframe(
            goster.style.map(renk, subset=["Durum"]),
            use_container_width=True,
            height=520,
            hide_index=True,
        )
        st.caption(f"{len(goster)} URL gösteriliyor")

        # CSV indir
        csv_bytes = goster.to_csv(index=False).encode("utf-8-sig")
        st.download_button(
            "📥 CSV Olarak İndir",
            data=csv_bytes,
            file_name="indeks_durumu.csv",
            mime="text/csv",
            use_container_width=True,
        )

# ── Otomatik yenile ───────────────────────────────────────────────────────────
st.divider()
ca, cb = st.columns([4, 1])
with ca:
    auto = st.toggle("Otomatik yenile (4 saniyede bir)", value=True)
with cb:
    if st.button("🔄 Yenile", use_container_width=True):
        st.rerun()

if auto:
    time.sleep(4)
    st.rerun()
