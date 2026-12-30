import streamlit as st
from playwright.sync_api import sync_playwright
from openpyxl import load_workbook
import os, time, tempfile, math, re, sys, subprocess

st.set_page_config(page_title="Mahsup — GİB Tersine Hesap", page_icon="🧮")

# ─── CHROMİUM YOLU OTO-TESPİT ────────────────────────────────────────────────
def chromium_yolu_bul():
    homes = []
    if sys.platform == "win32":
        homes = [
            os.path.expanduser(r"~\AppData\Local\ms-playwright"),
            os.path.join(os.environ.get("LOCALAPPDATA", ""), "ms-playwright"),
        ]
    elif sys.platform == "darwin":
        homes = [os.path.expanduser("~/Library/Caches/ms-playwright")]
    else:
        homes = [os.path.expanduser("~/.cache/ms-playwright")]

    for home in homes:
        if not os.path.isdir(home):
            continue
        for root, _, files in os.walk(home):
            for f in files:
                if f in ("chrome", "chrome.exe", "chromium", "chromium.exe"):
                    return os.path.join(root, f)

    for candidate in ("chromium-browser", "chromium", "google-chrome", "chrome"):
        cmd = ["where", candidate] if sys.platform == "win32" else ["which", candidate]
        path = subprocess.run(cmd, capture_output=True, text=True).stdout.strip()
        if path and os.path.isfile(path):
            return path

    for fixed in (
        "/usr/bin/chromium",
        "/usr/bin/chromium-browser",
        "/usr/bin/google-chrome",
        "/snap/bin/chromium",
    ):
        if os.path.isfile(fixed):
            return fixed
    return None

CHROMIUM_PATH = chromium_yolu_bul()

# ─── YARDIMCI FONKSİYONLAR ───────────────────────────────────────────────────
TARIH_PATTERN = re.compile(r"^(\d{1,2})[./](\d{1,2})[./](\d{4})$")

def tarih_normalize(s: str) -> str:
    m = TARIH_PATTERN.match(s.strip())
    if m:
        return f"{m.group(1).zfill(2)}.{m.group(2).zfill(2)}.{m.group(3)}"
    return s.strip()

def tutar_dogrula_tek(deger_str: str):
    """Kural: Nokta içermemeli, ondalık varsa virgül ile ayrılmalı, virgülden sonra en fazla 2 hane olmalı."""
    deger = deger_str.strip()
    if not deger:
        return False, "Hedef tutar boş bırakılamaz."
    if "." in deger:
        return False, "Nokta (.) içeriyor — ondalık ayracı virgül (,) olmalıdır."
    if "," in deger:
        parcalar = deger.split(",")
        if len(parcalar) > 2:
            return False, "Birden fazla virgül içeriyor."
        if len(parcalar[1]) > 2:
            return False, f"Ondalık kısmı {len(parcalar[1])} hane — en fazla 2 hane olabilir."
    temiz = deger.replace(",", "")
    if not temiz.isdigit():
        return False, "Geçersiz karakter (yalnızca rakam ve virgül kabul edilir)."
    if float(deger.replace(",", ".")) <= 0:
        return False, "Tutar sıfırdan büyük olmalıdır."
    return True, None

def tarih_dogrula_tek(t_str: str):
    if not TARIH_PATTERN.match(t_str.strip()):
        return False, "Tarih GG.AA.YYYY formatında olmalıdır."
    return True, None

def gib_tek_sorgu(page, tmp_dir: str, miktar_float: float, vade: str, odeme: str) -> float:
    reset_btn = page.query_selector("#reset")
    if reset_btn and reset_btn.is_visible():
        reset_btn.click()
        page.wait_for_selector("#odenecekMiktar1", timeout=10000)

    dropdown_id = "gecikmeTipi1"
    mevcut = page.query_selector(f"input[name='{dropdown_id}']")
    mevcut_deger = (mevcut.get_attribute("value") or "") if mevcut else ""
    if "Gecikme Zammı" not in mevcut_deger and "gecikmezammi" not in mevcut_deger.lower():
        dropdown_div = page.wait_for_selector(f"#{dropdown_id}", timeout=5000)
        dropdown_div.scroll_into_view_if_needed()
        dropdown_div.click()
        time.sleep(0.3)
        page.wait_for_selector("ul[role='listbox']", timeout=5000)
        gecikme_li = (
            page.query_selector("li[data-value='Gecikme Zammı']")
            or page.query_selector("li:has-text('Gecikme Zammı')")
        )
        if gecikme_li:
            gecikme_li.click()
        else:
            page.keyboard.press("Escape")

    inp_miktar = page.wait_for_selector("#odenecekMiktar1", timeout=10000)
    inp_miktar.click()
    inp_miktar.fill(f"{miktar_float:.2f}".replace(".", ","))

    inp_vade = page.wait_for_selector("#vadeTarihi1", timeout=10000)
    inp_vade.click()
    inp_vade.fill(tarih_normalize(vade))
    page.keyboard.press("Escape")

    inp_odeme = page.wait_for_selector("#odemeTarihi1", timeout=10000)
    inp_odeme.click()
    inp_odeme.fill(tarih_normalize(odeme))
    page.keyboard.press("Escape")

    page.wait_for_selector("#submit:enabled", timeout=10000)
    page.click("#submit")
    page.wait_for_selector("#exportPdfButton:enabled", timeout=30000)

    excel_yolu = os.path.join(tmp_dir, f"mahsup_{int(time.time() * 1000)}.xlsx")
    with page.expect_download() as dl_info:
        page.get_by_text("Excel'e Aktar").click()
    dl_info.value.save_as(excel_yolu)

    wb = load_workbook(excel_yolu, data_only=True)
    val = wb.active["G3"].value
    try:
        os.remove(excel_yolu)
    except Exception:
        pass
    return 0.0 if val is None else float(str(val).replace(",", "."))

# ─── SESSION STATE ────────────────────────────────────────────────────────────
for key, default in [
    ("dogrulandi", False),
    ("veri_cache", None),
    ("sonuc_cache", None),
]:
    if key not in st.session_state:
        st.session_state[key] = default

# ─── BAŞLIK VE AÇIKLAMA ──────────────────────────────────────────────────────
st.title("🧮 Mahsup — GİB Tersine Anapara Bulucu")
st.markdown(
    "Hedef **(Anapara + Gecikme Zammı)** tutarına göre GİB sorgusuyla en yakın anaparayı bulur.\n\n"
    "*(\\*) Tutar verisi şu kurala uymazsa hata verecektir: "
    "Nokta içermemeli, ondalık varsa virgül ile ayrılmalı, virgülden sonra en fazla iki hane olmalı.*"
)

# ─── VERİ GİRİŞİ ─────────────────────────────────────────────────────────────
col1, col2, col3 = st.columns(3)
with col1:
    hedef_str = st.text_input("Hedef Toplam (TL) (*)", value="100,00")
with col2:
    vade_str = st.text_input("Vade Tarihi (GG.AA.YYYY)", value="01.01.2025")
with col3:
    odeme_str = st.text_input("Ödeme / Mahsup Tarihi (GG.AA.YYYY)", value="05.01.2025")

max_eksik = st.number_input("Maksimum Kabul Edilen Eksiklik (TL)", min_value=0.0, value=3.0, step=0.5)

enter_tiklandi = st.button("↵ Enter (Veriyi Kontrol Ederek Hata Denetiminden Geçirir.)")

# ─── HATA DENETİMİ ───────────────────────────────────────────────────────────
if enter_tiklandi:
    st.session_state.dogrulandi = False
    st.session_state.veri_cache = None
    st.session_state.sonuc_cache = None

    hatalar = []
    ok_tutar, err_tutar = tutar_dogrula_tek(hedef_str)
    if not ok_tutar:
        hatalar.append({"Alan": "Hedef Toplam (*)", "Girilen Değer": hedef_str, "Hata": err_tutar})

    ok_vade, err_vade = tarih_dogrula_tek(vade_str)
    if not ok_vade:
        hatalar.append({"Alan": "Vade Tarihi", "Girilen Değer": vade_str, "Hata": err_vade})

    ok_odeme, err_odeme = tarih_dogrula_tek(odeme_str)
    if not ok_odeme:
        hatalar.append({"Alan": "Ödeme / Mahsup Tarihi", "Girilen Değer": odeme_str, "Hata": err_odeme})

    if hatalar:
        st.error(f"❌ {len(hatalar)} hata bulundu. Lütfen düzeltip tekrar kontrol edin.")
        st.table(hatalar)
        st.stop()

    st.session_state.dogrulandi = True
    st.session_state.veri_cache = {
        "hedef_toplam": float(hedef_str.strip().replace(",", ".")),
        "hedef_str": hedef_str.strip(),
        "vade": tarih_normalize(vade_str),
        "odeme": tarih_normalize(odeme_str),
        "max_eksik": float(max_eksik),
    }
    st.success("✅ Veriler geçerli. İşlemi başlatmak için aşağıdan **Başlat** butonuna tıklayın.")

# ─── BAŞLAT ───────────────────────────────────────────────────────────────────
if st.session_state.dogrulandi and st.session_state.veri_cache:
    if st.button("🚀 Başlat", type="primary"):
        veri = st.session_state.veri_cache
        hedef_toplam = veri["hedef_toplam"]
        vade = veri["vade"]
        odeme = veri["odeme"]
        max_eksik_val = veri["max_eksik"]

        durum = st.empty()
        tmp_dir = tempfile.mkdtemp()

        try:
            with sync_playwright() as p:
                launch_kwargs = dict(
                    headless=True,
                    args=[
                        "--no-sandbox",
                        "--disable-dev-shm-usage",
                        "--disable-blink-features=AutomationControlled",
                    ],
                )
                if CHROMIUM_PATH:
                    launch_kwargs["executable_path"] = CHROMIUM_PATH

                browser = p.chromium.launch(**launch_kwargs)
                context = browser.new_context(accept_downloads=True)
                page = context.new_page()
                gib_url = "https://dijital.gib.gov.tr/hesaplamalar/GecikmeZamVeFaizHesaplama"
                page.goto(gib_url)
                page.wait_for_load_state("networkidle")

                durum.info("🔄 1. Sorgu: 1.000,00 TL referans oran alınıyor...")
                ref_miktar = 1000.0
                ref_zam = gib_tek_sorgu(page, tmp_dir, ref_miktar, vade, odeme)
                ref_toplam = ref_miktar + ref_zam

                if ref_toplam <= 0:
                    browser.close()
                    st.error("❌ GİB'den geçerli sonuç alınamadı.")
                    st.stop()

                tahmin = math.floor(((hedef_toplam * ref_miktar) / ref_toplam) * 100) / 100
                alt_sinir = hedef_toplam - max_eksik_val
                en_iyi = None
                sorgu_sayisi = 1

                for _ in range(6):
                    sorgu_sayisi += 1
                    durum.info(f"🔄 {sorgu_sayisi}. Sorgu: {tahmin:.2f} TL test ediliyor...")
                    zam = gib_tek_sorgu(page, tmp_dir, tahmin, vade, odeme)
                    toplam = round(tahmin + zam, 2)

                    if toplam <= hedef_toplam and (en_iyi is None or toplam > en_iyi["toplam"]):
                        en_iyi = {"miktar": tahmin, "zam": zam, "toplam": toplam}

                    if alt_sinir <= toplam <= hedef_toplam:
                        en_iyi = {"miktar": tahmin, "zam": zam, "toplam": toplam}
                        break

                    fark = hedef_toplam - toplam
                    duzeltme = (fark / ref_toplam) * ref_miktar
                    if abs(duzeltme) < 0.01:
                        duzeltme = -0.01 if toplam > hedef_toplam else 0.01
                    tahmin = max(0.0, round(tahmin + duzeltme, 2))

                browser.close()

            durum.empty()
            if en_iyi:
                st.session_state.sonuc_cache = {
                    **en_iyi,
                    "hedef_toplam": hedef_toplam,
                    "sorgu_sayisi": sorgu_sayisi,
                }
            else:
                st.warning("⚠️ Uygun anapara bulunamadı.")
        except Exception as e:
            st.error(f"❌ Hata: {e}")

# ─── SONUÇ ────────────────────────────────────────────────────────────────────
if st.session_state.sonuc_cache:
    s = st.session_state.sonuc_cache
    fark_tl = round(s["hedef_toplam"] - s["toplam"], 2)
    anapara_str = f"{s['miktar']:.2f}".replace(".", ",")

    st.markdown("---")
    st.success(f"✅ Tamamlandı ({s['sorgu_sayisi']} GİB sorgusu)")
    st.metric("Bulunan Anapara", f"{anapara_str} TL")
    c1, c2, c3 = st.columns(3)
    c1.metric("Gecikme Zammı", f"{s['zam']:.2f}".replace(".", ",") + " TL")
    c2.metric("Toplam", f"{s['toplam']:.2f}".replace(".", ",") + " TL")
    c3.metric("Eksik Fark", f"{fark_tl:.2f}".replace(".", ",") + " TL")

    st.components.v1.html(
        f"""
        <button onclick="
            navigator.clipboard.writeText('{anapara_str}').then(function() {{
                this.innerText = '\\u2705 Kopyalandı!';
                setTimeout(() => this.innerText = '\\U0001f4cb Anaparayı Kopyala', 2000);
            }}.bind(this));
        " style="
            padding:8px 18px; font-size:14px; cursor:pointer;
            border:1px solid #ccc; border-radius:6px;
            background:#f0f2f6; color:#333;
        ">\\U0001f4cb Anaparayı Kopyala</button>
        """,
        height=48,
    )
