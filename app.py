import streamlit as st
from playwright.sync_api import sync_playwright
from openpyxl import load_workbook, Workbook
import os, time, tempfile, math, re, sys, subprocess, io, zipfile

st.set_page_config(page_title="Ana Para Rapor Portalı", page_icon="📄", layout="centered")

MAX_SATIR = 8
GIB_URL = "https://dijital.gib.gov.tr/hesaplamalar/GecikmeZamVeFaizHesaplama"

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
TARIH_SATIR_PATTERN = re.compile(r"\b(\d{1,2})[./](\d{1,2})[./](\d{4})\b")
TARIH_TAM_PATTERN   = re.compile(r"^(\d{1,2})[./](\d{1,2})[./](\d{4})$")

def tarih_normalize(s: str) -> str:
    m = TARIH_TAM_PATTERN.match(s.strip())
    if m:
        return f"{m.group(1).zfill(2)}.{m.group(2).zfill(2)}.{m.group(3)}"
    return s.strip()

def tutar_dogrula_ham(deger_str: str):
    """Kural: Nokta içermemeli, ondalık varsa virgül ile ayrılmalı, virgülden sonra en fazla 2 hane olmalı."""
    deger = str(deger_str).strip()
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

def tarih_dogrula_ham(t_str: str):
    if not TARIH_TAM_PATTERN.match(str(t_str).strip()):
        return False, "Tarih GG.AA.YYYY formatında olmalıdır."
    return True, None

def parse_coklu_satir(metin: str):
    satirlar, hatali = [], []
    for idx, raw in enumerate(metin.strip().splitlines(), start=1):
        line = raw.strip()
        if not line:
            continue
        hucreler = line.split("\t")
        if len(hucreler) >= 3:
            hedef = hucreler[0].strip()
            vade  = tarih_normalize(hucreler[1].strip())
            odeme = tarih_normalize(hucreler[2].strip())
            satirlar.append((hedef, vade, odeme))
            continue

        tarihler = TARIH_SATIR_PATTERN.findall(line)
        if len(tarihler) >= 2:
            ilk = TARIH_SATIR_PATTERN.search(line)
            hedef = line[:ilk.start()].strip().rstrip("\t ,")
            vade  = f"{tarihler[0][0].zfill(2)}.{tarihler[0][1].zfill(2)}.{tarihler[0][2]}"
            odeme = f"{tarihler[1][0].zfill(2)}.{tarihler[1][1].zfill(2)}.{tarihler[1][2]}"
            if hedef:
                satirlar.append((hedef, vade, odeme))
            else:
                hatali.append((idx, line, "Hedef tutar ayrıştırılamadı."))
            continue

        hatali.append((idx, line, "3 sütun bulunamadı (Hedef Tutar, Vade, Ödeme)."))
    return satirlar, hatali

def gib_sayfa_ac(context, eski_page=None):
    if eski_page is not None:
        try:
            eski_page.close()
        except Exception:
            pass
    page = context.new_page()
    page.set_default_timeout(25000)
    page.goto(GIB_URL, wait_until="domcontentloaded", timeout=40000)
    try:
        page.wait_for_load_state("networkidle", timeout=20000)
    except Exception:
        pass
    page.wait_for_selector("#odenecekMiktar1", state="visible", timeout=25000)
    page.wait_for_selector("#submit", state="visible", timeout=25000)
    time.sleep(0.5)
    return page

def gib_tek_sorgu(
    page,
    tmp_dir: str,
    miktar_float: float,
    vade: str,
    odeme: str,
    etiket: str = "sorgu",
    reset_kullan: bool = True,
):
    if reset_kullan:
        reset_btn = page.query_selector("#reset")
        if reset_btn and reset_btn.is_visible() and reset_btn.is_enabled():
            reset_btn.click()
            page.wait_for_selector("#odenecekMiktar1", state="visible", timeout=15000)
            time.sleep(0.4)

    dropdown_id = "gecikmeTipi1"
    mevcut = page.query_selector(f"input[name='{dropdown_id}']")
    mevcut_deger = (mevcut.get_attribute("value") or "") if mevcut else ""
    if "Gecikme Zammı" not in mevcut_deger and "gecikmezammi" not in mevcut_deger.lower():
        dropdown_div = page.wait_for_selector(f"#{dropdown_id}", state="visible", timeout=10000)
        dropdown_div.scroll_into_view_if_needed()
        dropdown_div.click()
        time.sleep(0.35)
        try:
            page.wait_for_selector("ul[role='listbox']", timeout=8000)
            gecikme_li = (
                page.query_selector("li[data-value='Gecikme Zammı']")
                or page.query_selector("li:has-text('Gecikme Zammı')")
            )
            if gecikme_li:
                gecikme_li.click()
            else:
                page.keyboard.press("Escape")
        except Exception:
            page.keyboard.press("Escape")

    inp_miktar = page.wait_for_selector("#odenecekMiktar1", state="visible", timeout=15000)
    inp_miktar.click()
    inp_miktar.fill("")
    inp_miktar.fill(f"{miktar_float:.2f}".replace(".", ","))

    inp_vade = page.wait_for_selector("#vadeTarihi1", state="visible", timeout=15000)
    inp_vade.click()
    inp_vade.fill("")
    inp_vade.fill(tarih_normalize(vade))
    page.keyboard.press("Escape")

    inp_odeme = page.wait_for_selector("#odemeTarihi1", state="visible", timeout=15000)
    inp_odeme.click()
    inp_odeme.fill("")
    inp_odeme.fill(tarih_normalize(odeme))
    page.keyboard.press("Escape")

    page.wait_for_selector("#submit:enabled", timeout=15000)
    page.click("#submit")

    try:
        page.wait_for_selector("#exportPdfButton:enabled", timeout=35000)
    except Exception:
        page.reload(wait_until="domcontentloaded", timeout=35000)
        raise

    time.sleep(0.6)

    stamp = int(time.time() * 1000)
    pdf_yolu = os.path.join(tmp_dir, f"{etiket}_{stamp}.pdf")
    excel_yolu = os.path.join(tmp_dir, f"{etiket}_{stamp}.xlsx")

    pdf_bytes = None
    try:
        with page.expect_download(timeout=20000) as dl_info:
            page.click("#exportPdfButton")
        dl_info.value.save_as(pdf_yolu)
        with open(pdf_yolu, "rb") as f:
            pdf_bytes = f.read()
    except Exception:
        pdf_bytes = None

    excel_bytes = None
    zam_float = 0.0
    try:
        with page.expect_download(timeout=60000) as xl_info:
            page.get_by_text("Excel'e Aktar").click()
        xl_info.value.save_as(excel_yolu)

        wb = load_workbook(excel_yolu, data_only=True)
        val = wb.active["G3"].value
        with open(excel_yolu, "rb") as f:
            excel_bytes = f.read()
        zam_float = 0.0 if val is None else float(str(val).replace(",", "."))
    except Exception:
        excel_bytes = None
        zam_float = 0.0

    for p_file in (pdf_yolu, excel_yolu):
        try:
            if os.path.exists(p_file):
                os.remove(p_file)
        except Exception:
            pass

    time.sleep(0.7)
    return zam_float, pdf_bytes, excel_bytes

def gib_sorgu_kurtarmali(
    context,
    page,
    tmp_dir,
    miktar_float,
    vade,
    odeme,
    etiket,
    durum_fn=None,
    ilk_sorgu_mu=False,
):
    for deneme in range(2):
        try:
            reset_kullan = not (ilk_sorgu_mu and deneme == 0)
            zam, pdf_b, xl_b = gib_tek_sorgu(
                page, tmp_dir, miktar_float, vade, odeme, etiket, reset_kullan=reset_kullan
            )
            return zam, pdf_b, xl_b, page, False
        except Exception as exc:
            if durum_fn:
                durum_fn(f"⚠️ {etiket} ({deneme + 1}. deneme) zaman aşımına uğradı, GİB oturumu yenileniyor...")
            page = gib_sayfa_ac(context, page)
    return 0.0, None, None, page, True

def toplu_xlsx_ve_zip_olustur(sonuc_listesi):
    wb = Workbook()
    ws = wb.active
    ws.title = "Mahsup Sonuclari"
    ws.append([
        "Sira", "Hedef Toplam", "Vade Tarihi", "Odeme Tarihi",
        "Bulunan Anapara", "GIB Gecikme Zammi", "Gerceklesen Toplam", "Eksik Fark", "Sorgu Sayisi"
    ])

    zbuf = io.BytesIO()
    with zipfile.ZipFile(zbuf, "w", zipfile.ZIP_DEFLATED) as zf:
        for idx, r in enumerate(sonuc_listesi, start=1):
            ws.append([
                idx, r["hedef"], r["vade"], r["odeme"],
                r["miktar"], r["zam"], r["toplam"], r["fark"], r["sorgu_sayisi"]
            ])
            if r.get("pdf_bytes"):
                zf.writestr(f"satir_{idx}_gib.pdf", r["pdf_bytes"])
            if r.get("excel_bytes"):
                zf.writestr(f"satir_{idx}_gib.xlsx", r["excel_bytes"])

        xbuf = io.BytesIO()
        wb.save(xbuf)
        zf.writestr("mahsup_toplu_sonuc.xlsx", xbuf.getvalue())

    return zbuf.getvalue()

def dogrula_ve_onbellekle(metin: str, eksiklik: float):
    satirlar, parse_hatalari = parse_coklu_satir(metin)
    if parse_hatalari:
        return False, parse_hatalari, []

    hatalar = []
    temiz_satirlar = []
    for idx, (hedef_s, vade_s, odeme_s) in enumerate(satirlar, start=1):
        ok_t, err_t = tutar_dogrula_ham(hedef_s)
        if not ok_t:
            hatalar.append({"Satır": idx, "Alan": "Tutar (*)", "Değer": hedef_s, "Hata": err_t})
        ok_v, err_v = tarih_dogrula_ham(vade_s)
        if not ok_v:
            hatalar.append({"Satır": idx, "Alan": "Vade Tarihi", "Değer": vade_s, "Hata": err_v})
        ok_o, err_o = tarih_dogrula_ham(odeme_s)
        if not ok_o:
            hatalar.append({"Satır": idx, "Alan": "Ödeme Tarihi", "Değer": odeme_s, "Hata": err_o})
        if ok_t and ok_v and ok_o:
            temiz_satirlar.append((float(hedef_s.replace(",", ".")), vade_s, odeme_s, hedef_s))

    if hatalar:
        return False, hatalar, []

    st.session_state.dogrulandi = True
    st.session_state.satirlar_cache = temiz_satirlar
    st.session_state.eksik_cache = float(eksiklik)
    return True, [], temiz_satirlar

# ─── SESSION STATE ────────────────────────────────────────────────────────────
for key, default in [
    ("dogrulandi", False),
    ("satirlar_cache", []),
    ("eksik_cache", 1.0),
    ("sonuc_listesi", []),
    ("zip_bytes", None),
    ("form_sayaci", 0),
]:
    if key not in st.session_state:
        st.session_state[key] = default

# ─── STİL (GÖRSELLE UYUMLU SADE DÜZEN) ────────────────────────────────────────
st.markdown(
    """
    <style>
    .block-container {max-width: 780px; padding-top: 2.2rem;}
    .portal-baslik {
        display: flex; align-items: center; gap: 12px;
        font-size: 2.15rem; font-weight: 800; color: #111; margin-bottom: 0.6rem;
    }
    .portal-aciklama {
        font-size: 0.98rem; color: #333; line-height: 1.5; margin-bottom: 0.85rem;
        text-align: justify;
    }
    .portal-uyari-bosluk {
        height: 0.9rem;
    }
    .portal-not {
        font-size: 0.88rem; font-style: italic; color: #444; margin-bottom: 1.1rem;
        text-align: justify;
    }
    div[data-testid="stTextArea"] textarea {
        background-color: #f4f4f4;
        border: 1px solid #bdbdbd;
        border-radius: 6px;
        font-family: Consolas, "Courier New", monospace;
        font-size: 0.95rem;
        color: #333;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

# ─── BAŞLIK VE AÇIKLAMA ──────────────────────────────────────────────────────
st.markdown('<div class="portal-baslik">📄 Ana Para Rapor Portalı</div>', unsafe_allow_html=True)
st.markdown(
    '<div class="portal-aciklama">'
    'Başlık satırı olmadan <strong>Tutar(*) / Vade Tarihi / Ödeme Tarihi</strong> '
    'sütunlarını Excel\'den kopyalayıp aşağıdaki kutuya yapıştırın <strong>(Ctrl+V)</strong>. '
    'Sonucu kopyalayıp aynı yere yapıştırabilirsiniz. GİB Sitesi çıktılarına <strong>İndir</strong> '
    'butonu ile ulaşılabilir.'
    '<div class="portal-uyari-bosluk"></div>'
    '<strong>Uyarı:</strong> Tek seferde en fazla 8 satır (yaklaşık 32–40 GİB sorgusu) önerilir. '
    'Daha yüksek adetlerde GİB tarafında yavaşlama veya zaman aşımı yaşanabilir; '
    'büyük listeleri en fazla 8 satırlık partiler halinde çalıştırın.'
    '</div>',
    unsafe_allow_html=True,
)
st.markdown(
    '<div class="portal-not">'
    '(*) Tutar verisi şu kurala uymazsa hata verecektir: Nokta içermemeli, ondalık varsa '
    'virgül ile ayrılmalı, virgülden sonra en fazla iki hane olmalı.'
    '</div>',
    unsafe_allow_html=True,
)

# ─── YAPIŞTIRMA KUTUSU VE ANA BUTON ──────────────────────────────────────────
fs = st.session_state.form_sayaci
ornek_veri = "1500   01.01.2023 15.06.2023\n2300   15.03.2023 20.09.2023"

metin_giris = st.text_area(
    "Girdi Kutusu",
    value=ornek_veri,
    height=185,
    label_visibility="collapsed",
    key=f"ta_mahsup_{fs}",
)

enter_tiklandi = st.button("↵ Enter (Veriyi Kontrol Ederek Hata Denetiminden Geçirir.)")

# ─── ORTAK TOLERANS & ALTINDA BAŞLAT / TEMİZLE ────────────────────────────────
max_eksik = st.number_input(
    "Maksimum Kabul Edilen Eksiklik (TL)",
    min_value=0.0,
    value=1.0,
    step=0.5,
    help="Tüm satırlar için ortak uygulanır.",
    key=f"eksik_{fs}",
)

btn_sol, btn_sag = st.columns([1.4, 1])
with btn_sol:
    baslat_tiklandi = st.button("🚀 Başlat", type="primary", use_container_width=True)
with btn_sag:
    temizle_tiklandi = st.button("Temizle", use_container_width=True)

# ─── TEMİZLE ──────────────────────────────────────────────────────────────────
if temizle_tiklandi:
    st.session_state.dogrulandi = False
    st.session_state.satirlar_cache = []
    st.session_state.sonuc_listesi = []
    st.session_state.zip_bytes = None
    st.session_state.form_sayaci += 1
    st.rerun()

# ─── HATA DENETİMİ ───────────────────────────────────────────────────────────
if enter_tiklandi:
    st.session_state.dogrulandi = False
    st.session_state.satirlar_cache = []
    st.session_state.sonuc_listesi = []
    st.session_state.zip_bytes = None

    if not metin_giris.strip():
        st.warning("⚠️ Lütfen en az bir satır veri yapıştırın.")
    else:
        ok, hatalar, temiz_satirlar = dogrula_ve_onbellekle(metin_giris, max_eksik)
        if not ok:
            if hatalar and "Satır" in hatalar[0]:
                st.error(f"❌ {len(hatalar)} hata bulundu. Lütfen düzeltip tekrar kontrol edin.")
                st.table(hatalar)
            else:
                st.error(f"❌ {len(hatalar)} satırda format hatası:")
                st.table([{"Satır": s, "İçerik": ic, "Hata": h} for s, ic, h in hatalar])
            st.stop()

        if len(temiz_satirlar) > MAX_SATIR:
            st.error(f"❌ Tek seferde en fazla {MAX_SATIR} satır girebilirsiniz ({len(temiz_satirlar)} satır algılandı).")
            st.stop()

        st.success(f"✅ {len(temiz_satirlar)} satır geçerli (Ortak Eksiklik Limiti: {max_eksik:.2f} TL). **Başlat** ile çalıştırın.")

# ─── ÇOKLU SORGULAMA ──────────────────────────────────────────────────────────
if baslat_tiklandi:
    if not metin_giris.strip():
        st.warning("⚠️ Lütfen en az bir satır veri yapıştırın.")
        st.stop()

    ok, hatalar, temiz_satirlar = dogrula_ve_onbellekle(metin_giris, max_eksik)
    if not ok:
        if hatalar and "Satır" in hatalar[0]:
            st.error(f"❌ {len(hatalar)} hata bulundu. Lütfen düzeltip tekrar deneyin.")
            st.table(hatalar)
        else:
            st.error(f"❌ {len(hatalar)} satırda format hatası:")
            st.table([{"Satır": s, "İçerik": ic, "Hata": h} for s, ic, h in hatalar])
        st.stop()

    if len(temiz_satirlar) > MAX_SATIR:
        st.error(f"❌ Tek seferde en fazla {MAX_SATIR} satır girebilirsiniz ({len(temiz_satirlar)} satır algılandı).")
        st.stop()

    satirlar = temiz_satirlar
    max_eksik_val = float(max_eksik)
    durum = st.empty()
    ilerleme = st.progress(0)
    tmp_dir = tempfile.mkdtemp()
    sonuclar = []
    ref_cache = {}
    toplam_gib_sorgusu = 0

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

            durum.info("🔄 Tarayıcı ve GİB sayfası açılıyor...")
            browser = p.chromium.launch(**launch_kwargs)
            context = browser.new_context(accept_downloads=True)
            page = gib_sayfa_ac(context)

            toplam_satir = len(satirlar)
            for s_idx, (hedef_toplam, vade, odeme, hedef_ham) in enumerate(satirlar, start=1):
                if toplam_gib_sorgusu > 0 and toplam_gib_sorgusu % 18 == 0:
                    durum.info(f"🔄 Oturum tazeleniyor ({toplam_gib_sorgusu}. GİB sorgusu sonrası)...")
                    page = gib_sayfa_ac(context, page)

                ref_key = (vade, odeme)
                ref_miktar = 1000.0
                sorgu_sayisi = 0
                satir_hatali = False

                if ref_key in ref_cache:
                    ref_zam = ref_cache[ref_key]
                else:
                    durum.info(f"🔄 Satır {s_idx}/{toplam_satir}: Referans oran alınıyor...")
                    ref_zam, _, _, page, err = gib_sorgu_kurtarmali(
                        context,
                        page,
                        tmp_dir,
                        ref_miktar,
                        vade,
                        odeme,
                        f"s{s_idx}_ref",
                        durum.info,
                        ilk_sorgu_mu=(toplam_gib_sorgusu == 0),
                    )
                    toplam_gib_sorgusu += 1
                    sorgu_sayisi = 1
                    if not err:
                        ref_cache[ref_key] = ref_zam
                    else:
                        satir_hatali = True

                ref_toplam = ref_miktar + ref_zam
                if satir_hatali or ref_toplam <= 0:
                    sonuclar.append({
                        "hedef": hedef_toplam, "vade": vade, "odeme": odeme,
                        "miktar": 0.0, "zam": 0.0, "toplam": 0.0, "fark": hedef_toplam,
                        "sorgu_sayisi": max(1, sorgu_sayisi), "pdf_bytes": None, "excel_bytes": None,
                    })
                    st.session_state.sonuc_listesi = list(sonuclar)
                    st.session_state.zip_bytes = toplu_xlsx_ve_zip_olustur(sonuclar)
                    ilerleme.progress(s_idx / toplam_satir)
                    continue

                tahmin = math.floor(((hedef_toplam * ref_miktar) / ref_toplam) * 100) / 100
                alt_sinir = hedef_toplam - max_eksik_val
                en_iyi = None

                for adim in range(1, 7):
                    sorgu_sayisi += 1
                    toplam_gib_sorgusu += 1
                    durum.info(f"🔄 Satır {s_idx}/{toplam_satir} — {sorgu_sayisi}. sorgu ({tahmin:.2f} TL)...")
                    zam, pdf_b, xl_b, page, err = gib_sorgu_kurtarmali(
                        context,
                        page,
                        tmp_dir,
                        tahmin,
                        vade,
                        odeme,
                        f"s{s_idx}_a{adim}",
                        durum.info,
                        ilk_sorgu_mu=(toplam_gib_sorgusu == 1),
                    )
                    if err:
                        continue

                    toplam = round(tahmin + zam, 2)
                    kayit = {
                        "miktar": tahmin, "zam": zam, "toplam": toplam,
                        "pdf_bytes": pdf_b, "excel_bytes": xl_b,
                    }
                    if toplam <= hedef_toplam and (en_iyi is None or toplam > en_iyi["toplam"]):
                        en_iyi = kayit
                    if alt_sinir <= toplam <= hedef_toplam:
                        en_iyi = kayit
                        break

                    fark = hedef_toplam - toplam
                    duzeltme = (fark / ref_toplam) * ref_miktar
                    if abs(duzeltme) < 0.01:
                        duzeltme = -0.01 if toplam > hedef_toplam else 0.01
                    tahmin = max(0.0, round(tahmin + duzeltme, 2))

                if en_iyi is None:
                    en_iyi = {"miktar": tahmin, "zam": 0.0, "toplam": tahmin, "pdf_bytes": None, "excel_bytes": None}

                sonuclar.append({
                    "hedef": hedef_toplam,
                    "vade": vade,
                    "odeme": odeme,
                    "miktar": en_iyi["miktar"],
                    "zam": en_iyi["zam"],
                    "toplam": en_iyi["toplam"],
                    "fark": round(hedef_toplam - en_iyi["toplam"], 2),
                    "sorgu_sayisi": sorgu_sayisi,
                    "pdf_bytes": en_iyi["pdf_bytes"],
                    "excel_bytes": en_iyi["excel_bytes"],
                })
                st.session_state.sonuc_listesi = list(sonuclar)
                st.session_state.zip_bytes = toplu_xlsx_ve_zip_olustur(sonuclar)
                ilerleme.progress(s_idx / toplam_satir)

            browser.close()

        durum.success(f"✅ {toplam_satir} satır tamamlandı (Toplam {toplam_gib_sorgusu} GİB sorgusu).")

    except Exception as e:
        if sonuclar:
            st.session_state.sonuc_listesi = list(sonuclar)
            st.session_state.zip_bytes = toplu_xlsx_ve_zip_olustur(sonuclar)
        st.error(f"❌ Hata: {e}")

# ─── SONUÇLAR ─────────────────────────────────────────────────────────────────
if st.session_state.sonuc_listesi:
    st.markdown("---")
    tablo_satirlari = []
    kopya_satirlari = []

    for i, r in enumerate(st.session_state.sonuc_listesi, start=1):
        ana_s = f"{r['miktar']:.2f}".replace(".", ",")
        zam_s = f"{r['zam']:.2f}".replace(".", ",")
        top_s = f"{r['toplam']:.2f}".replace(".", ",")
        frk_s = f"{r['fark']:.2f}".replace(".", ",")
        kopya_satirlari.append(f"{ana_s}\t{zam_s}")
        tablo_satirlari.append({
            "Satır": i,
            "Hedef": f"{r['hedef']:.2f}".replace(".", ","),
            "Vade": r["vade"],
            "Ödeme": r["odeme"],
            "Anapara": ana_s,
            "Gecikme Zammı": zam_s,
            "Toplam": top_s,
            "Eksik Fark": frk_s,
            "Sorgu": r["sorgu_sayisi"],
        })

    st.dataframe(tablo_satirlari, use_container_width=True, hide_index=True)

    kopya_metni = "\n".join(kopya_satirlari)
    st.code(kopya_metni, language=None)

    kopya_js = kopya_metni.replace("\\", "\\\\").replace("`", "\\`")
    st.components.v1.html(
        f"""
        <button onclick="
            navigator.clipboard.writeText(`{kopya_js}`).then(function() {{
                this.innerText = 'Kopyalandı!';
                setTimeout(() => this.innerText = 'Sonucu Kopyala', 2000);
            }}.bind(this)).catch(function() {{
                this.innerText = 'Kopyalanamadı';
                setTimeout(() => this.innerText = 'Sonucu Kopyala', 2000);
            }}.bind(this));
        " style="
            padding:8px 18px; font-size:14px; cursor:pointer;
            border:1px solid #bdbdbd; border-radius:6px;
            background:#f4f4f4; color:#333;
        ">Sonucu Kopyala</button>
        """,
        height=48,
    )

if st.session_state.zip_bytes:
    st.download_button(
        label="İndir",
        data=st.session_state.zip_bytes,
        file_name="mahsup_toplu_rapor.zip",
        mime="application/zip",
    )
