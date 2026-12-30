# ─── SONUÇ ────────────────────────────────────────────────────────────────────
if st.session_state.sonuc_cache:
    s = st.session_state.sonuc_cache
    fark_tl = round(s["hedef_toplam"] - s["toplam"], 2)
    anapara_str = f"{s['miktar']:.2f}".replace(".", ",")
    zam_str = f"{s['zam']:.2f}".replace(".", ",")
    kopya_metni = f"{anapara_str}\t{zam_str}"

    st.markdown("---")
    st.success(f"✅ Tamamlandı ({s['sorgu_sayisi']} GİB sorgusu)")
    st.metric("Bulunan Anapara", f"{anapara_str} TL")
    c1, c2, c3 = st.columns(3)
    c1.metric("Gecikme Zammı", f"{zam_str} TL")
    c2.metric("Toplam", f"{s['toplam']:.2f}".replace(".", ",") + " TL")
    c3.metric("Eksik Fark", f"{fark_tl:.2f}".replace(".", ",") + " TL")

    kopya_js = kopya_metni.replace("\\", "\\\\").replace("`", "\\`")
    st.components.v1.html(
        f"""
        <button onclick="
            navigator.clipboard.writeText(`{kopya_js}`).then(function() {{
                this.innerText = '\\u2705 Kopyalandı!';
                setTimeout(() => this.innerText = '\\U0001f4cb Sonucu Kopyala', 2000);
            }}.bind(this)).catch(function() {{
                this.innerText = '\\u274c Kopyalanamadı';
                setTimeout(() => this.innerText = '\\U0001f4cb Sonucu Kopyala', 2000);
            }}.bind(this));
        " style="
            padding:8px 18px; font-size:14px; cursor:pointer;
            border:1px solid #ccc; border-radius:6px;
            background:#f0f2f6; color:#333;
        ">\\U0001f4cb Sonucu Kopyala</button>
        """,
        height=48,
    )
