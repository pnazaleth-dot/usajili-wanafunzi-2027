import streamlit as st
import pandas as pd
import os, io
from datetime import date
from PIL import Image

st.set_page_config(page_title="Mfumo wa Usajili na Vidato", page_icon="🎓", layout="wide", initial_sidebar_state="expanded")

st.markdown("""<style>
.block-container { border: 6px solid #0047AB; border-radius: 16px; padding: 2rem 1.8rem !important; margin: 1.5rem auto; background: #FFF; box-shadow: 0 6px 20px rgba(0,71,171,0.18); }
section[data-testid="stSidebar"] > div:first-child { border: 5px solid #0047AB !important; border-radius: 16px !important; margin: 10px 0 10px 10px !important; padding: 0.8rem !important; background-color: #FFFFFF !important; box-shadow: 0 6px 20px rgba(0,71,171,0.18) !important; }
.block-container, .block-container p, .block-container span, .block-container label, .block-container h1, .block-container h2, .block-container h3, .block-container div, [data-testid="stMetricValue"], [data-testid="stMetricLabel"] { color: #006400 !important; font-weight: 800 !important; }
.kichwa-kijani { color: #006400 !important; font-size: 2rem; font-weight: 900 !important; margin-bottom: 0; line-height: 1.2; }
.maelezo-kijani { color: #008000 !important; font-size: 0.95rem; font-weight: 800 !important; margin: 4px 0 18px 0; }
div.stButton > button, div.stDownloadButton > button, div.stFormSubmitButton > button { font-weight: 900 !important; border-radius: 10px !important; }
div.stButton > button *, div.stDownloadButton > button *, div.stFormSubmitButton > button * { color: #FFFFFF !important; }
div.stButton > button[kind="secondary"] *, div.stDownloadButton > button[kind="secondary"] * { color: #006400 !important; }
div[data-baseweb="tab-list"] { gap: 8px !important; flex-wrap: wrap !important; margin-bottom: 10px !important; }
button[data-baseweb="tab"] { background-color: #111111 !important; border: 2px solid #000000 !important; border-radius: 10px !important; padding: 10px 16px !important; }
button[data-baseweb="tab"] * { color: #FFFFFF !important; font-weight: 900 !important; }
button[data-baseweb="tab"][aria-selected="true"] { background-color: #000000 !important; border: 3px solid #008000 !important; }
</style>""", unsafe_allow_html=True)

F_WANAFUNZI, F_WAHITIMU = "wanafunzi_shule.csv", "wahitimu_shule.csv"
F_PIC, F_PROF = "shule_logo.jpg", "shule_info.csv"
EXCEL_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
VIDATO_ORODHA = ["KIDATO CHA KWANZA", "KIDATO CHA PILI", "KIDATO CHA TATU", "KIDATO CHA NNE"]

def pakia(f):
    if os.path.exists(f) and os.path.getsize(f) > 0:
        try: return pd.read_csv(f).to_dict("records")
        except Exception: pass
    return []

def hifadhi(d, f):
    try:
        if len(d) > 0: pd.DataFrame(d).to_csv(f, index=False)
        elif os.path.exists(f): os.remove(f)
    except Exception: pass

def hifadhi_picha_ndogo(file_obj, dest_path):
    img = Image.open(file_obj)
    if img.mode in ("RGBA", "P"): img = img.convert("RGB")
    img.thumbnail((250, 250))
    img.save(dest_path, format="JPEG", quality=75, optimize=True)

def tengeneza_excel_vidato(df_w):
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as w:
        df_w.to_excel(w, index=False, sheet_name="Wanafunzi_Wote")
        for vid in VIDATO_ORODHA:
            sub = df_w[df_w["Kidato"] == vid]
            if not sub.empty:
                sub.to_excel(w, index=False, sheet_name=vid.replace("KIDATO CHA ", "Form_"))
    return out.getvalue()

def tengeneza_template_f1():
    out = io.BytesIO()
    df_t = pd.DataFrame({"Jina Kamili": ["ASHURA JUMA HAMISI"], "Jinsia": ["KE"], "Shule Aliyotoka": ["SHULE YA MSINGI UHURU"], "Namba ya Mzazi": ["0712000000"]})
    with pd.ExcelWriter(out, engine="openpyxl") as w: df_t.to_excel(w, index=False, sheet_name="Kiolezo_Form_One")
    return out.getvalue()

for k_st, d_val in [("wanafunzi", pakia(F_WANAFUNZI)), ("wahitimu", pakia(F_WAHITIMU)), ("u_key", 0), ("ujumbe", "")]:
    if k_st not in st.session_state: st.session_state[k_st] = d_val

with st.sidebar:
    prof_data = pakia(F_PROF)
    def_shule = prof_data[0]["Shule"] if prof_data else "SHULE YA SEKONDARI"
    def_ms = prof_data[0]["Msimamizi"] if prof_data else "Paul MWASAMBAPA"

    st.markdown('<div style="border:2px solid #0047AB;border-radius:10px;padding:8px;background:#F0F5FF;margin-bottom:8px;text-align:center;"><span style="color:#0047AB !important;font-weight:900;">🏫 WASIFU WA SHULE</span></div>', unsafe_allow_html=True)
    c_p1, c_p2 = st.columns([1, 2])
    with c_p1:
        if os.path.exists(F_PIC): st.image(F_PIC, width=65)
        else: st.markdown('<div style="width:58px;height:58px;border-radius:50%;background:#0047AB;color:#FFF !important;border:2px solid #006400;display:flex;align-items:center;justify-content:center;font-size:1.5rem;">🏫</div>', unsafe_allow_html=True)
    with c_p2:
        st.markdown(f"<div style='font-size:0.85rem;line-height:1.2;'><b>{def_shule}</b><br><span style='font-size:0.76rem;color:#008000;'>{def_ms}</span></div>", unsafe_allow_html=True)

    with st.expander("✏️ Badili Nembo / Taarifa"):
        p_up = st.file_uploader("Pakia Nembo:", type=["png", "jpg", "jpeg"], key="shule_pic")
        if p_up:
            hifadhi_picha_ndogo(p_up, F_PIC)
            st.rerun()
        shule_in = st.text_input("Jina la Shule:", value=def_shule)
        ms_in = st.text_input("Msimamizi:", value=def_ms)
        if shule_in != def_shule or ms_in != def_ms:
            hifadhi([{"Shule": shule_in, "Msimamizi": ms_in}], F_PROF)
            st.rerun()

    st.divider()
    st.markdown("### 📊 Dashibodi ya Wanafunzi")
    if not st.session_state.wanafunzi: st.info("Bado hakuna wanafunzi waliosajiliwa.")
    else:
        df_d = pd.DataFrame(st.session_state.wanafunzi)
        d1, d2 = st.columns(2)
        d1.metric("Wanafunzi Wote", len(df_d))
        d2.metric("Wahitimu", len(st.session_state.wahitimu))
        d3, d4 = st.columns(2)
        d3.metric("Wavulana (ME)", len(df_d[df_d["Jinsia"] == "ME"]))
        d4.metric("Wasichana (KE)", len(df_d[df_d["Jinsia"] == "KE"]))
        st.bar_chart(df_d.groupby("Kidato")["Usajili"].count(), height=150)

st.markdown(f'<div class="kichwa-kijani">🎓 Mfumo wa Usajili na Upandishaji Vidato</div>', unsafe_allow_html=True)
st.markdown(f'<div class="maelezo-kijani">✨ {def_shule} | Paul MWASAMBAPA designer</div>', unsafe_allow_html=True)
if st.session_state.ujumbe:
    st.success(st.session_state.ujumbe)
    st.session_state.ujumbe = ""

t1, t2, t3, t4 = st.tabs(["🆕 Pokea Wanafunzi Wapya", "📤 Pakia Faili (Form One)", "🔄 Pandisha Vidato (Mwaka Mpya)", "📋 Orodha ya Vidato & Wahitimu"])

with t1:
    with st.form("fomu_mwanafunzi", clear_on_submit=True):
        st.markdown("**📝 Sajili Mwanafunzi Mpya (Kidato cha Kwanza au Mhamiaji)**")
        a1, a2, a3 = st.columns([2, 1, 1.5])
        jina = a1.text_input("Jina Kamili la Mwanafunzi:", placeholder="Mfano: JUMA BAKARI JUMA")
        jinsia = a2.selectbox("Jinsia:", ["ME", "KE"])
        kidato_chag = a3.selectbox("Kidato Anachoingia:", VIDATO_ORODHA, index=0)
        b1, b2, b3 = st.columns(3)
        mkondo = b1.selectbox("Mkondo:", ["A", "B", "C", "D"])
        shule_toka = b2.text_input("Shule Aliyotoka:", placeholder="Mfano: S/M MAPINDUZI")
        mzazi = b3.text_input("Namba ya Simu ya Mzazi:", placeholder="Mfano: 0712345678")
        
        if st.form_submit_button("✅ Sajili Mwanafunzi", type="primary", use_container_width=True):
            if jina.strip():
                mwaka_huu = date.today().year
                namba_mpya = f"SHL/{mwaka_huu}/{len(st.session_state.wanafunzi) + len(st.session_state.wahitimu) + 1:03d}"
                st.session_state.wanafunzi.append({
                    "Usajili": namba_mpya,
                    "Jina Kamili": jina.strip().upper(),
                    "Jinsia": jinsia,
                    "Kidato": kidato_chag,
                    "Mkondo": mkondo,
                    "Shule Aliyotoka": shule_toka.strip().upper() or "-",
                    "Namba ya Mzazi": mzazi.strip() or "-",
                    "Tarehe ya Usajili": date.today().strftime("%d/%m/%Y")
                })
                hifadhi(st.session_state.wanafunzi, F_WANAFUNZI)
                st.session_state.ujumbe = f"✅ **{jina.strip().upper()}** amesajiliwa **{kidato_chag}** (Namba: **{namba_mpya}**)!"
                st.rerun()
            else:
                st.warning("⚠️ Tafadhali jaza jina kamili la mwanafunzi.")

with t2:
    c_up1, c_up2 = st.columns([2.5, 1.5])
    c_up1.info("Pakia orodha ya wanafunzi wapya wa **Kidato cha Kwanza** (Safu: `Jina Kamili`, `Jinsia`, `Shule Aliyotoka`, `Namba ya Mzazi`).")
    c_up2.download_button("📄 Pakua Kiolezo", tengeneza_template_f1(), "Kiolezo_Kidato_Cha_Kwanza.xlsx", EXCEL_MIME, use_container_width=True)
    mkondo_up = st.selectbox("Panga Wanafunzi Hawa Mkondo Gani:", ["A", "B", "C", "D"], key="mk_up")
    f_up = st.file_uploader("Chagua faili la Excel au CSV:", type=["csv", "xlsx"], key=f"up_{st.session_state.u_key}")
    if f_up:
        try:
            df_u = pd.read_csv(f_up) if f_up.name.endswith(".csv") else pd.read_excel(f_up)
            df_u.columns = df_u.columns.str.strip()
            if "Jina Kamili" in df_u.columns:
                df_u = df_u.dropna(subset=["Jina Kamili"]).copy()
                mwaka_huu = date.today().year
                chanzo_id = len(st.session_state.wanafunzi) + len(st.session_state.wahitimu) + 1
                wapya = []
                for idx, r in enumerate(df_u.to_dict("records")):
                    wapya.append({
                        "Usajili": f"SHL/{mwaka_huu}/{chanzo_id + idx:03d}",
                        "Jina Kamili": str(r["Jina Kamili"]).strip().upper(),
                        "Jinsia": str(r.get("Jinsia", "ME")).strip().upper() if pd.notna(r.get("Jinsia")) else "ME",
                        "Kidato": "KIDATO CHA KWANZA",
                        "Mkondo": mkondo_up,
                        "Shule Aliyotoka": str(r.get("Shule Aliyotoka", "-")).strip().upper() if pd.notna(r.get("Shule Aliyotoka")) else "-",
                        "Namba ya Mzazi": str(r.get("Namba ya Mzazi", "-")).strip() if pd.notna(r.get("Namba ya Mzazi")) else "-",
                        "Tarehe ya Usajili": date.today().strftime("%d/%m/%Y")
                    })
                st.session_state.wanafunzi.extend(wapya)
                hifadhi(st.session_state.wanafunzi, F_WANAFUNZI)
                st.session_state.u_key += 1
                st.session_state.ujumbe = f"✅ Jumla ya wanafunzi wapya **{len(wapya)}** wamesajiliwa Kidato cha Kwanza!"
                st.rerun()
            else:
                st.error("⚠️ Faili lazima liwe na safu ya **Jina Kamili**.")
        except Exception as e:
            st.error(f"Hitilafu: {e}")

with t3:
    st.subheader("🔄 Kupandisha Wanafunzi Vidato (Mwaka Mpya wa Masomo)")
    st.warning("⚠️ **Muhimu:** Ukibonyeza kitufe hiki, wanafunzi wote watapanda daraja moja mbele: Kidato cha IV watahitimu, Kidato cha III watakuwa cha IV, Kidato cha II watakuwa cha III, na Kidato cha I watakuwa cha II (ili kuacha nafasi wazi kwa Kidato cha I wapya).")
    
    if not st.session_state.wanafunzi:
        st.info("Hakuna wanafunzi waliopo shuleni wa kuwapandisha vidato.")
    else:
        df_prev = pd.DataFrame(st.session_state.wanafunzi)
        p1, p2, p3, p4 = st.columns(4)
        p1.metric("Kidato cha I ➡️ II", len(df_prev[df_prev["Kidato"] == "KIDATO CHA KWANZA"]))
        p2.metric("Kidato cha II ➡️ III", len(df_prev[df_prev["Kidato"] == "KIDATO CHA PILI"]))
        p3.metric("Kidato cha III ➡️ IV", len(df_prev[df_prev["Kidato"] == "KIDATO CHA TATU"]))
        p4.metric("Kidato cha IV ➡️ Wahitimu", len(df_prev[df_prev["Kidato"] == "KIDATO CHA NNE"]))

        thibitisha = st.checkbox("Ndiyo, nimehakiki na niko tayari kupandisha vidato vyote sasa.")
        if st.button("🚀 Pandisha Vidato Vyote Sasa", type="primary", disabled=not thibitisha, use_container_width=True):
            wanaoendelea = []
            waliohitimu_wapya = []
            mwaka_hitimu = date.today().year
            for m in st.session_state.wanafunzi:
                k = m["Kidato"]
                if k == "KIDATO CHA KWANZA":
                    m["Kidato"] = "KIDATO CHA PILI"
                    wanaoendelea.append(m)
                elif k == "KIDATO CHA PILI":
                    m["Kidato"] = "KIDATO CHA TATU"
                    wanaoendelea.append(m)
                elif k == "KIDATO CHA TATU":
                    m["Kidato"] = "KIDATO CHA NNE"
                    wanaoendelea.append(m)
                elif k == "KIDATO CHA NNE":
                    m["Mwaka wa Kuhitimu"] = mwaka_hitimu
                    waliohitimu_wapya.append(m)
            
            st.session_state.wanafunzi = wanaoendelea
            st.session_state.wahitimu.extend(waliohitimu_wapya)
            hifadhi(st.session_state.wanafunzi, F_WANAFUNZI)
            hifadhi(st.session_state.wahitimu, F_WAHITIMU)
            st.session_state.ujumbe = f"🎉 Hongera! Wanafunzi **{len(wanaoendelea)}** wamepanda vidato, na **{len(waliohitimu_wapya)}** wamehamishiwa kwenye orodha ya Wahitimu!"
            st.rerun()

with t4:
    st.subheader("📋 Orodha ya Wanafunzi Kwa Kila Kidato")
    if not st.session_state.wanafunzi and not st.session_state.wahitimu:
        st.info("Bado hakuna taarifa zilizohifadhiwa.")
    else:
        chaguo_tazama = st.selectbox("Chagua Orodha ya Kutazama:", ["WOTE WALIOPO SHULENI"] + VIDATO_ORODHA + ["🎓 WAHITIMU (WALIOHITIMU KIDATO CHA IV)"])
        tafuta = st.text_input("🔍 Tafuta Mwanafunzi (Jina au Namba ya Usajili):", placeholder="Mfano: JUMA au SHL/2027/001...")
        
        if chaguo_tazama == "🎓 WAHITIMU (WALIOHITIMU KIDATO CHA IV)":
            df_show = pd.DataFrame(st.session_state.wahitimu)
        else:
            df_show = pd.DataFrame(st.session_state.wanafunzi)
            if not df_show.empty and chaguo_tazama != "WOTE WALIOPO SHULENI":
                df_show = df_show[df_show["Kidato"] == chaguo_tazama]

        if df_show.empty:
            st.warning("Hakuna wanafunzi katika kipengele hiki.")
        else:
            if tafuta:
                df_show = df_show[df_show.apply(lambda r: r.astype(str).str.contains(tafuta, case=False, regex=False, na=False).any(), axis=1)]
            st.dataframe(df_show, use_container_width=True, hide_index=True)

            if not pd.DataFrame(st.session_state.wanafunzi).empty:
                st.download_button(
                    "📗 Pakua Orodha ya Wanafunzi Wote (Excel)",
                    tengeneza_excel_vidato(pd.DataFrame(st.session_state.wanafunzi)),
                    f"Orodha_Wanafunzi_{date.today().strftime('%Y%m%d')}.xlsx",
                    EXCEL_MIME,
                    type="primary",
                    use_container_width=True
                )
