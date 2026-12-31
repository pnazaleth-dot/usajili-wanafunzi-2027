import streamlit as st
import pandas as pd
import os, io
from datetime import date
from PIL import Image

st.set_page_config(page_title="Mfumo wa Usajili na Vidato", page_icon="🎓", layout="wide", initial_sidebar_state="expanded")

st.markdown("""<style>
.block-container { border: 6px solid #0047AB; border-radius: 16px; padding: 2rem 1.8rem !important; margin: 1.5rem auto; background: #FFF; box-shadow: 0 6px 20px rgba(0,71,171,0.18); }
section[data-testid="stSidebar"] > div:first-child { border: 5px solid #0047AB !important; border-radius: 16px !important; margin: 10px 0 10px 10px !important; padding: 0.8rem !important; background-color: #FFFFFF !important; box-shadow: 0 6px 20px rgba(0, 71, 171, 0.18) !important; }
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
MIKONDO_MIKUU = ["MKONDO WA SAYANSI", "MKONDO WA AMALI"]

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

def onyesha_jedwali_kidato(df_k, k_jina, idx):
    rangi, bg = ("#0047AB", "#F0F5FF") if idx % 2 == 0 else ("#6A0DAD", "#F8F0FF")
    st.markdown(f'<div style="border:4px solid {rangi};border-radius:12px;padding:12px;background:{bg};margin-bottom:16px;overflow-x:auto;"><div style="color:#006400 !important;font-weight:900;font-size:1.05rem;margin-bottom:8px;">🎓 {k_jina} (Jumla: {len(df_k)} Wanafunzi)</div><style>.vid-{idx} table{{width:100%;border-collapse:collapse;background:#FFF;font-size:0.88rem;}}.vid-{idx} th{{background-color:{rangi};color:#FFF !important;font-weight:900;padding:8px;text-align:left;}}.vid-{idx} td{{padding:7px 8px;border-bottom:1px solid #E0E0E0;color:#006400 !important;font-weight:800;}}</style><div class="vid-{idx}">{df_k.to_html(index=False, border=0)}</div></div>', unsafe_allow_html=True)

def tengeneza_excel_vidato(df_w):
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as w:
        df_w.to_excel(w, index=False, sheet_name="Wanafunzi_Wote")
        for vid in VIDATO_ORODHA:
            sub = df_w[df_w["Kidato"] == vid]
            if not sub.empty: sub.to_excel(w, index=False, sheet_name=vid.replace("KIDATO CHA ", "Form_"))
        if "Mkondo Mkuu" in df_w.columns:
            for mk in MIKONDO_MIKUU:
                sub_m = df_w[df_w["Mkondo Mkuu"] == mk]
                if not sub_m.empty: sub_m.to_excel(w, index=False, sheet_name=mk.replace("MKONDO WA ", "Mkondo_"))
    return out.getvalue()

def tengeneza_template_f1():
    out = io.BytesIO()
    df_t = pd.DataFrame({
        "Jina Kamili": ["ASHURA JUMA HAMISI", "BARAKA JOSEPH KWEKA"],
        "Jinsia": ["KE", "ME"],
        "Mkondo Mkuu": ["MKONDO WA SAYANSI", "MKONDO WA AMALI"],
        "Fani / Tahasusi": ["SAYANSI YA JUMLA", "UFUNDI UMEME"],
        "Shule Aliyotoka": ["S/M UHURU", "S/M MAPINDUZI"],
        "Namba ya Mzazi": ["0712000000", "0754000000"]
    })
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
        if "Mkondo Mkuu" not in df_d.columns: df_d["Mkondo Mkuu"] = "MKONDO WA SAYANSI"
        d1, d2 = st.columns(2)
        d1.metric("Wanafunzi Wote", len(df_d)); d2.metric("Wahitimu", len(st.session_state.wahitimu))
        d3, d4 = st.columns(2)
        d3.metric("🔬 Sayansi", len(df_d[df_d["Mkondo Mkuu"] == "MKONDO WA SAYANSI"]))
        d4.metric("🛠️ Amali", len(df_d[df_d["Mkondo Mkuu"] == "MKONDO WA AMALI"]))
        st.bar_chart(df_d.groupby("Kidato")["Usajili"].count(), height=150)

st.markdown('<div class="kichwa-kijani">🎓 Mfumo wa Usajili (Mkondo wa Amali & Sayansi)</div>', unsafe_allow_html=True)
st.markdown(f'<div class="maelezo-kijani">✨ {def_shule} | Paul MWASAMBAPA designer</div>', unsafe_allow_html=True)

if st.session_state.ujumbe:
    st.success(st.session_state.ujumbe)
    st.session_state.ujumbe = ""

t1, t2, t3, t4 = st.tabs(["🆕 Pokea Wanafunzi Wapya", "📤 Pakia Faili (Form One)", "🔄 Pandisha Vidato (Ufaulu)", "📋 Majedwali ya Kila Kidato"])

with t1:
    st.markdown("**📝 Sajili Mwanafunzi Mpya (Chagua Mkondo wa Amali au Sayansi)**")
    mkondo_mkuu = st.radio("Chagua Mkondo wa Mtaala:", MIKONDO_MIKUU, horizontal=True)
    with st.form("fomu_mwanafunzi", clear_on_submit=True):
        a1, a2, a3 = st.columns([2, 1, 1.5])
        jina = a1.text_input("Jina Kamili la Mwanafunzi:", placeholder="Mfano: JUMA BAKARI JUMA")
        jinsia = a2.selectbox("Jinsia:", ["ME", "KE"])
        kidato_chag = a3.selectbox("Kidato Anachoingia:", VIDATO_ORODHA, index=0)
        b1, b2, b3, b4 = st.columns([1.5, 1, 1.5, 1.5])
        if mkondo_mkuu == "MKONDO WA AMALI":
            fani = b1.selectbox("Fani ya Amali:", ["UFUNDI UMEME", "TEHAMA (ICT)", "USHONAJI", "KILIMO & MIFUGO", "UJENZI", "USEREMALA", "UTALII & MAPISHI", "FANI NYINGINE"])
        else:
            fani = b1.selectbox("Mchepuo wa Sayansi/Jumla:", ["SAYANSI YA JUMLA", "PCM / PCB / PGM", "EGM / HGE", "SANAA & LUGHA", "BIASHARA"])
        darasa_mkondo = b2.selectbox("Darasa:", ["A", "B", "C", "D"])
        shule_toka = b3.text_input("Shule Aliyotoka:", placeholder="Mfano: S/M MAPINDUZI")
        mzazi = b4.text_input("Simu ya Mzazi:", placeholder="0712345678")
        if st.form_submit_button("✅ Sajili Mwanafunzi", type="primary", use_container_width=True):
            if jina.strip():
                mwaka_huu = date.today().year
                namba_mpya = f"SHL/{mwaka_huu}/{len(st.session_state.wanafunzi) + len(st.session_state.wahitimu) + 1:03d}"
                st.session_state.wanafunzi.append({
                    "Usajili": namba_mpya,
                    "Jina Kamili": jina.strip().upper(),
                    "Jinsia": jinsia,
                    "Kidato": kidato_chag,
                    "Mkondo Mkuu": mkondo_mkuu,
                    "Fani / Tahasusi": fani,
                    "Darasa": darasa_mkondo,
                    "Shule Aliyotoka": shule_toka.strip().upper() or "-",
                    "Namba ya Mzazi": mzazi.strip() or "-",
                    "Tarehe": date.today().strftime("%d/%m/%Y")
                })
                hifadhi(st.session_state.wanafunzi, F_WANAFUNZI)
                st.session_state.ujumbe = f"✅ **{jina.strip().upper()}** amesajiliwa **{kidato_chag}** ({mkondo_mkuu} - {fani})!"
                st.rerun()
            else: st.warning("⚠️ Tafadhali jaza jina kamili la mwanafunzi.")
    if st.session_state.wanafunzi:
        df_wote = pd.DataFrame(st.session_state.wanafunzi)
        st.markdown("### 📋 Wanafunzi Waliosajiliwa (Kwa Kila Kidato)")
        for idx, vid in enumerate(VIDATO_ORODHA):
            df_vid = df_wote[df_wote["Kidato"] == vid]
            if not df_vid.empty: onyesha_jedwali_kidato(df_vid, vid, idx)
