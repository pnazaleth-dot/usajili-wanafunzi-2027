import streamlit as st
import pandas as pd
import os, io
from datetime import date
from PIL import Image

st.set_page_config(page_title="Mfumo wa Usajili na Vidato", page_icon="🎓", layout="wide", initial_sidebar_state="expanded")

st.markdown("""<style>
.block-container { border: 6px solid #0047AB; border-radius: 16px; padding: 2rem 1.8rem !important; margin: 1.5rem auto; background: #FFF; box-shadow: 0 6px 20px rgba(0,71,171,0.18); }
section[data-testid="stSidebar"] > div:first-child { border: 5px solid #0047AB !important; border-radius: 16px !important; margin: 10px 0 10px 10px !important; padding: 0.8rem !important; background-color: #FFFFFF !important; box-shadow: 0 6px 20px rgba(0, 71, 171, 0.18) !important; }
.block-container, .block-container p, .block-container span, .block-container label, .block-container h1, .block-container h2, .block-container h3, .block-container div,
section[data-testid="stSidebar"] p, section[data-testid="stSidebar"] span, section[data-testid="stSidebar"] label, section[data-testid="stSidebar"] h1, section[data-testid="stSidebar"] h2, section[data-testid="stSidebar"] h3, section[data-testid="stSidebar"] div,
[data-testid="stMetricValue"], [data-testid="stMetricLabel"] { color: #4B0082 !important; font-weight: 800 !important; }
.kichwa-zambarau { color: #4B0082 !important; font-size: 2rem; font-weight: 900 !important; margin-bottom: 0; line-height: 1.2; }
.maelezo-zambarau { color: #6A0DAD !important; font-size: 0.95rem; font-weight: 800 !important; margin: 4px 0 18px 0; }
div.stButton > button, div.stDownloadButton > button, div.stFormSubmitButton > button { background-color: #6A0DAD !important; border: 2px solid #4B0082 !important; font-weight: 900 !important; border-radius: 10px !important; }
div.stButton > button:hover, div.stDownloadButton > button:hover, div.stFormSubmitButton > button:hover { background-color: #4B0082 !important; }
div.stButton > button *, div.stDownloadButton > button *, div.stFormSubmitButton > button * { color: #FFFFFF !important; }
div[data-baseweb="tab-list"] { gap: 8px !important; flex-wrap: wrap !important; margin-bottom: 10px !important; }
button[data-baseweb="tab"] { background-color: #4B0082 !important; border: 2px solid #6A0DAD !important; border-radius: 10px !important; padding: 10px 16px !important; }
button[data-baseweb="tab"] * { color: #FFFFFF !important; font-weight: 900 !important; }
button[data-baseweb="tab"][aria-selected="true"] { background-color: #6A0DAD !important; border: 3px solid #0047AB !important; }
</style>""", unsafe_allow_html=True)

F_WANAFUNZI, F_WAHITIMU = "wanafunzi_shule.csv", "wahitimu_shule.csv"
F_PIC, F_PROF = "shule_logo.jpg", "shule_info.csv"
EXCEL_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
VIDATO_ORODHA = ["KIDATO CHA KWANZA", "KIDATO CHA PILI", "KIDATO CHA TATU", "KIDATO CHA NNE"]
MIKONDO_MIKUU = ["MKONDO WA SAYANSI", "MKONDO WA AMALI"]
FANI_AMALI = ["UFUNDI UMEME", "TEHAMA (ICT)", "USHONAJI", "KILIMO & MIFUGO", "UJENZI", "USEREMALA", "UTALII & MAPISHI", "FANI NYINGINE"]

def pakia(f):
    if os.path.exists(f) and os.path.getsize(f) > 0:
        try:
            rek = pd.read_csv(f).to_dict("records")
            for r in rek:
                r.setdefault("Mkondo Mkuu", "MKONDO WA SAYANSI")
                r.setdefault("Fani ya Amali", "-")
                r.pop("Darasa", None)
                r.pop("Mkondo", None)
                r.pop("Fani / Tahasusi", None)
            return rek
        except Exception:
            pass
    return list()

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
    rangi, bg = ("#6A0DAD", "#F8F0FF") if idx % 2 == 0 else ("#0047AB", "#F0F5FF")
    st.markdown(f'<div style="border:4px solid {rangi};border-radius:12px;padding:12px;background:{bg};margin-bottom:16px;overflow-x:auto;"><div style="color:#4B0082 !important;font-weight:900;font-size:1.05rem;margin-bottom:8px;">🎓 {k_jina} (Jumla: {len(df_k)} Wanafunzi)</div><style>.vid-{idx} table{{width:100%;border-collapse:collapse;background:#FFF;font-size:0.88rem;}}.vid-{idx} th{{background-color:{rangi};color:#FFF !important;font-weight:900;padding:8px;text-align:left;}}.vid-{idx} td{{padding:7px 8px;border-bottom:1px solid #E0E0E0;color:#4B0082 !important;font-weight:800;}}</style><div class="vid-{idx}">{df_k.to_html(index=False, border=0)}</div></div>', unsafe_allow_html=True)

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
        "Fani ya Amali": ["-", "UFUNDI UMEME"],
        "Shule Aliyotoka": ["S/M UHURU", "S/M MAPINDUZI"],
        "Namba ya Mzazi": ["0712000000", "0754000000"]
    })
    with pd.ExcelWriter(out, engine="openpyxl") as w: df_t.to_excel(w, index=False, sheet_name="Kiolezo_Form_One")
    return out.getvalue()

for k_st, d_val in [("wanafunzi", pakia(F_WANAFUNZI)), ("wahitimu", pakia(F_WAHITIMU)), ("u_key", 0), ("ujumbe", "")]:
    if k_st not in st.session_state: st.session_state[k_st] = d_val
with st.sidebar:
    prof_data = pakia(F_PROF)
    def_shule = prof_data[0].get("Shule", "SHULE YA SEKONDARI") if prof_data else "SHULE YA SEKONDARI"
    def_ms = prof_data[0].get("Msimamizi", "Paul MWASAMBAPA") if prof_data else "Paul MWASAMBAPA"
    st.markdown('<div style="border:2px solid #6A0DAD;border-radius:10px;padding:8px;background:#F8F0FF;margin-bottom:8px;text-align:center;"><span style="color:#4B0082 !important;font-weight:900;">🏫 WASIFU WA SHULE</span></div>', unsafe_allow_html=True)
    c_p1, c_p2 = st.columns([1, 2])
    with c_p1:
        if os.path.exists(F_PIC): st.image(F_PIC, width=65)
        else: st.markdown('<div style="width:58px;height:58px;border-radius:50%;background:#6A0DAD;color:#FFF !important;border:2px solid #0047AB;display:flex;align-items:center;justify-content:center;font-size:1.5rem;">🏫</div>', unsafe_allow_html=True)
    with c_p2:
        st.markdown(f"<div style='font-size:0.85rem;line-height:1.2;color:#4B0082;'><b>{def_shule}</b><br><span style='font-size:0.76rem;color:#6A0DAD;'>{def_ms}</span></div>", unsafe_allow_html=True)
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

st.markdown('<div class="kichwa-zambarau">🎓 Mfumo wa Usajili (Mkondo wa Amali & Sayansi)</div>', unsafe_allow_html=True)
st.markdown(f'<div class="maelezo-zambarau">✨ {def_shule} | Paul MWASAMBAPA designer</div>', unsafe_allow_html=True)

if st.session_state.ujumbe:
    st.success(st.session_state.ujumbe)
    st.session_state.ujumbe = ""

t1, t2, t3, t4 = st.tabs(["🆕 Pokea Wanafunzi Wapya", "📤 Pakia Faili (Form One)", "🔄 Pandisha Vidato (Ufaulu)", "📋 Majedwali & Usimamizi"])

with t1:
    st.markdown("**📝 Sajili Mwanafunzi Mpya (Chagua Mkondo wa Amali au Sayansi)**")
    mkondo_mkuu = st.radio("Chagua Mkondo wa Mtaala:", MIKONDO_MIKUU, horizontal=True)
    with st.form("fomu_mwanafunzi", clear_on_submit=True):
        a1, a2, a3 = st.columns([2, 1, 1.5])
        jina = a1.text_input("Jina Kamili la Mwanafunzi:", placeholder="Mfano: JUMA BAKARI JUMA")
        jinsia = a2.selectbox("Jinsia:", ["ME", "KE"])
        kidato_chag = a3.selectbox("Kidato Anachoingia:", VIDATO_ORODHA, index=0)
        if mkondo_mkuu == "MKONDO WA AMALI":
            b1, b2, b3 = st.columns([1.5, 1.5, 1.5])
            fani = b1.selectbox("Fani ya Amali:", FANI_AMALI)
            shule_toka = b2.text_input("Shule Aliyotoka:", placeholder="Mfano: S/M MAPINDUZI")
            mzazi = b3.text_input("Simu ya Mzazi:", placeholder="0712345678")
        else:
            fani = "-"
            b1, b2 = st.columns(2)
            shule_toka = b1.text_input("Shule Aliyotoka:", placeholder="Mfano: S/M MAPINDUZI")
            mzazi = b2.text_input("Simu ya Mzazi:", placeholder="0712345678")
        if st.form_submit_button("✅ Sajili Mwanafunzi", type="primary", use_container_width=True):
            if jina.strip():
                mwaka_huu = date.today().year
                namba_mpya = f"SHL/{mwaka_huu}/{len(st.session_state.wanafunzi) + len(st.session_state.wahitimu) + 1:03d}"
                st.session_state.wanafunzi.append({
                    "Usajili": namba_mpya, "Jina Kamili": jina.strip().upper(), "Jinsia": jinsia,
                    "Kidato": kidato_chag, "Mkondo Mkuu": mkondo_mkuu, "Fani ya Amali": fani,
                    "Shule Aliyotoka": shule_toka.strip().upper() or "-",
                    "Namba ya Mzazi": mzazi.strip() or "-", "Tarehe": date.today().strftime("%d/%m/%Y")
                })
                hifadhi(st.session_state.wanafunzi, F_WANAFUNZI)
                st.session_state.ujumbe = f"✅ **{jina.strip().upper()}** amesajiliwa **{kidato_chag}** ({mkondo_mkuu})!"
                st.rerun()
            else: st.warning("⚠️ Tafadhali jaza jina kamili la mwanafunzi.")
    if st.session_state.wanafunzi:
        df_wote = pd.DataFrame(st.session_state.wanafunzi)
        st.markdown("### 📋 Wanafunzi Waliosajiliwa (Kwa Kila Kidato)")
        for idx, vid in enumerate(VIDATO_ORODHA):
            df_vid = df_wote[df_wote["Kidato"] == vid]
            if not df_vid.empty: onyesha_jedwali_kidato(df_vid, vid, idx)
with t2:
    c_up1, c_up2 = st.columns([2.5, 1.5])
    c_up1.info("Pakia faili la wanafunzi wapya wa **Kidato cha Kwanza**. Safu: `Jina Kamili`, `Jinsia`, `Mkondo Mkuu`, `Fani ya Amali`, `Shule Aliyotoka`, `Namba ya Mzazi`.")
    c_up2.download_button("📄 Pakua Kiolezo", tengeneza_template_f1(), "Kiolezo_Amali_Sayansi.xlsx", EXCEL_MIME, use_container_width=True)
    mk_default = st.selectbox("Mkondo Chaguo-msingi (Kama haupo kwenye faili):", MIKONDO_MIKUU)
    f_up = st.file_uploader("Chagua faili la Excel au CSV:", type=["csv", "xlsx"], key=f"up_{st.session_state.u_key}")
    if f_up:
        try:
            df_u = pd.read_csv(f_up) if f_up.name.endswith(".csv") else pd.read_excel(f_up)
            df_u.columns = df_u.columns.str.strip()
            if "Jina Kamili" in df_u.columns:
                df_u = df_u.dropna(subset=["Jina Kamili"]).copy()
                mwaka_huu = date.today().year
                chanzo_id = len(st.session_state.wanafunzi) + len(st.session_state.wahitimu) + 1
                wapya = list()
                for idx, r in enumerate(df_u.to_dict("records")):
                    mk_val = str(r.get("Mkondo Mkuu", mk_default)).strip().upper() if pd.notna(r.get("Mkondo Mkuu")) else mk_default
                    mk_val = "MKONDO WA AMALI" if "AMALI" in mk_val else ("MKONDO WA SAYANSI" if "SAYANSI" in mk_val else mk_default)
                    fani_val = str(r.get("Fani ya Amali", "-")).strip().upper() if (mk_val == "MKONDO WA AMALI" and pd.notna(r.get("Fani ya Amali"))) else "-"
                    wapya.append({
                        "Usajili": f"SHL/{mwaka_huu}/{chanzo_id + idx:03d}", "Jina Kamili": str(r["Jina Kamili"]).strip().upper(),
                        "Jinsia": str(r.get("Jinsia", "ME")).strip().upper() if pd.notna(r.get("Jinsia")) else "ME",
                        "Kidato": "KIDATO CHA KWANZA", "Mkondo Mkuu": mk_val, "Fani ya Amali": fani_val,
                        "Shule Aliyotoka": str(r.get("Shule Aliyotoka", "-")).strip().upper() if pd.notna(r.get("Shule Aliyotoka")) else "-",
                        "Namba ya Mzazi": str(r.get("Namba ya Mzazi", "-")).strip() if pd.notna(r.get("Namba ya Mzazi")) else "-",
                        "Tarehe": date.today().strftime("%d/%m/%Y")
                    })
                st.session_state.wanafunzi.extend(wapya)
                hifadhi(st.session_state.wanafunzi, F_WANAFUNZI)
                st.session_state.u_key += 1
                st.session_state.ujumbe = f"✅ Jumla ya wanafunzi wapya **{len(wapya)}** wamesajiliwa Kidato cha Kwanza!"
                st.rerun()
            else: st.error("⚠️ Faili lazima liwe na safu ya **Jina Kamili**.")
        except Exception as e: st.error(f"Hitilafu: {e}")

with t3:
    st.subheader("🔄 Pandisha Wanafunzi Waliofaulu Kwenda Kidato Kingine")
    if not st.session_state.wanafunzi: st.info("Hakuna wanafunzi waliopo shuleni wa kuwapandisha vidato.")
    else:
        df_prev = pd.DataFrame(st.session_state.wanafunzi)
        p1, p2, p3, p4 = st.columns(4)
        p1.metric("Kidato cha I", len(df_prev[df_prev["Kidato"] == "KIDATO CHA KWANZA"])); p2.metric("Kidato cha II", len(df_prev[df_prev["Kidato"] == "KIDATO CHA PILI"]))
        p3.metric("Kidato cha III", len(df_prev[df_prev["Kidato"] == "KIDATO CHA TATU"])); p4.metric("Kidato cha IV", len(df_prev[df_prev["Kidato"] == "KIDATO CHA NNE"]))
        st.divider()
        vid_chanzo = st.selectbox("1️⃣ Chagua Kidato Unachopandisha:", VIDATO_ORODHA, key="sel_pandisha")
        ramani_panda = {"KIDATO CHA KWANZA": "KIDATO CHA PILI", "KIDATO CHA PILI": "KIDATO CHA TATU", "KIDATO CHA TATU": "KIDATO CHA NNE", "KIDATO CHA NNE": "🎓 WAHITIMU (WALIOHITIMU KIDATO CHA IV)"}
        vid_lengwa = ramani_panda[vid_chanzo]
        df_kundi = df_prev[df_prev["Kidato"] == vid_chanzo].copy()
        if df_kundi.empty: st.warning(f"⚠️ Hakuna wanafunzi kwenye **{vid_chanzo}** kwa sasa.")
        else:
            df_kundi.insert(0, "Amefaulu?", True)
            df_hariri = st.data_editor(df_kundi, column_config={"Amefaulu?": st.column_config.CheckboxColumn("Amefaulu?", default=True)}, disabled=[c for c in df_kundi.columns if c != "Amefaulu?"], use_container_width=True, hide_index=True, key=f"ed_{vid_chanzo}")
            waliofaulu_ids = set(df_hariri[df_hariri["Amefaulu?"] == True]["Usajili"].tolist())
            idadi_faulu, idadi_baki = len(waliofaulu_ids), len(df_kundi) - len(waliofaulu_ids)
            if st.button(f"🚀 Pandisha Waliofaulu ({idadi_faulu}) Kwenda {vid_lengwa}", type="primary", use_container_width=True):
                if idadi_faulu == 0: st.error("⚠️ Hakuna mwanafunzi aliyewekewa tiki ya kufaulu!")
                else:
                    wanaoendelea, waliohitimu_wapya = list(), list()
                    for m in st.session_state.wanafunzi:
                        if m["Usajili"] in waliofaulu_ids:
                            if vid_chanzo == "KIDATO CHA NNE":
                                m["Mwaka wa Kuhitimu"] = date.today().year
                                waliohitimu_wapya.append(m)
                            else:
                                m["Kidato"] = vid_lengwa
                                wanaoendelea.append(m)
                        else: wanaoendelea.append(m)
                    st.session_state.wanafunzi = wanaoendelea
                    st.session_state.wahitimu.extend(waliohitimu_wapya)
                    hifadhi(st.session_state.wanafunzi, F_WANAFUNZI); hifadhi(st.session_state.wahitimu, F_WAHITIMU)
                    st.session_state["kidato_kilichopanda"] = vid_lengwa
                    st.session_state.ujumbe = f"✅ Wanafunzi **{idadi_faulu}** wamepanda kwenda **{vid_lengwa}** (Waliobaki/Kariri: **{idadi_baki}**)!"
                    st.rerun()
        if "kidato_kilichopanda" in st.session_state:
            k_mpya = st.session_state["kidato_kilichopanda"]
            st.markdown(f"### 📋 Jedwali Jipya la {k_mpya} (Baada ya Upandishaji)")
            if k_mpya == "🎓 WAHITIMU (WALIOHITIMU KIDATO CHA IV)":
                df_ony = pd.DataFrame(st.session_state.wahitimu)
                if not df_ony.empty: onyesha_jedwali_kidato(df_ony, k_mpya, 4)
            else:
                df_all_now = pd.DataFrame(st.session_state.wanafunzi)
                df_ony = df_all_now[df_all_now["Kidato"] == k_mpya] if not df_all_now.empty else pd.DataFrame()
                if not df_ony.empty: onyesha_jedwali_kidato(df_ony, k_mpya, VIDATO_ORODHA.index(k_mpya) if k_mpya in VIDATO_ORODHA else 1)

with t4:
    st.subheader("📋 Majedwali ya Wanafunzi (Chuja, Hamisha Mkondo & Futa Waliohama)")
    if not st.session_state.wanafunzi and not st.session_state.wahitimu: st.info("Bado hakuna taarifa zilizohifadhiwa.")
    else:
        f_c1, f_c2 = st.columns([2, 1.5])
        tafuta = f_c1.text_input("🔍 Tafuta Mwanafunzi:", placeholder="Jina, Usajili, au Fani...")
        chuja_mkondo = f_c2.selectbox("🎯 Chuja Kwa Mkondo:", ["MIKONDO YOTE", "MKONDO WA SAYANSI", "MKONDO WA AMALI"])
        if st.session_state.wanafunzi:
            df_wote = pd.DataFrame(st.session_state.wanafunzi)
            for col_n, def_v in [("Mkondo Mkuu", "MKONDO WA SAYANSI"), ("Fani ya Amali", "-")]:
                if col_n not in df_wote.columns: df_wote[col_n] = def_v
                else: df_wote[col_n] = df_wote[col_n].fillna(def_v)
            df_onyesha = df_wote.copy()
            if chuja_mkondo != "MIKONDO YOTE": df_onyesha = df_onyesha[df_onyesha["Mkondo Mkuu"] == chuja_mkondo]
            if tafuta: df_onyesha = df_onyesha[df_onyesha.apply(lambda r: r.astype(str).str.contains(tafuta, case=False, regex=False, na=False).any(), axis=1)]
            for idx, vid in enumerate(VIDATO_ORODHA):
                df_vid = df_onyesha[df_onyesha["Kidato"] == vid]
                if not df_vid.empty: onyesha_jedwali_kidato(df_vid, f"{vid} ({chuja_mkondo})", idx)
            st.divider()
            with st.expander("🔄 Hamisha Mwanafunzi Mkondo (Amali ↔ Sayansi)"):
                hm1, hm2 = st.columns(2)
                vid_hama = hm1.selectbox("Chagua Kidato:", VIDATO_ORODHA, key="vid_hama")
                mk_hama = hm2.selectbox("Mkondo Alipo Sasa:", MIKONDO_MIKUU, key="mk_hama")
                df_hama = df_wote[(df_wote["Kidato"] == vid_hama) & (df_wote["Mkondo Mkuu"] == mk_hama)]
                if df_hama.empty: st.warning(f"Hakuna wanafunzi katika {vid_hama} ({mk_hama}).")
                else:
                    ch_m_hama = st.selectbox("Chagua Mwanafunzi:", df_hama["Usajili"].astype(str) + " - " + df_hama["Jina Kamili"].astype(str))
                    hm3, hm4 = st.columns(2)
                    mk_mpya = hm3.selectbox("Mkondo Mpya Anaohamia:", MIKONDO_MIKUU, index=1 if mk_hama == "MKONDO WA SAYANSI" else 0, key="mk_mpya")
                    fani_mpya = hm4.selectbox("Fani ya Amali:", FANI_AMALI, key="fani_mpya") if mk_mpya == "MKONDO WA AMALI" else "-"
                    if st.button("✅ Thibitisha Kuhama Mkondo", type="primary", use_container_width=True):
                        id_hama = ch_m_hama.split(" - ")[0]
                        for m in st.session_state.wanafunzi:
                            if m["Usajili"] == id_hama:
                                m["Mkondo Mkuu"], m["Fani ya Amali"] = mk_mpya, fani_mpya
                        hifadhi(st.session_state.wanafunzi, F_WANAFUNZI)
                        st.session_state.ujumbe = f"✅ Mwanafunzi **{ch_m_hama.split(' - ')[1]}** amehamishiwa **{mk_mpya}**!"
                        st.rerun()
            with st.expander("🗑️ Futa Wanafunzi Waliohama Shule (Kwa Kidato na Mkondo)"):
                ft1, ft2 = st.columns(2)
                vid_futa = ft1.selectbox("Chagua Kidato:", VIDATO_ORODHA, key="vid_futa")
                mk_futa = ft2.selectbox("Chagua Mkondo:", ["MIKONDO YOTE"] + MIKONDO_MIKUU, key="mk_futa")
                df_futa_list = df_wote[df_wote["Kidato"] == vid_futa].copy()
