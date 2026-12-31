if st.session_state.ujumbe:
    st.success(st.session_state.ujumbe)
    st.session_state.ujumbe = ""

t1, t2, t3, t4 = st.tabs(["🆕 Pokea Wanafunzi Wapya", "📤 Pakia Faili (Form One)", "🔄 Pandisha Vidato (Ufaulu)", "📋 Majedwali ya Kila Kidato"])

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

    if st.session_state.wanafunzi:
        df_wote = pd.DataFrame(st.session_state.wanafunzi)
        st.markdown("### 📋 Wanafunzi Waliosajiliwa (Kwa Kila Kidato)")
        for idx, vid in enumerate(VIDATO_ORODHA):
            df_vid = df_wote[df_wote["Kidato"] == vid]
            if not df_vid.empty:
                onyesha_jedwali_kidato(df_vid, vid, idx)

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
    st.subheader("🔄 Pandisha Wanafunzi Waliofaulu Kwenda Kidato Kingine")
    if not st.session_state.wanafunzi:
        st.info("Hakuna wanafunzi waliopo shuleni wa kuwapandisha vidato.")
    else:
        df_prev = pd.DataFrame(st.session_state.wanafunzi)
        p1, p2, p3, p4 = st.columns(4)
        p1.metric("Kidato cha I", len(df_prev[df_prev["Kidato"] == "KIDATO CHA KWANZA"]))
        p2.metric("Kidato cha II", len(df_prev[df_prev["Kidato"] == "KIDATO CHA PILI"]))
        p3.metric("Kidato cha III", len(df_prev[df_prev["Kidato"] == "KIDATO CHA TATU"]))
        p4.metric("Kidato cha IV", len(df_prev[df_prev["Kidato"] == "KIDATO CHA NNE"]))

        st.divider()
        vid_chanzo = st.selectbox("1️⃣ Chagua Kidato Unachopandisha:", VIDATO_ORODHA, key="sel_pandisha")
        ramani_panda = {
            "KIDATO CHA KWANZA": "KIDATO CHA PILI",
            "KIDATO CHA PILI": "KIDATO CHA TATU",
            "KIDATO CHA TATU": "KIDATO CHA NNE",
            "KIDATO CHA NNE": "🎓 WAHITIMU (WALIOHITIMU KIDATO CHA IV)"
        }
        vid_lengwa = ramani_panda[vid_chanzo]
        st.info(f"Wanafunzi watakaowekewa tiki ya kufaulu watapanda kutoka **{vid_chanzo}** ➡️ **{vid_lengwa}**.")

        df_kundi = df_prev[df_prev["Kidato"] == vid_chanzo].copy()
        if df_kundi.empty:
            st.warning(f"⚠️ Hakuna wanafunzi kwenye **{vid_chanzo}** kwa sasa.")
        else:
            df_kundi.insert(0, "Amefaulu?", True)
            st.markdown(f"**2️⃣ Hakiki Waliofaulu ({vid_chanzo}):** *(Ondoa tiki kwa ambaye hajafaulu ili akariri darasa)*")
            df_hariri = st.data_editor(
                df_kundi,
                column_config={"Amefaulu?": st.column_config.CheckboxColumn("Amefaulu?", default=True)},
                disabled=[c for c in df_kundi.columns if c != "Amefaulu?"],
                use_container_width=True,
                hide_index=True,
                key=f"ed_{vid_chanzo}"
            )

            waliofaulu_ids = set(df_hariri[df_hariri["Amefaulu?"] == True]["Usajili"].tolist())
            idadi_faulu = len(waliofaulu_ids)
            idadi_baki = len(df_kundi) - idadi_faulu

            if st.button(f"🚀 Pandisha Waliofaulu ({idadi_faulu}) Kwenda {vid_lengwa}", type="primary", use_container_width=True):
                if idadi_faulu == 0:
                    st.error("⚠️ Hakuna mwanafunzi aliyewekewa tiki ya kufaulu!")
                else:
                    wanaoendelea, waliohitimu_wapya = [], []
                    mwaka_hitimu = date.today().year
                    for m in st.session_state.wanafunzi:
                        if m["Usajili"] in waliofaulu_ids:
                            if vid_chanzo == "KIDATO CHA NNE":
                                m["Mwaka wa Kuhitimu"] = mwaka_hitimu
                                waliohitimu_wapya.append(m)
                            else:
                                m["Kidato"] = vid_lengwa
                                wanaoendelea.append(m)
                        else:
                            wanaoendelea.append(m)

                    st.session_state.wanafunzi = wanaoendelea
                    st.session_state.wahitimu.extend(waliohitimu_wapya)
                    hifadhi(st.session_state.wanafunzi, F_WANAFUNZI)
                    hifadhi(st.session_state.wahitimu, F_WAHITIMU)
                    st.session_state["kidato_kilichopanda"] = vid_lengwa
                    st.session_state.ujumbe = f"✅ Wanafunzi **{idadi_faulu}** wamepanda kwenda **{vid_lengwa}** (Waliobaki/Kariri: **{idadi_baki}**)!"
                    st.rerun()

        if "kidato_kilichopanda" in st.session_state:
            k_mpya = st.session_state["kidato_kilichopanda"]
            st.markdown(f"### 📋 Jedwali Jipya la {k_mpya} (Baada ya Upandishaji)")
            if k_mpya == "🎓 WAHITIMU (WALIOHITIMU KIDATO CHA IV)":
                df_ony = pd.DataFrame(st.session_state.wahitimu)
                if not df_ony.empty:
                    onyesha_jedwali_kidato(df_ony, k_mpya, 4)
            else:
                df_all_now = pd.DataFrame(st.session_state.wanafunzi)
                df_ony = df_all_now[df_all_now["Kidato"] == k_mpya] if not df_all_now.empty else pd.DataFrame()
                if not df_ony.empty:
                    idx_r = VIDATO_ORODHA.index(k_mpya) if k_mpya in VIDATO_ORODHA else 1
                    onyesha_jedwali_kidato(df_ony, k_mpya, idx_r)

with t4:
    st.subheader("📋 Majedwali ya Wanafunzi Kwa Kila Kidato")
    if not st.session_state.wanafunzi and not st.session_state.wahitimu:
        st.info("Bado hakuna taarifa zilizohifadhiwa.")
    else:
        tafuta = st.text_input("🔍 Tafuta Mwanafunzi (Jina au Namba ya Usajili):", placeholder="Mfano: JUMA au SHL/2027/001...")
        
        if st.session_state.wanafunzi:
            df_wote = pd.DataFrame(st.session_state.wanafunzi)
            if tafuta:
                df_wote = df_wote[df_wote.apply(lambda r: r.astype(str).str.contains(tafuta, case=False, regex=False, na=False).any(), axis=1)]
            
            for idx, vid in enumerate(VIDATO_ORODHA):
with t4:
    st.subheader("📋 Majedwali ya Wanafunzi Kwa Kila Kidato")
    if not st.session_state.wanafunzi and not st.session_state.wahitimu:
        st.info("Bado hakuna taarifa zilizohifadhiwa.")
    else:
        tafuta = st.text_input("🔍 Tafuta Mwanafunzi (Jina au Namba ya Usajili):", placeholder="Mfano: JUMA au SHL/2027/001...")
        
        if st.session_state.wanafunzi:
            df_wote = pd.DataFrame(st.session_state.wanafunzi)
            if tafuta:
                df_wote = df_wote[df_wote.apply(lambda r: r.astype(str).str.contains(tafuta, case=False, regex=False, na=False).any(), axis=1)]
            
            for idx, vid in enumerate(VIDATO_ORODHA):
                df_vid = df_wote[df_wote["Kidato"] == vid]
                if not df_vid.empty:
                    onyesha_jedwali_kidato(df_vid, vid, idx)

            with st.expander("✏️ Ondoa Mwanafunzi Mmoja (Aliyehama au Kukosewa)"):
                df_raw = pd.DataFrame(st.session_state.wanafunzi)
                ch_m = st.selectbox("Chagua mwanafunzi:", df_raw["Usajili"] + " - " + df_raw["Jina Kamili"] + " (" + df_raw["Kidato"] + ")")
                if st.button("Ondoa Mwanafunzi Huyu"):
                    usajili_futa = ch_m.split(" - ")[0]
                    st.session_state.wanafunzi = [m for m in st.session_state.wanafunzi if m["Usajili"] != usajili_futa]
                    hifadhi(st.session_state.wanafunzi, F_WANAFUNZI)
                    st.rerun()

            st.download_button(
                "📗 Pakua Majedwali Yote ya Vidato (Excel)",
                tengeneza_excel_vidato(pd.DataFrame(st.session_state.wanafunzi)),
                f"Orodha_Vidato_{date.today().strftime('%Y%m%d')}.xlsx",
                EXCEL_MIME,
                type="primary",
                use_container_width=True
            )

        if st.session_state.wahitimu:
            st.divider()
            df_wah = pd.DataFrame(st.session_state.wahitimu)
            if tafuta:
                df_wah = df_wah[df_wah.apply(lambda r: r.astype(str).str.contains(tafuta, case=False, regex=False, na=False).any(), axis=1)]
            if not df_wah.empty:
                onyesha_jedwali_kidato(df_wah, "🎓 WAHITIMU (WALIOHITIMU KIDATO CHA NNE)", 4)
