with t2:
    c_up1, c_up2 = st.columns([2.5, 1.5])
    c_up1.info("Pakia faili la wanafunzi wapya wa **Kidato cha Kwanza**. Safu: `Jina Kamili`, `Jinsia`, `Mkondo Mkuu`, `Fani / Tahasusi`, `Shule Aliyotoka`, `Namba ya Mzazi`.")
    c_up2.download_button("📄 Pakua Kiolezo", tengeneza_template_f1(), "Kiolezo_Amali_Sayansi.xlsx", EXCEL_MIME, use_container_width=True)
    u_c1, u_c2 = st.columns(2)
    mk_default = u_c1.selectbox("Mkondo Chaguo-msingi:", MIKONDO_MIKUU)
    darasa_up = u_c2.selectbox("Panga Darasa Gani:", ["A", "B", "C", "D"], key="mk_up")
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
                    wapya.append({
                        "Usajili": f"SHL/{mwaka_huu}/{chanzo_id + idx:03d}",
                        "Jina Kamili": str(r["Jina Kamili"]).strip().upper(),
                        "Jinsia": str(r.get("Jinsia", "ME")).strip().upper() if pd.notna(r.get("Jinsia")) else "ME",
                        "Kidato": "KIDATO CHA KWANZA",
                        "Mkondo Mkuu": mk_val,
                        "Fani / Tahasusi": str(r.get("Fani / Tahasusi", "SAYANSI YA JUMLA")).strip().upper() if pd.notna(r.get("Fani / Tahasusi")) else "SAYANSI YA JUMLA",
                        "Darasa": darasa_up,
                        "Shule Aliyotoka": str(r.get("Shule Aliyotoka", "-")).strip().upper() if pd.notna(r.get("Shule Aliyotoka")) else "-",
                        "Namba ya Mzazi": str(r.get("Namba ya Mzazi", "-")).strip() if pd.notna(r.get("Namba ya Mzazi")) else "-",
                        "Tarehe": date.today().strftime("%d/%m/%Y")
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
        ramani_panda = {"KIDATO CHA KWANZA": "KIDATO CHA PILI", "KIDATO CHA PILI": "KIDATO CHA TATU", "KIDATO CHA TATU": "KIDATO CHA NNE", "KIDATO CHA NNE": "🎓 WAHITIMU (WALIOHITIMU KIDATO CHA IV)"}
        vid_lengwa = ramani_panda[vid_chanzo]
        st.info(f"Wanafunzi watakaowekewa tiki ya kufaulu watapanda kutoka **{vid_chanzo}** ➡️ **{vid_lengwa}**.")
        df_kundi = df_prev[df_prev["Kidato"] == vid_chanzo].copy()
        if df_kundi.empty:
            st.warning(f"⚠️ Hakuna wanafunzi kwenye **{vid_chanzo}** kwa sasa.")
        else:
            df_kundi.insert(0, "Amefaulu?", True)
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
                    wanaoendelea, waliohitimu_wapya = list(), list()
                    for m in st.session_state.wanafunzi:
                        if m["Usajili"] in waliofaulu_ids:
                            if vid_chanzo == "KIDATO CHA NNE":
                                m["Mwaka wa Kuhitimu"] = date.today().year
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
                    onyesha_jedwali_kidato(df_ony, k_mpya, VIDATO_ORODHA.index(k_mpya) if k_mpya in VIDATO_ORODHA else 1)
with t4:
    st.subheader("📋 Majedwali ya Wanafunzi (Chuja, Hamisha Mkondo & Futa Waliohama)")
    if not st.session_state.wanafunzi and not st.session_state.wahitimu:
        st.info("Bado hakuna taarifa zilizohifadhiwa.")
    else:
        f_c1, f_c2 = st.columns([2, 1.5])
        tafuta = f_c1.text_input("🔍 Tafuta Mwanafunzi:", placeholder="Jina, Usajili, au Fani...")
        chuja_mkondo = f_c2.selectbox("🎯 Chuja Kwa Mkondo:", ["MIKONDO YOTE", "MKONDO WA SAYANSI", "MKONDO WA AMALI"])
        if st.session_state.wanafunzi:
            df_wote = pd.DataFrame(st.session_state.wanafunzi)
            for col_n, def_v in [("Mkondo Mkuu", "MKONDO WA SAYANSI"), ("Fani / Tahasusi", "SAYANSI YA JUMLA"), ("Darasa", "A")]:
                if col_n not in df_wote.columns:
                    df_wote[col_n] = def_v
                else:
                    df_wote[col_n] = df_wote[col_n].fillna(def_v)
            df_onyesha = df_wote.copy()
            if chuja_mkondo != "MIKONDO YOTE":
                df_onyesha = df_onyesha[df_onyesha["Mkondo Mkuu"] == chuja_mkondo]
            if tafuta:
                df_onyesha = df_onyesha[df_onyesha.apply(lambda r: r.astype(str).str.contains(tafuta, case=False, regex=False, na=False).any(), axis=1)]
            for idx, vid in enumerate(VIDATO_ORODHA):
                df_vid = df_onyesha[df_onyesha["Kidato"] == vid]
                if not df_vid.empty:
                    onyesha_jedwali_kidato(df_vid, f"{vid} ({chuja_mkondo})", idx)

            st.divider()
            with st.expander("🔄 Hamisha Mwanafunzi Mkondo (Amali ↔ Sayansi)"):
                hm1, hm2 = st.columns(2)
                vid_hama = hm1.selectbox("Chagua Kidato:", VIDATO_ORODHA, key="vid_hama")
                mk_hama = hm2.selectbox("Mkondo Alipo Sasa:", MIKONDO_MIKUU, key="mk_hama")
                df_hama = df_wote[(df_wote["Kidato"] == vid_hama) & (df_wote["Mkondo Mkuu"] == mk_hama)]
                if df_hama.empty:
                    st.warning(f"Hakuna wanafunzi katika {vid_hama} ({mk_hama}).")
                else:
                    ch_m_hama = st.selectbox(
                        "Chagua Mwanafunzi:",
                        df_hama["Usajili"].astype(str) + " - " + df_hama["Jina Kamili"].astype(str) + " (" + df_hama["Fani / Tahasusi"].astype(str) + ")"
                    )
                    hm3, hm4, hm5 = st.columns([1.5, 1.5, 1])
                    mk_mpya = hm3.selectbox("Mkondo Mpya Anaohamia:", MIKONDO_MIKUU, index=1 if mk_hama == "MKONDO WA SAYANSI" else 0, key="mk_mpya")
                    if mk_mpya == "MKONDO WA AMALI":
                        fani_mpya = hm4.selectbox("Fani Mpya:", ["UFUNDI UMEME", "TEHAMA (ICT)", "USHONAJI", "KILIMO & MIFUGO", "UJENZI", "USEREMALA", "UTALII & MAPISHI", "FANI NYINGINE"], key="fani_mpya")
                    else:
                        fani_mpya = hm4.selectbox("Fani Mpya:", ["SAYANSI YA JUMLA", "PCM / PCB / PGM", "EGM / HGE", "SANAA & LUGHA", "BIASHARA"], key="fani_mpya")
                    darasa_jipya = hm5.selectbox("Darasa Jipya:", ["A", "B", "C", "D"], key="darasa_jipya")
                    if st.button("✅ Thibitisha Kuhama Mkondo", type="primary", use_container_width=True):
                        id_hama = ch_m_hama.split(" - ")[0]
                        for m in st.session_state.wanafunzi:
                            if m["Usajili"] == id_hama:
                                m["Mkondo Mkuu"] = mk_mpya
                                m["Fani / Tahasusi"] = fani_mpya
                                m["Darasa"] = darasa_jipya
                        hifadhi(st.session_state.wanafunzi, F_WANAFUNZI)
                        st.session_state.ujumbe = f"✅ Mwanafunzi **{ch_m_hama.split(' - ')[1]}** amehamishiwa **{mk_mpya} ({fani_mpya})**!"
                        st.rerun()

            with st.expander("🗑️ Futa Wanafunzi Waliohama Shule (Kwa Kidato na Mkondo)"):
                ft1, ft2 = st.columns(2)
                vid_futa = ft1.selectbox("Chagua Kidato:", VIDATO_ORODHA, key="vid_futa")
                mk_futa = ft2.selectbox("Chagua Mkondo:", ["MIKONDO YOTE"] + MIKONDO_MIKUU, key="mk_futa")
                df_futa_list = df_wote[df_wote["Kidato"] == vid_futa].copy()
                if mk_futa != "MIKONDO YOTE":
                    df_futa_list = df_futa_list[df_futa_list["Mkondo Mkuu"] == mk_futa]
                if df_futa_list.empty:
                    st.info(f"Hakuna wanafunzi katika {vid_futa} ({mk_futa}).")
                else:
                    df_futa_list.insert(0, "Futa (Amehama)?", False)
                    cols_show = ["Futa (Amehama)?", "Usajili", "Jina Kamili", "Jinsia", "Mkondo Mkuu", "Fani / Tahasusi", "Darasa"]
                    df_ed_futa = st.data_editor(
                        df_futa_list[cols_show],
                        column_config={"Futa (Amehama)?": st.column_config.CheckboxColumn("Futa (Amehama)?", default=False)},
                        disabled=["Usajili", "Jina Kamili", "Jinsia", "Mkondo Mkuu", "Fani / Tahasusi", "Darasa"],
                        use_container_width=True,
                        hide_index=True,
                        key=f"ed_futa_{vid_futa}_{mk_futa}"
                    )
                    ids_kufuta = set(df_ed_futa[df_ed_futa["Futa (Amehama)?"] == True]["Usajili"].tolist())
                    if st.button(f"🗑️ Futa Waliochaguliwa ({len(ids_kufuta)}) Kwenye Mfumo", use_container_width=True):
                        if not ids_kufuta:
                            st.warning("⚠️ Weka tiki angalau kwa mwanafunzi mmoja aliyehama.")
                        else:
                            st.session_state.wanafunzi = [m for m in st.session_state.wanafunzi if m["Usajili"] not in ids_kufuta]
                            hifadhi(st.session_state.wanafunzi, F_WANAFUNZI)
                            st.session_state.ujumbe = f"🗑️ Wanafunzi **{len(ids_kufuta)}** waliohama shule wameondolewa kwenye orodha ya **{vid_futa}**!"
                            st.rerun()

            st.download_button("📗 Pakua Majedwali Yote (Excel)", tengeneza_excel_vidato(df_wote), f"Orodha_Amali_Sayansi_{date.today().strftime('%Y%m%d')}.xlsx", EXCEL_MIME, type="primary", use_container_width=True)

        if st.session_state.wahitimu:
            st.divider()
            df_wah = pd.DataFrame(st.session_state.wahitimu)
            if tafuta:
                df_wah = df_wah[df_wah.apply(lambda r: r.astype(str).str.contains(tafuta, case=False, regex=False, na=False).any(), axis=1)]
            if not df_wah.empty:
                onyesha_jedwali_kidato(df_wah, "🎓 WAHITIMU (WALIOHITIMU KIDATO CHA NNE)", 4)
