st.subheader("1. Upload Input Files")
    col1, col2, col3 = st.columns(3)

    with col1:
        leads_file = st.file_uploader(
            "1️⃣ SF Leads File (.xlsx / .csv)",
            type=["xlsx", "csv"],
            key="leads",
        )
        if leads_file is not None:
            st.session_state["saved_leads"] = (leads_file.getvalue(), leads_file.name)

    with col2:
        apify_file = st.file_uploader(
            "2️⃣ Apify Results File (.xlsx / .csv)",
            type=["xlsx", "csv"],
            key="apify",
        )
        if apify_file is not None:
            st.session_state["saved_apify"] = (apify_file.getvalue(), apify_file.name)
        elif "loaded_apify_df" in st.session_state:
            st.success("✅ Apify results auto-loaded from Tab 2!")

    with col3:
        crm_file = st.file_uploader(
            "3️⃣ CRM All Accounts (.xlsx / .csv)",
            type=["xlsx", "csv"],
            key="crm",
        )
        if crm_file is not None:
            st.session_state["saved_crm"] = (crm_file.getvalue(), crm_file.name)

    if st.button("🚀 Run Lead Classification", type="primary", use_container_width=True):
        has_leads = leads_file is not None or "saved_leads" in st.session_state
        has_crm = crm_file is not None or "saved_crm" in st.session_state

        if not has_leads or not has_crm:
            st.error("Please upload at least the **Leads File** and the **CRM All Accounts File** (if they appear uploaded, click × and re-select them).")
        else:
            progress_bar = st.progress(0, text="Loading files...")
            try:
                l_bytes, l_name = (
                    (leads_file.getvalue(), leads_file.name)
                    if leads_file is not None
                    else st.session_state["saved_leads"]
                )
                c_bytes, c_name = (
                    (crm_file.getvalue(), crm_file.name)
                    if crm_file is not None
                    else st.session_state["saved_crm"]
                )

                df_leads = load_uploaded_file(l_bytes, l_name)
                df_crm = load_uploaded_file(c_bytes, c_name)

                df_apify = None
                if apify_file is not None:
                    df_apify = load_uploaded_file(apify_file.getvalue(), apify_file.name)
                elif "saved_apify" in st.session_state:
                    a_bytes, a_name = st.session_state["saved_apify"]
                    df_apify = load_uploaded_file(a_bytes, a_name)
                elif "loaded_apify_df" in st.session_state:
                    df_apify = st.session_state["loaded_apify_df"]
