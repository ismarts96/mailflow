
@app.get("/preview-unified")
def preview_unified():
    token = (request.args.get("token") or "").strip()
    idx_str = (request.args.get("idx") or "").strip()
    mode = (request.args.get("mode") or "mails").strip()

    if not token or token not in TOKENS:
        abort(400, "Falta token.")
    if not idx_str.isdigit():
        abort(400, "idx inválido.")

    idx = int(idx_str)
    token_info = TOKENS[token]

    if mode == "mails":
        xls = pd.ExcelFile(token_info["path"])
        df, df_cols = get_df_and_cols(xls)
        if idx < 0 or idx >= len(df):
            abort(400, "idx fuera de rango.")
        html = render_mail_html(token_info, df, df_cols, idx)
    
    elif mode == "mds":
        df = load_mds_df(token_info["path"])
        if idx < 0 or idx >= len(df):
            abort(400, "idx fuera de rango.")
        layout = get_mds_layout(token_info, idx) or DEFAULT_MDS_LAYOUT
        html = render_mds_mail_from_row_with_layout(df.iloc[idx], layout)
    else:
        abort(400, f"Modo desconocido: {mode}")

    return html, 200, {"Content-Type": "text/html; charset=utf-8"}
