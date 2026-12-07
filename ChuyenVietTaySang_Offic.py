def make_excel(blocks, notes):
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as w:
        ws = w.book.create_sheet("VanBanDayDu")
        if "Sheet" in w.book.sheetnames:
            del w.book["Sheet"]
        row_i = 1
        yf, hf = PatternFill("solid", start_color="FFF2CC", end_color="FFF2CC"), PatternFill("solid", start_color="D9E1F2", end_color="D9E1F2")
        rf, bf = Font(color="9C0006", bold=True), Font(bold=True)
        for b in blocks:
            t, note = b.get("loai", "doan_van"), str(b.get("ghi_chu_loi", "")).strip()
            if t == "bang" and b.get("cot"):
                cols, rows = b["cot"], b.get("hang", [])
                hdrs = cols + (["Kiểm tra / Ghi chú"] if notes else [])
                for ci, h in enumerate(hdrs, 1):
                    c = ws.cell(row_i, ci, str(h))
                    c.font, c.fill = bf, hf
                row_i += 1
                for r in rows:
                    vals = r if isinstance(r, list) else [r.get(c, "") for c in cols]
                    rn = str(vals[len(cols)]) if len(vals) > len(cols) else ""
                    for ci in range(len(cols)):
                        c = ws.cell(row_i, ci + 1, str(vals[ci]) if ci < len(vals) else "")
                        if notes and rn.strip():
                            c.fill = yf
                    if notes:
                        nc = ws.cell(row_i, len(cols) + 1, rn)
                        if rn.strip():
                            nc.fill, nc.font = yf, rf
                    row_i += 1
                row_i += 1
            else:
                c = ws.cell(row_i, 1, str(b.get("noi_dung", "")))
                if t == "tieu_de":
                    c.font = bf
                if notes and note:
                    nc = ws.cell(row_i, 2, f"⚠️ {note}")
                    nc.font, nc.fill = rf, yf
                row_i += 1
        for col in ws.columns:
            ws.column_dimensions[col[0].column_letter].width = min(max(max((len(str(c.value or "")) for c in col), default=12) + 4, 15), 55)
    return out.getvalue()

def make_pdf(blocks, notes):
    fp = "DejaVuSans.ttf"
    if not os.path.exists(fp):
        urllib.request.urlretrieve("".join(["https://githubusercontent.com", "dejavu-fonts/dejavu-fonts/master/ttf/DejaVuSans.ttf"]), fp)
    pdf = FPDF("P", "mm", "A4")
    pdf.add_page()
    pdf.add_font("DejaVu", "", fp)
    pdf.add_font("DejaVu", "B", fp)
    for b in blocks:
        t, note = b.get("loai", "doan_van"), str(b.get("ghi_chu_loi", "")).strip()
        if t == "tieu_de":
            pdf.set_font("DejaVu", "B", 12)
            pdf.multi_cell(0, 7, str(b.get("noi_dung", "")), align="C")
            pdf.ln(1)
        elif t == "bang" and b.get("cot"):
            cols, rows = b["cot"], b.get("hang", [])
            hdrs = cols + (["Kiểm tra"] if notes else [])
            pdf.set_font("DejaVu", "B", 8)
            pdf.set_fill_color(230, 230, 230)
            with pdf.table(text_align="LEFT", line_height=5) as tbl:
                hr = tbl.row()
                for h in hdrs:
                    hr.cell(str(h))
                pdf.set_font("DejaVu", "", 8)
                for r in rows:
                    vals = r if isinstance(r, list) else [r.get(c, "") for c in cols]
                    rn = str(vals[len(cols)]) if len(vals) > len(cols) else ""
                    row = tbl.row()
                    pdf.set_fill_color(255, 242, 204) if (notes and rn.strip()) else pdf.set_fill_color(255, 255, 255)
                    for i in range(len(cols)):
                        row.cell(str(vals[i]) if i < len(vals) else "")
                    if notes:
                        if rn.strip():
                            pdf.set_text_color(156, 0, 6)
                            row.cell(rn)
                            pdf.set_text_color(0, 0, 0)
                        else:
                            row.cell("")
            pdf.ln(3)
        else:
            pdf.set_font("DejaVu", "", 10)
            pdf.multi_cell(0, 6, str(b.get("noi_dung", "")) + (f" [Kiểm tra: {note}]" if (notes and note) else ""))
            pdf.ln(1)
    return bytes(pdf.output())

if st.button("🚀 ĐỌC & CHÉP NGUYÊN VĂN TOÀN BỘ TÀI LIỆU", type="primary"):
    if not api_key:
        st.error("⚠️ Vui lòng nhập Gemini API Key ở thanh bên trái!")
    elif not uploaded_files:
        st.warning("⚠️ Vui lòng tải lên ít nhất 1 file ảnh hoặc PDF!")
    else:
        try:
            client = genai.Client(api_key=api_key)
            all_blocks, total = [], len(uploaded_files)
            pbar, box = st.progress(0), st.empty()
            prompt = 'Hãy đọc và chép lại NGUYÊN VĂN 100% toàn bộ nội dung trong tài liệu/hình ảnh tiếng Việt này theo đúng thứ tự từ trên xuống dưới (bao gồm CẢ chữ đánh máy lẫn chữ viết tay, quốc hiệu, tiêu đề, căn cứ, nội dung, bảng biểu và chữ ký). Đồng thời KIỂM TRA CHÍNH TẢ VÀ DỮ LIỆU BẤT THƯỜNG thật kỹ (lỗi sai chính tả tiếng Việt, chữ viết tay mờ/tẩy xóa khó đọc, sai ký hiệu loại đất, SĐT thiếu/thừa số, CCCD không đủ 12 số, sai lệch số liệu). Giữ nguyên số 0 ở đầu SĐT/CCCD. Trả về JSON: {"khoi_noi_dung": [{"loai": "tieu_de", "noi_dung": "Tiêu đề / Quốc hiệu", "ghi_chu_loi": ""}, {"loai": "doan_van", "noi_dung": "Nguyên văn đoạn chữ in hoặc viết tay", "ghi_chu_loi": "Ghi rõ lỗi chính tả/số liệu bất thường nếu có, để trống nếu chuẩn"}, {"loai": "bang", "cot": ["Cột 1", "Cột 2"], "hang": [["giá trị 1", "giá trị 2", "Ghi rõ lỗi chính tả/ký hiệu đất/SĐT/CCCD hàng này nếu có, để trống nếu bình thường"]]}]}'
            for idx, f in enumerate(uploaded_files):
                box.info(f"🔄 Đang đọc nguyên văn file {idx+1}/{total}: **{f.name}**...")
                part = types.Part.from_bytes(data=f.getvalue(), mime_type="application/pdf") if f.name.lower().endswith(".pdf") else Image.open(f)
                if not isinstance(part, types.Part):
                    part.thumbnail((2000, 2000))
                res = call_gemini(client, part, prompt, box)
                raw = json.loads(res.text)
                items = raw if isinstance(raw, list) else [raw]
                if total > 1 and not merge_same:
                    all_blocks.append({"loai": "tieu_de", "noi_dung": f"--- TỆP: {f.name} ---", "ghi_chu_loi": ""})
                for it in items:
                    if isinstance(it, dict) and "khoi_noi_dung" in it:
                        all_blocks.extend(it["khoi_noi_dung"])
                    elif isinstance(it, dict) and "loai" in it:
                        all_blocks.append(it)
                pbar.progress((idx + 1) / total)
                if idx < total - 1:
                    time.sleep(1.5)
            st.session_state["blocks"] = merge_similar_blocks(all_blocks) if merge_same else all_blocks
            box.success("✅ Đã đọc và tái tạo nguyên văn toàn bộ tài liệu!")
        except Exception as e:
            st.error(f"❌ Có lỗi xảy ra: {e}")

if st.session_state.get("blocks"):
    blks = st.session_state["blocks"]
    st.subheader("📄 Xem trước nội dung đã số hóa theo đúng bản gốc")
    for b in blks:
        t, note = b.get("loai", "doan_van"), str(b.get("ghi_chu_loi", "")).strip()
        if t == "tieu_de":
            st.markdown(f"### {b.get('noi_dung', '')}")
        elif t == "bang" and b.get("cot"):
            cols, rows = b["cot"], b.get("hang", [])
            hdrs = cols + (["Kiểm tra / Ghi chú"] if check_spell else [])
            nrows = []
            for r in rows:
                vals = r if isinstance(r, list) else [r.get(c, "") for c in cols]
                row_data = [str(vals[i]) if i < len(vals) else "" for i in range(len(cols))]
                if check_spell:
                    row_data.append(str(vals[len(cols)]) if len(vals) > len(cols) else "")
                nrows.append(row_data)
            st.dataframe(pd.DataFrame(nrows, columns=hdrs), use_container_width=True)
        else:
            txt = str(b.get("noi_dung", ""))
            st.markdown(f"{txt}  :red[*(⚠️ Kiểm tra: {note})*]") if (check_spell and note) else st.write(txt)
    c1, c2, c3 = st.columns(3)
    c1.download_button("📥 Tải file Word (.docx)", make_word(blks, check_spell), "VanBan_NguyenVan.docx")
    c2.download_button("📥 Tải file Excel (.xlsx)", make_excel(blks, check_spell), "VanBan_NguyenVan.xlsx")
    c3.download_button("📥 Tải file PDF (.pdf)", make_pdf(blks, check_spell), "VanBan_NguyenVan.pdf")
