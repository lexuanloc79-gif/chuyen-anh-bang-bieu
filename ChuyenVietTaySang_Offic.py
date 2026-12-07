import streamlit as st
import os, json, time, io, urllib.request
import pandas as pd
from docx import Document
from docx.shared import RGBColor, Pt
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from openpyxl.styles import PatternFill, Font
from fpdf import FPDF
from google import genai
from google.genai import types
from PIL import Image

st.set_page_config(page_title="Trích Xuất & Kiểm Tra Bảng Biểu", page_icon="📄", layout="wide")
st.title("📄 Chuyển Ảnh & PDF Bảng Biểu Sang Excel / Word / PDF")

default_key = st.secrets.get("GEMINI_API_KEY", "") if "GEMINI_API_KEY" in st.secrets else ""
api_key = st.sidebar.text_input("🔑 Mã Gemini API Key:", value=default_key, type="password")
check_spell = st.sidebar.checkbox("🔍 Soi lỗi chính tả, SĐT & trùng lặp (tô vàng ở bản tải về)", value=True)
uploaded_files = st.file_uploader("1. Chọn các file ảnh hoặc PDF bảng biểu (có thể chọn nhiều file cùng lúc):", type=["png", "jpg", "jpeg", "webp", "pdf"], accept_multiple_files=True)

def call_gemini(client, part, prompt, box):
    last_err = None
    for m in ["gemini-3.5-flash-lite", "gemini-3-flash-preview", "gemini-3.5-flash"]:
        for i in range(5):
            try:
                return client.models.generate_content(model=m, contents=[part, prompt], config=types.GenerateContentConfig(response_mime_type="application/json", temperature=0.1))
            except Exception as e:
                last_err = e
                if any(k in str(e) for k in ["503", "429", "UNAVAILABLE", "RESOURCE_EXHAUSTED"]):
                    box.warning(f"⏳ Máy chủ bận ({m}), thử lại sau {5*(i+1)}s ({i+1}/5)...")
                    time.sleep(5 * (i + 1))
                    continue
                break
    raise last_err

def make_excel(df, meta_lines, notes):
    out = io.BytesIO()
    start_r = len(meta_lines) + 1 if meta_lines else 0
    with pd.ExcelWriter(out, engine="openpyxl") as w:
        df.to_excel(w, index=False, startrow=start_r, sheet_name="DuLieu")
        ws = w.sheets["DuLieu"]
        for i, line in enumerate(meta_lines, 1):
            ws.cell(i, 1, line).font = Font(bold=True)
        yf, rf = PatternFill("solid", start_color="FFF2CC", end_color="FFF2CC"), Font(color="9C0006", bold=True)
        warn_col = len(df.columns)
        for r_idx in range(start_r + 2, start_r + len(df) + 2):
            w_val = ws.cell(r_idx, warn_col).value
            if notes and w_val and str(w_val).strip():
                for c_idx in range(1, warn_col + 1):
                    ws.cell(r_idx, c_idx).fill = yf
                ws.cell(r_idx, warn_col).font = rf
        for col in ws.columns:
            ws.column_dimensions[col[0].column_letter].width = min(max(max((len(str(c.value or "")) for c in col[start_r:]), default=12) + 4, 14), 48)
    return out.getvalue()

def make_word(df, title, meta_lines, notes):
    doc = Document()
    doc.styles["Normal"].font.name, doc.styles["Normal"].font.size = "Times New Roman", Pt(11)
    doc.add_heading(title or "BẢNG TỔNG HỢP DỮ LIỆU", level=1)
    for line in meta_lines:
        doc.add_paragraph(line)
    cols = list(df.columns)
    tbl = doc.add_table(rows=1, cols=len(cols))
    tbl.style = "Table Grid"
    for i, h in enumerate(cols):
        tbl.rows[0].cells[i].paragraphs[0].add_run(str(h)).bold = True
    for _, r in df.iterrows():
        cells = tbl.add_row().cells
        for i, c in enumerate(cols):
            cells[i].text = str(r[c])
        w_txt = str(r[cols[-1]]).strip()
        if notes and w_txt:
            for c in cells:
                c._tc.get_or_add_tcPr().append(parse_xml('<w:shd ' + nsdecls("w") + ' w:fill="FFF2CC"/>'))
            for run in cells[-1].paragraphs[0].runs:
                run.font.color.rgb, run.bold = RGBColor(156, 0, 6), True
    out = io.BytesIO()
    doc.save(out)
    return out.getvalue()
def make_pdf(df, title, meta_lines, notes):
    fp = "DejaVuSans.ttf"
    if not os.path.exists(fp):
        urllib.request.urlretrieve("".join(["https://github.com", "dejavu-fonts/raw/master/ttf/DejaVuSans.ttf"]), fp)
    pdf = FPDF("L", "mm", "A4")
    pdf.add_page()
    pdf.add_font("DejaVu", "", fp)
    pdf.add_font("DejaVu", "B", fp)
    pdf.set_font("DejaVu", "B", 13)
    pdf.cell(0, 9, title or "BẢNG TỔNG HỢP DỮ LIỆU", new_x="LMARGIN", new_y="NEXT", align="C")
    pdf.set_font("DejaVu", "", 9)
    for line in meta_lines:
        pdf.cell(0, 5, line, new_x="LMARGIN", new_y="NEXT")
    pdf.ln(2)
    cols = list(df.columns)
    pdf.set_font("DejaVu", "B", 8)
    pdf.set_fill_color(230, 230, 230)
    with pdf.table(text_align="LEFT", line_height=5) as tbl:
        hr = tbl.row()
        for h in cols:
            hr.cell(str(h))
        pdf.set_font("DejaVu", "", 8)
        for _, r in df.iterrows():
            w_txt = str(r[cols[-1]]).strip()
            row = tbl.row()
            pdf.set_fill_color(255, 242, 204) if (notes and w_txt) else pdf.set_fill_color(255, 255, 255)
            for i, c in enumerate(cols):
                if notes and i == len(cols) - 1 and w_txt:
                    pdf.set_text_color(156, 0, 6)
                    row.cell(w_txt)
                    pdf.set_text_color(0, 0, 0)
                else:
                    row.cell(str(r[c]))
    return bytes(pdf.output())

def audit_table_rows(client, rows, box):
    box.info("🔍 Bước 2/2: Đang rà soát lỗi chính tả, SĐT, CCCD, ký hiệu đất và kiểm tra trùng mã...")
    audit_prompt = (
        "Bạn là chuyên gia thẩm định hồ sơ đất đai và rà soát chính tả tiếng Việt cực kỳ khắt khe. "
        "Hãy kiểm tra toàn bộ danh sách các dòng dưới đây và cập nhật cột 'Cảnh báo / Lỗi chính tả' cho từng dòng (nếu bình thường thì để trống \"\"). "
        "BẮT BUỘC kiểm tra kỹ 5 điểm sau:\n"
        "1. Trùng mã / Định danh: Nếu mã định danh hoặc số thửa bị trùng lặp với dòng khác phía trên, ghi rõ 'Định danh trùng [mã] phía trên'.\n"
        "2. Số điện thoại: SĐT di động VN phải đủ 10 số và đúng đầu số phổ biến (03, 05, 07, 08, 09). Báo rõ nếu thiếu/thừa số (ví dụ: 'SĐT có 11 chữ số'), sai đầu số (ví dụ: 'đầu số 099 không chuẩn'), hoặc để trống SĐT.\n"
        "3. Lỗi chính tả & chữ viết tay: Soi từng tên người, tên địa danh, ghi chú; báo rõ từ viết sai chính tả/thiếu dấu (ví dụ: 'Hoc -> Học', 'Hoờ -> Hờ'), chữ viết đè gạch xóa, hoặc chữ mờ khó đọc.\n"
        "4. Ký hiệu loại đất & CCCD: Kiểm tra mã đất (ONT, ODT, CLN, LUC, BHK, HNK, NTS, RSX...); báo nếu ký hiệu lạ/viết sai hoặc CCCD không đủ 12 số.\n"
        "5. Giữ nguyên 100% giá trị các cột dữ liệu gốc, chỉ điền kết quả kiểm tra vào cột 'Cảnh báo / Lỗi chính tả'. Trả về JSON: {\"du_lieu\": [...]}\n"
        f"Dữ liệu cần rà soát:\n{json.dumps({'du_lieu': rows}, ensure_ascii=False)}"
    )
    res = call_gemini(client, "Thẩm định dữ liệu bảng biểu", audit_prompt, box)
    audited = json.loads(res.text)
    if isinstance(audited, dict) and isinstance(audited.get("du_lieu"), list):
        return audited["du_lieu"]
    return rows

if st.button("🚀 BẮT ĐẦU TRÍCH XUẤT & KIỂM TRA DỮ LIỆU", type="primary"):
    if not api_key:
        st.error("⚠️ Vui lòng nhập Gemini API Key ở thanh bên trái!")
    elif not uploaded_files:
        st.warning("⚠️ Vui lòng tải lên ít nhất 1 file ảnh hoặc PDF!")
    else:
        try:
            client = genai.Client(api_key=api_key)
            all_rows, meta_lines, doc_title = [], [], ""
            total = len(uploaded_files)
            pbar, box = st.progress(0), st.empty()
            prompt = 'Hãy đọc chính xác toàn bộ nội dung bảng biểu và thông tin đầu trang trong ảnh/PDF tiếng Việt này theo đúng cấu trúc thực tế của văn bản (tự động nhận diện đúng tên các cột của văn bản, ví dụ Định Danh, Chủ SD, Đất HT, Ghi chú...; KHÔNG tự ý sửa lỗi chính tả gốc, giữ nguyên số 0 đầu SĐT/CCCD/mã số). Trả về duy nhất 1 JSON Object: {"tieu_de": "Tiêu đề văn bản nếu có", "thong_tin_chung": ["Các dòng thông tin đầu trang như Người Dẫn Đạc: ..., Người Hiệp Thương: ..."], "du_lieu": [{"Tên cột 1": "giá trị", "Tên cột 2": "giá trị", "Cảnh báo / Lỗi chính tả": ""}]}'
            for idx, f in enumerate(uploaded_files):
                box.info(f"🔄 Bước 1/2: Đang trích xuất file {idx+1}/{total}: **{f.name}**...")
                part = types.Part.from_bytes(data=f.getvalue(), mime_type="application/pdf") if f.name.lower().endswith(".pdf") else Image.open(f)
                if not isinstance(part, types.Part):
                    part.thumbnail((2000, 2000))
                res = call_gemini(client, part, prompt, box)
                raw = json.loads(res.text)
                items = raw if isinstance(raw, list) else [raw]
                for it in items:
                    if not isinstance(it, dict):
                        continue
                    if "du_lieu" in it and isinstance(it["du_lieu"], list):
                        if it.get("tieu_de") and not doc_title:
                            doc_title = str(it["tieu_de"])
                        for m in it.get("thong_tin_chung", []):
                            if m and str(m) not in meta_lines:
                                meta_lines.append(str(m))
                        all_rows.extend([r for r in it["du_lieu"] if isinstance(r, dict)])
                    else:
                        all_rows.append(it)
                pbar.progress((idx + 1) / total)
                if idx < total - 1:
                    time.sleep(1.5)
            if check_spell and all_rows:
                all_rows = audit_table_rows(client, all_rows, box)
            df = pd.DataFrame(all_rows).fillna("")
            w_col = "Cảnh báo / Lỗi chính tả"
            if w_col not in df.columns:
                df[w_col] = ""
            other_cols = [c for c in df.columns if c != w_col]
            df = df[other_cols + ([w_col] if check_spell else [])]
            st.session_state["res_data"] = {"df": df, "title": doc_title, "meta": meta_lines}
            box.success("✅ Hoàn tất trích xuất và kiểm tra dữ liệu!")
        except Exception as e:
            st.error(f"❌ Có lỗi xảy ra: {e}")

if st.session_state.get("res_data"):
    rd = st.session_state["res_data"]
    df_show, t_show, m_show = rd["df"], rd["title"], rd["meta"]
    st.subheader(f"📊 {t_show or 'Kết quả trích xuất'}")
    if m_show:
        st.write(" | ".join(m_show))
    st.dataframe(df_show, use_container_width=True)
    c1, c2, c3 = st.columns(3)
    c1.download_button("📥 Tải file Excel (.xlsx)", make_excel(df_show, m_show, check_spell), "KetQua_TrichXuat.xlsx", use_container_width=True)
    c2.download_button("📥 Tải file Word (.docx)", make_word(df_show, t_show, m_show, check_spell), "KetQua_TrichXuat.docx", use_container_width=True)
    c3.download_button("📥 Tải file PDF (.pdf)", make_pdf(df_show, t_show, m_show, check_spell), "KetQua_TrichXuat.pdf", use_container_width=True)
