import streamlit as st
import os
import json
import time
import io
import urllib.request
import fitz
import pandas as pd
from docx import Document
from docx.shared import RGBColor
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from openpyxl.styles import PatternFill, Font
from fpdf import FPDF
from google import genai
from google.genai import types
from PIL import Image

st.set_page_config(page_title="Chuyển Ảnh & PDF Bảng Biểu Sang Excel / Word / PDF", page_icon="📄", layout="wide")
st.title("📄 Chuyển Ảnh & PDF Bảng Biểu Viết Tay Sang Excel / Word / PDF")

default_key = st.secrets.get("GEMINI_API_KEY", "") if "GEMINI_API_KEY" in st.secrets else ""
api_key = st.sidebar.text_input("🔑 Mã Gemini API Key:", value=default_key, type="password", help="Nhập mã API Key của bạn nếu chưa cấu hình sẵn trên hệ thống")

with st.sidebar.expander("❓ Chưa có API Key? Xem hướng dẫn (Miễn phí)"):
    st.write("**Cách lấy mã miễn phí trong 1 phút:**")
    st.write("1. Truy cập trang: https://aistudio." + "google" + ".com/app/apikey")
    st.write("2. Đăng nhập bằng tài khoản **Gmail** của bạn.")
    st.write("3. Bấm nút màu xanh **Create API key** (Tạo khóa API).")
    st.write("4. Bấm **Copy** đoạn mã vừa tạo và dán vào ô **🔑 Mã Gemini API Key** ở phía trên.")
    st.caption("*(Lưu ý: Mỗi tài khoản Gmail được Google miễn phí khoảng 1.000 trang mỗi ngày).*")

uploaded_files = st.file_uploader(
    "1. Chọn các file PDF hoặc Ảnh bảng biểu (có thể chọn nhiều file cùng lúc):",
    type=["pdf", "png", "jpg", "jpeg", "webp"],
    accept_multiple_files=True
)

def call_gemini_with_retry(client, img, prompt, status_box):
    models_to_try = ["gemini-3.5-flash-lite", "gemini-3-flash-preview", "gemini-3.5-flash"]
    last_error = None
    for model_name in models_to_try:
        for attempt in range(5):
            try:
                return client.models.generate_content(
                    model=model_name,
                    contents=[img, prompt],
                    config=types.GenerateContentConfig(response_mime_type="application/json", temperature=0.1)
                )
            except Exception as e:
                last_error = e
                err_str = str(e)
                if "503" in err_str or "429" in err_str or "UNAVAILABLE" in err_str or "RESOURCE_EXHAUSTED" in err_str:
                    wait_sec = 5 * (attempt + 1)
                    status_box.warning(f"⏳ Máy chủ bận ({model_name}), tự động thử lại sau {wait_sec}s ({attempt+1}/5)...")
                    time.sleep(wait_sec)
                    continue
                break
    raise last_error

def create_excel_bytes(df, meta_lines):
    output = io.BytesIO()
    start_row = len(meta_lines) + 1 if meta_lines else 0
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, startrow=start_row, sheet_name="DuLieu")
        ws = writer.sheets["DuLieu"]
        for i, line in enumerate(meta_lines):
            ws.cell(row=i + 1, column=1, value=line)
        yellow_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
        red_font = Font(color="9C0006", bold=True)
        warn_col_idx = len(df.columns)
        header_row_excel = start_row + 1
        for row_idx in range(header_row_excel + 1, header_row_excel + len(df) + 1):
            warn_val = ws.cell(row=row_idx, column=warn_col_idx).value
            if warn_val and str(warn_val).strip():
                for col_idx in range(1, warn_col_idx + 1):
                    ws.cell(row=row_idx, column=col_idx).fill = yellow_fill
                ws.cell(row=row_idx, column=warn_col_idx).font = red_font
        for col in ws.columns:
            col_letter = col[0].column_letter
            max_len = max((len(str(cell.value or "")) for cell in col), default=12)
            ws.column_dimensions[col_letter].width = min(max(max_len + 4, 14), 45)
    return output.getvalue()

def create_word_bytes(df, title_text, meta_lines):
    doc = Document()
    doc.add_heading(title_text or "BẢNG TỔNG HỢP DỮ LIỆU", level=1)
    for line in meta_lines:
        doc.add_paragraph(line)
    cols = list(df.columns)
    table = doc.add_table(rows=1, cols=len(cols))
    table.style = "Table Grid"
    hdr_cells = table.rows[0].cells
    for i, col_name in enumerate(cols):
        hdr_cells[i].text = str(col_name)
    for _, row_data in df.iterrows():
        row_cells = table.add_row().cells
        for i, col_name in enumerate(cols):
            row_cells[i].text = str(row_data[col_name] if pd.notna(row_data[col_name]) else "")
        warn_text = str(row_data[cols[-1]] if pd.notna(row_data[cols[-1]]) else "").strip()
        if warn_text:
            xml_str = chr(60) + 'w:shd ' + nsdecls("w") + ' w:fill="FFF2CC"/' + chr(62)
            for cell in row_cells:
                cell._tc.get_or_add_tcPr().append(parse_xml(xml_str))
            for paragraph in row_cells[-1].paragraphs:
                for run in paragraph.runs:
                    run.font.color.rgb = RGBColor(156, 0, 6)
                    run.font.bold = True
    output = io.BytesIO()
    doc.save(output)
    return output.getvalue()

def ensure_vietnamese_font():
    font_path = "DejaVuSans.ttf"
    if not os.path.exists(font_path):
        url = "https://raw." + "githubusercontent.com" + "/matplotlib/matplotlib/main/lib/matplotlib/mpl-data/fonts/ttf/DejaVuSans.ttf"
        urllib.request.urlretrieve(url, font_path)
    return font_path

def create_pdf_bytes(df, title_text, meta_lines):
    font_path = ensure_vietnamese_font()
    pdf = FPDF(orientation="L", unit="mm", format="A4")
    pdf.add_page()
    pdf.add_font("DejaVu", "", font_path)
    pdf.add_font("DejaVu", "B", font_path)
    
    pdf.set_font("DejaVu", "B", 13)
    pdf.cell(0, 10, title_text or "BẢNG TỔNG HỢP DỮ LIỆU", new_x="LMARGIN", new_y="NEXT", align="C")
    
    pdf.set_font("DejaVu", "", 9)
    for line in meta_lines:
        pdf.cell(0, 5, line, new_x="LMARGIN", new_y="NEXT")
    pdf.ln(3)

    cols = list(df.columns)
    num_cols = len(cols)
    usable_width = 277.0
    col_widths = [usable_width / num_cols] * num_cols
    font_size = 8 if num_cols <= 6 else (7 if num_cols <= 9 else 6)
    
    pdf.set_font("DejaVu", "B", font_size)
    pdf.set_fill_color(230, 230, 230)
    with pdf.table(col_widths=col_widths, text_align="LEFT", line_height=5.5) as table:
        hdr_row = table.row()
        for h in cols:
            hdr_row.cell(str(h))
        
        pdf.set_font("DejaVu", "", font_size)
        for _, row_data in df.iterrows():
            warn_text = str(row_data[cols[-1]] if pd.notna(row_data[cols[-1]]) else "").strip()
            row = table.row()
            if warn_text:
                pdf.set_fill_color(255, 242, 204)
            else:
                pdf.set_fill_color(255, 255, 255)
            for i, col_name in enumerate(cols):
                val = str(row_data[col_name] if pd.notna(row_data[col_name]) else "")
                if i == num_cols - 1 and warn_text:
                    pdf.set_text_color(156, 0, 6)
                    row.cell(val)
                    pdf.set_text_color(0, 0, 0)
                else:
                    row.cell(val)
                
    return bytes(pdf.output())

def extract_images_from_uploads(files):
    items = []
    for f in files:
        if f.name.lower().endswith(".pdf"):
            pdf_doc = fitz.open(stream=f.read(), filetype="pdf")
            for page_idx in range(len(pdf_doc)):
                page = pdf_doc[page_idx]
                pix = page.get_pixmap(dpi=150)
                img = Image.open(io.BytesIO(pix.tobytes("png")))
                items.append((f"{f.name} (Trang {page_idx + 1})", img))
        else:
            img = Image.open(f)
            items.append((f.name, img))
    return items

def build_dynamic_dataframe(records, ordered_cols):
    warn_col = "Cảnh báo / Kiểm tra chính tả"
    final_cols = [c for c in ordered_cols if c != warn_col] + [warn_col]
    df = pd.DataFrame(records)
    for c in final_cols:
        if c not in df.columns:
            df[c] = ""
    return df[final_cols]

if st.button("🚀 BẮT ĐẦU TRÍCH XUẤT DỮ LIỆU", type="primary"):
    if not api_key:
        st.error("⚠️ Vui lòng nhập Gemini API Key ở thanh bên trái!")
    elif not uploaded_files:
        st.warning("⚠️ Vui lòng tải lên ít nhất 1 file PDF hoặc Ảnh!")
    else:
        all_records = []
        ordered_columns = []
        doc_title = ""
        meta_lines = []
        progress_bar = st.progress(0)
        status_box = st.empty()
        live_table_box = st.empty()
        processed_count = 0
        total = 0

        try:
            client = genai.Client(api_key=api_key)
            status_box.info("📂 Đang đọc và tách trang các file PDF / Ảnh...")
            pages_to_process = extract_images_from_uploads(uploaded_files)
            total = len(pages_to_process)

            prompt = (
                'Hãy phân tích hình ảnh tài liệu/bảng biểu viết tay hoặc đánh máy này và trích xuất ĐÚNG THEO CẤU TRÚC CỘT GỐC trong hình thành JSON theo định dạng: '
                '{"tieu_de": "Tiêu đề chính của bảng nếu có", "thong_tin_chung": ["Các dòng thông tin đầu trang ngoài bảng nếu có, ví dụ Người dẫn đạc: ..., Ngày tháng: ..."], '
                '"ten_cac_cot": ["Tên chính xác cột 1 trong ảnh", "Tên cột 2", "..."], '
                '"du_lieu": [{"Tên chính xác cột 1 trong ảnh": "giá trị", "Tên cột 2": "giá trị", "canh_bao": "Ghi rõ lỗi chính tả, chữ mờ khó đọc hoặc số liệu bất thường ở dòng này. Để trống nếu bình thường"}]}. '
                'Lưu ý: Giữ nguyên tên các cột đúng như trong ảnh (nếu bảng không có tiêu đề cột thì đặt là Cột 1, Cột 2...), giữ nguyên số 0 ở đầu số điện thoại/mã số.'
            )

            for idx, (item_label, img) in enumerate(pages_to_process):
                status_box.info(f"🔄 Đang xử lý {idx+1}/{total}: **{item_label}**...")
                img.thumbnail((1600, 1600))
                        for idx, (item_label, img) in enumerate(pages_to_process):
                status_box.info(f"🔄 Đang xử lý {idx+1}/{total}: **{item_label}**...")
                img.thumbnail((1600, 1600))
                response = call_gemini_with_retry(client, img, prompt, status_box)
                data = json.loads(response.text)

                if data.get("tieu_de") and not doc_title:
                    doc_title = str(data["tieu_de"]).strip()
                for m in data.get("thong_tin_chung", []):
                    m_str = str(m).strip()
                    if m_str and m_str not in meta_lines:
                        meta_lines.append(m_str)

                for c in data.get("ten_cac_cot", []):
                    c_str = str(c).strip()
                    if c_str and c_str not in ordered_columns:
                        ordered_columns.append(c_str)

                for row in data.get("du_lieu", []):
                    clean_row = {}
                    for k, v in row.items():
                        if k == "canh_bao":
                            clean_row["Cảnh báo / Kiểm tra chính tả"] = v
                        else:
                            k_str = str(k).strip()
                            if k_str not in ordered_columns:
                                ordered_columns.append(k_str)
                            clean_row[k_str] = v
                    all_records.append(clean_row)

                processed_count = idx + 1
                progress_bar.progress(processed_count / total)
                if all_records:
                    live_table_box.dataframe(build_dynamic_dataframe(all_records, ordered_columns), use_container_width=True)

                if idx < total - 1:
                    time.sleep(1.5)

            status_box.success(f"✅ Hoàn tất trích xuất toàn bộ {total}/{total} trang!")

        except Exception as e:
            status_box.error(f"⚠️ Dừng lại tại trang {processed_count + 1}/{total} do lỗi: {e}")

        if all_records:
            live_table_box.empty()
            df = build_dynamic_dataframe(all_records, ordered_columns)
            st.subheader(f"📊 {doc_title or 'Kết quả trích xuất'} ({processed_count}/{total} trang)")
            if meta_lines:
                st.write(" | ".join(meta_lines))
            st.dataframe(df, use_container_width=True)

            col1, col2, col3 = st.columns(3)
            with col1:
                st.download_button("📥 Tải file Excel (.xlsx)", data=create_excel_bytes(df, meta_lines), file_name="KetQua_TrichXuat.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            with col2:
                st.download_button("📥 Tải file Word (.docx)", data=create_word_bytes(df, doc_title, meta_lines), file_name="KetQua_TrichXuat.docx", mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document")
            with col3:
                st.download_button("📥 Tải file PDF (.pdf)", data=create_pdf_bytes(df, doc_title, meta_lines), file_name="KetQua_TrichXuat.pdf", mime="application/pdf")

