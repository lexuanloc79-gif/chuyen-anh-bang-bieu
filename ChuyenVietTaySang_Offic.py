import streamlit as st
import os, json, time, io, urllib.request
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
st.title("📄 Chuyển Ảnh & PDF Bảng Biểu Sang Excel / Word / PDF")

default_key = st.secrets.get("GEMINI_API_KEY", "") if "GEMINI_API_KEY" in st.secrets else ""
api_key = st.sidebar.text_input("🔑 Mã Gemini API Key:", value=default_key, type="password", help="Nhập mã API Key của bạn nếu chưa cấu hình sẵn trên hệ thống")
uploaded_files = st.file_uploader("1. Chọn các file ảnh hoặc PDF bảng biểu (có thể chọn nhiều file cùng lúc):", type=["png", "jpg", "jpeg", "webp", "pdf"], accept_multiple_files=True)

def call_gemini_with_retry(client, content_part, prompt, status_box):
    models_to_try = ["gemini-3.5-flash-lite", "gemini-3-flash-preview", "gemini-3.5-flash"]
    last_error = None
    for model_name in models_to_try:
        for attempt in range(5):
            try:
                return client.models.generate_content(
                    model=model_name,
                    contents=[content_part, prompt],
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
        for i, line in enumerate(meta_lines, start=1):
            ws.cell(row=i, column=1, value=line)
        yellow_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
        red_font = Font(color="9C0006", bold=True)
        warn_col = len(df.columns)
        for row_idx in range(start_row + 2, start_row + len(df) + 2):
            warn_val = ws.cell(row=row_idx, column=warn_col).value
            if warn_val and str(warn_val).strip():
                for col_idx in range(1, warn_col + 1):
                    ws.cell(row=row_idx, column=col_idx).fill = yellow_fill
                ws.cell(row=row_idx, column=warn_col).font = red_font
        for col in ws.columns:
            max_len = max((len(str(c.value or "")) for c in col[start_row:]), default=12)
            ws.column_dimensions[col[0].column_letter].width = min(max(max_len + 4, 14), 45)
    return output.getvalue()

def create_word_bytes(df, title, meta_lines):
    doc = Document()
    doc.add_heading(title or "BẢNG TỔNG HỢP DỮ LIỆU", level=1)
    for line in meta_lines:
        doc.add_paragraph(line)
    cols = list(df.columns)
    table = doc.add_table(rows=1, cols=len(cols))
    table.style = "Table Grid"
    for i, h_text in enumerate(cols):
        table.rows[0].cells[i].text = str(h_text)
    for _, r in df.iterrows():
        row_cells = table.add_row().cells
        for i, c in enumerate(cols):
            row_cells[i].text = str(r[c])
        warn_text = str(r[cols[-1]]).strip()
        if warn_text:
            xml_str = '<w:shd ' + nsdecls("w") + ' w:fill="FFF2CC"/>'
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
        font_url = "".join(["https://githubusercontent.com", "dejavu-fonts/dejavu-fonts/master/ttf/DejaVuSans.ttf"])
        urllib.request.urlretrieve(font_url, font_path)
    return font_path

def create_pdf_bytes(df, title, meta_lines):
    font_path = ensure_vietnamese_font()
    pdf = FPDF(orientation="L", unit="mm", format="A4")
    pdf.add_page()
    pdf.add_font("DejaVu", "", font_path)
    pdf.add_font("DejaVu", "B", font_path)
    pdf.set_font("DejaVu", "B", 13)
    pdf.cell(0, 10, title or "BẢNG TỔNG HỢP DỮ LIỆU", new_x="LMARGIN", new_y="NEXT", align="C")
    pdf.set_font("DejaVu", "", 9)
    for line in meta_lines:
        pdf.cell(0, 5, line, new_x="LMARGIN", new_y="NEXT")
    pdf.ln(2)
    cols = list(df.columns)
    pdf.set_font("DejaVu", "B", 8)
    pdf.set_fill_color(230, 230, 230)
    with pdf.table(text_align="LEFT", line_height=5) as table:
        hdr_row = table.row()
        for h in cols:
            hdr_row.cell(str(h))
        pdf.set_font("DejaVu", "", 8)
        for _, r in df.iterrows():
            warn_text = str(r[cols[-1]]).strip()
            row = table.row()
            pdf.set_fill_color(255, 242, 204) if warn_text else pdf.set_fill_color(255, 255, 255)
            for i, c in enumerate(cols):
                if i == len(cols) - 1 and warn_text:
                    pdf.set_text_color(156, 0, 6)
                    row.cell(warn_text)
                    pdf.set_text_color(0, 0, 0)
                else:
                    row.cell(str(r[c]))
    return bytes(pdf.output())

def render_download_buttons(df, title, meta_lines):
    c1, c2, c3 = st.columns(3)
    c1.download_button("📥 Tải file Excel (.xlsx)", create_excel_bytes(df, meta_lines), "KetQua_TrichXuat.xlsx")
    c2.download_button("📥 Tải file Word (.docx)", create_word_bytes(df, title, meta_lines), "KetQua_TrichXuat.docx")
    c3.download_button("📥 Tải file PDF (.pdf)", create_pdf_bytes(df, title, meta_lines), "KetQua_TrichXuat.pdf")

if st.button("🚀 BẮT ĐẦU TRÍCH XUẤT DỮ LIỆU", type="primary"):
    if not api_key:
        st.error("⚠️ Vui lòng nhập Gemini API Key ở thanh bên trái!")
    elif not uploaded_files:
        st.warning("⚠️ Vui lòng tải lên ít nhất 1 file ảnh hoặc PDF!")
    else:
        try:
            client = genai.Client(api_key=api_key)
            all_rows, meta_lines = [], []
            doc_title = ""
            total = len(uploaded_files)
            progress_bar = st.progress(0)
            status_box = st.empty()
            prompt = 'Hãy đọc chính xác toàn bộ nội dung bảng biểu trong ảnh/PDF tiếng Việt này theo đúng cấu trúc thực tế của văn bản (KHÔNG tự ý đổi tên cột hay ép sang mẫu khác). Trả về duy nhất 1 JSON Object (không bọc trong mảng list): {"tieu_de": "Tiêu đề chính của văn bản nếu có", "thong_tin_chung": ["Các dòng thông tin đầu trang như cơ quan, ngày tháng, người dẫn đạc... nếu có"], "du_lieu": [{"Tên cột đúng như trong văn bản 1": "giá trị", "Tên cột 2": "giá trị", "Cảnh báo / Lỗi chính tả": "Ghi rõ lỗi chính tả, chữ mờ, sai định dạng SĐT/CCCD nếu có, để trống nếu bình thường"}]}. Giữ nguyên số 0 ở đầu SĐT, CCCD, mã định danh.'

            for idx, uploaded_file in enumerate(uploaded_files):
                status_box.info(f"🔄 Đang xử lý file {idx+1}/{total}: **{uploaded_file.name}**...")
                if uploaded_file.name.lower().endswith(".pdf"):
                    content_part = types.Part.from_bytes(data=uploaded_file.getvalue(), mime_type="application/pdf")
                else:
                    img = Image.open(uploaded_file)
                    img.thumbnail((1600, 1600))
                    content_part = img

                response = call_gemini_with_retry(client, content_part, prompt, status_box)
                raw_data = json.loads(response.text)
                items = raw_data if isinstance(raw_data, list) else [raw_data]

                for item in items:
                    if not isinstance(item, dict):
                        continue
                    if "du_lieu" in item and isinstance(item["du_lieu"], list):
                        if item.get("tieu_de") and not doc_title:
                            doc_title = str(item["tieu_de"])
                        for m in item.get("thong_tin_chung", []):
                            if m and str(m) not in meta_lines:
                                meta_lines.append(str(m))
                        for row in item["du_lieu"]:
                            if isinstance(row, dict):
                                all_rows.append(row)
                    else:
                        all_rows.append(item)

                progress_bar.progress((idx + 1) / total)
                if idx < total - 1:
                    time.sleep(1.5)

            status_box.success("✅ Hoàn tất trích xuất dữ liệu!")
            df = pd.DataFrame(all_rows).fillna("")
            warn_col = "Cảnh báo / Lỗi chính tả"
            if warn_col not in df.columns:
                df[warn_col] = ""
            other_cols = [c for c in df.columns if c != warn_col]
            df = df[other_cols + [warn_col]]

            st.subheader(f"📊 {doc_title or 'Kết quả trích xuất'}")
            for line in meta_lines:
                st.write(line)
            st.dataframe(df, use_container_width=True)
            render_download_buttons(df, doc_title, meta_lines)
        except Exception as e:
            st.error(f"❌ Có lỗi xảy ra: {e}")

