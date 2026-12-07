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

def create_excel_bytes(df, header_info):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, startrow=3, sheet_name="DuLieu")
        ws = writer.sheets["DuLieu"]
        ws["A1"] = f"Người Dẫn Đạc: {header_info['nguoi_dan_dac']}"
        ws["A2"] = f"Người Hiệp Thương: {header_info['nguoi_hiep_thuong']}"
        yellow_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
        red_font = Font(color="9C0006", bold=True)
        for row_idx in range(5, len(df) + 5):
            warn_val = ws.cell(row=row_idx, column=5).value
            if warn_val and str(warn_val).strip():
                for col_idx in range(1, 6):
                    ws.cell(row=row_idx, column=col_idx).fill = yellow_fill
                ws.cell(row=row_idx, column=5).font = red_font
        for col_letter, width in {"A": 15, "B": 35, "C": 15, "D": 25, "E": 45}.items():
            ws.column_dimensions[col_letter].width = width
    return output.getvalue()

def create_word_bytes(rows, header_info):
    doc = Document()
    doc.add_heading("BẢNG TỔNG HỢP DỮ LIỆU ĐẤT ĐAI", level=1)
    doc.add_paragraph(f"Người Dẫn Đạc: {header_info['nguoi_dan_dac']}")
    doc.add_paragraph(f"Người Hiệp Thương: {header_info['nguoi_hiep_thuong']}")
    table = doc.add_table(rows=1, cols=5)
    table.style = "Table Grid"
    hdr_cells = table.rows[0].cells
    for i, h_text in enumerate(["Định Danh", "Chủ SD", "Đất HT", "Ghi chú", "Cảnh báo / Lỗi chính tả"]):
        hdr_cells[i].text = h_text
    for r in rows:
        row_cells = table.add_row().cells
        row_cells[0].text = str(r.get("dinh_danh", ""))
        row_cells[1].text = str(r.get("chu_sd", ""))
        row_cells[2].text = str(r.get("dat_ht", ""))
        row_cells[3].text = str(r.get("ghi_chu", ""))
        warn_text = str(r.get("canh_bao", "")).strip()
        row_cells[4].text = warn_text
        if warn_text:
            xml_str = chr(60) + 'w:shd ' + nsdecls("w") + ' w:fill="FFF2CC"/' + chr(62)
            for cell in row_cells:
                cell._tc.get_or_add_tcPr().append(parse_xml(xml_str))
            for paragraph in row_cells[4].paragraphs:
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

def create_pdf_bytes(rows, header_info):
    font_path = ensure_vietnamese_font()
    pdf = FPDF(orientation="L", unit="mm", format="A4")
    pdf.add_page()
    pdf.add_font("DejaVu", "", font_path)
    pdf.add_font("DejaVu", "B", font_path)
    
    pdf.set_font("DejaVu", "B", 14)
    pdf.cell(0, 10, "BẢNG TỔNG HỢP DỮ LIỆU ĐẤT ĐAI", new_x="LMARGIN", new_y="NEXT", align="C")
    
    pdf.set_font("DejaVu", "", 10)
    pdf.cell(0, 6, f"Người Dẫn Đạc: {header_info['nguoi_dan_dac']}", new_x="LMARGIN", new_y="NEXT")
    pdf.cell(0, 6, f"Người Hiệp Thương: {header_info['nguoi_hiep_thuong']}", new_x="LMARGIN", new_y="NEXT")
    pdf.ln(3)

    col_widths = [30, 65, 30, 62, 90]
    headers = ["Định Danh", "Chủ SD", "Đất HT", "Ghi chú", "Cảnh báo / Lỗi chính tả"]
    
    pdf.set_font("DejaVu", "B", 9)
    pdf.set_fill_color(230, 230, 230)
    with pdf.table(col_widths=col_widths, text_align="LEFT", line_height=6) as table:
        hdr_row = table.row()
        for h in headers:
            hdr_row.cell(h)
        
        pdf.set_font("DejaVu", "", 9)
        for r in rows:
            warn_text = str(r.get("canh_bao", "")).strip()
            row = table.row()
            if warn_text:
                pdf.set_fill_color(255, 242, 204)
            else:
                pdf.set_fill_color(255, 255, 255)
            row.cell(str(r.get("dinh_danh", "")))
            row.cell(str(r.get("chu_sd", "")))
            row.cell(str(r.get("dat_ht", "")))
            row.cell(str(r.get("ghi_chu", "")))
            if warn_text:
                pdf.set_text_color(156, 0, 6)
                row.cell(warn_text)
                pdf.set_text_color(0, 0, 0)
            else:
                row.cell("")
                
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

def build_dataframe(rows):
    df = pd.DataFrame(rows)
    for col in ["dinh_danh", "chu_sd", "dat_ht", "ghi_chu", "canh_bao"]:
        if col not in df.columns:
            df[col] = ""
    df = df[["dinh_danh", "chu_sd", "dat_ht", "ghi_chu", "canh_bao"]]
    df.rename(columns={"dinh_danh": "Định Danh", "chu_sd": "Chủ SD", "dat_ht": "Đất HT", "ghi_chu": "Ghi chú", "canh_bao": "Cảnh báo / Lỗi chính tả"}, inplace=True)
    return df

if st.button("🚀 BẮT ĐẦU TRÍCH XUẤT DỮ LIỆU", type="primary"):
    if not api_key:
        st.error("⚠️ Vui lòng nhập Gemini API Key ở thanh bên trái!")
    elif not uploaded_files:
        st.warning("⚠️ Vui lòng tải lên ít nhất 1 file PDF hoặc Ảnh!")
    else:
        all_rows = []
        header_info = {"nguoi_dan_dac": "", "nguoi_hiep_thuong": ""}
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

            prompt = 'Hãy đọc hình ảnh bảng kê viết tay tiếng Việt này, trích xuất dữ liệu và KIỂM TRA CHÍNH TẢ / DỮ LIỆU BẤT THƯỜNG thành JSON: {"nguoi_dan_dac": "", "nguoi_hiep_thuong": "", "danh_sach": [{"dinh_danh": "", "chu_sd": "", "dat_ht": "", "ghi_chu": "", "canh_bao": "Ghi rõ lỗi chính tả, chữ mờ khó đọc, sai ký hiệu đất hoặc SĐT thiếu/thừa số. Để trống nếu bình thường"}]}. Giữ nguyên số 0 đầu SĐT.'

            for idx, (item_label, img) in enumerate(pages_to_process):
                status_box.info(f"🔄 Đang xử lý {idx+1}/{total}: **{item_label}**...")
                img.thumbnail((1600, 1600))
                response = call_gemini_with_retry(client, img, prompt, status_box)
                data = json.loads(response.text)

                if data.get("nguoi_dan_dac") and not header_info["nguoi_dan_dac"]:
                    header_info["nguoi_dan_dac"] = data["nguoi_dan_dac"]
                if data.get("nguoi_hiep_thuong") and not header_info["nguoi_hiep_thuong"]:
                    header_info["nguoi_hiep_thuong"] = data["nguoi_hiep_thuong"]

                for row in data.get("danh_sach", []):
                    all_rows.append(row)

                processed_count = idx + 1
                progress_bar.progress(processed_count / total)
                if all_rows:
                    live_table_box.dataframe(build_dataframe(all_rows), use_container_width=True)

                if idx < total - 1:
                    time.sleep(1.5)

            status_box.success(f"✅ Hoàn tất trích xuất toàn bộ {total}/{total} trang!")

        except Exception as e:
            status_box.error(f"⚠️ Dừng lại tại trang {processed_count + 1}/{total} do lỗi: {e}")
        if all_rows:
            live_table_box.empty()
            df = build_dataframe(all_rows)
            st.subheader(f"📊 Kết quả trích xuất ({processed_count}/{total} trang)")
            st.write(f"**Người Dẫn Đạc:** {header_info['nguoi_dan_dac']} | **Người Hiệp Thương:** {header_info['nguoi_hiep_thuong']}")
            st.dataframe(df, use_container_width=True)

            col1, col2, col3 = st.columns(3)
            with col1:
                st.download_button("📥 Tải file Excel (.xlsx)", data=create_excel_bytes(df, header_info), file_name="KetQua_DatDai.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            with col2:
                st.download_button("📥 Tải file Word (.docx)", data=create_word_bytes(all_rows, header_info), file_name="KetQua_DatDai.docx", mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document")
            with col3:
                st.download_button("📥 Tải file PDF (.pdf)", data=create_pdf_bytes(all_rows, header_info), file_name="KetQua_DatDai.pdf", mime="application/pdf")
