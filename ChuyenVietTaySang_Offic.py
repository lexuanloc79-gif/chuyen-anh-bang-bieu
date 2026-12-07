import streamlit as st
import os, json, time, io, urllib.request
import pandas as pd
from docx import Document
from docx.shared import RGBColor, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from openpyxl.styles import PatternFill, Font
from fpdf import FPDF
from google import genai
from google.genai import types
from PIL import Image

st.set_page_config(page_title="Số Hóa Nguyên Văn Ảnh & PDF Sang Word / Excel / PDF", page_icon="📄", layout="wide")
st.title("📄 Số Hóa Nguyên Văn Tài Liệu (Chữ In + Chữ Viết Tay + Bảng Biểu)")

default_key = st.secrets.get("GEMINI_API_KEY", "") if "GEMINI_API_KEY" in st.secrets else ""
api_key = st.sidebar.text_input("🔑 Mã Gemini API Key:", value=default_key, type="password")
check_spell = st.sidebar.checkbox("🔍 Bật tô vàng & ghi chú kiểm tra lỗi chính tả", value=True)
uploaded_files = st.file_uploader("1. Chọn các file ảnh hoặc PDF cần đọc và chép lại nguyên văn:", type=["png", "jpg", "jpeg", "webp", "pdf"], accept_multiple_files=True)

def call_gemini_with_retry(client, content_part, prompt, status_box):
    models = ["gemini-3.5-flash-lite", "gemini-3-flash-preview", "gemini-3.5-flash"]
    last_error = None
    for model_name in models:
        for attempt in range(5):
            try:
                return client.models.generate_content(
                    model=model_name,
                    contents=[content_part, prompt],
                    config=types.GenerateContentConfig(response_mime_type="application/json", temperature=0.1)
                )
            except Exception as e:
                last_error = e
                if any(k in str(e) for k in ["503", "429", "UNAVAILABLE", "RESOURCE_EXHAUSTED"]):
                    wait_sec = 5 * (attempt + 1)
                    status_box.warning(f"⏳ Máy chủ bận ({model_name}), thử lại sau {wait_sec}s ({attempt+1}/5)...")
                    time.sleep(wait_sec)
                    continue
                break
    raise last_error

def create_word_bytes(blocks, show_notes):
    doc = Document()
    doc.styles["Normal"].font.name = "Times New Roman"
    doc.styles["Normal"].font.size = Pt(12)
    for b in blocks:
        b_type = b.get("loai", "doan_van")
        note = str(b.get("ghi_chu_loi", "")).strip()
        if b_type == "tieu_de":
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = p.add_run(str(b.get("noi_dung", "")))
            run.bold = True
            run.font.size = Pt(13)
        elif b_type == "bang":
            cols, rows = b.get("cot", []), b.get("hang", [])
            if cols:
                all_cols = cols + (["Kiểm tra / Ghi chú"] if show_notes else [])
                table = doc.add_table(rows=1, cols=len(all_cols))
                table.style = "Table Grid"
                for i, h in enumerate(all_cols):
                    table.rows[0].cells[i].paragraphs[0].add_run(str(h)).bold = True
                for r in rows:
                    row_cells = table.add_row().cells
                    r_vals = r if isinstance(r, list) else [r.get(c, "") for c in cols]
                    for i in range(len(cols)):
                        row_cells[i].text = str(r_vals[i]) if i < len(r_vals) else ""
                    if show_notes:
                        row_note = str(r_vals[len(cols)]) if len(r_vals) > len(cols) else ""
                        row_cells[-1].text = row_note
                        if row_note.strip():
                            for cell in row_cells:
                                cell._tc.get_or_add_tcPr().append(parse_xml('<w:shd ' + nsdecls("w") + ' w:fill="FFF2CC"/>'))
                            for run in row_cells[-1].paragraphs[0].runs:
                                run.font.color.rgb = RGBColor(156, 0, 6)
                                run.bold = True
                doc.add_paragraph()
        else:
            p = doc.add_paragraph(str(b.get("noi_dung", "")))
            if show_notes and note:
                r_note = p.add_run(f"  [⚠️ Kiểm tra: {note}]")
                r_note.font.color.rgb = RGBColor(156, 0, 6)
                r_note.italic = True
    output = io.BytesIO()
    doc.save(output)
    return output.getvalue()

def create_excel_bytes(blocks, show_notes):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        ws = writer.book.create_sheet(title="VanBanDayDu")
        if "Sheet" in writer.book.sheetnames:
            del writer.book["Sheet"]
        curr_row = 1
        y_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
        h_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
        r_font, b_font = Font(color="9C0006", bold=True), Font(bold=True)
        for b in blocks:
            b_type = b.get("loai", "doan_van")
            note = str(b.get("ghi_chu_loi", "")).strip()
            if b_type == "bang":
                cols, rows = b.get("cot", []), b.get("hang", [])
                if cols:
                    all_cols = cols + (["Kiểm tra / Ghi chú"] if show_notes else [])
                    for c_idx, h in enumerate(all_cols, start=1):
                        c = ws.cell(row=curr_row, column=c_idx, value=str(h))
                        c.font, c.fill = b_font, h_fill
                    curr_row += 1
                    for r in rows:
                        r_vals = r if isinstance(r, list) else [r.get(c, "") for c in cols]
                        row_note = str(r_vals[len(cols)]) if len(r_vals) > len(cols) else ""
                        for c_idx in range(len(cols)):
                            c = ws.cell(row=curr_row, column=c_idx + 1, value=str(r_vals[c_idx]) if c_idx < len(r_vals) else "")
                            if show_notes and row_note.strip():
                                c.fill = y_fill
                        if show_notes:
                            nc = ws.cell(row=curr_row, column=len(cols) + 1, value=row_note)
                            if row_note.strip():
                                nc.fill, nc.font = y_fill, r_font
                        curr_row += 1
                    curr_row += 1
            else:
                c = ws.cell(row=curr_row, column=1, value=str(b.get("noi_dung", "")))
                if b_type == "tieu_de":
                    c.font = b_font
                if show_notes and note:
                    nc = ws.cell(row=curr_row, column=2, value=f"⚠️ {note}")
                    nc.font, nc.fill = r_font, y_fill
                curr_row += 1
        for col in ws.columns:
            max_len = max((len(str(c.value or "")) for c in col), default=12)
            ws.column_dimensions[col[0].column_letter].width = min(max(max_len + 4, 15), 55)
    return output.getvalue()

def create_pdf_bytes(blocks, show_notes):
    font_path = "DejaVuSans.ttf"
    if not os.path.exists(font_path):
        urllib.request.urlretrieve("https://github.com", font_path)
    pdf = FPDF(orientation="P", unit="mm", format="A4")
    pdf.add_page()
    pdf.add_font("DejaVu", "", font_path)
    pdf.add_font("DejaVu", "B", font_path)
    for b in blocks:
        b_type = b.get("loai", "doan_van")
        note = str(b.get("ghi_chu_loi", "")).strip()
        if b_type == "tieu_de":
            pdf.set_font("DejaVu", "B", 12)
            pdf.multi_cell(0, 7, str(b.get("noi_dung", "")), align="C")
            pdf.ln(1)
        elif b_type == "bang":
            cols, rows = b.get("cot", []), b.get("hang", [])
            if cols:
                all_cols = cols + (["Kiểm tra"] if show_notes else [])
                pdf.set_font("DejaVu", "B", 8)
                pdf.set_fill_color(230, 230, 230)
                with pdf.table(text_align="LEFT", line_height=5) as table:
                    hdr = table.row()
                    for h in all_cols:
                        hdr.cell(str(h))
                    pdf.set_font("DejaVu", "", 8)
                    for r in rows:
                        r_vals = r if isinstance(r, list) else [r.get(c, "") for c in cols]
                        row_note = str(r_vals[len(cols)]) if len(r_vals) > len(cols) else ""
                        row = table.row()
                        pdf.set_fill_color(255, 242, 204) if (show_notes and row_note.strip()) else pdf.set_fill_color(255, 255, 255)
                        for i in range(len(cols)):
                            row.cell(str(r_vals[i]) if i < len(r_vals) else "")
                        if show_notes:
                            if row_note.strip():
                                pdf.set_text_color(156, 0, 6)
                                row.cell(row_note)
                                pdf.set_text_color(0, 0, 0)
                            else:
                                row.cell("")
                pdf.ln(3)
        else:
            pdf.set_font("DejaVu", "", 10)
            text = str(b.get("noi_dung", "")) + (f" [Kiểm tra: {note}]" if (show_notes and note) else "")
            pdf.multi_cell(0, 6, text)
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
            all_blocks = []
            total = len(uploaded_files)
            progress_bar = st.progress(0)
            status_box = st.empty()
