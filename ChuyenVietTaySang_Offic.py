import streamlit as st
import os, json, time, io, urllib.request
import pandas as pd
from docx import Document
from docx.shared import RGBColor, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from openpyxl.styles import PatternFill, Font, Alignment
from fpdf import FPDF
from google import genai
from google.genai import types
from PIL import Image

st.set_page_config(page_title="Số Hóa Nguyên Văn Ảnh & PDF Sang Word / Excel / PDF", page_icon="📄", layout="wide")
st.title("📄 Số Hóa Nguyên Văn Tài Liệu (Chữ In + Chữ Viết Tay + Bảng Biểu)")

default_key = st.secrets.get("GEMINI_API_KEY", "") if "GEMINI_API_KEY" in st.secrets else ""
api_key = st.sidebar.text_input("🔑 Mã Gemini API Key:", value=default_key, type="password", help="Nhập mã API Key của bạn nếu chưa cấu hình sẵn trên hệ thống")
check_spell = st.sidebar.checkbox("🔍 Bật tô vàng & ghi chú kiểm tra lỗi chính tả / số liệu bất thường", value=True)

uploaded_files = st.file_uploader("1. Chọn các file ảnh hoặc PDF cần đọc và chép lại nguyên văn:", type=["png", "jpg", "jpeg", "webp", "pdf"], accept_multiple_files=True)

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

def create_word_bytes(blocks, show_notes):
    doc = Document()
    style = doc.styles["Normal"]
    style.font.name = "Times New Roman"
    style.font.size = Pt(12)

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
            cols = b.get("cot", [])
            rows = b.get("hang", [])
            if cols:
                all_cols = cols + (["Kiểm tra / Ghi chú"] if show_notes else [])
                table = doc.add_table(rows=1, cols=len(all_cols))
                table.style = "Table Grid"
                for i, h in enumerate(all_cols):
                    run = table.rows[0].cells[i].paragraphs[0].add_run(str(h))
                    run.bold = True
                for r in rows:
                    row_cells = table.add_row().cells
                    r_vals = r if isinstance(r, list) else [r.get(c, "") for c in cols]
                    for i in range(len(cols)):
                        row_cells[i].text = str(r_vals[i]) if i < len(r_vals) else ""
                    if show_notes:
                        row_note = str(r_vals[len(cols)]) if len(r_vals) > len(cols) else ""
                        row_cells[-1].text = row_note
                        if row_note.strip():
                            xml_str = '<w:shd ' + nsdecls("w") + ' w:fill="FFF2CC"/>'
                            for cell in row_cells:
                                cell._tc.get_or_add_tcPr().append(parse_xml(xml_str))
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
        yellow_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
        header_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
        red_font = Font(color="9C0006", bold=True)
        bold_font = Font(bold=True)

        for b in blocks:
            b_type = b.get("loai", "doan_van")
            note = str(b.get("ghi_chu_loi", "")).strip()
            if b_type == "bang":
                cols = b.get("cot", [])
                rows = b.get("hang", [])
                if cols:
                    all_cols = cols + (["Kiểm tra / Ghi chú"] if show_notes else [])
                    for c_idx, h in enumerate(all_cols, start=1):
                        cell = ws.cell(row=curr_row, column=c_idx, value=str(h))
                        cell.font = bold_font
                        cell.fill = header_fill
                    curr_row += 1
                    for r in rows:
                        r_vals = r if isinstance(r, list) else [r.get(c, "") for c in cols]
                        row_note = str(r_vals[len(cols)]) if len(r_vals) > len(cols) else ""
                        for c_idx in range(len(cols)):
                            val = str(r_vals[c_idx]) if c_idx < len(r_vals) else ""
                            cell = ws.cell(row=curr_row, column=c_idx + 1, value=val)
                            if show_notes and row_note.strip():
                                cell.fill = yellow_fill
                        if show_notes:
                            n_cell = ws.cell(row=curr_row, column=len(cols) + 1, value=row_note)
                            if row_note.strip():
                                n_cell.fill = yellow_fill
                                n_cell.font = red_font
                        curr_row += 1
                    curr_row += 1
            else:
                text = str(b.get("noi_dung", ""))
                cell = ws.cell(row=curr_row, column=1, value=text)
                if b_type == "tieu_de":
                    cell.font = bold_font
                if show_notes and note:
                    n_cell = ws.cell(row=curr_row, column=2, value=f"⚠️ {note}")
                    n_cell.font = red_font
                    n_cell.fill = yellow_fill
                curr_row += 1

        for col in ws.columns:
            max_len = max((len(str(c.value or "")) for c in col), default=12)
            ws.column_dimensions[col[0].column_letter].width = min(max(max_len + 4, 15), 55)
    return output.getvalue()

def ensure_vietnamese_font():
    font_path = "DejaVuSans.ttf"
    if not os.path.exists(font_path):
        font_url = "".join(["https://github.com", "/dejavu-fonts/dejavu-fonts/raw/master/ttf/DejaVuSans.ttf"])
        urllib.request.urlretrieve(font_url, font_path)
    return font_path

def create_pdf_bytes(blocks, show_notes):
    font_path = ensure_vietnamese_font()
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
            cols = b.get("cot", [])
            rows = b.get("hang", [])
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
            text = str(b.get("noi_dung", ""))
            if show_notes and note:
                text += f" [Kiểm tra: {note}]"
            pdf.multi_cell(0, 6, text)
            pdf.ln(1)
    return bytes(pdf.output())

def render_download_buttons(blocks, show_notes):
    c1, c2, c3 = st.columns(3)
