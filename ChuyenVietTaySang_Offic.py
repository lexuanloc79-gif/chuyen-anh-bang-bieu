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

st.set_page_config(page_title="Số Hóa & Kiểm Tra Văn Bản Thông Minh", page_icon="📄", layout="wide")
st.title("📄 Số Hóa Nguyên Văn & Kiểm Tra Lỗi Tài Liệu (Word / Excel / PDF)")

default_key = st.secrets.get("GEMINI_API_KEY", "") if "GEMINI_API_KEY" in st.secrets else ""
api_key = st.sidebar.text_input("🔑 Mã Gemini API Key:", value=default_key, type="password")
check_spell = st.sidebar.checkbox("🔍 Soi lỗi chính tả, SĐT & trùng lặp (tô vàng ở bản tải về)", value=True)

# --- 1. TÍCH HỢP CHỌN FILE HOẶC CHỤP CAMERA ĐIỆN THOẠI ---
tab_upload, tab_cam = st.tabs(["📁 Tải lên Ảnh / PDF có sẵn", "📸 Chụp trực tiếp bằng Camera"])

with tab_upload:
    uploaded_files = st.file_uploader(
        "Chọn các file ảnh hoặc PDF (văn bản hành chính, biên bản, bảng kê...):",
        type=["png", "jpg", "jpeg", "webp", "pdf"],
        accept_multiple_files=True
    )

with tab_cam:
    if "cam_photos" not in st.session_state:
        st.session_state["cam_photos"] = []
    
    cam_img = st.camera_input("Chụp ảnh tài liệu (hỗ trợ chụp nhiều trang liên tiếp)")
    col_cam1, col_cam2 = st.columns(2)
    if cam_img is not None:
        if col_cam1.button("➕ Lưu ảnh này vào danh sách xử lý", use_container_width=True):
            st.session_state["cam_photos"].append(cam_img)
            st.success(f"Đã lưu! Tổng số ảnh chụp: {len(st.session_state['cam_photos'])}")
    if st.session_state["cam_photos"]:
        if col_cam2.button("🗑️ Xóa tất cả ảnh đã chụp", use_container_width=True):
            st.session_state["cam_photos"] = []
            st.rerun()
        st.caption(f"📋 Đang có **{len(st.session_state['cam_photos'])}** ảnh chụp chờ số hóa.")

# Gộp chung file tải lên và ảnh chụp camera
all_files = list(uploaded_files or []) + st.session_state.get("cam_photos", [])

def call_gemini(client, contents, box):
    last_err = None
    for m in ["gemini-2.5-flash", "gemini-3-flash-preview", "gemini-3.5-flash"]:
        for i in range(5):
            try:
                return client.models.generate_content(
                    model=m,
                    contents=contents,
                    config=types.GenerateContentConfig(response_mime_type="application/json", temperature=0.1)
                )
            except Exception as e:
                last_err = e
                if any(k in str(e) for k in ["503", "429", "UNAVAILABLE", "RESOURCE_EXHAUSTED"]):
                    box.warning(f"⏳ Máy chủ bận ({m}), thử lại sau {5*(i+1)}s ({i+1}/5)...")
                    time.sleep(5 * (i + 1))
                    continue
                break
    raise last_err

def smart_merge_docs(docs_list):
    if not docs_list:
        return []
    merged = []
    for doc in docs_list:
        blocks = doc.get("khoi_noi_dung", [])
        if not blocks:
            continue
        cur_tbl = next((b for b in blocks if b.get("loai") == "bang" and b.get("cot")), None)
        prev_doc = merged[-1] if merged else None
        prev_tbl = next((b for b in prev_doc["khoi_noi_dung"] if b.get("loai") == "bang" and b.get("cot")), None) if prev_doc else None
        if cur_tbl and prev_tbl and [str(c).strip().lower() for c in cur_tbl["cot"]] == [str(c).strip().lower() for c in prev_tbl["cot"]]:
            prev_tbl["hang"].extend(cur_tbl.get("hang", []))
        else:
            merged.append(doc)
    return merged

def make_word(docs, notes):
    doc = Document()
    doc.styles["Normal"].font.name, doc.styles["Normal"].font.size = "Times New Roman", Pt(12)
    for idx, d in enumerate(docs):
        if idx > 0:
            doc.add_page_break()
        for b in d.get("khoi_noi_dung", []):
            t, note = b.get("loai", "doan_van"), str(b.get("ghi_chu_loi", "")).strip()
            if t == "tieu_de":
                p = doc.add_paragraph()
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                r = p.add_run(str(b.get("noi_dung", "")))
                r.bold, r.font.size = True, Pt(13)
            elif t == "bang" and b.get("cot"):
                cols, rows = b["cot"], b.get("hang", [])
                hdrs = cols + (["Kiểm tra / Ghi chú"] if notes else [])
                tbl = doc.add_table(rows=1, cols=len(hdrs))
                tbl.style = "Table Grid"
                for i, h in enumerate(hdrs):
                    tbl.rows[0].cells[i].paragraphs[0].add_run(str(h)).bold = True
                for r in rows:
                    cells = tbl.add_row().cells
                    vals = r if isinstance(r, list) else [r.get(c, "") for c in cols]
                    for i in range(len(cols)):
                        cells[i].text = str(vals[i]) if i < len(vals) else ""
                    if notes:
                        rn = str(vals[len(cols)]) if len(vals) > len(cols) else ""
                        cells[-1].text = rn
                        if rn.strip():
                            for c in cells:
                                c._tc.get_or_add_tcPr().append(parse_xml('<w:shd ' + nsdecls("w") + ' w:fill="FFF2CC"/>'))
                            for run in cells[-1].paragraphs[0].runs:
                                run.font.color.rgb, run.bold = RGBColor(156, 0, 6), True
                doc.add_paragraph()
            else:
                p = doc.add_paragraph(str(b.get("noi_dung", "")))
                if notes and note:
                    for run in p.runs:
                        run.font.highlight_color = 7
                    rn = p.add_run(f"  [⚠️ Kiểm tra: {note}]")
                    rn.font.color.rgb, rn.italic = RGBColor(156, 0, 6), True
    out = io.BytesIO()
    doc.save(out)
    return out.getvalue()

def make_excel(docs, notes):
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as w:
        yf, hf = PatternFill("solid", start_color="FFF2CC", end_color="FFF2CC"), PatternFill("solid", start_color="D9E1F2", end_color="D9E1F2")
        rf, bf = Font(color="9C0006", bold=True), Font(bold=True)
        for idx, d in enumerate(docs, 1):
            ws = w.book.create_sheet(f"TaiLieu_{idx}")
            row_i = 1
            for b in d.get("khoi_noi_dung", []):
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
                        c.fill = yf
                        nc = ws.cell(row_i, 2, f"⚠️ {note}")
                        nc.font, nc.fill = rf, yf
                    row_i += 1
            for col in ws.columns:
                ws.column_dimensions[col[0].column_letter].width = min(max(max((len(str(c.value or "")) for c in col), default=12) + 4, 15), 55)
        if "Sheet" in w.book.sheetnames:
            del w.book["Sheet"]
    return out.getvalue()

# --- 2. SỬA LỖI TẢI FONT & XUẤT PDF AN TOÀN ---
def get_unicode_font():
    fp = "DejaVuSans.ttf"
    if not os.path.exists(fp):
        urls = [
            "https://github.com",
            "https://githubusercontent.com"
        ]
        for u in urls:
            try:
                urllib.request.urlretrieve(u, fp)
                if os.path.exists(fp) and os.path.getsize(fp) > 10000:
                    return fp
            except Exception:
                continue
        return None
    return fp

def make_pdf(docs, notes):
    fp = get_unicode_font()
    pdf = FPDF("P", "mm", "A4")
    if fp:
        pdf.add_font("DejaVu", "", fp)
        pdf.add_font("DejaVu", "B", fp)
        font_name = "DejaVu"
    else:
        font_name = "Helvetica"  # Dự phòng nếu máy chủ bị chặn tải từ GitHub

    for d in docs:
        pdf.add_page()
        for b in d.get("khoi_noi_dung", []):
            t, note = b.get("loai", "doan_van"), str(b.get("ghi_chu_loi", "")).strip()
            if t == "tieu_de":
                pdf.set_font(font_name, "B", 12)
                pdf.multi_cell(0, 7, str(b.get("noi_dung", "")), align="C")
                pdf.ln(1)
            elif t == "bang" and b.get("cot"):
                cols, rows = b["cot"], b.get("hang", [])
                hdrs = cols + (["Kiểm tra"] if notes else [])
                pdf.set_font(font_name, "B", 8)
                pdf.set_fill_color(230, 230, 230)
                with pdf.table(text_align="LEFT", line_height=5) as tbl:
