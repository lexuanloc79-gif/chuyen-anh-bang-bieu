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
with st.sidebar.expander("💡 Hướng dẫn lấy mã Gemini API Key miễn phí"):
    st.markdown(
        "1. Truy cập [Google AI Studio](https://google.com) và đăng nhập tài khoản Google.\n"
        "2. Nhấn nút **Create API key** (Tạo khóa API).\n"
        "3. Sao chép đoạn mã bắt đầu bằng `AIza...` và dán vào ô phía trên."
    )
check_spell = st.sidebar.checkbox("🔍 Soi lỗi chính tả, SĐT & trùng lặp (tô vàng ở bản tải về)", value=True)

uploaded_files = st.file_uploader(
    "1. Chọn các file ảnh hoặc PDF (văn bản hành chính, biên bản, bảng kê...):",
    type=["png", "jpg", "jpeg", "webp", "pdf"],
    accept_multiple_files=True
)

if "cam_photos" not in st.session_state:
    st.session_state["cam_photos"] = []

with st.expander("📸 Hoặc chụp ảnh tài liệu trực tiếp bằng Camera (Điện thoại / Laptop)", expanded=False):
    cam_img = st.camera_input("Căn thẳng trang giấy, đủ sáng rồi bấm chụp")
    c_add, c_clr = st.columns([3, 1])
    if cam_img and c_add.button("➕ Lưu ảnh này vào danh sách xử lý", use_container_width=True):
        st.session_state["cam_photos"].append(cam_img)
        st.success(f"Đã lưu! Hiện có {len(st.session_state['cam_photos'])} ảnh chụp từ camera.")
    if st.session_state["cam_photos"] and c_clr.button("🗑️ Xóa ảnh chụp", use_container_width=True):
        st.session_state["cam_photos"] = []
        st.rerun()

def call_gemini(client, contents, box):
    last_err = None
    for m in ["gemini-2.5-flash", "gemini-2.5-flash-lite", "gemini-3-flash-preview", "gemini-3.5-flash"]:
        for i in range(3):
            try:
                return client.models.generate_content(model=m, contents=contents, config=types.GenerateContentConfig(response_mime_type="application/json", temperature=0.1))
            except Exception as e:
                last_err = e
                err_s = str(e)
                if "PerDay" in err_s or "free_tier_requests" in err_s or "404" in err_s:
                    break
                if any(k in err_s for k in ["503", "429", "UNAVAILABLE", "RESOURCE_EXHAUSTED"]):
                    box.warning(f"⏳ Máy chủ bận ({m}), thử lại sau {5*(i+1)}s ({i+1}/3)...")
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

def make_pdf(docs, notes):
    fp = "DejaVuSans.ttf"
    if not os.path.exists(fp):
        urllib.request.urlretrieve("".join(["https://githubusercontent.com", "dejavu-fonts/dejavu-fonts/master/ttf/DejaVuSans.ttf"]), fp)
    pdf = FPDF("P", "mm", "A4")
    pdf.add_font("DejaVu", "", fp)
    pdf.add_font("DejaVu", "B", fp)
    for d in docs:
        pdf.add_page()
        for b in d.get("khoi_noi_dung", []):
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
                if notes and note:
                    pdf.set_fill_color(255, 242, 204)
                    pdf.multi_cell(0, 6, f"{b.get('noi_dung', '')} [⚠️ {note}]", fill=True)
                else:
                    pdf.multi_cell(0, 6, str(b.get("noi_dung", "")))
                pdf.ln(1)
    return bytes(pdf.output())

def audit_docs(client, docs, box):
    audited_docs = []
    for idx, d in enumerate(docs, 1):
        box.info(f"🔍 Bước 2/2: Đang soi từng chữ & số liệu của Tài liệu {idx}/{len(docs)}...")
        audit_prompt = (
            "Bạn là biên tập viên chính tả và chuyên gia thẩm định hồ sơ đất đai tiếng Việt cực kỳ khắt khe. "
            "Hãy rà soát từng từ, từng con số trong JSON tài liệu dưới đây và điền chi tiết TẤT CẢ lỗi phát hiện được vào trường 'ghi_chu_loi' (với đoạn văn/tiêu đề) hoặc phần tử cuối cùng của mỗi hàng (với bảng biểu — đảm bảo độ dài mỗi hàng bằng số cột + 1). "
            "BẮT BUỘC soi kỹ 5 lỗi sau:\n"
            "1. Lỗi chính tả tiếng Việt: sai dấu hỏi/ngã, sai phụ âm đầu (l/n, s/x, tr/ch, r/d/gi, c/k/q), viết thiếu dấu (ví dụ 'Hoc -> Học', 'đắt -> đất'), lặp từ, sai ngữ pháp hoặc từ ngữ tối nghĩa.\n"
            "2. Trùng lặp dữ liệu: trùng mã định danh / số thửa / STT trong cùng bảng (ghi rõ 'Trùng mã ... phía trên').\n"
            "3. Số điện thoại: SĐT di động VN phải đủ 10 số và đúng đầu số phổ biến 03, 05, 07, 08, 09 (báo rõ nếu thừa/thiếu số, sai đầu số như 099, hoặc thiếu SĐT).\n"
            "4. CCCD & Ký hiệu đất: CCCD phải đủ 12 số (bắt đầu bằng 0), mã loại đất đúng quy định (ONT, ODT, CLN, LUC, BHK, HNK, NTS, RSX...).\n"
            "5. GIỮ NGUYÊN 100% nội dung gốc trong 'noi_dung' và các cột dữ liệu, chỉ ghi lỗi vào trường ghi chú (để trống \"\" nếu hoàn toàn đúng).\n"
            "Dữ liệu cần kiểm tra:\n" + json.dumps(d, ensure_ascii=False)
        )
        res = call_gemini(client, [audit_prompt], box)
        parsed = json.loads(res.text)
        audited_docs.append(parsed if (isinstance(parsed, dict) and "khoi_noi_dung" in parsed) else d)
    return audited_docs

if st.button("🚀 BẮT ĐẦU SỐ HÓA & KIỂM TRA VĂN BẢN", type="primary"):
    all_inputs = list(uploaded_files or []) + st.session_state.get("cam_photos", [])
    if not api_key:
        st.error("⚠️ Vui lòng nhập Gemini API Key ở thanh bên trái!")
    elif not all_inputs:
        st.warning("⚠️ Vui lòng tải lên ít nhất 1 file hoặc chụp ảnh từ Camera!")
    else:
        try:
            client = genai.Client(api_key=api_key)
            raw_docs, total = [], len(all_inputs)
            pbar, box = st.progress(0), st.empty()
            prompt = 'Hãy đọc NGUYÊN VĂN 100% tài liệu/hình ảnh tiếng Việt này và tái tạo đúng bố cục thực tế của nó: phần nào là tiêu đề/quốc hiệu thì ghi loai="tieu_de", phần nào là đoạn văn bản hành chính/lời văn/chữ ký (cả chữ in lẫn chữ viết tay) thì ghi loai="doan_van", CHỈ phần nào thực sự là khung bảng kẻ cột mới ghi loai="bang". TUYỆT ĐỐI KHÔNG biến đoạn văn thành bảng. Giữ nguyên lỗi chính tả gốc và số 0 đầu SĐT/CCCD. Trả về JSON: {"khoi_noi_dung": [{"loai": "tieu_de", "noi_dung": "...", "ghi_chu_loi": ""}, {"loai": "doan_van", "noi_dung": "...", "ghi_chu_loi": ""}, {"loai": "bang", "cot": ["Cột 1", "Cột 2"], "hang": [["giá trị 1", "giá trị 2", ""]]}]}'
            for idx, f in enumerate(all_inputs):
                fname = getattr(f, "name", f"Camera_{idx+1}.jpg")
                box.info(f"🔄 Bước 1/2: Đang đọc nguyên văn tài liệu {idx+1}/{total}: **{fname}**...")
                part = types.Part.from_bytes(data=f.getvalue(), mime_type="application/pdf") if fname.lower().endswith(".pdf") else Image.open(f)
                if not isinstance(part, types.Part):
                    part.thumbnail((2000, 2000))
                res = call_gemini(client, [part, prompt], box)
                raw = json.loads(res.text)
                items = raw if isinstance(raw, list) else [raw]
                for it in items:
                    if isinstance(it, dict) and "khoi_noi_dung" in it:
                        raw_docs.append({"ten_file": fname, "khoi_noi_dung": it["khoi_noi_dung"]})
                pbar.progress((idx + 1) / total)
                if idx < total - 1:
                    time.sleep(1.5)
            final_docs = smart_merge_docs(raw_docs)
            if check_spell and final_docs:
                final_docs = audit_docs(client, final_docs, box)
            st.session_state["smart_docs"] = final_docs
            box.success("✅ Hoàn tất số hóa nguyên văn & kiểm tra lỗi!")
        except Exception as e:
            st.error(f"❌ Có lỗi xảy ra: {e}")

if st.session_state.get("smart_docs"):
    docs = st.session_state["smart_docs"]
    c1, c2, c3 = st.columns(3)
    c1.download_button("📥 Tải file Word chuẩn văn bản (.docx)", make_word(docs, check_spell), "TaiLieu_Chuan.docx", use_container_width=True)
    c2.download_button("📥 Tải file Excel (.xlsx)", make_excel(docs, check_spell), "TaiLieu_Chuan.xlsx", use_container_width=True)
    c3.download_button("📥 Tải file PDF (.pdf)", make_pdf(docs, check_spell), "TaiLieu_Chuan.pdf", use_container_width=True)

    err_summary = []
    for i, d in enumerate(docs, 1):
        for b in d.get("khoi_noi_dung", []):
            if b.get("loai") == "bang" and b.get("cot"):
                cols = b["cot"]
                for r in b.get("hang", []):
                    vals = r if isinstance(r, list) else [r.get(c, "") for c in cols]
                    rn = str(vals[len(cols)]).strip() if len(vals) > len(cols) else ""
