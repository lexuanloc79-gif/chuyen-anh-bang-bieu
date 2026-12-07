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

st.set_page_config(page_title="Số Hóa Nguyên Văn Ảnh & PDF", page_icon="📄", layout="wide")
st.title("📄 Số Hóa Nguyên Văn Tài Liệu (Chữ In + Chữ Viết Tay + Bảng Biểu)")

default_key = st.secrets.get("GEMINI_API_KEY", "") if "GEMINI_API_KEY" in st.secrets else ""
api_key = st.sidebar.text_input("🔑 Mã Gemini API Key:", value=default_key, type="password")
check_spell = st.sidebar.checkbox("🔍 Bật tô vàng & ghi chú kiểm tra lỗi chính tả", value=True)
merge_same = st.sidebar.checkbox("🔗 Tự động gộp các trang / văn bản giống nhau", value=True)
uploaded_files = st.file_uploader("1. Chọn các file ảnh hoặc PDF cần đọc nguyên văn:", type=["png", "jpg", "jpeg", "webp", "pdf"], accept_multiple_files=True)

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

def merge_similar_blocks(blocks):
    merged = []
    seen_texts = set()
    for b in blocks:
        t = b.get("loai", "doan_van")
        if t == "bang" and b.get("cot"):
            cols = [str(c).strip() for c in b["cot"]]
            norm_cols = [c.lower() for c in cols]
            prev_tbl = next((x for x in reversed(merged) if x.get("loai") == "bang"), None)
            if prev_tbl and [str(c).strip().lower() for c in prev_tbl.get("cot", [])] == norm_cols:
                prev_tbl["hang"].extend(b.get("hang", []))
            else:
                merged.append({"loai": "bang", "cot": cols, "hang": list(b.get("hang", []))})
        else:
            txt = str(b.get("noi_dung", "")).strip()
            if not txt:
                continue
            key = txt.lower()
            if key not in seen_texts:
                seen_texts.add(key)
                merged.append(b)
    return merged

def make_word(blocks, notes):
    doc = Document()
    doc.styles["Normal"].font.name, doc.styles["Normal"].font.size = "Times New Roman", Pt(12)
    for b in blocks:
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
                rn = p.add_run(f"  [⚠️ Kiểm tra: {note}]")
                rn.font.color.rgb, rn.italic = RGBColor(156, 0, 6), True
    out = io.BytesIO()
    doc.save(out)
    return out.getvalue()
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

def deep_audit_blocks(client, blocks, box):
    box.info("🔍 Bước 2/2: Đang rà soát siêu kỹ lỗi chính tả, dấu câu, SĐT, CCCD và ký hiệu đất đai...")
    audit_prompt = (
        "Bạn là chuyên gia rà soát chính tả và thẩm định hồ sơ đất đai tiếng Việt cực kỳ khắt khe. "
        "Hãy kiểm tra từng từ, từng con số trong JSON dữ liệu dưới đây và điền chi tiết mọi lỗi phát hiện được vào trường 'ghi_chu_loi' (với đoạn văn) hoặc phần tử cuối cùng của mỗi hàng (với bảng biểu). "
        "Các tiêu chí BẮT BUỘC phải soi kỹ:\n"
        "1. Lỗi chính tả tiếng Việt: sai dấu thanh (hỏi/ngã), sai phụ âm (l/n, s/x, tr/ch, r/d/gi, c/k/q), viết sai tên đơn vị hành chính, từ viết tắt tối nghĩa hoặc chữ mờ không chắc chắn.\n"
        "2. Lỗi số điện thoại: SĐT di động VN phải đủ 10 số và bắt đầu bằng 03, 05, 07, 08, 09; báo rõ nếu thiếu số, thừa số hoặc sai đầu số.\n"
        "3. Lỗi CCCD/CMND: CCCD phải đủ 12 chữ số (bắt đầu bằng 0), CMND cũ 9 số; báo rõ nếu thiếu/thừa chữ số.\n"
        "4. Lỗi ký hiệu loại đất & diện tích: Kiểm tra mã đất theo Luật Đất đai (ONT, ODT, CLN, LUC, LUK, BHK, HNK, RSX, RPH, NTS, DGT, DTL...); báo rõ nếu ký hiệu lạ hoặc diện tích viết sai định dạng.\n"
        "5. Yêu cầu: GIỮ NGUYÊN 100% nội dung gốc đã trích xuất, chỉ bổ sung chi tiết lỗi vào cột/trường ghi chú (ví dụ: 'Sai chính tả: \"thửa đắt\" -> \"thửa đất\"; SĐT thiếu 1 số (9 số)'). Nếu hoàn toàn chuẩn xác thì để trống \"\".\n"
        f"Dữ liệu cần rà soát:\n{json.dumps({'khoi_noi_dung': blocks}, ensure_ascii=False)}"
    )
    res = call_gemini(client, "Rà soát lỗi chuyên sâu", audit_prompt, box)
    audited = json.loads(res.text)
    if isinstance(audited, dict) and "khoi_noi_dung" in audited:
        return audited["khoi_noi_dung"]
    return blocks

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
            prompt = 'Hãy đọc và chép lại NGUYÊN VĂN 100% toàn bộ nội dung trong tài liệu/hình ảnh tiếng Việt này theo đúng thứ tự từ trên xuống dưới (bao gồm CẢ chữ đánh máy lẫn chữ viết tay, quốc hiệu, tiêu đề, căn cứ, nội dung, bảng biểu và chữ ký). Giữ nguyên cả các lỗi chính tả gốc nếu người viết viết sai để bước sau kiểm tra, giữ nguyên số 0 ở đầu SĐT/CCCD. Trả về JSON: {"khoi_noi_dung": [{"loai": "tieu_de", "noi_dung": "Tiêu đề / Quốc hiệu", "ghi_chu_loi": ""}, {"loai": "doan_van", "noi_dung": "Nguyên văn đoạn chữ in hoặc viết tay", "ghi_chu_loi": ""}, {"loai": "bang", "cot": ["Cột 1", "Cột 2"], "hang": [["giá trị 1", "giá trị 2", ""]]}]}'
            for idx, f in enumerate(uploaded_files):
                box.info(f"🔄 Bước 1/2: Đang đọc nguyên văn file {idx+1}/{total}: **{f.name}**...")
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
            final_blocks = merge_similar_blocks(all_blocks) if merge_same else all_blocks
            if check_spell and final_blocks:
                final_blocks = deep_audit_blocks(client, final_blocks, box)
            st.session_state["blocks"] = final_blocks
            box.success("✅ Đã hoàn tất đọc nguyên văn & rà soát lỗi chính tả chuyên sâu!")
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
