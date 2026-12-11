import io
import json
import os
import time
import urllib.request
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from docx.shared import Pt, RGBColor
from fpdf import FPDF
from google import genai
from google.genai import types
from openpyxl.styles import Font, PatternFill
import pandas as pd
from PIL import Image, ImageOps
import streamlit as st

st.set_page_config(
    page_title="Số Hóa & Kiểm Tra Văn Bản Thông Minh",
    page_icon="📄",
    layout="wide",
)
st.title("📄 Số Hóa Nguyên Văn & Kiểm Tra Lỗi Tài Liệu (Word / Excel / PDF)")

default_key = (
    st.secrets.get("GEMINI_API_KEY", "")
    if "GEMINI_API_KEY" in st.secrets
    else ""
)
api_key = st.sidebar.text_input(
    "🔑 Mã Gemini API Key:",
    value=default_key,
    type="password",
    placeholder="Dán mã AIzaSy... vào đây",
)

with st.sidebar.expander(
    "❓ Hướng dẫn lấy mã API Key miễn phí", expanded=not bool(api_key)
):
  studio_url = "https://aistudio.google.com/api-keys?utm_source=google&utm_medium=cpc&utm_campaign=Cloud-SS-DR-AIS-FY26-global-gsem-1713578&utm_content=text-ad&utm_term=KW_ai%20studio&gad_source=1&gad_campaignid=23417416052&gbraid=0AAAAACn9t67bgPA_WuyNwyqHq0Ub4bvW4&gclid=EAIaIQobChMI7Krt4s_LmAMV88VMAh2WsQPBEAAYASAAEgLCs_D_BwE"
  st.markdown(
      f"1. Truy cập **[Google AI Studio]({studio_url})** và đăng nhập tài khoản"
      " Google.\n"
      "2. Bấm nút **Create API key** (Tạo khóa API).\n"
      "3. Chọn dự án có sẵn (hoặc bấm *Create API key in new project*).\n"
      "4. **Copy** đoạn mã bắt đầu bằng `AIzaSy...` và dán vào ô bên trên."
  )

doc_mode = st.sidebar.radio(
    "📌 Loại tài liệu cần xử lý:",
    [
        "Văn bản hành chính / Hồ sơ đất đai",
        "Vở ghi chép / Chấm bài tập (Toán, Văn...)",
    ],
    index=0,
)

check_spell = st.sidebar.checkbox(
    "🔍 Bật kiểm tra lỗi / Chấm bài (tô vàng ở bản tải về)", value=True
)

tab_upload, tab_cam = st.tabs(
    ["📁 Tải lên Ảnh / PDF có sẵn", "📸 Chụp trực tiếp bằng Camera"]
)

with tab_upload:
  uploaded_files = st.file_uploader(
      "Chọn các file ảnh hoặc PDF (văn bản hành chính, vở viết tay, bảng"
      " kê...):",
      type=["png", "jpg", "jpeg", "webp", "pdf"],
      accept_multiple_files=True,
  )

with tab_cam:
  if "cam_photos" not in st.session_state:
    st.session_state["cam_photos"] = list()

  cam_img = st.camera_input(
      "Chụp ảnh tài liệu (hỗ trợ chụp nhiều trang liên tiếp)"
  )
  col_cam1, col_cam2 = st.columns(2)
  if cam_img is not None:
    if col_cam1.button(
        "➕ Lưu ảnh này vào danh sách xử lý", use_container_width=True
    ):
      st.session_state["cam_photos"].append(cam_img)
      st.success(
          f"Đã lưu! Tổng số ảnh chụp: {len(st.session_state['cam_photos'])}"
      )
  if st.session_state["cam_photos"]:
    if col_cam2.button(
        "🗑️ Xóa tất cả ảnh đã chụp", use_container_width=True
    ):
      st.session_state["cam_photos"] = list()
      st.rerun()
    st.caption(
        f"📋 Đang có **{len(st.session_state['cam_photos'])}** ảnh chụp chờ số"
        " hóa."
    )

all_files = list(uploaded_files or list()) + st.session_state.get(
    "cam_photos", list()
)

DOC_SCHEMA = {
    "type": "OBJECT",
    "properties": {
        "khoi_noi_dung": {
            "type": "ARRAY",
            "items": {
                "type": "OBJECT",
                "properties": {
                    "loai": {
                        "type": "STRING",
                        "enum": ["tieu_de", "doan_van", "bang"],
                    },
                    "noi_dung": {"type": "STRING"},
                    "ghi_chu_loi": {"type": "STRING"},
                    "cot": {"type": "ARRAY", "items": {"type": "STRING"}},
                    "hang": {
                        "type": "ARRAY",
                        "items": {
                            "type": "ARRAY",
                            "items": {"type": "STRING"},
                        },
                    },
                },
                "required": ["loai", "noi_dung", "ghi_chu_loi"],
            },
        }
    },
    "required": ["khoi_noi_dung"],
}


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
    return list()
  merged = list()
  for doc in docs_list:
    blocks = doc.get("khoi_noi_dung", list())
    if not blocks:
      continue
    cur_tbl = next(
        (b for b in blocks if b.get("loai") == "bang" and b.get("cot")), None
    )
    prev_doc = merged[-1] if merged else None
    prev_tbl = (
        next(
            (
                b
                for b in prev_doc["khoi_noi_dung"]
                if b.get("loai") == "bang" and b.get("cot")
            ),
            None,
        )
        if prev_doc
        else None
    )
    if (
        cur_tbl
        and prev_tbl
        and [str(c).strip().lower() for c in cur_tbl["cot"]]
        == [str(c).strip().lower() for c in prev_tbl["cot"]]
    ):
      prev_tbl["hang"].extend(cur_tbl.get("hang", list()))
    else:
      merged.append(doc)
  return merged


def make_word(docs, notes):
  doc = Document()
  doc.styles["Normal"].font.name = "Times New Roman"
  doc.styles["Normal"].font.size = Pt(12)
  for idx, d in enumerate(docs):
    if idx > 0:
      doc.add_page_break()
    for b in d.get("khoi_noi_dung", list()):
      t = b.get("loai", "doan_van")
      note = str(b.get("ghi_chu_loi", "")).strip()
      if t == "tieu_de":
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(str(b.get("noi_dung", "")))
        r.bold = True
        r.font.size = Pt(13)
      elif t == "bang" and b.get("cot"):
        cols = b["cot"]
        rows = b.get("hang", list())
        hdrs = cols + (["Kiểm tra / Ghi chú"] if notes else list())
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
                c._tc.get_or_add_tcPr().append(
                    parse_xml('<w:shd ' + nsdecls("w") + ' w:fill="FFF2CC"/>')
                )
              for run in cells[-1].paragraphs[0].runs:
                run.font.color.rgb = RGBColor(156, 0, 6)
                run.bold = True
        doc.add_paragraph()
      else:
        p = doc.add_paragraph(str(b.get("noi_dung", "")))
        if notes and note:
          for run in p.runs:
            run.font.highlight_color = 7
          rn = p.add_run(f"  [⚠️ Nhận xét: {note}]")
          rn.font.color.rgb = RGBColor(156, 0, 6)
          rn.italic = True
  out = io.BytesIO()
  doc.save(out)
  return out.getvalue()


def make_excel(docs, notes):
  out = io.BytesIO()
  with pd.ExcelWriter(out, engine="openpyxl") as w:
    if not docs:
      ws = w.book.create_sheet("Thong_Bao")
      ws.cell(1, 1, "Không trích xuất được nội dung văn bản nào từ tài liệu.")
    else:
      yf = PatternFill("solid", start_color="FFF2CC", end_color="FFF2CC")
      hf = PatternFill("solid", start_color="D9E1F2", end_color="D9E1F2")
      rf = Font(color="9C0006", bold=True)
      bf = Font(bold=True)
      for idx, d in enumerate(docs, 1):
        ws = w.book.create_sheet(f"TaiLieu_{idx}")
        row_i = 1
        for b in d.get("khoi_noi_dung", list()):
          t = b.get("loai", "doan_van")
          note = str(b.get("ghi_chu_loi", "")).strip()
          if t == "bang" and b.get("cot"):
            cols = b["cot"]
            rows = b.get("hang", list())
            hdrs = cols + (["Kiểm tra / Ghi chú"] if notes else list())
            for ci, h in enumerate(hdrs, 1):
              c = ws.cell(row_i, ci, str(h))
              c.font = bf
              c.fill = hf
            row_i += 1
            for r in rows:
              vals = r if isinstance(r, list) else [r.get(c, "") for c in cols]
              rn = str(vals[len(cols)]) if len(vals) > len(cols) else ""
              for ci in range(len(cols)):
                c = ws.cell(
                    row_i, ci + 1, str(vals[ci]) if ci < len(vals) else ""
                )
                if notes and rn.strip():
                  c.fill = yf
              if notes:
                nc = ws.cell(row_i, len(cols) + 1, rn)
                if rn.strip():
                  nc.fill = yf
                  nc.font = rf
              row_i += 1
            row_i += 1
          else:
            c = ws.cell(row_i, 1, str(b.get("noi_dung", "")))
            if t == "tieu_de":
              c.font = bf
            if notes and note:
              c.fill = yf
              nc = ws.cell(row_i, 2, f"⚠️ {note}")
              nc.font = rf
              nc.fill = yf
            row_i += 1
        for col in ws.columns:
          max_len = max((len(str(c.value or "")) for c in col), default=12)
          ws.column_dimensions[col[0].column_letter].width = min(
              max(max_len + 4, 15), 55
          )
    if "Sheet" in w.book.sheetnames and len(w.book.sheetnames) > 1:
      del w.book["Sheet"]
  return out.getvalue()
def get_unicode_font():
    fp = "DejaVuSans.ttf"
    if os.path.exists(fp):
        with open(fp, "rb") as f:
            if f.read(4) not in (b"\x00\x01\x00\x00", b"OTTO", b"true", b"typ1"):
                os.remove(fp)

    if not os.path.exists(fp):
        urls = [
            "https://raw.githubusercontent." + "com/dejavu-fonts/dejavu-fonts/master/ttf/DejaVuSans.ttf",
            "https://cdn.jsdelivr." + "net/npm/dejavu-fonts-ttf@2.37.3/ttf/DejaVuSans.ttf",
        ]
        for u in urls:
            try:
                urllib.request.urlretrieve(u, fp)
                with open(fp, "rb") as f:
                    if f.read(4) in (b"\x00\x01\x00\x00", b"OTTO", b"true", b"typ1"):
                        return fp
                os.remove(fp)
            except Exception:
                if os.path.exists(fp):
                    os.remove(fp)
                continue
        return None
    return fp


def make_pdf(docs, notes):
    fp = get_unicode_font()
    pdf = FPDF("P", "mm", "A4")
    use_unicode = False
    if fp:
        try:
            pdf.add_font("DejaVu", "", fp)
            pdf.add_font("DejaVu", "B", fp)
            font_name = "DejaVu"
            use_unicode = True
        except Exception:
            font_name = "Helvetica"
    else:
        font_name = "Helvetica"

    def clean_txt(text):
        s = str(text)
        return s if use_unicode else s.encode("latin-1", "replace").decode("latin-1")

    if not docs:
        pdf.add_page()
        pdf.set_font(font_name, "", 11)
        pdf.multi_cell(0, 7, clean_txt("Không trích xuất được nội dung văn bản nào từ tài liệu."))
        return bytes(pdf.output())

    for d in docs:
        pdf.add_page()
        for b in d.get("khoi_noi_dung", list()):
            t = b.get("loai", "doan_van")
            note = str(b.get("ghi_chu_loi", "")).strip()
            if t == "tieu_de":
                pdf.set_font(font_name, "B", 12)
                pdf.multi_cell(0, 7, clean_txt(b.get("noi_dung", "")), align="C")
                pdf.ln(1)
            elif t == "bang" and b.get("cot"):
                cols = b["cot"]
                rows = b.get("hang", list())
                hdrs = cols + (["Kiểm tra"] if notes else list())
                pdf.set_font(font_name, "B", 8)
                pdf.set_fill_color(230, 230, 230)
                with pdf.table(text_align="LEFT", line_height=5) as tbl:
                    hr = tbl.row()
                    for h in hdrs:
                        hr.cell(clean_txt(h))
                    pdf.set_font(font_name, "", 8)
                    for r in rows:
                        vals = r if isinstance(r, list) else [r.get(c, "") for c in cols]
                        rn = str(vals[len(cols)]) if len(vals) > len(cols) else ""
                        row = tbl.row()
                        if notes and rn.strip():
                            pdf.set_fill_color(255, 242, 204)
                        else:
                            pdf.set_fill_color(255, 255, 255)
                        for i in range(len(cols)):
                            row.cell(clean_txt(vals[i]) if i < len(vals) else "")
                        if notes:
                            if rn.strip():
                                pdf.set_text_color(156, 0, 6)
                                row.cell(clean_txt(rn))
                                pdf.set_text_color(0, 0, 0)
                            else:
                                row.cell("")
                pdf.ln(3)
            else:
                pdf.set_font(font_name, "", 10)
                if notes and note:
                    pdf.set_fill_color(255, 242, 204)
                    pdf.multi_cell(0, 6, clean_txt(f"{b.get('noi_dung', '')} [⚠️ {note}]"), fill=True)
                else:
                    pdf.multi_cell(0, 6, clean_txt(b.get("noi_dung", "")))
                pdf.ln(1)
    return bytes(pdf.output())


def audit_docs(client, docs, box, mode):
    audited_docs = list()
    for idx, d in enumerate(docs, 1):
        box.info(f"🔍 Bước 2/2: Đang kiểm tra nội dung của Tài liệu {idx}/{len(docs)}...")
        if "bài tập" in mode.lower():
            audit_prompt = (
                "Bạn là giáo viên giỏi chuyên chấm bài tập và kiểm tra vở ghi chép học sinh. "
                "Hãy rà soát từng dòng, từng bài làm và phép tính trong JSON tài liệu dưới đây. "
                "Nếu phát hiện lỗi chính tả hoặc giải sai kết quả toán học/kiến thức, hãy ghi rõ nhận xét và đáp án đúng vào trường 'ghi_chu_loi' "
                "(với đoạn văn) hoặc phần tử cuối của hàng (với bảng). Nếu làm đúng hoàn toàn thì để trống \"\". "
                "GIỮ NGUYÊN 100% nội dung gốc ở trường 'noi_dung'.\nDữ liệu cần chấm:\n"
                + json.dumps(d, ensure_ascii=False)
            )
        else:
            audit_prompt = (
                "Bạn là biên tập viên chính tả và chuyên gia thẩm định hồ sơ đất đai tiếng Việt cực kỳ khắt khe. "
                "Hãy rà soát từng từ, từng con số trong JSON tài liệu dưới đây và điền chi tiết TẤT CẢ lỗi phát hiện được "
                "vào trường 'ghi_chu_loi' (với đoạn văn/tiêu đề) hoặc phần tử cuối cùng của mỗi hàng (với bảng biểu — nhớ đảm bảo độ dài mỗi hàng bằng số cột + 1). "
                "BẮT BUỘC soi kỹ 5 lỗi sau:\n"
                "1. Lỗi chính tả tiếng Việt: sai dấu hỏi/ngã, sai phụ âm đầu (l/n, s/x, tr/ch, r/d/gi, c/k/q), viết thiếu dấu, lặp từ, sai ngữ pháp.\n"
                "2. Trùng lặp dữ liệu: trùng mã định danh / số thửa / STT trong cùng bảng.\n"
                "3. Số điện thoại: SĐT di động VN phải đủ 10 số và đúng đầu số phổ biến 03, 05, 07, 08, 09.\n"
                "4. CCCD & Ký hiệu đất: CCCD đủ 12 số (bắt đầu bằng 0), mã loại đất đúng quy định (ONT, ODT, CLN, LUC, BHK, HNK, NTS, RSX...).\n"
                '5. GIỮ NGUYÊN 100% nội dung gốc trong \'noi_dung\' và các cột dữ liệu, chỉ ghi lỗi vào trường ghi chú (để trống "" nếu đúng).\n'
                "Dữ liệu cần kiểm tra:\n" + json.dumps(d, ensure_ascii=False)
            )
        res = call_gemini(client, [audit_prompt], box)
        parsed = json.loads(res.text)
        audited_docs.append(parsed if (isinstance(parsed, dict) and "khoi_noi_dung" in parsed) else d)
    return audited_docs
if st.button("🚀 BẮT ĐẦU SỐ HÓA & KIỂM TRA VĂN BẢN", type="primary"):
    if not api_key:
        st.error("⚠️ Vui lòng nhập Gemini API Key ở thanh bên trái!")
    elif not all_files:
        st.warning("⚠️ Vui lòng tải lên file hoặc chụp ít nhất 1 ảnh tài liệu!")
    else:
        try:
            client = genai.Client(api_key=api_key)
            raw_docs = list()
            total = len(all_files)
            pbar = st.progress(0)
            box = st.empty()
                        prompt = (
                "Hãy chép lại NGUYÊN VĂN nội dung trong ảnh thành từng dòng riêng biệt, trình bày sạch sẽ giống hệt trang viết tay.\n"
                "QUY TẮC BẮT BUỘC:\n"
                "1. TUYỆT ĐỐI KHÔNG viết lời mở đầu hay giải thích (không viết 'Dưới đây là...').\n"
                "2. TUYỆT ĐỐI KHÔNG dùng mã LaTeX (cấm dùng $, \\mathbb, \\text, \\begin, \\hspace, \\mid, \\le) và KHÔNG dùng ký hiệu Markdown (**, ---, ~~).\n"
                "3. Dùng trực tiếp ký tự toán học Unicode chuẩn để hiển thị đẹp trên Word: ∈, ∉, ℕ, ℤ, ℚ, ℝ, ≤, ≥, ≠, √, ², ³, ⋮, →, ∅ (ví dụ viết: B = { x ∈ ℕ | x² < 30 }).\n"
                "4. Bỏ qua hoàn toàn các chữ/số đã bị gạch xóa.\n"
                "5. Tách mỗi câu, mỗi ý thành một phần tử riêng trong danh sách 'khoi_noi_dung' (mỗi dòng là một object)."
            )
            for idx, f in enumerate(all_files):
                fname = getattr(f, "name", f"Camera_{idx+1}.jpg")
                box.info(f"🔄 Bước 1/2: Đang đọc nguyên văn file {idx+1}/{total}: **{fname}**...")
                if fname.lower().endswith(".pdf"):
                    part = types.Part.from_bytes(data=f.getvalue(), mime_type="application/pdf")
                else:
                    img = ImageOps.exif_transpose(Image.open(f)).convert("RGB")
                    img.thumbnail((2400, 2400))
                    buf = io.BytesIO()
                    img.save(buf, format="JPEG", quality=92)
                    part = types.Part.from_bytes(data=buf.getvalue(), mime_type="image/jpeg")

                res = call_gemini(client, [part, prompt], box)
                raw = json.loads(res.text) if res.text else dict()
                blocks = raw.get("khoi_noi_dung", list()) if isinstance(raw, dict) else list()

                if not blocks:
                    res_txt = client.models.generate_content(
                        model="gemini-3.8-flash",
                        contents=[part, prompt],
                    )
                    if res_txt.text and res_txt.text.strip():
                        lines = [ln.strip() for ln in res_txt.text.strip().splitlines() if ln.strip()]
                        blocks = [{"loai": "doan_van", "noi_dung": ln, "ghi_chu_loi": ""} for ln in lines]

                if blocks:
                    raw_docs.append({"ten_file": fname, "khoi_noi_dung": blocks})
                    res_txt = client.models.generate_content(
                        model="gemini-3.8-flash",
                        contents=[part, "Hãy chép lại nguyên văn toàn bộ chữ viết tay và công thức toán có trong ảnh này:"],
                    )
                    if res_txt.text and res_txt.text.strip():
                        blocks = [{"loai": "doan_van", "noi_dung": res_txt.text.strip(), "ghi_chu_loi": ""}]

                if blocks:
                    raw_docs.append({"ten_file": fname, "khoi_noi_dung": blocks})
                pbar.progress((idx + 1) / total)
                if idx < total - 1:
                    time.sleep(1.5)

            final_docs = smart_merge_docs(raw_docs)

            if not final_docs:
                st.session_state["smart_docs"] = list()
                box.warning("⚠️ Không tìm thấy nội dung chữ viết nào trong các file bạn đã tải lên!")
            else:
                if check_spell:
                    final_docs = audit_docs(client, final_docs, box, doc_mode)
                st.session_state["smart_docs"] = final_docs
                st.session_state["dl_word"] = make_word(final_docs, check_spell)
                st.session_state["dl_excel"] = make_excel(final_docs, check_spell)
                st.session_state["dl_pdf"] = make_pdf(final_docs, check_spell)
                box.success("✅ Hoàn tất số hóa nguyên văn & kiểm tra nội dung!")
        except Exception as e:
            st.error(f"❌ Có lỗi xảy ra: {e}")

if st.session_state.get("smart_docs"):
    docs = st.session_state["smart_docs"]
    c1, c2, c3 = st.columns(3)
    if st.session_state.get("dl_word"):
        c1.download_button("📥 Tải file Word (.docx)", st.session_state["dl_word"], "TaiLieu_Chuan.docx", use_container_width=True)
    if st.session_state.get("dl_excel"):
        c2.download_button("📥 Tải file Excel (.xlsx)", st.session_state["dl_excel"], "TaiLieu_Chuan.xlsx", use_container_width=True)
    if st.session_state.get("dl_pdf"):
        c3.download_button("📥 Tải file PDF (.pdf)", st.session_state["dl_pdf"], "TaiLieu_Chuan.pdf", use_container_width=True)

    with st.expander("👁️ Xem nhanh nội dung vừa số hóa", expanded=True):
        for i, d in enumerate(docs, 1):
            st.markdown(f"**--- Tài liệu {i} ---**")
            for b in d.get("khoi_noi_dung", list()):
                if b.get("loai") == "bang" and b.get("cot"):
                    rows_clean = [r[: len(b["cot"])] for r in b.get("hang", list())]
                    st.dataframe(pd.DataFrame(rows_clean, columns=b["cot"]), use_container_width=True)
                else:
                    st.write(b.get("noi_dung", ""))

    err_summary = list()
    for i, d in enumerate(docs, 1):
        for b in d.get("khoi_noi_dung", list()):
            if b.get("loai") == "bang" and b.get("cot"):
                cols = b["cot"]
                for r in b.get("hang", list()):
                    vals = r if isinstance(r, list) else [r.get(c, "") for c in cols]
                    rn = str(vals[len(cols)]).strip() if len(vals) > len(cols) else ""
                    if rn:
                        err_summary.append({
                            "Tài liệu": f"Phần {i}",
                            "Nội dung": " | ".join(str(x) for x in vals[: len(cols)]),
                            "Nhận xét / Lỗi phát hiện": rn,
                        })
            elif str(b.get("ghi_chu_loi", "")).strip():
                err_summary.append({
                    "Tài liệu": f"Phần {i}",
                    "Nội dung": str(b.get("noi_dung", ""))[:100],
                    "Nhận xét / Lỗi phát hiện": str(b["ghi_chu_loi"]).strip(),
                })

    if check_spell:
        if err_summary:
            st.subheader(f"⚠️ Danh sách {len(err_summary)} lỗi / nhận xét cần lưu ý")
            st.dataframe(pd.DataFrame(err_summary), use_container_width=True)
        else:
            st.info("✅ Không phát hiện lỗi sai nào.")
