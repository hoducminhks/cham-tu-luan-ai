import streamlit as st
import pandas as pd
import io
import json
import time
import fitz  # PyMuPDF
from PIL import Image
from docx import Document
from google import genai
from google.genai import types
import os
import zipfile
import unicodedata
from fpdf import FPDF

def create_paper_pdf(row_data):
    pdf = FPDF()
    pdf.add_page()
    font_candidates = [
        r"C:\Windows\Fonts\arial.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf"
    ]
    has_viet = False
    for fp in font_candidates:
        if os.path.exists(fp) and os.path.getsize(fp) > 50000:
            try:
                pdf.add_font("VietFont", "", fp)
                pdf.set_font("VietFont", size=12)
                has_viet = True
                break
            except Exception:
                continue

    def safe_t(s):
        s = str(s)
        if has_viet:
            return s
        s = s.replace("đ", "d").replace("Đ", "D")
        return unicodedata.normalize("NFKD", s).encode("ascii", "ignore").decode("ascii")

    if not has_viet:
        pdf.set_font("helvetica", size=12)

    pdf.cell(0, 10, safe_t("PHIẾU CHẤM BÀI TỰ LUẬN"), new_x="LMARGIN", new_y="NEXT", align="C")
    pdf.ln(4)
    pdf.cell(0, 8, safe_t(f"Họ và tên: {row_data.get('HoTen', '')} | Lớp: {row_data.get('Lop', '')}"), new_x="LMARGIN", new_y="NEXT")
    pdf.cell(0, 8, safe_t(f"Tệp bài làm: {row_data.get('FileGoc', '')}"), new_x="LMARGIN", new_y="NEXT")
    pdf.cell(0, 10, safe_t(f"TỔNG ĐIỂM: {row_data.get('TongDiem', 0)} ĐIỂM"), new_x="LMARGIN", new_y="NEXT")
    pdf.ln(3)
    pdf.multi_cell(0, 7, safe_t(f"Chi tiết điểm từng câu:\n{row_data.get('ChiTietDiem', '')}"))
    pdf.ln(4)
    pdf.multi_cell(0, 7, safe_t(f"Nhận xét của giáo viên:\n{row_data.get('NhanXet', '')}"))
    return bytes(pdf.output())

st.set_page_config(page_title="AI Chấm Bài Tự Luận Trên Giấy", layout="wide")

st.markdown("""
<style>
    html, body, [class*="css"], .stMarkdown p, .stTextArea textarea, .stTextInput input {
        font-size: 18px !important;
        line-height: 1.5 !important;
    }
    [data-testid="stToolbar"], [data-testid="stDecoration"], [data-testid="stStatusWidget"], .stAppDeployButton, button[kind="manageApp"], div[class*="manageApp"] {
        display: none !important;
    }
    footer {visibility: hidden !important;}
</style>
""", unsafe_allow_html=True)

def extract_word_text(docx_file):
    doc = Document(docx_file)
    lines = []
    for p in doc.paragraphs:
        if p.text.strip():
            lines.append(p.text.strip())
    for tbl in doc.tables:
        for row in tbl.rows:
            row_cells = [c.text.strip().replace("\n", " ") for c in row.cells]
            if any(row_cells):
                lines.append(" | ".join(row_cells))
    return "\n".join(lines)

def pdf_to_images(pdf_bytes):
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    imgs = []
    for page_num in range(len(doc)):
        page = doc.load_page(page_num)
        pix = page.get_pixmap(dpi=150)
        img = Image.open(io.BytesIO(pix.tobytes("png")))
        imgs.append((f"Trang_{page_num + 1}.png", img))
    return imgs

def grade_paper_with_ai(rubric_text, max_score, image_list, student_hint=""):
    api_key = str(st.secrets.get("GEMINI_API_KEY", "")).strip()
    if not api_key:
        return {"HoTen": "Lỗi", "Lop": "", "TongDiem": 0.0, "ChiTietDiem": "", "NhanXet": "Chưa cấu hình GEMINI_API_KEY"}

    client = genai.Client(api_key=api_key)
    prompt = f"""Bạn là giáo viên chấm thi tự luận chuyên nghiệp. Hãy đọc chữ viết tay trong các hình ảnh bài làm đính kèm và chấm điểm dựa trên Đề bài & Hướng dẫn chấm dưới đây:

=== ĐỀ BÀI & HƯỚNG DẪN CHẤM (TỪ FILE WORD) ===
{rubric_text}
=============================================

Yêu cầu chấm thi:
Yêu cầu chấm thi:
1. Bài làm của học sinh gồm {len(image_list)} trang ảnh xếp theo đúng thứ tự từ trang 1 đến trang {len(image_list)}. Bắt buộc đọc kỹ TOÀN BỘ tất cả các trang ảnh từ đầu đến cuối để không bỏ sót câu trả lời ở các trang sau.
2. Đọc thông tin Họ và tên, Lớp của học sinh ghi ở đầu trang 1 (nếu không thấy hoặc mờ, dùng tên gợi ý: '{student_hint}').
3. Đối chiếu toàn bộ phần làm bài trên tất cả các trang với từng ý trong Hướng dẫn chấm để cho điểm chính xác (chấm lẻ đến 0.25 điểm, tổng điểm tối đa là {max_score}).
4. Chỉ trả về kết quả dưới dạng JSON chuẩn (không kèm văn bản thừa bên ngoài) theo đúng cấu trúc sau:

{{
  "HoTen": "Họ và tên học sinh đọc được trên giấy",
  "Lop": "Tên lớp đọc được trên giấy",
  "TongDiem": 7.5,
  "ChiTietDiem": "Câu 1: 2.0đ; Câu 2: 3.5đ; Câu 3: 2.0đ",
  "NhanXet": "Nhận xét ngắn gọn ý làm tốt, ý thiếu hoặc lỗi sai cụ thể của học sinh"
}}"""

    contents_payload = [prompt] + image_list
    models_pool = ["gemini-3.8-flash", "gemini-3.5-flash-lite", "gemini-3.8-flash", "gemini-3.5-flash-lite"]
    res = None
    last_err = None

    for attempt, m_name in enumerate(models_pool):
        try:
            res = client.models.generate_content(
                model=m_name,
                contents=contents_payload,
                config=types.GenerateContentConfig(response_mime_type="application/json")
            )
            if res and res.text:
                break
        except Exception as err:
            last_err = err
            time.sleep(2 + attempt)

    if res is None or not res.text:
        return {"HoTen": student_hint, "Lop": "", "TongDiem": 0.0, "ChiTietDiem": "", "NhanXet": f"Lỗi AI: {last_err}"}

    try:
        data = json.loads(res.text.strip())
        return {
            "HoTen": str(data.get("HoTen", student_hint)),
            "Lop": str(data.get("Lop", "")),
            "TongDiem": float(data.get("TongDiem", 0.0)),
            "ChiTietDiem": str(data.get("ChiTietDiem", "")),
            "NhanXet": str(data.get("NhanXet", ""))
        }
    except Exception as e:
        return {"HoTen": student_hint, "Lop": "", "TongDiem": 0.0, "ChiTietDiem": "", "NhanXet": f"Lỗi đọc kết quả: {e}"}
st.title("📝 Hệ Thống Chấm Bài Tự Luận Trên Giấy Bằng AI")
st.caption("Xây dựng và phát triển bởi Hồ Đức Minh — Đọc chữ viết tay trực tiếp từ ảnh chụp hoặc file Scan PDF")

# Khóa bảo vệ bằng mật khẩu giáo viên
if "paper_auth" not in st.session_state:
    st.session_state.paper_auth = False

if not st.session_state.paper_auth:
    pwd = st.text_input("🔐 Nhập mật khẩu Giáo viên để sử dụng:", type="password")
    if st.button("🔓 Đăng nhập", type="primary"):
        real_pwd = str(st.secrets.get("TEACHER_PASSWORD", "admin123")).strip()
        if pwd.strip() == real_pwd:
            st.session_state.paper_auth = True
            st.rerun()
        else:
            st.error("❌ Mật khẩu không chính xác!")
else:
    col_b1, col_b2 = st.columns(2)

    with col_b1:
        st.subheader("1️⃣ Nạp Đề Thi & Đáp Án (File Word)")
        word_files = st.file_uploader(
            "Tải lên file Đề và file Đáp án/Biểu điểm (.docx):",
            type=["docx"],
            accept_multiple_files=True
        )
        max_diem = st.number_input("Thang điểm tối đa của bài thi:", 1.0, 100.0, 10.0, 0.5)

        rubric_content = ""
        if word_files:
            parts = []
            for wf in word_files:
                parts.append(f"--- TÀI LIỆU: {wf.name} ---\n{extract_word_text(wf)}")
            rubric_content = "\n\n".join(parts)
            with st.expander("👁️ Xem trước nội dung Đề & Đáp án đã đọc từ Word"):
                st.text_area("Nội dung chuẩn chấm:", rubric_content, height=200)

    with col_b2:
        st.subheader("2️⃣ Tải Lên Bài Làm Của Học Sinh")
        if "scan_up_key" not in st.session_state:
            st.session_state["scan_up_key"] = 0

        che_do_cham = st.radio(
            "Chọn chế độ chấm bài:",
            ["Chấm 1 học sinh (Tất cả ảnh/trang tải lên là của 1 em)", "Chấm nhiều học sinh (Chia đều theo số trang)"],
            key="che_do_cham_radio"
        )

        if "Chấm nhiều học sinh" in che_do_cham:
            pages_per_stu = st.number_input(
                "Số trang giấy mỗi học sinh:",
                min_value=1, max_value=10, value=2,
                help="Ví dụ: Mỗi học sinh làm 2 trang thì chọn 2. Hệ thống sẽ tự ghép 2 trang liên tiếp thành 1 bài."
            )
        else:
            pages_per_stu = 1

        scan_files = st.file_uploader(
            "Chọn các file ảnh chụp (.jpg, .png) hoặc file PDF bài làm:",
            type=["jpg", "jpeg", "png", "pdf"],
            accept_multiple_files=True,
            key=f"scan_uploader_{st.session_state['scan_up_key']}"
        )

    st.divider()

    col_btn1, col_btn2 = st.columns([3, 1])
    btn_start = col_btn1.button("🚀 BẮT ĐẦU CHẤM BÀI", type="primary", use_container_width=True)
    if col_btn2.button("🔄 Tiếp tục chấm bài mới", use_container_width=True):
        st.session_state["scan_up_key"] += 1
        st.rerun()

    if btn_start:
        if not rubric_content.strip():
            st.error("⚠️ Vui lòng tải lên ít nhất 1 file Word (.docx) chứa Đề bài và Đáp án!")
        elif not scan_files:
            st.error("⚠️ Vui lòng tải lên ảnh chụp hoặc file PDF bài làm của học sinh!")
        else:
            sorted_files = sorted(scan_files, key=lambda x: x.name)
            all_pages = []
            for f in sorted_files:
                fname = f.name
                if fname.lower().endswith(".pdf"):
                    pdf_imgs = pdf_to_images(f.read())
                    for p_label, p_img in pdf_imgs:
                        all_pages.append((f"{fname} - {p_label}", p_img))
                else:
                    img = Image.open(f)
                    all_pages.append((fname, img))

            student_batches = []
            if "Chấm 1 học sinh" in che_do_cham:
                imgs_only = [item[1] for item in all_pages]
                label = all_pages[0][0] if len(all_pages) == 1 else f"{all_pages[0][0]} (Gồm {len(all_pages)} trang)"
                student_batches.append((label, imgs_only))
            else:
                step = int(pages_per_stu)
                for idx in range(0, len(all_pages), step):
                    chunk = all_pages[idx:idx + step]
                    imgs_only = [item[1] for item in chunk]
                    label = chunk[0][0] if len(chunk) == 1 else f"{chunk[0][0]} (+{len(chunk)-1} trang)"
                    student_batches.append((label, imgs_only))

            st.info(f"Đang tiến hành chấm **{len(student_batches)} bài làm**...")
            progress_bar = st.progress(0)
            new_results = []

            for i, (hint_name, imgs_group) in enumerate(student_batches):
                res_item = grade_paper_with_ai(rubric_content, max_diem, imgs_group, student_hint=hint_name)
                # Đảm bảo tên FileGoc không bị trùng khi chấm nối tiếp nhiều đợt
                unique_file_tag = f"[Đợt {st.session_state['scan_up_key'] + 1}] {hint_name}"
                res_item["FileGoc"] = unique_file_tag
                new_results.append(res_item)
                st.session_state.setdefault("graded_images_map", {})[unique_file_tag] = imgs_group
                progress_bar.progress((i + 1) / len(student_batches))

            df_new = pd.DataFrame(new_results)
            if "graded_papers_df" in st.session_state and not st.session_state["graded_papers_df"].empty:
                st.session_state["graded_papers_df"] = pd.concat([st.session_state["graded_papers_df"], df_new], ignore_index=True)
            else:
                st.session_state["graded_papers_df"] = df_new

            st.success(f"🎉 Đã chấm xong {len(new_results)} bài làm! Bấm '🔄 Tiếp tục chấm bài mới' nếu muốn nạp thêm bài khác.")

    if "graded_papers_df" in st.session_state and not st.session_state["graded_papers_df"].empty:
        st.divider()
        c_hd1, c_hd2 = st.columns([4, 1])
        c_hd1.subheader(f"3️⃣ Bảng Điểm Tổng Hợp ({len(st.session_state['graded_papers_df'])} bài)")
        if c_hd2.button("🗑️ Xóa bảng điểm"):
            st.session_state["graded_papers_df"] = pd.DataFrame()
            st.session_state["graded_images_map"] = {}
            st.rerun()

        st.caption("Giáo viên có thể nhấp đúp vào ô điểm hoặc nhận xét trong bảng dưới để chỉnh sửa trực tiếp trước khi xuất file:")

        cols_order = ["HoTen", "Lop", "TongDiem", "ChiTietDiem", "NhanXet", "FileGoc"]
        df_show = st.session_state["graded_papers_df"][cols_order]
        edited_df = st.data_editor(df_show, use_container_width=True, num_rows="dynamic")

        excel_buf = io.BytesIO()
        with pd.ExcelWriter(excel_buf, engine="openpyxl") as writer:
            edited_df.to_excel(writer, index=False, sheet_name="BangDiemTuLuan")

        st.download_button(
            label="📥 TẢI BẢNG ĐIỂM EXCEL (.XLSX)",
            data=excel_buf.getvalue(),
            file_name="KetQua_ChamTuLuan_AI.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary"
        )

        st.divider()
        st.markdown("#### 📄 Xuất Phiếu Chấm Điểm Ra File PDF")
        ds_hs_pdf = [f"{idx} - {r['HoTen']} (Lớp: {r['Lop']} - {r['TongDiem']}đ)" for idx, r in edited_df.iterrows()]
        if ds_hs_pdf:
            chon_hs = st.selectbox("Chọn học sinh cần xuất phiếu PDF:", ds_hs_pdf)
            idx_hs = int(list(chon_hs.split(" - ")).pop(0))
            row_hs = edited_df.loc[idx_hs].to_dict()

            c_pdf1, c_pdf2 = st.columns(2)
            c_pdf1.download_button(
                label="📄 Tải phiếu PDF của em này",
                data=create_paper_pdf(row_hs),
                file_name=f"PhieuCham_{row_hs.get('Lop', '')}_{row_hs.get('HoTen', '')}.pdf".replace(" ", "_"),
                mime="application/pdf"
            )

            if c_pdf2.button(f"📦 Đóng gói tất cả {len(edited_df)} phiếu PDF (.ZIP)"):
                zip_buf = io.BytesIO()
                with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
                    for stt, (_, r_item) in enumerate(edited_df.iterrows(), 1):
                        fname_pdf = f"{stt}_{r_item.get('Lop', '')}_{r_item.get('HoTen', '')}.pdf".replace(" ", "_").replace("/", "-")
                        zf.writestr(fname_pdf, create_paper_pdf(r_item.to_dict()))
                st.session_state["paper_zip_bytes"] = zip_buf.getvalue()

            if st.session_state.get("paper_zip_bytes"):
                st.download_button(
                    label="📥 Tải xuống gói ZIP toàn bộ phiếu PDF",
                    data=st.session_state["paper_zip_bytes"],
                    file_name="ToanBo_PhieuCham_TuLuan.zip",
                    mime="application/zip",
                    type="primary"
                )

        with st.expander("🔍 Xem ảnh bài làm trên giấy để đối chiếu điểm"):
            sel_file = st.selectbox("Chọn bài làm cần xem:", edited_df["FileGoc"].tolist())
            imgs_view = st.session_state.get("graded_images_map", {}).get(sel_file, [])
            if imgs_view:
                cols_img = st.columns(len(imgs_view))
                for idx_im, im_obj in enumerate(imgs_view):
                    cols_img[idx_im].image(im_obj, caption=f"{sel_file} - Ảnh {idx_im + 1}", use_container_width=True)
