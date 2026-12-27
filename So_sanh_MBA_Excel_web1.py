import streamlit as st
import os
import time
import json
import re
import io
import unicodedata
import pandas as pd
from docx import Document
from docx.shared import Pt
from google import genai
from google.genai import types

# --- CẤU HÌNH TRANG WEB ---
st.set_page_config(
    page_title="AI Đối Soát & Thẩm Định Máy Biến Áp (MBA) - EVNHCMC",
    page_icon="⚡",
    layout="wide"
)

KNOWLEDGE_FILE = "knowledge_mba_history.json"

# --- HÀM LÀM SẠCH API KEY (CHỐNG LỖI CYRILLIC \u0410 / ASCII) ---
def sanitize_api_key(raw_key: str) -> str:
    """Loại bỏ ký tự lạ, chuyển Cyrillic về Latin và lọc bỏ ký tự phi ASCII"""
    if not raw_key:
        return ""
    cleaned = raw_key.replace('\u0410', 'A').replace('\u0430', 'a')
    cleaned = unicodedata.normalize('NFKD', cleaned)
    cleaned = cleaned.strip().encode('ascii', 'ignore').decode('ascii')
    return cleaned

# --- QUẢN LÝ TRẠNG THÁI THẨM ĐỊNH TỨC THÌ (SESSION STATE) ---
if "file_a_valid" not in st.session_state:
    st.session_state.file_a_valid = False
    st.session_state.file_a_id = ""
    st.session_state.file_a_msg = ""
    st.session_state.file_a_mode = ""  # "pdf" hoặc "json"
    st.session_state.file_a_json_content = None
    st.session_state.cached_std_json = None

if "file_b_valid" not in st.session_state:
    st.session_state.file_b_valid = False
    st.session_state.file_b_id = ""
    st.session_state.file_b_msg = ""

# --- HÀM TIỆN ÍCH LỊCH SỬ HỌC TẬP ---
def load_knowledge_base():
    if os.path.exists(KNOWLEDGE_FILE):
        try:
            with open(KNOWLEDGE_FILE, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return []
    return []

def save_to_knowledge_base(record_info):
    try:
        history = load_knowledge_base()
        history.append(record_info)
        with open(KNOWLEDGE_FILE, "w", encoding="utf-8") as f:
            json.dump(history[-20:], f, ensure_ascii=False, indent=4)
    except Exception as e:
        st.warning(f"⚠️ Không thể ghi nhận tri thức học lịch sử: {e}")

# --- ĐÓNG GÓI PDF THÀNH INLINE BYTES (TƯƠNG THÍCH CẢ AQ. VÀ AIzaSy...) ---
def make_pdf_part(uploaded_file):
    """Đọc dữ liệu PDF trực tiếp thành Part Inline Data, không phụ thuộc FileService Cloud"""
    return types.Part.from_bytes(
        data=uploaded_file.getvalue(),
        mime_type="application/pdf"
    )

def extract_json(text):
    try:
        match = re.search(r'\{.*\}', text, re.DOTALL)
        if match:
            return json.loads(match.group(0))
        return None
    except Exception:
        return None

# --- HÀM BÓC TÁCH TIÊU CHUẨN TỪ PDF RA JSON (TIẾT KIỆM TOKEN CHO CÁC LẦN SAU) ---
def extract_standard_to_json(client, uploaded_file, model_choice):
    pdf_part = make_pdf_part(uploaded_file)
    prompt = """
    Hãy đọc toàn bộ tài liệu PDF tiêu chuẩn/biên bản chuẩn máy biến áp này và trích xuất đầy đủ mọi thông số, ngưỡng đánh giá, dung sai và yêu cầu kỹ thuật thành MỘT file JSON có cấu trúc để làm dữ liệu chuẩn đối soát lâu dài.

    YÊU CẦU TRẢ VỀ DUY NHẤT ĐỊNH DẠNG JSON:
    {
        "ten_tai_lieu": "Tên tiêu chuẩn (ví dụ: TCCS 01, TCCS 10, hoặc BBTN chuẩn) và số hiệu",
        "loai_tai_lieu": "TCCS_01 / TCCS_10 / BBTN_MBA",
        "thong_so_chung_tham_chieu": "Công suất, cấp điện áp, tổ đấu dây, tiêu chuẩn áp dụng nếu có",
        "nguong_va_dung_sai": {
            "ty_so_bien_doi_K": "Ngưỡng sai số cho phép, yêu cầu tổ đấu dây",
            "dien_tro_mot_chieu_DC": "Độ lệch pha cho phép (%), điều kiện quy đổi nhiệt độ",
            "khong_tai_Po_Io": "Bảng giá trị hoặc công thức, ngưỡng Po và Io% theo từng mức công suất",
            "ngan_mach_Pk_Uk": "Bảng giá trị hoặc công thức, ngưỡng Pk (ở 75°C) và Uk% theo từng mức công suất",
            "tong_ton_hao_Po_Pk": "Ngưỡng tổng tổn hao (Po + Pk) theo từng mức công suất nếu có",
            "dien_tro_cach_dien": "Ngưỡng R60s, R15s, KHA = R60/R15 theo cấp điện áp",
            "chiu_ap_va_cam_ung": "Yêu cầu thử điện áp tăng cao tần số công nghiệp (AC) và điện áp cảm ứng (Induced overvoltage)",
            "dau_cach_dien": "Điện áp đánh thủng (kV), hàm lượng ẩm, tạp chất và các chỉ tiêu dầu"
        },
        "bang_so_lieu_chuan": [
            {"hang_muc": "...", "thong_so_hoac_cong_suat": "...", "gia_tri_chuan": "...", "dung_sai": "...", "don_vi": "..."}
        ],
        "quy_dinh_ket_luan": "Các điều kiện bắt buộc để kết luận Đạt hay Không Đạt"
    }
    Lưu ý: Trích xuất tối đa và chính xác toàn bộ các bảng số liệu/giá trị chuẩn có trong tài liệu.
    """
    response = client.models.generate_content(
        model=model_choice,
        contents=[pdf_part, prompt],
        config=types.GenerateContentConfig(
            response_mime_type="application/json",
            temperature=0.1,
            max_output_tokens=65536
        )
    )
    return extract_json(response.text)

# --- HÀM XUẤT BÁO CÁO WORD TỪ TEMPLATE ---
def fill_report_bytes(data_dict, template_path="Bao_Cao_mau.docx"):
    if not os.path.exists(template_path):
        return None

    doc = Document(template_path)
    clean_data = {
        k: str(v).replace("*", "").replace("#", "").replace("$", "").strip()
        for k, v in data_dict.items()
    }

    def replace_in_paragraphs(paragraphs):
        for p in paragraphs:
            for key, value in clean_data.items():
                if key in p.text:
                    p.text = p.text.replace(key, value)
                    for run in p.runs:
                        run.font.name = 'Arial'
                        run.font.size = Pt(11)

    replace_in_paragraphs(doc.paragraphs)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                replace_in_paragraphs(cell.paragraphs)

    bio = io.BytesIO()
    doc.save(bio)
    bio.seek(0)
    return bio

# --- THẨM ĐỊNH TỨC THÌ FILE A (PDF) VÀ FILE B (PDF) ---
def check_file_a_validity(client, uploaded_file, model_choice):
    try:
        pdf_part = make_pdf_part(uploaded_file)
        prompt = """
        Hãy phân tích tài liệu PDF này và kiểm tra xem:
        Tài liệu này có phải là một trong các loại sau không:
        1. Tiêu chuẩn cơ sở máy biến áp (TCCS 01, TCCS 10, Tiêu chuẩn kỹ thuật MBA phân phối của EVN/Tổng công ty Điện lực).
        2. Biên bản kiểm định / thử nghiệm / thí nghiệm xuất xưởng hoặc định kỳ của MÁY BIẾN ÁP (máy biến thế).

        YÊU CẦU TRẢ VỀ DUY NHẤT ĐỊNH DẠNG JSON:
        {
            "is_valid": true/false,
            "doc_type": "TCCS_01" hoặc "TCCS_10" hoặc "BBTN_MBA" hoặc "OTHER",
            "reason": "Giải thích ngắn gọn căn cứ xác định loại tài liệu"
        }
        """
        response = client.models.generate_content(
            model=model_choice,
            contents=[pdf_part, prompt],
            config=types.GenerateContentConfig(response_mime_type="application/json")
        )
        data = extract_json(response.text)
        if data:
            return data
        return {"is_valid": False, "reason": "Không thể trích xuất kết quả JSON"}
    except Exception as e:
        return {"is_valid": False, "reason": str(e)}

def check_file_b_validity(client, uploaded_file, model_choice):
    try:
        pdf_part = make_pdf_part(uploaded_file)
        prompt = """
        Hãy phân tích tài liệu PDF này và kiểm tra xem:
        Đây có phải là Biên bản kiểm định / Biên bản thử nghiệm / Thí nghiệm kỹ thuật của MÁY BIẾN ÁP (máy biến thế) hay không?

        YÊU CẦU TRẢ VỀ DUY NHẤT ĐỊNH DẠNG JSON:
        {
            "is_bbtn_mba": true/false,
            "reason": "Giải thích ngắn gọn căn cứ xác định"
        }
        """
        response = client.models.generate_content(
            model=model_choice,
            contents=[pdf_part, prompt],
            config=types.GenerateContentConfig(response_mime_type="application/json")
        )
        data = extract_json(response.text)
        if data:
            return data
        return {"is_bbtn_mba": False, "reason": "Không thể trích xuất kết quả JSON"}
    except Exception as e:
        return {"is_bbtn_mba": False, "reason": str(e)}

# --- GIAO DIỆN CHÍNH ---
st.title("⚡ AI Đối Soát & Thẩm Định Biên Bản Máy Biến Áp (MBA) - EVNHCMC")
st.caption("Hỗ trợ tạo & đọc bộ nhớ đệm tiêu chuẩn `.json` tiết kiệm token, quét vét cạn 100% thông số File đối soát & thẩm định kết luận biên bản")

# Đọc biến môi trường hoặc secrets an toàn
env_api_key = os.environ.get("GEMINI_API_KEY", "")
if not env_api_key:
    try:
        if "GEMINI_API_KEY" in st.secrets:
            env_api_key = st.secrets["GEMINI_API_KEY"]
    except Exception:
        pass

with st.sidebar:
    st.header("⚙️ Cấu hình Hệ thống")
    api_key_input = st.text_input(
        "Nhập Gemini API Key (AIzaSy... hoặc AQ...):",
        value=env_api_key,
        type="password",
        help="Khóa API được làm sạch tự động để loại bỏ ký tự lỗi mã hóa."
    )
    api_key = sanitize_api_key(api_key_input)

    if not api_key:
        st.info("💡 Vui lòng cung cấp API Key để ứng dụng thẩm định và xử lý hồ sơ.")

    model_name = st.selectbox("Mô hình AI:", ["gemini-2.5-flash", "gemini-2.5-pro"], index=0)

    st.divider()
    st.markdown("**Hồ sơ yêu cầu:**")
    st.markdown("- File Gốc (A): `TCCS 01 / TCCS 10 / BBTN chuẩn` (`.pdf` hoặc `.json` đã lưu)")
    st.markdown("- File Đối Chiếu (B): `Biên bản kiểm định / thử nghiệm MBA` (`.pdf`)")

    st.divider()
    st.subheader("📚 Lịch sử bộ nhớ")
    hist = load_knowledge_base()
    st.write(f"Số phiên đã ghi nhận: **{len(hist)}**")
    if st.button("Xóa bộ nhớ học tập"):
        if os.path.exists(KNOWLEDGE_FILE):
            os.remove(KNOWLEDGE_FILE)
            st.success("Đã làm sạch bộ nhớ!")
            st.rerun()

# --- 2 CỘT TẢI TÀI LIỆU VỚI CƠ CHẾ KIỂM TRA TỨC THÌ ---
col1, col2 = st.columns(2)

with col1:
    st.subheader("1. File Gốc (A) - PDF hoặc JSON tiêu chuẩn")
    file_a = st.file_uploader(
        "Tải lên TCCS 01 / TCCS 10 / Biên bản chuẩn (PDF) hoặc file tiêu chuẩn (.JSON)",
        type=["pdf", "json"],
        key="file_a"
    )

    if file_a:
        ext_a = os.path.splitext(file_a.name)[1].lower()
        safe_a_id = f"{file_a.name}_{file_a.size}"

        if ext_a == ".json":
            if st.session_state.file_a_id != safe_a_id:
                try:
                    raw_json = json.loads(file_a.getvalue().decode("utf-8"))
                    st.session_state.file_a_valid = True
                    st.session_state.file_a_id = safe_a_id
                    st.session_state.file_a_mode = "json"
                    st.session_state.file_a_json_content = raw_json
                    st.session_state.cached_std_json = None
                    ten_tl = raw_json.get("ten_tai_lieu", file_a.name)
                    st.session_state.file_a_msg = f"JSON Tiêu chuẩn ({ten_tl}) - Đã nạp trực tiếp, tiết kiệm token!"
                except Exception as e:
                    st.session_state.file_a_valid = False
                    st.session_state.file_a_id = safe_a_id
                    st.session_state.file_a_mode = "json"
                    st.session_state.file_a_json_content = None
                    st.session_state.file_a_msg = f"File JSON không hợp lệ hoặc bị lỗi cú pháp: {e}"

            if st.session_state.file_a_valid:
                st.success(f"✅ Hợp lệ: {st.session_state.file_a_msg}")
                with st.expander("👁️ Xem nhanh nội dung JSON tiêu chuẩn"):
                    st.json(st.session_state.file_a_json_content)
            else:
                st.error(f"❌ LỖI FILE JSON: {st.session_state.file_a_msg}")

        else:
            if not api_key:
                st.warning("⚠️ Vui lòng nhập API Key ở thanh bên trái trước để thẩm định file.")
            else:
                if st.session_state.file_a_id != safe_a_id:
                    with st.spinner("🔍 Đang thẩm định tính hợp lệ của File Gốc (PDF)..."):
                        client_temp = genai.Client(api_key=api_key)
                        res_a = check_file_a_validity(client_temp, file_a, model_name)
                        st.session_state.file_a_mode = "pdf"
                        st.session_state.file_a_json_content = None
                        st.session_state.cached_std_json = None
                        if res_a.get("is_valid"):
                            st.session_state.file_a_valid = True
                            st.session_state.file_a_id = safe_a_id
                            st.session_state.file_a_msg = f"{res_a.get('doc_type')} - {res_a.get('reason')}"
                        else:
                            st.session_state.file_a_valid = False
                            st.session_state.file_a_id = safe_a_id
                            st.session_state.file_a_msg = res_a.get("reason", "Tài liệu không đúng TCCS 01, TCCS 10 hoặc BBTN MBA.")

                if st.session_state.file_a_valid:
                    st.success(f"✅ Hợp lệ: {st.session_state.file_a_msg}")

                    if st.button("📦 Trích xuất File Gốc này thành .JSON (Tiết kiệm token lần sau)", use_container_width=True):
                        with st.spinner("⏳ Đang bóc tách toàn bộ tiêu chuẩn & dung sai ra file .json..."):
                            try:
                                client_temp = genai.Client(api_key=api_key)
                                std_data = extract_standard_to_json(client_temp, file_a, model_name)
                                if std_data:
                                    st.session_state.cached_std_json = std_data
                                    st.success("✅ Đã trích xuất thành công! Hãy bấm nút tải xuống bên dưới.")
                                else:
                                    st.error("❌ Không thể trích xuất cấu trúc JSON từ file PDF này.")
                            except Exception as e:
                                st.error(f"❌ Lỗi trích xuất JSON: {e}")

                    if st.session_state.cached_std_json:
                        json_str = json.dumps(st.session_state.cached_std_json, ensure_ascii=False, indent=4)
                        base_name = os.path.splitext(file_a.name)[0]
                        st.download_button(
                            label="💾 TẢI FILE TIÊU CHUẨN (.JSON)",
                            data=json_str.encode("utf-8"),
                            file_name=f"Tieu_Chuan_{base_name}.json",
                            mime="application/json",
                            use_container_width=True
                        )
                else:
                    st.error(f"❌ SAI ĐỊNH DẠNG FILE GỐC: {st.session_state.file_a_msg}\n\n👉 Vui lòng tải lại đúng file TCCS 01, TCCS 10, Biên bản kiểm định MBA (PDF) hoặc file tiêu chuẩn (.JSON)!")

with col2:
    st.subheader("2. File Đối Chiếu (B)")
    file_b = st.file_uploader("Biên bản kiểm định / thử nghiệm MBA (PDF)", type=["pdf"], key="file_b")

    if file_b:
        if not api_key:
            st.warning("⚠️ Vui lòng nhập API Key ở thanh bên trái trước để thẩm định file.")
        else:
            safe_b_id = f"{file_b.name}_{file_b.size}"
            if st.session_state.file_b_id != safe_b_id:
                with st.spinner("🔍 Đang thẩm định tính hợp lệ của File Đối Chiếu..."):
                    client_temp = genai.Client(api_key=api_key)
                    res_b = check_file_b_validity(client_temp, file_b, model_name)
                    if res_b.get("is_bbtn_mba"):
                        st.session_state.file_b_valid = True
                        st.session_state.file_b_id = safe_b_id
                        st.session_state.file_b_msg = res_b.get("reason", "Biên bản thử nghiệm MBA hợp lệ.")
                    else:
                        st.session_state.file_b_valid = False
                        st.session_state.file_b_id = safe_b_id
                        st.session_state.file_b_msg = res_b.get("reason", "Tài liệu không phải là biên bản thử nghiệm máy biến áp.")

            if st.session_state.file_b_valid:
                st.success(f"✅ Hợp lệ: {st.session_state.file_b_msg}")
            else:
                st.error(f"❌ SAI FILE ĐỐI CHIẾU: {st.session_state.file_b_msg}\n\n👉 Vui lòng tải lại đúng file Biên bản kiểm định/thử nghiệm máy biến thế!")

st.write("")

# Chỉ kích hoạt nút chạy khi cả 2 file đều hợp lệ
can_run = st.session_state.file_a_valid and st.session_state.file_b_valid

if st.button("🚀 BẮT ĐẦU ĐỐI SOÁT, THẨM ĐỊNH & XUẤT BÁO CÁO", type="primary", use_container_width=True, disabled=not can_run):
    status_box = st.status("Đang tiến hành quét vét cạn & thẩm định toàn diện biên bản MBA...", expanded=True)

    try:
        client = genai.Client(api_key=api_key)

        status_box.write("⏳ Đang chuẩn bị dữ liệu đầu vào cho AI...")
        pdf_part_2 = make_pdf_part(file_b)

        hist_items = load_knowledge_base()
        history_context = ""
        if hist_items:
            history_context = f"\n[LỊCH SỬ ĐỐI SOÁT TRƯỚC ĐÓ ĐỂ ĐẢM BẢO NHẤT QUÁN]:\n{json.dumps(hist_items[-3:], ensure_ascii=False)}"

        system_instruction = """
        Bạn là Chuyên gia Cao cấp về Thí nghiệm & Kiểm định Máy Biến Áp Phân Phối (EVN / TCCS 01 / TCCS 10).
        NGUYÊN TẮC BẮT BUỘC (QUÉT VÉT CẠN 100%):
        1. Bạn PHẢI liệt kê và đối soát TOÀN BỘ từng thông số, từng phép đo, từng pha (A/B/C hoặc AB/BC/CA), từng nấc phân áp (1, 2, 3, 4, 5...) có xuất hiện trong File 2 (Biên bản thử nghiệm MBA).
        2. TUYỆT ĐỐI KHÔNG ĐƯỢC tóm tắt, gộp dòng hay bỏ qua bất kỳ phép đo nào dù là hạng mục ĐẠT hay KHÔNG ĐẠT.
        3. Đối soát đầy đủ toàn bộ các nhóm chỉ tiêu:
           - Thông tin nhãn máy & thông số định mức (Công suất, điện áp, tổ đấu dây, năm sản xuất, số chế tạo, hãng...).
           - Kiểm tra bên ngoài / ngoại quan, độ kín, tiếp địa, phụ kiện (nếu có trong File 2).
           - Tỷ số biến đổi điện áp (K) và Tổ đấu dây tại TẤT CẢ các nấc phân áp.
           - Điện trở một chiều (DC) cuộn Cao áp và Hạ áp tại TẤT CẢ các pha/nấc, tính độ lệch giữa các pha (%) và quy đổi nhiệt độ nếu tiêu chuẩn có yêu cầu.
           - Thử nghiệm không tải: Tổn hao không tải (Po), Dòng điện không tải (Io%).
           - Thử nghiệm ngắn mạch: Tổn hao ngắn mạch (Pk quy về nhiệt độ chuẩn 75°C), Điện áp ngắn mạch (Uk%).
           - TỔNG TỔN HAO CỦA MBA (Po + Pk): Bắt buộc tính toán và đối chiếu với ngưỡng cho phép nếu có.
           - Điện trở cách điện cuộn dây (R15s, R60s, hệ số hấp thụ KHA = R60/R15) và nhiệt độ đo.
           - Thử nghiệm điện áp tăng cao tần số công nghiệp (AC withstand) và Thử nghiệm điện áp cảm ứng (Induced overvoltage).
           - Thử nghiệm dầu cách điện: Điện áp đánh thủng (kV), hàm lượng ẩm, tạp chất cơ học, góc tổn hao điện môi tgδ (nếu có).
           - Bất kỳ hạng mục đo lường bổ sung nào khác có mặt trong File 2.
        4. Với các thông số có trong File 2 nhưng không có ngưỡng quy định tương ứng trong File 1, vẫn PHẢI đưa vào bảng Comparison và ghi rõ cột Nguong_cho_phep là "Không quy định trong File chuẩn" và Result là "KHÔNG ĐÁNH GIÁ / CHỈ GHI NHẬN".
        5. Thẩm định ĐỘ TRUNG THỰC/CHÍNH XÁC của phần "Kết luận" ghi trên Biên bản hiện trường (File 2).
        """

        schema_instruction = """
        YÊU CẦU TRẢ VỀ ĐỊNH DẠNG JSON NGUYÊN KHỐI DUY NHẤT theo đúng schema sau:
        {
          "Thong_Tin_Chung": "Tổng hợp đầy đủ thông tin nhãn máy, trạm, chủng loại, công suất (kVA), điện áp, tổ đấu dây, số chế tạo, hãng SX, đơn vị thí nghiệm, ngày đo.",
          "Danh_Gia_Chi_Tiet": "Đánh giá tổng thể theo từng nhóm hạng mục (K, DC, Po/Io%, Pk/Uk%, Tổng tổn hao Po+Pk, Cách điện, Chịu áp AC & Cảm ứng, Dầu cách điện, Ngoại quan). Nêu rõ số lượng hạng mục Đạt / Không đạt / Cần lưu ý.",
          "Danh_Gia_Ket_Luan": "- Trích dẫn nguyên văn 'Nội dung Kết luận' ghi trên Biên bản hiện trường.\\n- Đánh giá Chuyên gia: So sánh kết luận gốc đó với toàn bộ dữ liệu thực tế đo được ở tất cả các hạng mục.\\n- Khẳng định rõ ràng: Kết luận trên biên bản là KHỚP (Chính xác) hay KHÔNG KHỚP (Sai lệch/Bỏ sót rủi ro/Chẩn đoán Đạt hay Không Đạt sai tiêu chuẩn). Nêu rõ lý do.",
          "Nhan_Dinh_Rui_Ro": "Nhận định chuyên môn tổng thể về tình trạng kỹ thuật, độ lão hóa cách điện, tổn hao, nguy cơ sự cố của MBA.",
          "Khuyen_Nghi": "Đề xuất vận hành cụ thể (Đủ điều kiện đóng điện/lắp đặt, cần theo dõi, lọc dầu, thử lại hạng mục nào, hoặc loại bỏ/bảo hành).",
          "Summary": [
            {"Thong_tin": "Tên thông tin chung", "File_chuan_A": "Yêu cầu/Giá trị chuẩn", "File_doi_chieu_B": "Thực tế trên File 2", "Ket_luan_so_bo": "Khớp / Sai lệch / Ghi nhận"}
          ],
          "Comparison": [
            {"Hang_muc": "Tên nhóm phép đo (ví dụ: Tỷ số biến K, Điện trở DC, Không tải, Ngắn mạch, Tổng tổn hao, Cách điện...)", "Parameter": "Chi tiết pha/nấc/vị trí đo", "Unit": "Đơn vị", "Gia_tri_goc": "Giá trị chuẩn từ File 1", "Gia_tri_doi_chieu": "Giá trị thực tế trên File 2", "Do_lech_phan_tram": "Độ lệch % hoặc chênh lệch", "Nguong_cho_phep": "Ngưỡng dung sai theo File 1", "Result": "ĐẠT / KHÔNG ĐẠT / KHÁC BIỆT / GHI NHẬN"}
          ],
          "Discrepancy_Alert": [
            {"Warning": "Tên cảnh báo hoặc hạng mục không đạt/sai lệch", "Detail": "Giải thích chi tiết số liệu vượt ngưỡng và rủi ro kỹ thuật"}
          ]
        }
        NHẮC LẠI: Bảng 'Comparison' phải liệt kê TOÀN BỘ từng dòng dữ liệu đo được từ File 2, KHÔNG ĐƯỢC cắt bớt hoặc gộp dòng.
        """

        if st.session_state.file_a_mode == "json" and st.session_state.file_a_json_content:
            std_json_text = json.dumps(st.session_state.file_a_json_content, ensure_ascii=False)
            prompt_main = f"""
            [DỮ LIỆU TIÊU CHUẨN CHUẨN HÓA (FILE GỐC A - DẠNG JSON)]:
            {std_json_text}

            Dựa trên Dữ liệu Tiêu chuẩn JSON ở trên (File 1) và TOÀN BỘ nội dung Biên bản kiểm định MBA (File 2 PDF đính kèm), hãy bóc tách và đối soát 100% các thông số có trong File 2.
            {history_context}

            {schema_instruction}
            """
            contents_payload = [pdf_part_2, prompt_main]
        else:
            pdf_part_1 = make_pdf_part(file_a)
            prompt_main = f"""
            Dựa trên File 1 (Chuẩn/TCCS PDF) và TOÀN BỘ nội dung File 2 (Biên bản kiểm định MBA PDF), hãy bóc tách và đối soát 100% các thông số có trong File 2.
            {history_context}

            {schema_instruction}
            """
            contents_payload = [pdf_part_1, pdf_part_2, prompt_main]

        status_box.write("🧠 Đang quét vét cạn 100% thông số từ File 2, đối soát tiêu chuẩn và thẩm định tổng thể...")
        response = client.models.generate_content(
            model=model_name,
            contents=contents_payload,
            config=types.GenerateContentConfig(
                system_instruction=system_instruction,
                response_mime_type="application/json",
                temperature=0.1,
                max_output_tokens=65536
            )
        )
        data_result = extract_json(response.text)

        if data_result:
            status_box.update(label="Đối soát & Thẩm định hoàn tất thành công!", state="complete", expanded=False)

            save_to_knowledge_base({
                "timestamp": time.strftime("%Y-%m-%d %H:%M:%S"),
                "file_a": file_a.name,
                "file_b": file_b.name,
                "evaluation_match": str(data_result.get("Danh_Gia_Ket_Luan", ""))[:250],
                "alerts_summary": data_result.get("Discrepancy_Alert", [])[:3]
            })

            st.subheader("📑 Kết quả thẩm định & Đối soát kỹ thuật MBA")

            with st.expander("📌 1. Thông tin chung máy biến áp", expanded=True):
                st.write(data_result.get("Thong_Tin_Chung", "Chưa có dữ liệu"))

            with st.expander("📊 2. Đánh giá số liệu đo so với tiêu chuẩn / File gốc", expanded=True):
                st.write(data_result.get("Danh_Gia_Chi_Tiet", "Chưa có dữ liệu"))

            with st.expander("🔍 3. Thẩm định tính chuẩn xác của Kết luận Biên bản", expanded=True):
                eval_text = str(data_result.get("Danh_Gia_Ket_Luan", ""))
                if "KHÔNG KHỚP" in eval_text.upper():
                    st.error(eval_text)
                else:
                    st.success(eval_text)

            with st.expander("⚠️ 4. Nhận định rủi ro & Tình trạng cách điện", expanded=True):
                st.write(data_result.get("Nhan_Dinh_Rui_Ro", "Chưa có dữ liệu"))

            with st.expander("💡 5. Khuyến nghị giải pháp vận hành", expanded=True):
                st.write(data_result.get("Khuyen_Nghi", "Chưa có dữ liệu"))

            st.divider()

            st.subheader("📋 Cảnh báo & Sai lệch chính (Discrepancy Alert)")
            alerts = data_result.get("Discrepancy_Alert", [])
            if alerts:
                for alert in alerts:
                    st.warning(f"**{alert.get('Warning')}**: {alert.get('Detail')}")
            else:
                st.success("Không phát hiện sai lệch bất thường vượt ngưỡng dung sai cho phép.")

            tab1, tab2 = st.tabs(["📊 Bảng So Sánh Chi Tiết", "📄 Tóm Tắt Thông Tin"])
            with tab1:
                df_comp = pd.DataFrame(data_result.get("Comparison", []))
                if not df_comp.empty:
                    st.dataframe(df_comp, use_container_width=True)
                else:
                    st.info("Không có dữ liệu đối chiếu tham số.")
            with tab2:
                df_sum = pd.DataFrame(data_result.get("Summary", []))
                if not df_sum.empty:
                    st.dataframe(df_sum, use_container_width=True)
                else:
                    st.info("Không có dữ liệu tóm tắt.")

            dl_col1, dl_col2 = st.columns(2)

            with dl_col1:
                excel_buffer = io.BytesIO()
                with pd.ExcelWriter(excel_buffer, engine='openpyxl') as writer:
                    for sheet_name in ["Summary", "Comparison", "Discrepancy_Alert"]:
                        content = data_result.get(sheet_name, [])
                        display_name = sheet_name.replace("_", " ")[:31]
                        df_sheet = pd.DataFrame(content)
                        df_sheet.to_excel(writer, sheet_name=display_name, index=False)
                        worksheet = writer.sheets[display_name]
                        for col in worksheet.columns:
                            worksheet.column_dimensions[col[0].column_letter].width = 28

                st.download_button(
                    label="📥 TẢI BÁO CÁO EXCEL ĐỐI SOÁT (.XLSX)",
                    data=excel_buffer.getvalue(),
                    file_name=f"Bao_Cao_Doi_Soat_MBA_{int(time.time())}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    type="primary",
                    use_container_width=True
                )

            with dl_col2:
                word_data = {
                    "{{THONG_TIN_CHUNG}}": data_result.get("Thong_Tin_Chung", ""),
                    "{{DANH_GIA}}": data_result.get("Danh_Gia_Chi_Tiet", ""),
                    "{{DANH_GIA_KET_LUAN}}": data_result.get("Danh_Gia_Ket_Luan", ""),
                    "{{NHAN_DINH}}": data_result.get("Nhan_Dinh_Rui_Ro", ""),
                    "{{KHUYEN_NGHI}}": data_result.get("Khuyen_Nghi", "")
                }
                doc_bytes = fill_report_bytes(word_data)
                if doc_bytes:
                    st.download_button(
                        label="📥 TẢI BÁO CÁO THẨM ĐỊNH (.DOCX)",
                        data=doc_bytes,
                        file_name=f"Bao_Cao_Tham_Dinh_MBA_{int(time.time())}.docx",
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                        use_container_width=True
                    )
                else:
                    st.info("ℹ️ Thêm file `Bao_Cao_mau.docx` vào cùng thư mục nếu muốn xuất thêm báo cáo Word.")

        else:
            status_box.update(label="Lỗi phân tích dữ liệu trả về!", state="error")
            st.error("Không thể phân tích dữ liệu JSON trả về từ mô hình.")
            st.text_area("Dữ liệu phản hồi gốc:", response.text, height=200)

    except Exception as e:
        status_box.update(label="Có lỗi phát sinh!", state="error")
        st.error(f"❌ Đã xảy ra lỗi kết nối hoặc xử lý: {str(e)}")
