import streamlit as st
import os
import time
import json
import re
import io
import unicodedata
import pandas as pd
from google import genai
from google.genai import types

# --- CẤU HÌNH TRANG WEB ---
st.set_page_config(
    page_title="AI Đối Soát Máy Biến Áp (MBA) - EVNHCMC",
    page_icon="⚡",
    layout="wide"
)

def sanitize_api_key(raw_key: str) -> str:
    """Loại bỏ ký tự lạ, chuyển Cyrillic về Latin và lọc bỏ ký tự phi ASCII"""
    if not raw_key:
        return ""
    # Chuyển đổi ký tự Cyrillic 'А' (\u0410) và 'а' (\u0430) thành 'A' / 'a' Latin
    cleaned = raw_key.replace('\u0410', 'A').replace('\u0430', 'a')
    # Chuẩn hóa Unicode
    cleaned = unicodedata.normalize('NFKD', cleaned)
    # Loại bỏ khoảng trắng và ký tự ngoài ASCII 128
    cleaned = cleaned.strip().encode('ascii', 'ignore').decode('ascii')
    return cleaned

KNOWLEDGE_FILE = "knowledge_mba_history.json"

# Quản lý trạng thái thẩm định tức thì qua Session State
if "file_a_valid" not in st.session_state:
    st.session_state.file_a_valid = False
    st.session_state.file_a_id = ""
    st.session_state.file_a_msg = ""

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
        st.warning(f"Không thể ghi nhận tri thức học lịch sử: {e}")

# --- ĐÓNG GÓI PDF THÀNH INLINE BYTES (TƯƠNG THÍCH CẢ ĐẦU AQ. VÀ AIzaSy...) ---
def make_pdf_part(uploaded_file):
    """Bọc dữ liệu PDF thành Part trực tiếp, không phụ thuộc FileService Cloud"""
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

# --- THẨM ĐỊNH TỨC THÌ FILE A VÀ FILE B ---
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
st.title("⚡ AI Đối Soát & So Sánh Thông Số Máy Biến Áp (MBA)")
st.caption("Hệ thống thẩm định tức thì tài liệu đầu vào & Đối soát hồ sơ thí nghiệm theo TCCS 01 / TCCS 10 / EVN")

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
        "Nhập Gemini API Key của bạn:", 
        value=env_api_key, 
        type="password",
        placeholder="Dán mã API Key vào đây (AIza... hoặc AQ...)",
        help="Khóa API được làm sạch tự động để loại bỏ lỗi mã hóa."
    )
    api_key = sanitize_api_key(api_key_input)
    
    if not api_key:
        st.info("💡 Bạn cần cung cấp API Key để ứng dụng thẩm định và xử lý hồ sơ.")
        
    model_name = st.selectbox("Mô hình AI:", ["gemini-2.5-flash", "gemini-2.5-pro","gemini-3.6-flash"], index=0)
    
    st.divider()
    st.subheader("📚 Lịch sử bộ nhớ")
    hist = load_knowledge_base()
    st.write(f"Số phiên đã ghi nhận: **{len(hist)}**")
    if st.button("Xóa bộ nhớ học tập"):
        if os.path.exists(KNOWLEDGE_FILE):
            os.remove(KNOWLEDGE_FILE)
            st.success("Đã làm sạch bộ nhớ!")
            st.rerun()

# 2 Cột tải tài liệu với cơ chế DÒ LỖI TỨC THÌ
col1, col2 = st.columns(2)

# --- CỘT 1: FILE GỐC (A) ---
with col1:
    st.subheader("1. File Gốc (A)")
    file_a = st.file_uploader("TCCS 01 / TCCS 10 / Biên bản chuẩn (PDF)", type=["pdf"], key="file_a")
    
    if file_a:
        if not api_key:
            st.warning("⚠️ Vui lòng nhập API Key ở thanh bên trái trước để thẩm định file.")
        else:
            safe_a_id = f"{file_a.name}_{file_a.size}"
            if st.session_state.file_a_id != safe_a_id:
                with st.spinner("🔍 Đang thẩm định tính hợp lệ của File Gốc..."):
                    client_temp = genai.Client(api_key=api_key)
                    res_a = check_file_a_validity(client_temp, file_a, model_name)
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
            else:
                st.error(f"❌ SAI ĐỊNH DẠNG FILE GỐC: {st.session_state.file_a_msg}\n\n👉 Vui lòng tải lại đúng file TCCS 01, TCCS 10 hoặc Biên bản kiểm định MBA!")

# --- CỘT 2: FILE ĐỐI CHIẾU (B) ---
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

can_run = st.session_state.file_a_valid and st.session_state.file_b_valid

# --- XỬ LÝ ĐỐI SOÁT CHUYÊN SÂU ---
if st.button("📊 BẮT ĐẦU ĐỐI SOÁT & XUẤT BÁO CÁO EXCEL", type="primary", use_container_width=True, disabled=not can_run):
    try:
        client = genai.Client(api_key=api_key)
        
        with st.status("Đang tiến hành đối soát chi tiết thông số MBA...", expanded=True) as status:
            st.write("⏳ Đang chuẩn bị tệp dữ liệu...")
            pdf_part_1 = make_pdf_part(file_a)
            pdf_part_2 = make_pdf_part(file_b)

            hist_items = load_knowledge_base()
            history_context = ""
            if hist_items:
                history_context = f"\n[LỊCH SỬ ĐỐI SOÁT TRƯỚC ĐÓ ĐỂ ĐỒNG NHẤT TIÊU CHÍ VÀ DUNG SAI]:\n{json.dumps(hist_items[-3:], ensure_ascii=False)}"

            system_instruction = """
            Bạn là Chuyên gia Cao cấp về Thí nghiệm & Kiểm định Máy Biến Áp Phân Phối (EVN/TCCS).
            Nhiệm vụ của bạn: Đối soát toàn diện các hạng mục đo lường giữa File 1 (Chuẩn / TCCS 01 / TCCS 10) với File 2 (Biên bản kiểm định đối chiếu).
            Tiêu chuẩn kiểm tra:
            1. Tỷ số biến đổi điện áp (K) và Tổ đấu dây ở tất cả các nấc phân áp.
            2. Điện trở một chiều (DC) các cuộn dây Cao áp và Hạ áp, tính độ lệch pha (%) so với quy chuẩn.
            3. Thử nghiệm không tải: Tổn hao không tải (Po), Dòng điện không tải (Io%).
            4. Thử nghiệm ngắn mạch: Tổn hao ngắn mạch (Pk quy về 75°C), Điện áp ngắn mạch (Uk%).
            5. Điện trở cách điện cuộn dây (R60s, R15s, Hệ số hấp thụ KHA = R60/R15).
            6. Thử nghiệm đặc tính cách điện của dầu: Điện áp đánh thủng (kV), hàm lượng ẩm, tạp chất.
            """

            prompt_main = f"""
            Dựa trên File 1 (Chuẩn/TCCS) và File 2 (Biên bản đối chiếu), hãy thực hiện đối soát chi tiết và phát hiện mọi điểm bất thường, sai khác hoặc vượt ngưỡng dung sai cho phép.
            {history_context}

            YÊU CẦU TRẢ VỀ ĐỊNH DẠNG JSON NGUYÊN KHỐI DUY NHẤT theo đúng schema sau (không thêm markdown hay giải thích thừa):
            {{
              "Summary": [
                {{"Thong_tin": "Trạm / Model / Công suất / Hãng sản xuất", "File_chuan_A": "...", "File_doi_chieu_B": "...", "Ket_luan_so_bo": "Khớp / Sai lệch"}}
              ],
              "Comparison": [
                {{"Hang_muc": "Tên hạng mục đo (DC, K, Po, Pk, R60...)", "Parameter": "Tham số (Pha A/B/C, Nấc...)", "Unit": "Đơn vị (V, A, W, Ohm, MOhm, kV...)", "Gia_tri_goc": "...", "Gia_tri_doi_chieu": "...", "Do_lech_phan_tram": "...", "Nguong_cho_phep": "...", "Result": "ĐẠT / KHÔNG ĐẠT / KHÁC BIỆT"}}
              ],
              "Discrepancy_Alert": [
                {{"Warning": "Sai khác hoặc vượt ngưỡng", "Detail": "Phân tích rủi ro kỹ thuật và khuyến nghị vận hành"}}
              ]
            }}
            Lưu ý: Bóc tách toàn diện tất cả các thông số có trong tài liệu.
            """

            st.write("🧠 AI Chuyên gia đang thực hiện đối soát chi tiết & đánh giá dung sai...")
            response = client.models.generate_content(
                model=model_name,
                contents=[pdf_part_1, pdf_part_2, prompt_main],
                config=types.GenerateContentConfig(
                    system_instruction=system_instruction,
                    response_mime_type="application/json"
                )
            )
            data_result = extract_json(response.text)
            
            status.update(label="Đối soát hoàn tất thành công!", state="complete")

        if data_result:
            save_to_knowledge_base({
                "timestamp": time.strftime("%Y-%m-%d %H:%M:%S"),
                "file_a": file_a.name,
                "file_b": file_b.name,
                "alerts_summary": data_result.get("Discrepancy_Alert", [])[:3]
            })

            st.subheader("📋 Cảnh báo & Sai lệch chính (Discrepancy Alert)")
            alerts = data_result.get("Discrepancy_Alert", [])
            if alerts:
                for alert in alerts:
                    st.warning(f"**{alert.get('Warning')}**: {alert.get('Detail')}")
            else:
                st.success("Không phát hiện sai lệch bất thường vượt ngưỡng dung sai cho phép.")

            tab1, tab2 = st.tabs(["📊 Bảng So Sánh Chi Tiết", "📄 Thông Tin Chung MBA"])
            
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

            excel_buffer = io.BytesIO()
            with pd.ExcelWriter(excel_buffer, engine='openpyxl') as writer:
                for sheet_name, content in data_result.items():
                    display_name = sheet_name.replace("_", " ")[:31]
                    df_sheet = pd.DataFrame(content)
                    df_sheet.to_excel(writer, sheet_name=display_name, index=False)
                    worksheet = writer.sheets[display_name]
                    for col in worksheet.columns:
                        worksheet.column_dimensions[col[0].column_letter].width = 28

            st.download_button(
                label="📥 TẢI VỀ BÁO CÁO EXCEL ĐỐI SOÁT MBA (.XLSX)",
                data=excel_buffer.getvalue(),
                file_name=f"Bao_Cao_Doi_Soat_MBA_{int(time.time())}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                use_container_width=True
            )

        else:
            st.error("Không thể phân tích dữ liệu JSON trả về từ mô hình.")
            st.text_area("Dữ liệu phản hồi gốc:", response.text, height=200)

    except Exception as e:
        st.error(f"Đã xảy ra lỗi kết nối hoặc xử lý: {str(e)}")
