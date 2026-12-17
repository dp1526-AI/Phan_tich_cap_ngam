import streamlit as st
from google import genai
from google.genai import types
import time, os, re, json, io
from docx import Document
from docx.shared import Pt

st.set_page_config(
    page_title="AI Phân Tích & Thẩm Định Cáp Ngầm EVNHCMC",
    page_icon="⚡",
    layout="wide"
)

KNOWLEDGE_FILE = "knowledge_history.json"
QT_CACHE_FILE = "qt_ct_02_cache.json"

# Khởi tạo file lịch sử nếu chưa có
if not os.path.exists(KNOWLEDGE_FILE):
    with open(KNOWLEDGE_FILE, "w", encoding="utf-8") as f:
        json.dump([], f, ensure_ascii=False, indent=4)

# Quản lý trạng thái thẩm định file
if "bb_valid" not in st.session_state:
    st.session_state.bb_valid = False
    st.session_state.bb_name = ""
    st.session_state.bb_msg = ""

def clean_api_key(key: str) -> str:
    """Loại bỏ triệt để ký tự Cyrillic \u0410 và ký tự ngoài ASCII khỏi API Key"""
    if not key:
        return ""
    k = key.replace('\u0410', 'A')
    k = k.strip().encode('ascii', 'ignore').decode('ascii')
    return k

def load_qt_cache():
    """Đọc bản ghi nhớ QT-CT-02 đã lưu cục bộ"""
    if os.path.exists(QT_CACHE_FILE):
        try:
            with open(QT_CACHE_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
                if data.get("content"):
                    return data
        except Exception:
            return None
    return None

def save_qt_cache(filename, summary_content, updated_at=None):
    """Lưu bản ghi nhớ QT-CT-02 xuống đĩa để dùng vĩnh viễn cho các lần sau"""
    cache_data = {
        "filename": filename,
        "updated_at": updated_at or time.strftime("%Y-%m-%d %H:%M:%S"),
        "content": summary_content
    }
    with open(QT_CACHE_FILE, "w", encoding="utf-8") as f:
        json.dump(cache_data, f, ensure_ascii=False, indent=4)
    return cache_data

def save_to_knowledge_base(record_info):
    try:
        with open(KNOWLEDGE_FILE, "r+", encoding="utf-8") as f:
            history = json.load(f)
            history.append(record_info)
            f.seek(0)
            json.dump(history[-20:], f, ensure_ascii=False, indent=4)
            f.truncate()
    except Exception as e:
        st.warning(f"⚠️ Không thể lưu lịch sử: {e}")

def fill_report_bytes(data_dict, template_path="Bao_Cao_mau.docx"):
    if not os.path.exists(template_path):
        return None

    doc = Document(template_path)
    clean_data = {k: str(v).replace("*", "").replace("#", "").replace("$", "").strip()
                  for k, v in data_dict.items()}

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

def upload_bytes_to_gemini(client, uploaded_file):
    safe_ascii_name = f"doc_{int(time.time() * 1000)}.pdf"
    bio = io.BytesIO(uploaded_file.getvalue())
    bio.name = safe_ascii_name

    file = client.files.upload(
        file=bio,
        config=types.UploadFileConfig(
            display_name=safe_ascii_name,
            mime_type="application/pdf"
        )
    )
    while file.state.name == "PROCESSING":
        time.sleep(1)
        file = client.files.get(name=file.name)
    return file

def check_and_extract_qt(client, uploaded_file):
    """Kiểm tra tính hợp lệ VÀ trích xuất toàn bộ tiêu chuẩn QT-CT-02 trong 1 lần gọi duy nhất"""
    try:
        pdf_file = upload_bytes_to_gemini(client, uploaded_file)
        prompt = """
        Thực hiện 2 nhiệm vụ sau với tài liệu PDF đính kèm:
        1. Kiểm tra đây có phải là Quy trình thử nghiệm cáp ngầm 'QT-CT-02' của EVNHCMC hay không.
        2. Nếu ĐÚNG, hãy trích xuất ĐẦY ĐỦ, CHÍNH XÁC mọi ngưỡng tiêu chuẩn, chỉ tiêu kỹ thuật, điều kiện đánh giá Đạt/Không Đạt, điện áp khởi phát PD, biên độ pC/dBmV, vị trí, chu kỳ CBM, quy định hộp nối/đầu cáp... để lưu làm cơ sở dữ liệu đối soát lâu dài (không bỏ sót bảng biểu/con số).

        Trả về DUY NHẤT định dạng JSON sau:
        {
            "is_qt_ct_02": true/false,
            "reason": "Giải thích ngắn gọn lý do hợp lệ/không hợp lệ",
            "extracted_standards": "Toàn bộ nội dung tiêu chuẩn kỹ thuật trích xuất dạng văn bản rõ ràng (để trống nếu false)"
        }
        """
        chat = client.chats.create(
            model="gemini-3.6-flash",
            config=types.GenerateContentConfig(response_mime_type="application/json")
        )
        res = chat.send_message(message=[pdf_file, prompt])

        try:
            client.files.delete(name=pdf_file.name)
        except Exception:
            pass

        match = re.search(r'\{.*\}', res.text, re.DOTALL)
        if match:
            return json.loads(match.group(0))
        return {"is_qt_ct_02": False, "reason": "Không thể trích xuất JSON", "extracted_standards": ""}
    except Exception as e:
        return {"is_qt_ct_02": False, "reason": str(e), "extracted_standards": ""}

def check_bb_validity(client, uploaded_file):
    try:
        pdf_file = upload_bytes_to_gemini(client, uploaded_file)
        prompt = """
        Kiểm tra tài liệu PDF này có phải là Biên bản thử nghiệm cáp ngầm (đặc biệt là thí nghiệm CBM, Phóng điện cục bộ PD, hoặc đo đạc cáp ngầm trung/cao thế) hay không.
        Trả về DUY NHẤT định dạng JSON:
        {"is_cable_report": true/false, "reason": "Giải thích ngắn gọn"}
        """
        chat = client.chats.create(
            model="gemini-3.6-flash",
            config=types.GenerateContentConfig(response_mime_type="application/json")
        )
        res = chat.send_message(message=[pdf_file, prompt])
        match = re.search(r'\{.*\}', res.text, re.DOTALL)
        if match:
            data = json.loads(match.group(0))
            return data, pdf_file
        return {"is_cable_report": False, "reason": "Không thể trích xuất JSON"}, pdf_file
    except Exception as e:
        return {"is_cable_report": False, "reason": str(e)}, None

# --- GIAO DIỆN CHÍNH ---
st.title("⚡ AI Phân Tích & Thẩm Định Biên Bản Cáp Ngầm - EVNHCMC")
st.caption("Hệ thống tự động ghi nhớ, xuất/nhập file học quy trình QT-CT-02 (tối ưu token) & Đối soát biên bản hiện trường")

qt_cache = load_qt_cache()

with st.sidebar:
    st.header("⚙️ Cấu hình hệ thống")
    raw_api_key = st.text_input("Nhập Google Gemini API Key (AQ... hoặc AIzaSy...):", type="password")
    api_key = clean_api_key(raw_api_key)
    st.divider()
    st.markdown("**Trạng thái Quy trình QT-CT-02:**")
    if qt_cache:
        st.success(f"Đã ghi nhớ: `{qt_cache['filename']}`")
        st.caption(f"Cập nhật lúc: {qt_cache['updated_at']}")

        # Nút tải file học ở sidebar
        qt_json_bytes = json.dumps(qt_cache, ensure_ascii=False, indent=4).encode("utf-8")
        st.download_button(
            label="📥 Xuất file học QT-CT-02 (.json)",
            data=qt_json_bytes,
            file_name="qt_ct_02_da_hoc.json",
            mime="application/json",
            use_container_width=True
        )

        if st.button("🗑️ Xóa bộ nhớ QT-CT-02 để nạp lại", use_container_width=True):
            if os.path.exists(QT_CACHE_FILE):
                os.remove(QT_CACHE_FILE)
            st.rerun()
    else:
        st.warning("Chưa có bộ nhớ QT-CT-02.")

    st.divider()
    st.markdown("**Yêu cầu tệp:**")
    st.markdown("- Quy trình: `QT-CT-02` (nạp PDF 1 lần hoặc nạp lại file `.json` đã xuất)")
    st.markdown("- Biên bản: `Biên bản thử nghiệm / CBM cáp ngầm`")

col1, col2 = st.columns(2)

# --- CỘT 1: FILE QUY TRÌNH (DÙNG BỘ NHỚ / XUẤT / NẠP LẠI FILE HỌC) ---
with col1:
    st.subheader("1. File Quy trình kỹ thuật (QT-CT-02)")
    if qt_cache:
        st.info(
            f"✅ **Đã sẵn sàng từ bộ nhớ QT-CT-02** (nguồn: `{qt_cache['filename']}`).\n\n"
            "Không cần tải lại PDF và không tốn token đọc lại quy trình!"
        )
        # Nút xuất file học ngay trong cột 1 để dễ thao tác
        qt_json_bytes = json.dumps(qt_cache, ensure_ascii=False, indent=4).encode("utf-8")
        st.download_button(
            label="💾 Tải về file đã học (QT-CT-02 .json)",
            data=qt_json_bytes,
            file_name="qt_ct_02_da_hoc.json",
            mime="application/json",
            key="dl_qt_col1",
            use_container_width=True
        )
        with st.expander("👁️ Xem nội dung tiêu chuẩn AI đang ghi nhớ"):
            st.text(qt_cache["content"])
        qt_ready = True
    else:
        qt_ready = False
        tab_pdf, tab_json = st.tabs(["📄 Học từ PDF gốc (1 lần)", "📂 Nạp file đã học (.json)"])

        with tab_pdf:
            uploaded_qt = st.file_uploader("Tải lên Quy trình QT-CT-02 (PDF)", type=["pdf"], key="qt_file")
            if uploaded_qt:
                if not api_key:
                    st.warning("⚠️ Vui lòng nhập API Key ở thanh bên trái trước.")
                else:
                    if st.button("💾 Đọc & Ghi nhớ QT-CT-02 (1 lần)", type="primary", use_container_width=True):
                        with st.spinner("🔍 Đang thẩm định và trích xuất toàn bộ tiêu chuẩn QT-CT-02..."):
                            client_temp = genai.Client(api_key=api_key)
                            res_qt = check_and_extract_qt(client_temp, uploaded_qt)
                            if res_qt.get("is_qt_ct_02") and res_qt.get("extracted_standards"):
                                save_qt_cache(uploaded_qt.name, res_qt["extracted_standards"])
                                st.success(f"✅ Đã học & lưu thành công: {res_qt.get('reason')}")
                                st.rerun()
                            else:
                                st.error(f"❌ SAI QUY TRÌNH HOẶC LỖI TRÍCH XUẤT: {res_qt.get('reason')}")

        with tab_json:
            uploaded_qt_json = st.file_uploader(
                "Tải lên file học đã xuất trước đó (.json) — Không tốn token",
                type=["json"],
                key="qt_json_file"
            )
            if uploaded_qt_json:
                if st.button("⚡ Nạp ngay file đã học", type="primary", use_container_width=True):
                    try:
                        imported_data = json.loads(uploaded_qt_json.getvalue().decode("utf-8"))
                        if imported_data.get("content"):
                            save_qt_cache(
                                imported_data.get("filename", uploaded_qt_json.name),
                                imported_data["content"],
                                imported_data.get("updated_at")
                            )
                            st.success("✅ Đã nạp lại tri thức QT-CT-02 thành công (0 token)!")
                            st.rerun()
                        else:
                            st.error("❌ File JSON không đúng cấu trúc file học QT-CT-02 (thiếu trường 'content').")
                    except Exception as e:
                        st.error(f"❌ Lỗi đọc file JSON: {e}")

# --- CỘT 2: UPLOAD VÀ CHECK FILE BIÊN BẢN ---
with col2:
    st.subheader("2. File Biên bản hiện trường")
    uploaded_bb = st.file_uploader("Tải lên Biên bản thử nghiệm cáp (PDF)", type=["pdf"], key="bb_file")

    if uploaded_bb:
        if not api_key:
            st.warning("⚠️ Vui lòng nhập API Key ở thanh bên trái trước để hệ thống thẩm định file.")
        else:
            safe_bb_id = f"{uploaded_bb.name}_{uploaded_bb.size}"
            if st.session_state.bb_name != safe_bb_id:
                with st.spinner("🔍 Đang thẩm định file Biên bản thử nghiệm cáp ngầm..."):
                    client_temp = genai.Client(api_key=api_key)
                    res_bb, _ = check_bb_validity(client_temp, uploaded_bb)
                    if res_bb.get("is_cable_report"):
                        st.session_state.bb_valid = True
                        st.session_state.bb_name = safe_bb_id
                        st.session_state.bb_msg = res_bb.get("reason", "Biên bản hợp lệ.")
                    else:
                        st.session_state.bb_valid = False
                        st.session_state.bb_name = safe_bb_id
                        st.session_state.bb_msg = res_bb.get("reason", "Không phải biên bản thử nghiệm cáp ngầm.")

            if st.session_state.bb_valid:
                st.success(f"✅ Hợp lệ: {st.session_state.bb_msg}")
            else:
                st.error(f"❌ SAI BIÊN BẢN: {st.session_state.bb_msg}\n\n👉 Vui lòng tải lại đúng file Biên bản thử nghiệm cáp ngầm!")

st.write("")

# --- NÚT BẮT ĐẦU PHÂN TÍCH ---
can_run = qt_ready and st.session_state.bb_valid

if st.button("🚀 BẮT ĐẦU THẨM ĐỊNH & PHÂN TÍCH", type="primary", use_container_width=True, disabled=not can_run):
    status_box = st.status("Đang tiến hành phân tích và thẩm định đối soát...", expanded=True)

    try:
        client = genai.Client(api_key=api_key)

        status_box.write("⏳ Đang nạp Biên bản hiện trường (dùng trực tiếp bộ nhớ QT-CT-02 để tiết kiệm token)...")
        pdf_bb = upload_bytes_to_gemini(client, uploaded_bb)

        system_instruction = """
        Bạn là Chuyên gia Kiểm định Cáp ngầm Cao thế & Trung thế Bậc cao của EVNHCMC.
        Nhiệm vụ: Phân tích chỉ tiêu Phóng điện cục bộ (CBM/PD), đối soát nghiêm ngặt quy trình QT-CT-02
        và thẩm định ĐỘ TRUNG THỰC/CHÍNH XÁC của phần kết luận trên biên bản hiện trường.
        """

        status_box.write("🧠 Đang bóc tách thông số kỹ thuật và thẩm định tính trung thực của kết luận...")

        history_context = ""
        if os.path.exists(KNOWLEDGE_FILE):
            with open(KNOWLEDGE_FILE, "r", encoding="utf-8") as f:
                hist = json.load(f)
                if hist:
                    history_context = f"\n[LỊCH SỬ ĐỐI SOÁT ĐỂ ĐẢM BẢO NHẤT QUÁN]:\n{json.dumps(hist[-3:], ensure_ascii=False)}"

        main_prompt = f"""
        Dưới đây là TIÊU CHUẨN QUY TRÌNH QT-CT-02 ĐÃ ĐƯỢC GHI NHỚ (thay thế cho file PDF quy trình):
        <QUY_TRINH_QT_CT_02>
        {qt_cache['content']}
        </QUY_TRINH_QT_CT_02>

        Dựa vào tiêu chuẩn QT-CT-02 ở trên và Biên bản Thử nghiệm Phóng điện cục bộ CBM (tệp PDF đính kèm), hãy thực hiện phân tích chuyên sâu.
        {history_context}

        Hãy xuất thông tin ĐÚNG BẮT BUỘC theo các thẻ sau:

        [THONG_TIN_CHUNG]
        Tên tuyến cáp, chủng loại, chiều dài, điện áp vận hành, đơn vị thực hiện, ngày thử nghiệm.
        [/THONG_TIN_CHUNG]

        [DANH_GIA]
        Phân tích số liệu CBM chi tiết: Điện áp khởi phát PD, Biên độ phóng điện tối đa (pC hoặc dBmV), vị trí điểm PD (m), tần suất xung. So sánh cụ thể với ngưỡng tiêu chuẩn trong QT-CT-02.
        [/DANH_GIA]

        [DANH_GIA_KET_LUAN]
        - Trích dẫn nguyên văn "Nội dung Kết luận" ghi trên Biên bản hiện trường.
        - Đánh giá Chuyên gia: So sánh kết luận gốc đó với dữ liệu kỹ thuật thực tế đo được.
        - Khẳng định rõ ràng: Kết luận trên biên bản là KHỚP (Chính xác) hay KHÔNG KHỚP (Sai lệch/Bỏ sót rủi ro/Chẩn đoán Đạt hay Không Đạt sai quy trình QT-CT-02). Nêu rõ lý do.
        [/DANH_GIA_KET_LUAN]

        [NHAN_DINH]
        Nhận định chuyên môn về mức độ lão hóa cách điện, rủi ro phóng điện hộp nối/đầu cáp, dự báo nguy cơ sự cố.
        [/NHAN_DINH]

        [KHUYEN_NGHI]
        Đề xuất vận hành (Rút ngắn chu kỳ CBM, sửa chữa hộp nối, giảm tải hoặc thay thế).
        [/KHUYEN_NGHI]
        """

        chat = client.chats.create(
            model="gemini-3.6-flash",
            config=types.GenerateContentConfig(system_instruction=system_instruction)
        )
        response = chat.send_message(message=[pdf_bb, main_prompt])
        text = response.text

        try:
            client.files.delete(name=pdf_bb.name)
        except Exception:
            pass

        status_box.update(label="Thẩm định hoàn tất thành công!", state="complete", expanded=False)

        def extract_content(tag, full_text):
            pattern = rf"\[{tag}\](.*?)\[/{tag}\]"
            match = re.search(pattern, full_text, re.DOTALL)
            return match.group(1).strip() if match else "Dữ liệu trống"

        data = {
            "{{THONG_TIN_CHUNG}}": extract_content("THONG_TIN_CHUNG", text),
            "{{DANH_GIA}}": extract_content("DANH_GIA", text),
            "{{DANH_GIA_KET_LUAN}}": extract_content("DANH_GIA_KET_LUAN", text),
            "{{NHAN_DINH}}": extract_content("NHAN_DINH", text),
            "{{KHUYEN_NGHI}}": extract_content("KHUYEN_NGHI", text)
        }

        save_to_knowledge_base({
            "timestamp": time.strftime("%Y-%m-%d %H:%M:%S"),
            "file_bb": uploaded_bb.name,
            "evaluation_match": data["{{DANH_GIA_KET_LUAN}}"][:250]
        })

        st.subheader("📑 Kết quả thẩm định & Đối soát kỹ thuật")

        with st.expander("📌 1. Thông tin chung tuyến cáp", expanded=True):
            st.write(data["{{THONG_TIN_CHUNG}}"])

        with st.expander("📊 2. Đánh giá số liệu đo CBM so với QT-CT-02", expanded=True):
            st.write(data["{{DANH_GIA}}"])

        with st.expander("🔍 3. Thẩm định tính chuẩn xác của Kết luận Biên bản", expanded=True):
            if "KHÔNG KHỚP" in data["{{DANH_GIA_KET_LUAN}}"].upper():
                st.error(data["{{DANH_GIA_KET_LUAN}}"])
            else:
                st.success(data["{{DANH_GIA_KET_LUAN}}"])

        with st.expander("⚠️ 4. Nhận định rủi ro & Cách điện", expanded=True):
            st.write(data["{{NHAN_DINH}}"])

        with st.expander("💡 5. Khuyến nghị giải pháp vận hành", expanded=True):
            st.write(data["{{KHUYEN_NGHI}}"])

        doc_bytes = fill_report_bytes(data)
        if doc_bytes:
            st.download_button(
                label="📥 TẢI XUỐNG BÁO CÁO HOÀN THIỆN (.DOCX)",
                data=doc_bytes,
                file_name=f"Bao_Cao_CBM_{int(time.time())}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                type="primary",
                use_container_width=True
            )
        else:
            st.info("ℹ️ Không tìm thấy file `Bao_Cao_mau.docx` trong thư mục chạy để tạo file tải về.")

    except Exception as e:
        status_box.update(label="Có lỗi phát sinh!", state="error")
        st.error(f"❌ Lỗi hệ thống: {e}")
