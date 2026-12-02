import base64
import io
import os
from pathlib import Path
import tempfile
import time
from typing import Dict, List
import zipfile

from dotenv import load_dotenv
import streamlit as st

from excel_error_chatbot import ExcelErrorChatbot, ExcelGeneralChatbot
from excel_scanner_v2 import xuat_file_excel_auto_fix, xuat_file_excel_to_do

BASE_DIR = Path(__file__).resolve().parent
load_dotenv(dotenv_path=BASE_DIR / ".env", override=False)

# =====================================================================
# CẤU HÌNH ICON & AVATAR (SỬA TRỰC TIẾP TẠI ĐÂY)
# =====================================================================
# Avatar hỗ trợ: emoji ("🤖", "🧑‍💻") HOẶC tên file ảnh đặt cùng thư mục BASE_DIR
# Ví dụ: "bot_avt.png", "user_avt.png", "rkreg6cav9rmt0d1mgzaejfjnr_preview_0.gif"
AVATARS: Dict[str, str] = {
    "assistant": "🤖",
    "user": "🧑‍💻",
}

# Icon chính của giao diện web app
ICONS: Dict[str, str] = {
    "app": "🕵️‍♂️",
    "scan": "🔍",
    "todo": "📝",
    "autofix": "🛠️",
    "zip": "🗂️",
    "chat": "🌟",
    "banner": "🌸",
    "spinner": "⏳",
}

# Kho icon tham khảo để bạn tự copy/đổi nhanh:
# - Kiểm tra & dữ liệu: 🔍 🔎 📋 📌 📍 🏷️ 🗂️ 📁 📂 🗃️ 📊 📈 📉 🧾 📝 📑 🧮
# - Công thức, liên kết & sửa lỗi: 🔗 🧩 ⚙️ 🛠️ 🔧 🪛 🧪 🩺 🩹 🧼 ✨ 🪄 🧯 🚨 ⚠️ ❌ ✅ 🟢 🟡 🔴
# - Tiến trình & thời gian: ⏳ ⌛ 🔄 🔁 🔃 🔂 ⚡ 🚀 💨 ⏱️ ⏲️ 🧭 📡 🎯
# - Trò chuyện & nhân vật: 🤖 🧠 💬 💭 🗨️ 👤 🧑‍💻 👨‍💻 👩‍💻 🧑‍🔧 👨‍🔧 🙋‍♂️ 🙋‍♀️ 🤝 💡 💎 🛡️ 🌸 🍀

DEFAULT_UNIQUE_COLUMNS: List[str] = [
    "Mã hồ sơ",
    "Mã thiết bị",
    "Mã nhân viên",
    "Mã vật tư",
]
DEFAULT_ALLOW_NEGATIVE_COLUMNS: List[str] = [
    "Chênh lệch",
    "Lãi lỗ",
    "Biến động",
]

LOAI_LOI_VI: Dict[str, str] = {
    "LECH_KIEU_DU_LIEU": "Lệch kiểu dữ liệu",
    "LOI_CONG_THUC": "Lỗi công thức",
    "LIEN_KET_SAI": "Liên kết sai",
    "NGAY_BAT_DAU_LON_HON_NGAY_KET_THUC": "Ngày bắt đầu lớn hơn ngày kết thúc",
    "O_TRONG": "Ô trống dữ liệu",
    "SO_AM_BAT_THUONG": "Số âm bất thường",
    "TRUNG_DU_LIEU": "Trùng lặp dữ liệu",
}

SUGGESTED_QUESTIONS: List[str] = [
    "Tóm tắt nhanh các nhóm lỗi chính và cách sửa",
    "Các lỗi ngày tháng và liên kết nằm ở trang tính và dòng nào?",
    "Kiểm tra các lỗi công thức và số âm bất thường",
]
GENERAL_SUGGESTED_QUESTIONS: List[str] = [
    "Lỗi #REF! do liên kết workbook bị hỏng thì xử lý thế nào?",
    "Giải thích #DIV/0!, #VALUE! và #N/A",
    "Hướng dẫn viết hàm IFERROR và XLOOKUP",
]


def _humanize_text(text: str) -> str:
  """Chuyển các mã lỗi viết hoa gạch dưới sang tên tiếng Việt thân thiện."""
  out = text
  for code, label in LOAI_LOI_VI.items():
    out = out.replace(code, label)
  return out


def _resolve_avatar(role: str) -> str:
  """Trả về đường dẫn tuyệt đối nếu AVATARS[role] là tên file tồn tại, ngược lại trả về emoji/chuỗi."""
  raw = AVATARS.get(role, "🤖" if role == "assistant" else "🧑‍💻")
  candidate = BASE_DIR / raw
  if candidate.exists() and candidate.is_file():
    return str(candidate)
  return raw


def _gif_to_data_uri(gif_path: Path) -> str:
  """Chuyển file GIF sang chuỗi data URI base64 để nhúng an toàn vào HTML."""
  b64 = base64.b64encode(gif_path.read_bytes()).decode("ascii")
  return f"data:image/gif;base64,{b64}"


def _find_waiting_gif() -> Path | None:
  """Tìm file GIF chờ cho banner (mặc định dùng waiting.gif)."""
  candidates = [
      BASE_DIR / "waiting.gif",
  ]
  for path in candidates:
    if path.exists() and path.is_file():
      return path
  return None


def _find_center_gif() -> Path | None:
  """Tìm file GIF khác biệt cho khung ở giữa; nếu chưa có thì dùng lại waiting.gif."""
  candidates = [
      BASE_DIR / "waiting_pet.gif",
  ]
  for path in candidates:
    if path.exists() and path.is_file():
      return path
  return None


def _render_centered_gif(
    gif_path: Path | None = None, width: int = 130
) -> None:
  """Hiển thị ảnh GIF căn giữa màn hình bằng Base64."""
  target_gif = gif_path or _find_center_gif()
  if target_gif is None or not target_gif.exists():
    return
  uri = _gif_to_data_uri(target_gif)
  st.markdown(
      f"""
      <div class="gif-center-wrap">
        <img src="{uri}" width="{width}" alt="Center Loading GIF" />
      </div>
      """,
      unsafe_allow_html=True,
  )


def _cleanup_previous_batch() -> None:
  """Đóng bot cũ và dọn file tạm trước khi quét lô mới."""
  old_bots: Dict[str, ExcelErrorChatbot] = st.session_state.get(
      "bots_by_name", {}
  )
  for bot in old_bots.values():
    bot.close()

  for key in ("tmp_paths_by_name", "todo_paths_by_name", "autofix_paths_by_name"):
    for p in st.session_state.get(key, {}).values():
      if p and os.path.exists(p):
        try:
          os.remove(p)
        except OSError:
          pass


def _scan_single_file(
    uploaded_file,
) -> tuple[ExcelErrorChatbot, str, str | None, str | None]:
  """Quét một file Excel, xuất bản tô đỏ và bản tự sửa (bỏ qua ô trống và liên kết sai)."""
  with tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx") as tmp:
    tmp.write(uploaded_file.getbuffer())
    tmp_path = tmp.name

  bot = ExcelErrorChatbot(
      excel_path=tmp_path,
      unique_columns=DEFAULT_UNIQUE_COLUMNS,
      allow_negative_columns=DEFAULT_ALLOW_NEGATIVE_COLUMNS,
  )

  todo_path: str | None = None
  autofix_path: str | None = None
  if len(bot.errors) > 0:
    out_todo = str(Path(tmp_path).with_name(f"to_do_{uploaded_file.name}"))
    xuat_file_excel_to_do(tmp_path, bot.errors, out_todo)
    todo_path = out_todo

    out_fix = str(Path(tmp_path).with_name(f"auto_fix_{uploaded_file.name}"))
    xuat_file_excel_auto_fix(tmp_path, bot.errors, out_fix)
    autofix_path = out_fix

  return bot, tmp_path, todo_path, autofix_path


def _run_batch_scan(uploaded_files, batch_signature: str) -> None:
  """Quét toàn bộ danh sách file với hiệu ứng động và thanh tiến trình trực quan."""
  _cleanup_previous_batch()

  bots_by_name: Dict[str, ExcelErrorChatbot] = {}
  tmp_paths_by_name: Dict[str, str] = {}
  todo_paths_by_name: Dict[str, str] = {}
  autofix_paths_by_name: Dict[str, str] = {}

  gif_path = _find_waiting_gif()
  banner_gif_html = (
      f'<img class="banner-gif" src="{_gif_to_data_uri(gif_path)}"'
      ' alt="Scanning" />'
      if gif_path is not None
      else f'<span class="banner-emoji">{ICONS["banner"]}</span>'
  )

  loader_box = st.empty()
  progress_bar = st.progress(0, text="Đang khởi tạo tiến trình quét...")

  total = len(uploaded_files)
  for idx, uf in enumerate(uploaded_files, start=1):
    pct = int(((idx - 1) / max(total, 1)) * 100)
    progress_bar.progress(
        pct, text=f"Đang quét file {idx}/{total}: {uf.name}..."
    )

    with loader_box.container():
      st.markdown(
          f"""
          <div class="processing-banner">
            {banner_gif_html}
            <div>
              <div class="processing-title">Đang phân tích file {idx}/{total}: {uf.name}</div>
              <div class="processing-sub">Hệ thống đang rà soát công thức, liên kết, dữ liệu lệch kiểu, trùng lặp và ngày tháng...</div>
            </div>
          </div>
          """,
          unsafe_allow_html=True,
      )
      center_gif_path = _find_center_gif() or gif_path
      if center_gif_path is not None:
        _render_centered_gif(center_gif_path, width=150)
    time.sleep(0.05)

    bot, tmp_path, todo_path, autofix_path = _scan_single_file(uf)
    bots_by_name[uf.name] = bot
    tmp_paths_by_name[uf.name] = tmp_path
    if todo_path:
      todo_paths_by_name[uf.name] = todo_path
    if autofix_path:
      autofix_paths_by_name[uf.name] = autofix_path

    progress_bar.progress(
        int((idx / max(total, 1)) * 100),
        text=f"Hoàn tất {idx}/{total} file: {uf.name}",
    )

  loader_box.empty()
  progress_bar.empty()

  st.session_state["batch_signature"] = batch_signature
  st.session_state["bots_by_name"] = bots_by_name
  st.session_state["tmp_paths_by_name"] = tmp_paths_by_name
  st.session_state["todo_paths_by_name"] = todo_paths_by_name
  st.session_state["autofix_paths_by_name"] = autofix_paths_by_name
  st.session_state["messages_by_file"] = {uf.name: [] for uf in uploaded_files}


st.set_page_config(
    page_title="Kiểm Tra Lỗi Excel AI",
    page_icon=ICONS["app"],
    layout="wide",
    initial_sidebar_state="collapsed",
)

st.markdown(
    """
    <style>
      [data-testid="stSidebar"],
      [data-testid="collapsedControl"] {
        display: none !important;
      }

      @keyframes bgShift {
        0% { background-position: 0% 50%; }
        50% { background-position: 100% 50%; }
        100% { background-position: 0% 50%; }
      }

      @keyframes fadeSlideUp {
        from { opacity: 0; transform: translateY(12px); }
        to { opacity: 1; transform: translateY(0); }
      }

      @keyframes shimmerSweep {
        0% { transform: translateX(-100%) skewX(-18deg); }
        100% { transform: translateX(250%) skewX(-18deg); }
      }

      @keyframes pulseGlow {
        0%, 100% { box-shadow: 0 8px 24px rgba(37, 99, 235, 0.22); }
        50% { box-shadow: 0 12px 32px rgba(14, 165, 233, 0.36); }
      }

      @keyframes softPulseBg {
        0%, 100% { border-color: #38bdf8; box-shadow: 0 8px 24px rgba(14, 165, 233, 0.14); }
        50% { border-color: #2563eb; box-shadow: 0 12px 30px rgba(37, 99, 235, 0.24); }
      }

      .stApp {
        background: linear-gradient(-45deg, #f0f7ff, #eef2ff, #f5f3ff, #ecfeff);
        background-size: 300% 300%;
        animation: bgShift 14s ease infinite;
      }

      [data-testid="stBottom"] > div {
        background: rgba(255, 255, 255, 0.85) !important;
        backdrop-filter: blur(12px);
        border-top: 1px solid rgba(148, 163, 184, 0.25);
      }

      .hero-banner {
        position: relative;
        overflow: hidden;
        background: linear-gradient(135deg, #0f172a 0%, #1e3a8a 45%, #0284c7 100%);
        padding: 24px 28px;
        border-radius: 18px;
        color: #ffffff;
        animation: fadeSlideUp 0.45s ease-out, pulseGlow 4s ease-in-out infinite;
        margin-bottom: 18px;
      }
      .hero-banner::after {
        content: "";
        position: absolute;
        top: 0;
        left: 0;
        width: 45%;
        height: 100%;
        background: linear-gradient(
          90deg,
          rgba(255, 255, 255, 0) 0%,
          rgba(255, 255, 255, 0.16) 50%,
          rgba(255, 255, 255, 0) 100%
        );
        animation: shimmerSweep 5.5s infinite;
      }
      .hero-banner h1 {
        margin: 0 0 6px 0;
        font-size: 1.65rem;
        font-weight: 750;
        color: #ffffff;
      }
      .hero-banner p {
        margin: 0;
        font-size: 0.95rem;
        color: #bae6fd;
      }

      .processing-banner {
        display: flex;
        align-items: center;
        gap: 14px;
        background: linear-gradient(135deg, rgba(255, 255, 255, 0.94), rgba(224, 242, 254, 0.9));
        border: 1.5px solid #38bdf8;
        border-radius: 16px;
        padding: 14px 18px;
        margin: 10px 0 12px 0;
        animation: fadeSlideUp 0.25s ease-out, softPulseBg 2.2s ease-in-out infinite;
      }
      .banner-gif {
        width: 42px;
        height: 42px;
        flex-shrink: 0;
        object-fit: contain;
        border-radius: 8px;
        mix-blend-mode: darken;
      }
      .banner-emoji {
        font-size: 28px;
        line-height: 1;
        flex-shrink: 0;
      }
      .processing-title {
        font-weight: 750;
        font-size: 1rem;
        color: #0f172a;
      }
      .processing-sub {
        font-size: 0.86rem;
        color: #334155;
        margin-top: 2px;
      }

      .gif-center-wrap {
        display: flex;
        justify-content: center;
        align-items: center;
        margin: 8px 0 14px 0;
        animation: fadeSlideUp 0.3s ease-out;
      }
      .gif-center-wrap img {
        border-radius: 0;
        box-shadow: none;
        mix-blend-mode: darken;
      }

      [data-testid="stFileUploader"] {
        background: rgba(255, 255, 255, 0.86);
        backdrop-filter: blur(10px);
        border: 1.5px dashed #60a5fa;
        border-radius: 16px;
        padding: 14px 18px;
        box-shadow: 0 6px 20px rgba(15, 23, 42, 0.05);
        transition: all 0.25s ease;
        animation: fadeSlideUp 0.5s ease-out;
      }
      [data-testid="stFileUploader"]:hover {
        border-color: #2563eb;
        background: rgba(255, 255, 255, 0.96);
        transform: translateY(-2px);
        box-shadow: 0 12px 26px rgba(37, 99, 235, 0.12);
      }

      .stat-grid {
        display: grid;
        grid-template-columns: repeat(auto-fit, minmax(190px, 1fr));
        gap: 14px;
        margin: 16px 0 14px 0;
        animation: fadeSlideUp 0.45s ease-out;
      }
      .stat-box {
        border-radius: 15px;
        padding: 16px 18px;
        backdrop-filter: blur(8px);
        border: 1px solid rgba(255, 255, 255, 0.7);
        box-shadow: 0 6px 18px rgba(15, 23, 42, 0.05);
        transition: transform 0.22s ease, box-shadow 0.22s ease;
      }
      .stat-box:hover {
        transform: translateY(-3px) scale(1.01);
        box-shadow: 0 12px 24px rgba(15, 23, 42, 0.09);
      }
      .stat-total {
        background: linear-gradient(135deg, rgba(255, 228, 230, 0.92) 0%, rgba(254, 205, 211, 0.85) 100%);
        color: #9f1239;
      }
      .stat-sheet {
        background: linear-gradient(135deg, rgba(224, 242, 254, 0.92) 0%, rgba(219, 234, 254, 0.85) 100%);
        color: #1e3a8a;
      }
      .stat-ok {
        background: linear-gradient(135deg, rgba(209, 250, 229, 0.92) 0%, rgba(167, 243, 208, 0.85) 100%);
        color: #065f46;
      }
      .stat-label {
        font-size: 0.76rem;
        font-weight: 700;
        text-transform: uppercase;
        letter-spacing: 0.05em;
        opacity: 0.85;
      }
      .stat-value {
        font-size: 1.5rem;
        font-weight: 800;
        margin-top: 4px;
      }

      .badge-chip {
        display: inline-block;
        padding: 5px 12px;
        margin: 4px 6px 4px 0;
        border-radius: 999px;
        font-size: 0.83rem;
        font-weight: 600;
        background: rgba(255, 255, 255, 0.88);
        color: #1e293b;
        border: 1px solid #cbd5e1;
        box-shadow: 0 2px 6px rgba(15, 23, 42, 0.04);
        transition: all 0.2s ease;
      }
      .badge-chip:hover {
        background: #2563eb;
        border-color: #2563eb;
        color: #ffffff;
        transform: translateY(-1px);
      }

      .chat-panel {
        background: rgba(255, 255, 255, 0.75);
        backdrop-filter: blur(10px);
        border: 1px solid rgba(203, 213, 225, 0.75);
        border-radius: 16px;
        padding: 16px 18px;
        margin-top: 12px;
        margin-bottom: 18px;
        box-shadow: 0 6px 20px rgba(15, 23, 42, 0.04);
        animation: fadeSlideUp 0.35s ease-out;
      }

      [data-testid="stChatMessage"] {
        background: rgba(255, 255, 255, 0.9);
        backdrop-filter: blur(8px);
        border: 1px solid rgba(226, 232, 240, 0.9);
        border-radius: 16px;
        padding: 12px 16px;
        box-shadow: 0 4px 14px rgba(15, 23, 42, 0.04);
        animation: fadeSlideUp 0.3s ease-out;
      }
    </style>
    """,
    unsafe_allow_html=True,
)

st.markdown(
    f"""
    <div class="hero-banner">
      <h1>{ICONS["app"]} Trợ lý kiểm tra lỗi & hỏi đáp file Excel</h1>
      <p>Tải một hoặc nhiều file Excel (.xlsx) để quét lỗi hàng loạt, hỏi đáp trực tiếp hoặc xuất file tô đỏ / tự sửa.</p>
    </div>
    """,
    unsafe_allow_html=True,
)

if not os.environ.get("GEMINI_API_KEY"):
  st.error(
      "Thiếu GEMINI_API_KEY. Hãy thêm vào file .env hoặc đặt biến môi trường"
      " trước khi chạy."
  )
  st.stop()

with st.container(border=True):
  chat_col, guide_col = st.columns([1.35, 1])

  with chat_col:
    st.subheader(f"{ICONS['chat']} Hỏi đáp Excel — không cần tải file")
    st.caption(
        "Hỏi về lỗi thường gặp, liên kết workbook, cách viết hàm hoặc cách dùng"
        " ứng dụng. Muốn phân tích lỗi trong file, hãy tải file ở bên dưới."
    )

    general_messages = st.session_state.setdefault("general_messages", [])
    for msg in general_messages:
      with st.chat_message(msg["role"], avatar=_resolve_avatar(msg["role"])):
        st.markdown(msg["content"])

    quick_cols = st.columns(len(GENERAL_SUGGESTED_QUESTIONS))
    selected_general_question: str | None = None
    for idx, question in enumerate(GENERAL_SUGGESTED_QUESTIONS):
      with quick_cols[idx]:
        if st.button(
            question,
            key=f"general_quick_q_{idx}",
            use_container_width=True,
        ):
          selected_general_question = question

    with st.form("general_excel_chat_form", clear_on_submit=True):
      general_input = st.text_input(
          "Câu hỏi Excel",
          placeholder="Ví dụ: Vì sao hàm XLOOKUP trả về #N/A?",
      )
      general_submitted = st.form_submit_button(
          "Gửi câu hỏi", use_container_width=True
      )

    active_general_question = selected_general_question or (
        general_input.strip() if general_submitted else ""
    )
    if active_general_question:
      general_messages.append({
          "role": "user",
          "content": active_general_question,
      })
      with st.spinner("Đang tìm hướng dẫn Excel phù hợp..."):
        general_chatbot = st.session_state.get("general_excel_chatbot")
        if general_chatbot is None:
          general_chatbot = ExcelGeneralChatbot()
          st.session_state["general_excel_chatbot"] = general_chatbot
        general_answer = general_chatbot.ask(active_general_question)
      general_messages.append({
          "role": "assistant",
          "content": general_answer,
      })
      st.rerun()

  with guide_col:
    st.subheader("🧭 Lỗi Excel thường gặp")
    st.markdown(
        "**Liên kết bị hỏng — `#REF!`**\n"
        "- Tham chiếu ô/sheet bị xóa hoặc đổi tên; workbook nguồn bị di chuyển"
        " hoặc đổi tên.\n"
        "- Với liên kết workbook, kiểm tra **Data → Workbook Links → Change"
        " Source**. Lưu bản sao trước khi ngắt liên kết.\n"
        "- Siêu liên kết mở sai: kiểm tra URL hoặc đường dẫn tệp đích."
    )
    st.markdown(
        "**Quy tắc viết hàm**\n"
        "- Bắt đầu bằng `=`; đủ đối số và đúng thứ tự; ghép đủ dấu ngoặc.\n"
        "- Văn bản đặt trong dấu ngoặc kép; vùng ô dùng `:`.\n"
        "- Dấu phân cách đối số có thể là `,` hoặc `;` tùy thiết lập Excel."
    )
    st.code(
        '=XLOOKUP(E2,A:A,B:B,"Không tìm thấy")\n'
        '=IFERROR(A2/B2,"Kiểm tra dữ liệu")'
    )
    with st.expander("Một số mã lỗi phổ biến"):
      st.markdown(
          "- `#DIV/0!`: chia cho 0 hoặc ô chia trống.\n"
          "- `#VALUE!`: sai kiểu dữ liệu/đối số.\n"
          "- `#NAME?`: sai tên hàm hoặc tên vùng chưa khai báo.\n"
          "- `#N/A`: hàm tra cứu không tìm thấy giá trị.\n"
          "- `#NUM!`: đối số hoặc kết quả số không hợp lệ.\n"
          "- `#NULL!`: vùng tham chiếu giao nhau không đúng.\n"
          "- `#SPILL!`: vùng kết quả mảng bị ô khác chặn.\n"
          "- `#CALC!`: Excel không thể tính kết quả trong tình huống đó."
      )
    st.markdown(
        "[Microsoft: lỗi công thức](https://support.microsoft.com/en-us/"
        "office/how-to-avoid-broken-formulas-in-excel-8309381d-33e8-42f6-"
        "b889-84ef6df1d586) · "
        "[Quản lý liên kết workbook](https://support.microsoft.com/en-us/"
        "excel/manage-workbook-links)"
    )

st.markdown("### 📎 Tải file để kiểm tra lỗi cụ thể")
uploaded_files = st.file_uploader(
    "Tải lên một hoặc nhiều file Excel (.xlsx) cần kiểm tra",
    type=["xlsx"],
    accept_multiple_files=True,
)

if uploaded_files:
  batch_signature = "|".join(f"{f.name}_{f.size}" for f in uploaded_files)

  if st.session_state.get("batch_signature") != batch_signature:
    _run_batch_scan(uploaded_files, batch_signature)

  bots_by_name: Dict[str, ExcelErrorChatbot] = st.session_state.get(
      "bots_by_name", {}
  )
  todo_paths_by_name: Dict[str, str] = st.session_state.get(
      "todo_paths_by_name", {}
  )
  autofix_paths_by_name: Dict[str, str] = st.session_state.get(
      "autofix_paths_by_name", {}
  )

  total_all_errors = sum(len(b.errors) for b in bots_by_name.values())
  files_with_errors = sum(1 for b in bots_by_name.values() if len(b.errors) > 0)

  st.markdown(
      f"""
      <div class="stat-grid">
        <div class="stat-box {'stat-ok' if total_all_errors == 0 else 'stat-total'}">
          <div class="stat-label">Tổng lỗi cả lô</div>
          <div class="stat-value">{total_all_errors} lỗi</div>
        </div>
        <div class="stat-box stat-sheet">
          <div class="stat-label">Số file đã kiểm tra</div>
          <div class="stat-value">{len(uploaded_files)} file</div>
        </div>
        <div class="stat-box stat-sheet">
          <div class="stat-label">File có phát hiện lỗi</div>
          <div class="stat-value">{files_with_errors} file</div>
        </div>
      </div>
      """,
      unsafe_allow_html=True,
  )

  act_col1, act_col2, _ = st.columns([1.4, 2.2, 2.4])
  with act_col1:
    if st.button(f"{ICONS['scan']} Kiểm tra lại tất cả", use_container_width=True):
      _run_batch_scan(uploaded_files, batch_signature)
      st.rerun()

  with act_col2:
    if todo_paths_by_name:
      zip_buf = io.BytesIO()
      with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for fname, tpath in todo_paths_by_name.items():
          if os.path.exists(tpath):
            zf.write(tpath, arcname=f"to_do_{fname}")
        for fname, fpath in autofix_paths_by_name.items():
          if os.path.exists(fpath):
            zf.write(fpath, arcname=f"auto_fix_{fname}")
      zip_buf.seek(0)
      st.download_button(
          label=f"{ICONS['zip']} Tải trọn bộ file xuất (.zip)",
          data=zip_buf.getvalue(),
          file_name="danh_sach_file_kiem_tra.zip",
          mime="application/zip",
          use_container_width=True,
      )

  file_names = [uf.name for uf in uploaded_files]
  selected_file = st.selectbox(
      "Chọn file để xem thống kê hoặc hỏi đáp:", file_names
  )
  active_bot = bots_by_name[selected_file]

  by_type: Dict[str, int] = {}
  by_sheet: Dict[str, int] = {}
  for err in active_bot.errors:
    by_type[err["loai_loi"]] = by_type.get(err["loai_loi"], 0) + 1
    by_sheet[err["sheet"]] = by_sheet.get(err["sheet"], 0) + 1

  st.caption(
      f"File **{selected_file}** có **{len(active_bot.errors)}** lỗi trên"
      f" **{len(by_sheet)}** trang tính."
  )

  if by_type:
    chips_html = "".join(
        f'<span class="badge-chip">{LOAI_LOI_VI.get(k, k)}: {v}</span>'
        for k, v in sorted(by_type.items())
    )
    st.markdown(f"<div>{chips_html}</div>", unsafe_allow_html=True)

  dl_c1, dl_c2, _ = st.columns([1.8, 1.8, 2.4])
  with dl_c1:
    if selected_file in todo_paths_by_name and os.path.exists(
        todo_paths_by_name[selected_file]
    ):
      with open(todo_paths_by_name[selected_file], "rb") as f_single:
        st.download_button(
            label=f"{ICONS['todo']} Tải file tô đỏ ({selected_file})",
            data=f_single.read(),
            file_name=f"to_do_{selected_file}",
            mime=(
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            ),
            key=f"dl_todo_{selected_file}",
            use_container_width=True,
        )

  with dl_c2:
    if selected_file in autofix_paths_by_name and os.path.exists(
        autofix_paths_by_name[selected_file]
    ):
      with open(autofix_paths_by_name[selected_file], "rb") as f_fix:
        st.download_button(
            label=f"{ICONS['autofix']} Tải file tự sửa ({selected_file})",
            data=f_fix.read(),
            file_name=f"auto_fix_{selected_file}",
            mime=(
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            ),
            key=f"dl_fix_{selected_file}",
            use_container_width=True,
        )

  st.markdown('<div class="chat-panel">', unsafe_allow_html=True)
  st.markdown(f"### {ICONS['chat']} Hỏi đáp với trợ lý AI — `{selected_file}`")
  st.caption(
      "Bạn có thể đặt câu hỏi tự do hoặc chọn câu hỏi gợi ý bên dưới mà không"
      " cần xuất file:"
  )

  q_cols = st.columns(len(SUGGESTED_QUESTIONS))
  selected_quick_q: str | None = None
  for idx, q_text in enumerate(SUGGESTED_QUESTIONS):
    with q_cols[idx]:
      if st.button(
          q_text, key=f"quick_q_{selected_file}_{idx}", use_container_width=True
      ):
        selected_quick_q = q_text

  messages_by_file = st.session_state.setdefault("messages_by_file", {})
  msgs = messages_by_file.setdefault(selected_file, [])

  for msg in msgs:
    role = msg["role"]
    with st.chat_message(role, avatar=_resolve_avatar(role)):
      st.markdown(_humanize_text(msg["content"]))

  user_input = st.chat_input(f"Hỏi về lỗi trong file {selected_file}...")
  active_question = user_input or selected_quick_q

  if active_question:
    msgs.append({"role": "user", "content": active_question})
    with st.chat_message("user", avatar=_resolve_avatar("user")):
      st.markdown(active_question)

    with st.chat_message("assistant", avatar=_resolve_avatar("assistant")):
      with st.spinner(f"{ICONS['spinner']} Đang đối chiếu dữ liệu và tổng hợp câu trả lời..."):
        raw_answer = active_bot.ask(active_question)
        clean_answer = _humanize_text(raw_answer)
      st.markdown(clean_answer)

    msgs.append({"role": "assistant", "content": clean_answer})
    if selected_quick_q and not user_input:
      st.rerun()

  st.markdown("</div>", unsafe_allow_html=True)