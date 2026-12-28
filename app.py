import html
import os
import socket
import threading
import time
import uuid
from pathlib import Path

import fitz
import qrcode
import streamlit as st
from pptx import Presentation

# ============================================================
# FILEHUB v3.0 — Two-way classroom file sharing
# Shared folders (not session_state) allow separate browsers
# on the same Streamlit server to see the same uploaded files.
# ============================================================

st.set_page_config(
    page_title="FileHub | Smart Classroom",
    page_icon="📁",
    layout="wide",
    initial_sidebar_state="expanded",
)

BASE_DIR = Path(__file__).resolve().parent
UPLOAD_DIR = BASE_DIR / "uploads"
MOBILE_DIR = UPLOAD_DIR / "mobile_to_board"
BOARD_DIR = UPLOAD_DIR / "board_to_mobile"
for folder in (UPLOAD_DIR, MOBILE_DIR, BOARD_DIR):
    folder.mkdir(parents=True, exist_ok=True)

MAX_FILE_AGE_SECONDS = 12 * 60 * 60
MAX_UPLOAD_MB = int(os.environ.get("MAX_UPLOAD_MB", "100"))
ALLOWED_EXTENSIONS = {".pdf", ".ppt", ".pptx", ".png", ".jpg", ".jpeg", ".webp"}

# ---------- URL / QR ----------
def local_ip():
    try:
        sock = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        sock.connect(("1.1.1.1", 80))
        ip = sock.getsockname()[0]
        sock.close()
        return ip
    except OSError:
        return "127.0.0.1"

# Set APP_URL to the externally reachable URL when hosted remotely.
# Example: https://your-app.streamlit.app
APP_URL = os.environ.get("APP_URL", f"http://{local_ip()}:8501").strip()

def make_qr_bytes(url: str) -> bytes:
    qr = qrcode.QRCode(box_size=8, border=3)
    qr.add_data(url)
    qr.make(fit=True)
    image = qr.make_image(fill_color="black", back_color="white")
    output = __import__("io").BytesIO()
    image.save(output, format="PNG")
    return output.getvalue()

# ---------- Cleanup ----------
def cleanup_expired_files():
    """Remove files older than 12 hours whenever the app is accessed."""
    cutoff = time.time() - MAX_FILE_AGE_SECONDS
    for folder in (MOBILE_DIR, BOARD_DIR):
        for path in folder.iterdir():
            if path.is_file():
                try:
                    if path.stat().st_mtime < cutoff:
                        path.unlink(missing_ok=True)
                except OSError:
                    pass

def cleanup_worker():
    """Best-effort cleanup while the Streamlit server process is running."""
    while True:
        time.sleep(10 * 60)
        cleanup_expired_files()

cleanup_expired_files()
if not st.session_state.get("_cleanup_worker_started", False):
    # A daemon worker periodically cleans files during active server uptime.
    # Sleep/hosting suspension pauses this worker; cleanup runs again on wake.
    worker = threading.Thread(target=cleanup_worker, daemon=True)
    worker.start()
    st.session_state["_cleanup_worker_started"] = True

def clear_all_data():
    for folder in (MOBILE_DIR, BOARD_DIR):
        for path in folder.iterdir():
            if path.is_file():
                try:
                    path.unlink()
                except OSError:
                    pass

# ---------- File helpers ----------
def safe_upload_name(original_name: str) -> str:
    clean = Path(original_name).name
    suffix = Path(clean).suffix.lower()
    stem = Path(clean).stem[:100] or "file"
    return f"{uuid.uuid4().hex[:10]}_{stem}{suffix}"

def list_files(folder: Path):
    cleanup_expired_files()
    return sorted(
        [p for p in folder.iterdir() if p.is_file()],
        key=lambda p: p.stat().st_mtime,
        reverse=True,
    )

def size_format(size):
    if size < 1024:
        return f"{size} B"
    if size < 1024**2:
        return f"{size/1024:.1f} KB"
    return f"{size/1024**2:.2f} MB"

def file_icon(ext):
    icons = {
        ".pdf": ("bi-file-earmark-pdf-fill", "#ef4444"),
        ".ppt": ("bi-file-earmark-ppt-fill", "#f97316"),
        ".pptx": ("bi-file-earmark-ppt-fill", "#f97316"),
        ".png": ("bi-file-earmark-image-fill", "#0d9488"),
        ".jpg": ("bi-file-earmark-image-fill", "#0d9488"),
        ".jpeg": ("bi-file-earmark-image-fill", "#0d9488"),
        ".webp": ("bi-file-earmark-image-fill", "#0d9488"),
    }
    return icons.get(ext, ("bi-file-earmark-fill", "#6366f1"))

def save_uploads(uploaded_files, destination: Path):
    saved = 0
    errors = []
    for uploaded in uploaded_files or []:
        original = Path(uploaded.name).name
        suffix = Path(original).suffix.lower()
        if suffix not in ALLOWED_EXTENSIONS:
            errors.append(f"{original}: यह फाइल प्रकार स्वीकार नहीं है।")
            continue
        data = uploaded.getvalue()
        if len(data) > MAX_UPLOAD_MB * 1024 * 1024:
            errors.append(f"{original}: फाइल {MAX_UPLOAD_MB} MB से बड़ी है।")
            continue
        target = destination / safe_upload_name(original)
        target.write_bytes(data)
        saved += 1
    return saved, errors

def display_file_name(path: Path):
    # Remove generated unique prefix for display only.
    return path.name.split("_", 1)[-1] if "_" in path.name else path.name

def preview_file(file: Path):
    ext = file.suffix.lower()
    if ext in {".png", ".jpg", ".jpeg", ".webp"}:
        st.image(str(file), use_container_width=True)
    elif ext == ".pdf":
        try:
            with fitz.open(file) as doc:
                st.info(f"PDF • {len(doc)} पेज")
                if len(doc):
                    page_no = st.number_input(
                        "पेज चुनें", min_value=1, max_value=len(doc),
                        value=1, key=f"preview_page_{file.name}"
                    )
                    page = doc[int(page_no) - 1]
                    pix = page.get_pixmap(matrix=fitz.Matrix(1.3, 1.3))
                    st.image(pix.tobytes("png"), use_container_width=True)
        except Exception as exc:
            st.warning(f"PDF preview उपलब्ध नहीं: {exc}")
    elif ext == ".pptx":
        try:
            prs = Presentation(str(file))
            st.info(f"PowerPoint • {len(prs.slides)} स्लाइड")
            for index, slide in enumerate(prs.slides, 1):
                with st.container(border=True):
                    st.markdown(f"**Slide {index}**")
                    for shape in slide.shapes:
                        if getattr(shape, "has_text_frame", False) and shape.text.strip():
                            st.write(shape.text)
                        if shape.shape_type == 13:
                            st.image(shape.image.blob, width=250)
        except Exception as exc:
            st.warning(f"PowerPoint preview उपलब्ध नहीं: {exc}")
    elif ext == ".ppt":
        st.info("पुरानी PPT फाइल डाउनलोड करके PowerPoint में खोलें।")

def render_file_list(folder: Path, key_prefix: str, allow_delete=True):
    files = list_files(folder)
    if not files:
        st.info("अभी कोई फाइल उपलब्ध नहीं है।")
        return
    for file in files:
        shown_name = display_file_name(file)
        icon, color = file_icon(file.suffix.lower())
        st.markdown(
            f"""
            <div class="file-card">
              <span style="font-size:25px;color:{color}">
                <i class="bi {icon}"></i>
              </span>
              <span class="file-name">{html.escape(shown_name)}</span>
              <div class="file-meta">{file.suffix.upper()} • {size_format(file.stat().st_size)}</div>
            </div>
            """,
            unsafe_allow_html=True,
        )
        with st.expander("देखें / डाउनलोड करें"):
            preview_file(file)
            left, right = st.columns(2)
            with left:
                st.download_button(
                    "⬇️ डाउनलोड करें",
                    data=file.read_bytes(),
                    file_name=shown_name,
                    key=f"{key_prefix}_download_{file.name}",
                    use_container_width=True,
                )
            if allow_delete:
                with right:
                    if st.button(
                        "🗑️ हटाएँ",
                        key=f"{key_prefix}_delete_{file.name}",
                        use_container_width=True,
                    ):
                        file.unlink(missing_ok=True)
                        st.rerun()

# ---------- Styling ----------
st.markdown(
    """
    <link rel="stylesheet" href="https://cdn.jsdelivr.net/npm/bootstrap-icons@1.11.3/font/bootstrap-icons.min.css">
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');
    html, body, [class*="css"] {font-family:Inter,sans-serif;}
    .stApp {background:#f5f7fc;}
    [data-testid="stSidebar"] {background:#111827;}
    [data-testid="stSidebar"] * {color:#e5e7eb;}
    .main-title {font-size:32px;font-weight:800;color:#172033;}
    .subtitle {color:#778197;margin-bottom:22px;}
    .stat-card {background:white;padding:20px;border-radius:15px;border:1px solid #e8ebf2;min-height:120px;}
    .stat-icon {font-size:23px;color:#6366f1;background:#eef0ff;padding:10px 13px;border-radius:11px;display:inline-block;}
    .stat-number {font-size:28px;font-weight:800;color:#182033;margin-top:12px;}
    .stat-label {color:#81899b;font-size:13px;}
    .section-title {font-size:20px;font-weight:700;color:#202a3d;margin:24px 0 13px;}
    .file-card {background:white;border:1px solid #e8ebf2;border-radius:13px;padding:15px;margin:10px 0;}
    .file-name {font-weight:650;color:#202a3d;overflow-wrap:anywhere;margin-left:8px;}
    .file-meta {color:#929bad;font-size:12px;margin-top:5px;}
    .upload-banner {background:linear-gradient(120deg,#4f46e5,#7c3aed);border-radius:17px;padding:22px;color:white;margin:12px 0 20px;}
    .upload-banner h2 {color:white;font-size:23px;}
    .upload-banner p {color:#e4e4ff;}
    div[data-testid="stFileUploader"] {background:white;border:1px dashed #a5a9ee;border-radius:13px;padding:12px;}
    .stButton button,.stDownloadButton button {border-radius:10px;font-weight:700;min-height:48px;}
    .stDownloadButton button {background:#eef0ff;color:#5145cd;border:1px solid #dedfff;}
    div[role="tab"] {font-size:17px;font-weight:700;padding:12px;}
    footer {visibility:hidden;}
    </style>
    """,
    unsafe_allow_html=True,
)

# ---------- Sidebar ----------
with st.sidebar:
    st.markdown(
        """
        <div style="padding:12px 5px 18px">
          <div style="font-size:31px;color:#a5b4fc"><i class="bi bi-cloud-arrow-up-fill"></i></div>
          <div style="font-size:25px;font-weight:800;color:white">FileHub<span style="color:#818cf8">.</span></div>
          <div style="font-size:11px;color:#94a3b8">SMART CLASSROOM FILE SHARING</div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    st.markdown("### 📱 ऐप खोलने के लिए QR")
    st.image(make_qr_bytes(APP_URL), use_container_width=True)
    st.caption("मोबाइल कैमरे से QR स्कैन करें")
    st.code(APP_URL, language=None)
    st.markdown("---")
    page = st.radio(
        "मेन्यू",
        ["Dashboard", "Two-Way Sharing", "My Files"],
        format_func=lambda item: {
            "Dashboard": "▦  Dashboard",
            "Two-Way Sharing": "⇄  Two-Way Sharing",
            "My Files": "▤  My Files",
        }[item],
        label_visibility="collapsed",
    )
    st.markdown("---")
    st.caption("फाइलें साझा सर्वर के अस्थायी uploads फोल्डर में रखी जाती हैं।")
    st.caption("FILEHUB • VERSION 3.0")

# ---------- Page data ----------
mobile_files = list_files(MOBILE_DIR)
board_files = list_files(BOARD_DIR)
all_files = list_files(MOBILE_DIR) + list_files(BOARD_DIR)
total_size = sum(item.stat().st_size for item in all_files)
pdf_count = sum(item.suffix.lower() == ".pdf" for item in all_files)
ppt_count = sum(item.suffix.lower() in {".ppt", ".pptx"} for item in all_files)
image_count = sum(item.suffix.lower() in {".png", ".jpg", ".jpeg", ".webp"} for item in all_files)

# ---------- Dashboard ----------
if page == "Dashboard":
    st.markdown('<div class="main-title">FileHub Dashboard</div>', unsafe_allow_html=True)
    st.markdown('<div class="subtitle">कक्षा की फाइलें एक जगह साझा करें।</div>', unsafe_allow_html=True)
    c1, c2, c3, c4 = st.columns(4)
    for col, icon, number, label in [
        (c1, "bi-folder2-open", len(all_files), "कुल फाइलें"),
        (c2, "bi-file-earmark-pdf", pdf_count, "PDF"),
        (c3, "bi-file-earmark-slides", ppt_count, "Presentations"),
        (c4, "bi-images", image_count, "Images"),
    ]:
        with col:
            st.markdown(
                f'<div class="stat-card"><div class="stat-icon"><i class="bi {icon}"></i></div>'
                f'<div class="stat-number">{number}</div><div class="stat-label">{label}</div></div>',
                unsafe_allow_html=True,
            )
    st.markdown('<div class="section-title">Two-Way File Sharing</div>', unsafe_allow_html=True)
    left, right = st.columns(2)
    with left:
        st.info(f"📱 मोबाइल ➜ स्मार्ट बोर्ड\n\n{len(mobile_files)} प्रेजेंटेशन उपलब्ध")
    with right:
        st.info(f"🖥️ स्मार्ट बोर्ड ➜ मोबाइल\n\n{len(board_files)} क्लास नोट्स उपलब्ध")
    st.markdown('<div class="section-title">Storage Overview</div>', unsafe_allow_html=True)
    st.progress(min(total_size / (MAX_UPLOAD_MB * 1024 * 1024), 1.0))
    st.caption(f"{size_format(total_size)} इस्तेमाल • {MAX_UPLOAD_MB} MB reference")
    st.markdown('<div class="section-title">हाल की फाइलें</div>', unsafe_allow_html=True)
    for file in sorted(all_files, key=lambda p: p.stat().st_mtime, reverse=True)[:5]:
        st.write(f"📄 **{display_file_name(file)}** · {size_format(file.stat().st_size)}")
    if not all_files:
        st.info("अभी कोई फाइल नहीं है। Two-Way Sharing टैब से पहली फाइल अपलोड करें।")

# ---------- Two-way sharing ----------
elif page == "Two-Way Sharing":
    st.markdown('<div class="main-title">⇄ Two-Way File Sharing</div>', unsafe_allow_html=True)
    st.markdown('<div class="subtitle">मोबाइल और स्मार्ट बोर्ड के बीच फाइलें साझा करें।</div>', unsafe_allow_html=True)
    tab_mobile, tab_board = st.tabs([
        "📱 मोबाइल ➜ स्मार्ट बोर्ड",
        "🖥️ स्मार्ट बोर्ड ➜ मोबाइल",
    ])

    with tab_mobile:
        st.markdown(
            '<div class="upload-banner"><h2>📱 Presentation Upload</h2>'
            '<p>मोबाइल से PPT या PDF अपलोड करें। स्मार्ट बोर्ड पर यही पेज खोलकर फाइल डाउनलोड करें।</p></div>',
            unsafe_allow_html=True,
        )
        incoming = st.file_uploader(
            "PPT / PPTX / PDF चुनें",
            type=["pdf", "ppt", "pptx"],
            accept_multiple_files=True,
            key="mobile_to_board_uploader",
        )
        if st.button("⬆️ स्मार्ट बोर्ड पर भेजें", type="primary", key="send_to_board"):
            count, errors = save_uploads(incoming, MOBILE_DIR)
            if count:
                st.success(f"{count} फाइल(ें) साझा हो गईं।")
            for error in errors:
                st.error(error)
            if count:
                st.rerun()
        st.markdown('<div class="section-title">स्मार्ट बोर्ड पर उपलब्ध Presentations</div>', unsafe_allow_html=True)
        render_file_list(MOBILE_DIR, "mobile", allow_delete=True)

    with tab_board:
        st.markdown(
            '<div class="upload-banner"><h2>🖥️ Class Notes Share</h2>'
            '<p>स्मार्ट बोर्ड से PDF या इमेज अपलोड करें। छात्र QR स्कैन करके डाउनलोड कर सकते हैं।</p></div>',
            unsafe_allow_html=True,
        )
        notes = st.file_uploader(
            "PDF / PNG / JPG / WEBP चुनें",
            type=["pdf", "png", "jpg", "jpeg", "webp"],
            accept_multiple_files=True,
            key="board_to_mobile_uploader",
        )
        if st.button("⬆️ छात्रों के लिए नोट्स साझा करें", type="primary", key="send_to_mobile"):
            count, errors = save_uploads(notes, BOARD_DIR)
            if count:
                st.success(f"{count} नोट्स साझा हो गए।")
            for error in errors:
                st.error(error)
            if count:
                st.rerun()
        st.markdown('<div class="section-title">छात्रों के लिए उपलब्ध Class Notes</div>', unsafe_allow_html=True)
        render_file_list(BOARD_DIR, "board", allow_delete=True)

# ---------- My Files ----------
elif page == "My Files":
    st.markdown('<div class="main-title">My Files</div>', unsafe_allow_html=True)
    st.markdown('<div class="subtitle">साझा की गई सभी फाइलें देखें, खोजें और डाउनलोड करें।</div>', unsafe_allow_html=True)
    search = st.text_input("फाइल खोजें", placeholder="फाइल का नाम लिखें...")
    category = st.selectbox("फाइल का प्रकार", ["सभी", "PDF", "PowerPoint", "Images"])
    selected = []
    for folder in (MOBILE_DIR, BOARD_DIR):
        selected.extend(list_files(folder))
    selected = [
        file for file in selected
        if search.lower() in display_file_name(file).lower()
    ]
    if category == "PDF":
        selected = [f for f in selected if f.suffix.lower() == ".pdf"]
    elif category == "PowerPoint":
        selected = [f for f in selected if f.suffix.lower() in {".ppt", ".pptx"}]
    elif category == "Images":
        selected = [f for f in selected if f.suffix.lower() in {".png", ".jpg", ".jpeg", ".webp"}]
    st.caption(f"{len(selected)} फाइलें मिलीं")
    for file in selected:
        st.markdown(f"**{html.escape(display_file_name(file))}** · {size_format(file.stat().st_size)}")
        with st.expander("Preview / Download"):
            preview_file(file)
            st.download_button(
                "⬇️ डाउनलोड करें",
                data=file.read_bytes(),
                file_name=display_file_name(file),
                key=f"library_download_{file.name}",
                use_container_width=True,
            )
    if not selected:
        st.info("कोई फाइल नहीं मिली।")

# ---------- Clear all ----------
st.markdown("---")
with st.expander("⚠️ क्लास समाप्त होने पर डेटा साफ करें"):
    st.warning("इससे सभी साझा की गई फाइलें स्थायी रूप से हट जाएँगी।")
    confirm = st.checkbox("हाँ, मैं सभी फाइलें हटाना चाहता/चाहती हूँ।", key="confirm_clear_all")
    if st.button("🗑️ CLEAR ALL DATA", type="primary", disabled=not confirm, use_container_width=True):
        clear_all_data()
        st.session_state["confirm_clear_all"] = False
        st.success("सभी साझा फाइलें हटा दी गई हैं।")
        st.rerun()

st.markdown("---")
st.markdown(
    "<center style='color:#9aa2b1;font-size:12px'>FileHub • Smart Classroom File Sharing • Version 3.0</center>",
    unsafe_allow_html=True,
)
