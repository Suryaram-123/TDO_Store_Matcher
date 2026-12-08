from datetime import datetime
from pathlib import Path
import shutil
import time
import uuid
import streamlit as st
from engine import process_workbook

BASE = Path(__file__).resolve().parent
CSS_PATH = BASE / "static" / "style.css"


def safe_unlink(path: Path) -> None:
    try:
        path.unlink()
    except FileNotFoundError:
        pass


def build_output_filename() -> str:
    today_str = datetime.now().strftime("%Y-%m-%d")
    return f"dupe_output_{today_str}.xlsx"


def format_elapsed(seconds: float) -> str:
    total = max(0, int(round(seconds)))
    mins, secs = divmod(total, 60)
    if mins > 0:
        return f"{mins}m {secs}s"
    return f"{secs}s"


st.set_page_config(
    page_title="TDO Store Matching",
    layout="wide",
)

base_css = CSS_PATH.read_text(encoding="utf-8") if CSS_PATH.exists() else ""

st.markdown(
    f"""
    <style>
    {base_css}

    /* Streamlit container & widget overrides to match exact index.html UI */
    #MainMenu, header[data-testid="stHeader"], footer {{
        display: none !important;
    }}
    .stApp {{
        background: radial-gradient(circle at 20% 10%, #1242b0 0, transparent 30%), linear-gradient(135deg, #061b60, #020a25 72%) !important;
        font-family: Inter, Segoe UI, Arial, sans-serif !important;
        color: #fff !important;
    }}
    .stApp::before {{
        content: "";
        position: fixed;
        inset: 0;
        background-image: radial-gradient(#18a8ff 1px, transparent 1px);
        background-size: 28px 28px;
        opacity: .13;
        pointer-events: none;
    }}
    .block-container {{
        position: relative;
        max-width: 1200px !important;
        margin: auto !important;
        padding: 42px 28px !important;
    }}
    /* Right column styled as the exact .card container */
    div[data-testid="stHorizontalBlock"] > div[data-testid="stColumn"]:nth-child(2) {{
        background: linear-gradient(145deg, #ffffffee, #eaf1ffdf) !important;
        color: #10193a !important;
        border: 1px solid #fff !important;
        padding: 34px 36px !important;
        border-radius: 24px !important;
        box-shadow: 0 30px 80px #0008 !important;
        backdrop-filter: blur(18px) !important;
        text-align: center !important;
    }}
    /* File uploaders styled as .drop */
    [data-testid="stFileUploader"] {{
        margin: 12px 0 6px !important;
    }}
    [data-testid="stFileUploader"] section {{
        min-height: 112px !important;
        border: 2px dashed #77a7ef !important;
        border-radius: 16px !important;
        background: #f7faff !important;
        display: flex !important;
        align-items: center !important;
        justify-content: center !important;
        flex-direction: column !important;
        padding: 14px !important;
    }}
    [data-testid="stFileUploader"] section * {{
        color: #0956ed !important;
    }}
    [data-testid="stFileUploader"] small {{
        color: #7c87a6 !important;
    }}
    [data-testid="stFileUploader"] button {{
        background: #e8f0fe !important;
        color: #0956ed !important;
        border: 1px solid #77a7ef !important;
        border-radius: 8px !important;
        padding: 6px 14px !important;
        font-weight: 700 !important;
        width: auto !important;
    }}
    /* Execute analysis button styled as button */
    div.stButton > button {{
        width: 100% !important;
        border: 0 !important;
        border-radius: 12px !important;
        padding: 15px !important;
        font-weight: 800 !important;
        font-size: 16px !important;
        color: #fff !important;
        background: linear-gradient(90deg, #078a2a, #00c853) !important;
        cursor: pointer !important;
        margin-top: 8px !important;
    }}
    div.stButton > button:disabled {{
        opacity: .45 !important;
        cursor: not-allowed !important;
    }}
    /* Download button styled as .download */
    div[data-testid="stDownloadButton"] > button {{
        width: 100% !important;
        border: 0 !important;
        border-radius: 12px !important;
        padding: 15px !important;
        font-weight: 800 !important;
        font-size: 16px !important;
        color: #fff !important;
        background: linear-gradient(90deg, #074fd6, #0aa9ef) !important;
        cursor: pointer !important;
        margin-top: 8px !important;
    }}
    .card-header h3 {{
        font-size: 26px;
        margin: 14px 0 4px;
        color: #10193a;
    }}
    .card-header .muted {{
        color: #66708e;
        margin-bottom: 4px;
        font-size: 14px;
    }}
    .slot-label {{
        font-size: 12px;
        font-weight: 800;
        letter-spacing: 0.4px;
        color: #074fd6;
        text-align: left;
        margin-top: 10px;
    }}
    .status-box {{
        min-height: 24px;
        margin: 10px 0 6px;
        color: #334;
        font-size: 13px;
        font-weight: 600;
    }}
    .metrics-strip {{
        display: flex;
        flex-wrap: wrap;
        justify-content: space-around;
        gap: 12px;
        margin: 8px 0 12px;
        padding: 10px 14px;
        border-radius: 12px;
        background: #eef4ff;
        border: 1px solid #cfe0ff;
        color: #10193a;
        font-size: 13px;
    }}
    .metrics-strip span b {{
        color: #074fd6;
        font-size: 15px;
    }}
    .version-footer {{
        position: fixed;
        left: 16px;
        bottom: 8px;
        font-size: 11px;
        line-height: 1.2;
        color: rgba(255, 255, 255, 0.45);
        letter-spacing: 0.4px;
        pointer-events: none;
        z-index: 9999;
    }}
    </style>
    """,
    unsafe_allow_html=True,
)

# Exact background orbs + header from index.html
st.markdown(
    """
    <div class="orb a"></div>
    <div class="orb b"></div>
    <header style="margin-bottom: 36px;">
        <div class="brand">NIQ</div>
        <div>
            <h1>Trade Dimensions Operations</h1>
            <p>Store Matching Automation Engine</p>
        </div>
    </header>
    """,
    unsafe_allow_html=True,
)

col_left, col_right = st.columns([1.15, 0.85], gap="large")

with col_left:
    st.markdown(
        """
        <div class="copy" style="padding-top: 28px;">
            <span class="eyebrow">QUALITY ANALYSIS</span>
            <h2>Upload. Validate. <strong>Match.</strong></h2>
        </div>
        """,
        unsafe_allow_html=True,
    )

with col_right:
    st.markdown(
        """
        <div class="card-header">
            <div class="shield">✓</div>
            <h3>Upload your workbooks</h3>
            <p class="muted">All file types supported • No upload size limit</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    st.markdown('<div class="slot-label">1. Matches To Review</div>', unsafe_allow_html=True)
    matches_file = st.file_uploader(
        "Upload Matches To Review file",
        type=None,
        accept_multiple_files=False,
        label_visibility="collapsed",
        key="matches_uploader",
    )

    st.markdown('<div class="slot-label">2. Dupe Browser</div>', unsafe_allow_html=True)
    browser_file = st.file_uploader(
        "Upload Dupe Browser file",
        type=None,
        accept_multiple_files=False,
        label_visibility="collapsed",
        key="browser_uploader",
    )

    current_sig = (
        (matches_file.name, matches_file.size) if matches_file is not None else None,
        (browser_file.name, browser_file.size) if browser_file is not None else None,
    )
    if st.session_state.get("last_file_sig") != current_sig:
        st.session_state["last_file_sig"] = current_sig
        st.session_state.pop("output_bytes", None)
        st.session_state.pop("output_filename", None)
        st.session_state.pop("result_info", None)
        st.session_state.pop("error_text", None)

    ready_to_run = (matches_file is not None) and (browser_file is not None)

    if ready_to_run:
        st.markdown(
            f'<div class="status-box">Ready: {matches_file.name} + {browser_file.name}</div>',
            unsafe_allow_html=True,
        )
    elif matches_file is not None:
        st.markdown('<div class="status-box">Matches To Review selected. Upload Dupe Browser to continue.</div>', unsafe_allow_html=True)
    elif browser_file is not None:
        st.markdown('<div class="status-box">Dupe Browser selected. Upload Matches To Review to continue.</div>', unsafe_allow_html=True)
    else:
        st.markdown('<div class="status-box">Upload any files or drag and drop here</div>', unsafe_allow_html=True)

    run_btn = st.button("Execute analysis", disabled=not ready_to_run)

    if run_btn and ready_to_run:
        uploads = BASE / "uploads"
        outputs = BASE / "outputs"
        uploads.mkdir(exist_ok=True)
        outputs.mkdir(exist_ok=True)
        token = uuid.uuid4().hex
        dl_name = build_output_filename()
        m_ext = Path(matches_file.name).suffix or ".xlsx"
        b_ext = Path(browser_file.name).suffix or ".xlsx"
        m_path = uploads / f"{token}_matches{m_ext}"
        b_path = uploads / f"{token}_browser{b_ext}"
        out_path = outputs / f"{token}_{dl_name}"

        with m_path.open("wb") as f:
            shutil.copyfileobj(matches_file, f)
        with b_path.open("wb") as f:
            shutil.copyfileobj(browser_file, f)

        try:
            start_ts = time.perf_counter()
            with st.spinner("Running analysis..."):
                result = process_workbook(m_path, b_path, out_path)
            elapsed_sec = time.perf_counter() - start_ts
            safe_unlink(m_path)
            safe_unlink(b_path)
            st.session_state["output_bytes"] = out_path.read_bytes()
            st.session_state["output_filename"] = dl_name
            safe_unlink(out_path)
            st.session_state["result_info"] = {
                "tdlinx_match": result.tdlinx_rows,
                "duplicate_match": result.duplicate_rows,
                "processing_time": format_elapsed(elapsed_sec),
            }
            st.session_state["error_text"] = None
        except Exception as e:
            safe_unlink(m_path)
            safe_unlink(b_path)
            safe_unlink(out_path)
            st.session_state.pop("output_bytes", None)
            st.session_state.pop("output_filename", None)
            st.session_state.pop("result_info", None)
            st.session_state["error_text"] = str(e) or repr(e)

    if st.session_state.get("error_text"):
        st.markdown(
            f'<div class="status-box" style="color:#c62828;">{st.session_state["error_text"]}</div>',
            unsafe_allow_html=True,
        )

    if st.session_state.get("output_bytes") and st.session_state.get("result_info"):
        info = st.session_state["result_info"]
        dl_name = st.session_state.get("output_filename") or build_output_filename()
        proc_time_label = info.get("processing_time") or "0s"
        st.markdown(
            f"""
            <div class="status-box" style="color:#078a2a;">Analysis complete in {proc_time_label}. Ready to download.</div>
            <div class="metrics-strip">
                <span>TDLINX Match: <b>{info["tdlinx_match"]}</b></span>
                <span>Duplicate Match: <b>{info["duplicate_match"]}</b></span>
            </div>
            """,
            unsafe_allow_html=True,
        )
        st.download_button(
            label="Download processed workbook",
            data=st.session_state["output_bytes"],
            file_name=dl_name,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

# Small version label at bottom of UI
st.markdown('<div class="version-footer">version:1.4.3</div>', unsafe_allow_html=True)