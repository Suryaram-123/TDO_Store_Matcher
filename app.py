from datetime import datetime
from pathlib import Path
import hashlib
import tempfile
import traceback
import uuid

import streamlit as st
from engine import process_workbook

BASE = Path(__file__).resolve().parent

st.set_page_config(
    page_title="TDO Store Matching",
    layout="wide",
)


def file_signature(file):
    if file is None:
        return ""

    content = file.getvalue()
    return hashlib.sha256(content).hexdigest()


# Load CSS
css_path = (
    BASE / "static" / "style.css"
    if (BASE / "static" / "style.css").exists()
    else BASE / "style.css"
)
base_css = (
    css_path.read_text(encoding="utf-8")
    if css_path.exists()
    else ""
)

st.markdown(
    f"""
    <style>
    {base_css}

    #MainMenu, header[data-testid="stHeader"], footer {{
        display: none !important;
    }}

    .stApp {{
        background: radial-gradient(
            circle at 20% 10%, #1242b0 0, transparent 30%
        ), linear-gradient(135deg, #061b60, #020a25 72%);
        font-family: Inter, Segoe UI, Arial, sans-serif;
        color: white;
    }}

    .block-container {{
        max-width: 1200px;
        padding: 42px 28px;
    }}

    .tdo-center-title {{
        text-align: center;
        margin: 0 auto;
    }}

    div[data-testid="stColumn"]:nth-child(2) {{
        background: linear-gradient(145deg, #ffffffee, #eaf1ffdf);
        color: #10193a;
        border: 1px solid white;
        padding: 28px;
        border-radius: 24px;
        box-shadow: 0 30px 80px #0008;
    }}

    [data-testid="stFileUploader"] section {{
        min-height: 120px;
        border: 2px dashed #77a7ef;
        border-radius: 16px;
        background: #f7faff;
    }}

    [data-testid="stFileUploader"] section * {{
        color: #0956ed !important;
    }}

    [data-testid="stFileUploader"] button {{
        background: linear-gradient(90deg, #074fd6, #0aa9ef) !important;
        color: white !important;
        border: 0 !important;
        border-radius: 10px !important;
    }}

    [data-testid="stFileUploader"] button * {{
        color: white !important;
    }}

    div.stButton > button {{
        width: 100%;
        border: 0;
        border-radius: 12px;
        padding: 15px;
        font-weight: 800;
        color: white;
        background: linear-gradient(90deg, #078a2a, #00c853);
    }}

    div[data-testid="stDownloadButton"] > button {{
        width: 100%;
        border-radius: 12px;
        padding: 15px;
        font-weight: 800;
        color: white;
        background: linear-gradient(90deg, #074fd6, #0aa9ef);
    }}

    .status-box {{
        margin: 12px 0;
        font-size: 14px;
        font-weight: 600;
        color: #334;
    }}

    .metrics-strip {{
        display: flex;
        justify-content: space-around;
        gap: 8px;
        margin: 12px 0;
        padding: 12px;
        border-radius: 12px;
        background: #eef4ff;
        color: #10193a;
    }}

    .metrics-strip b {{
        color: #074fd6;
        font-size: 17px;
    }}
    </style>
    """,
    unsafe_allow_html=True,
)

# Header
st.markdown(
    """
    <div class="orb a"></div>
    <div class="orb b"></div>

    <header style="margin-bottom:36px;">
        <div class="brand">NIQ</div>
        <div class="tdo-center-title">
            <h1>Trade Dimensions Operations</h1>
            <p>Store Matching Automation Engine</p>
        </div>
    </header>
    """,
    unsafe_allow_html=True,
)

col_left, col_right = st.columns(
    [1.15, 0.85],
    gap="large",
)

with col_left:
    st.markdown(
        """
        <div class="copy" style="padding-top:28px;">
            <span class="eyebrow">QUALITY ANALYSIS</span>
            <h2>
                Upload. Validate. Match.
            </h2>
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
            <p class="muted">
                Upload both workbooks to begin.
            </p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    matches_file = st.file_uploader(
        "Matches To Review Workbook",
        type=["xlsx"],
        key="matches_file",
    )

    browser_file = st.file_uploader(
        "Browser Duplicate Workbook",
        type=["xlsx", "csv"],
        key="browser_file",
    )

    is_valid = (
        matches_file is not None
        and browser_file is not None
    )

    current_sig = (
        file_signature(matches_file),
        file_signature(browser_file),
    )

    if st.session_state.get("last_file_sig") != current_sig:
        st.session_state["last_file_sig"] = current_sig
        st.session_state.pop("output_bytes", None)
        st.session_state.pop("result_info", None)
        st.session_state.pop("error_text", None)

    if not is_valid:
        st.markdown(
            '<div class="status-box">'
            'Please upload both required workbooks.'
            '</div>',
            unsafe_allow_html=True,
        )

    run_btn = st.button(
        "Execute analysis",
        disabled=not is_valid,
    )

    if run_btn and is_valid:
        try:
            with tempfile.TemporaryDirectory() as tmpdir:
                tmp_path = Path(tmpdir)
                token = uuid.uuid4().hex
                matches_path = tmp_path / f"{token}_matches.xlsx"
                browser_suffix = Path(browser_file.name).suffix.lower()
                browser_path = tmp_path / f"{token}_browser{browser_suffix}"
                output_path = tmp_path / f"{token}_processed.xlsx"

                matches_path.write_bytes(matches_file.getvalue())
                browser_path.write_bytes(browser_file.getvalue())

                with st.spinner("Processing both workbooks..."):
                    result = process_workbook(
                        str(matches_path),
                        str(browser_path),
                        str(output_path),
                    )

                res_out = getattr(result, "output_path", "")
                final_out = (
                    output_path
                    if output_path.exists()
                    else Path(res_out) if res_out else None
                )

                if not final_out or not final_out.exists():
                    raise RuntimeError(
                        f"Processed workbook was not generated. "
                        f"Expected: {output_path}"
                    )

                st.session_state["output_bytes"] = final_out.read_bytes()
                st.session_state["result_info"] = {
                    "tdlinx_matches": result.tdlinx_rows,
                    "dupe_matches": result.duplicate_rows,
                    "pair_groups": result.pair_groups,
                }
                st.session_state.pop("error_text", None)

        except Exception:
            st.session_state.pop("output_bytes", None)
            st.session_state.pop("result_info", None)
            st.session_state["error_text"] = traceback.format_exc()

    if st.session_state.get("error_text"):
        st.error(st.session_state["error_text"])

    if (
        st.session_state.get("output_bytes")
        and st.session_state.get("result_info")
    ):

        info = st.session_state["result_info"]
        today_str = datetime.now().strftime("%Y-%m-%d")
        download_filename = f"Dupe_Output_{today_str}.xlsx"

        st.success("Analysis completed successfully!")

        st.markdown(
            f"""
            <div class="metrics-strip">
                <span>TDLinx match: <b>{info['tdlinx_matches']}</b></span>
                <span>Dupe match: <b>{info['dupe_matches']}</b></span>
                <span>Pairs: <b>{info['pair_groups']}</b></span>
            </div>
            """,
            unsafe_allow_html=True,
        )

        st.download_button(
            label="Download processed workbook",
            data=st.session_state["output_bytes"],
            file_name=download_filename,
            mime=(
                "application/vnd.openxmlformats-officedocument."
                "spreadsheetml.sheet"
            ),
        )