
import streamlit as st
import subprocess
import tempfile
import shutil
import fitz
from pathlib import Path

st.set_page_config(
    page_title="Christmas and Good Luck",
    page_icon="🎄",
    layout="wide",
    initial_sidebar_state="collapsed"
)

# ======================================
# 全局样式
# ======================================

st.markdown("""
<style>
#MainMenu {visibility:hidden;}
footer {visibility:hidden;}
header {visibility:hidden;}

.stApp {
    background: #FAF8F2;
}

.block-container {
    max-width: 1250px;
    padding-top: 2rem;
    padding-bottom: 3rem;
}

.stButton > button {
    height: 52px;
    border-radius: 12px;
    border: 1px solid #A51F30;
    background: #A51F30;
    color: white;
    font-size: 16px;
    font-weight: 600;
    transition: all .25s ease;
}

.stButton > button:hover {
    background: #7D1725;
    border-color: #7D1725;
    color: white;
    transform: translateY(-2px);
}
</style>
""", unsafe_allow_html=True)


# ======================================
# Excel重新计算和转换
# ======================================

def convert_excel(excel_bytes):

    office = (
        shutil.which("libreoffice")
        or shutil.which("soffice")
    )

    if not office:
        raise RuntimeError("LibreOffice is not installed.")

    with tempfile.TemporaryDirectory() as temp:

        folder = Path(temp)

        excel_file = folder / "tree.xlsx"
        excel_file.write_bytes(excel_bytes)

        pdf_file = folder / "tree.pdf"

        profile = folder / "lo_profile"

        command = [
            office,
            f"-env:UserInstallation={profile.as_uri()}",
            "--headless",
            "--convert-to",
            'pdf:calc_pdf_Export:{"SinglePageSheets":{"type":"boolean","value":"true"}}',
            "--outdir",
            str(folder),
            str(excel_file)
        ]

        result = subprocess.run(
            command,
            capture_output=True,
            text=True,
            timeout=120
        )

        if not pdf_file.exists():
            raise RuntimeError(
                result.stderr or result.stdout or
                "Excel conversion failed."
            )

        doc = fitz.open(str(pdf_file))

        if doc.page_count == 0:
            raise RuntimeError("No worksheet page found.")

        page = doc[0]

        pix = page.get_pixmap(
            matrix=fitz.Matrix(2.5, 2.5),
            alpha=False
        )

        image_bytes = pix.tobytes("png")

        doc.close()

        return image_bytes


# ======================================
# 页面状态
# ======================================

if "page" not in st.session_state:
    st.session_state.page = "home"


# ======================================
# 首页：Christmas and Good Luck
# ======================================

if st.session_state.page == "home":

    st.markdown("""
    <div style="
        min-height:65vh;
        display:flex;
        flex-direction:column;
        justify-content:center;
        align-items:center;
        text-align:center;
        padding:35px 10px;
        background:
        radial-gradient(circle at 15% 20%,
        rgba(185,154,96,.10), transparent 30%),
        radial-gradient(circle at 85% 80%,
        rgba(65,105,75,.10), transparent 30%);
    ">

        <div style="
            font-size:13px;
            letter-spacing:5px;
            color:#A58B5B;
            margin-bottom:28px;
        ">
            ✦ CHRISTMAS 2026 ✦
        </div>

        <div style="
            font-family:Georgia,serif;
            font-size:clamp(34px,6vw,64px);
            font-weight:bold;
            color:#A51F30;
            letter-spacing:1px;
            line-height:1.25;
        ">
            Christmas and Good Luck
        </div>

        <div style="
            width:75px;
            height:2px;
            background:#B99A60;
            margin:30px auto;
        ">
        </div>

        <div style="
            font-family:Georgia,serif;
            font-size:clamp(21px,3vw,30px);
            color:#426B4C;
            letter-spacing:2px;
        ">
            For James Xu 2026
        </div>

        <div style="
            font-size:17px;
            color:#B99A60;
            margin-top:28px;
            letter-spacing:8px;
        ">
            ✧  ✦  ✧
        </div>

    </div>
    """, unsafe_allow_html=True)

    left, center, right = st.columns([1, 1.5, 1])

    with center:

        if st.button(
            "🎄 Enter Christmas",
            use_container_width=True
        ):
            st.session_state.page = "tree"
            st.rerun()


# ======================================
# 圣诞树：完整Excel视觉
# ======================================

elif st.session_state.page == "tree":

    left, center, right = st.columns([1, 2, 1])

    with left:
        if st.button("← Back"):
            st.session_state.page = "home"
            st.rerun()

    with right:
        if st.button("✨ Refresh / Recalculate"):
            st.cache_data.clear()
            st.rerun()

    excel_path = Path(__file__).parent / "tree.xlsx"

    if not excel_path.exists():

        st.error("tree.xlsx not found.")

    else:

        try:

            with st.spinner("Preparing your Christmas tree..."):

                image_bytes = convert_excel(
                    excel_path.read_bytes()
                )

            st.image(
                image_bytes,
                use_container_width=True
            )

        except Exception as e:

            st.error("Unable to render the Excel worksheet.")
            st.exception(e)
