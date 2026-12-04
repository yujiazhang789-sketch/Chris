import streamlit as st
import subprocess
import tempfile
import shutil
import fitz
from pathlib import Path


# ==========================================
# 1. 网站设置
# ==========================================

st.set_page_config(
    page_title="Christmas and Good Luck",
    page_icon="🎄",
    layout="wide",
    initial_sidebar_state="collapsed"
)

st.markdown("""
<style>
#MainMenu {visibility:hidden;}
footer {visibility:hidden;}
header {visibility:hidden;}

.stApp {
    background-color: #FAFCFA;
}

.block-container {
    max-width: 1200px;
    padding-top: 2rem;
    padding-bottom: 2rem;
}

.stButton > button {
    height: 55px;
    border-radius: 12px;
    background-color: #A51F30;
    color: white;
    border: none;
    font-size: 17px;
    font-weight: 600;
}

.stButton > button:hover {
    background-color: #7D1725;
    color: white;
}
</style>
""", unsafe_allow_html=True)


# ==========================================
# 2. 原始Excel完整转换
# ==========================================

@st.cache_data(show_spinner="正在读取原始Excel，请稍候...")
def convert_excel_to_image(excel_bytes):

    # 检查LibreOffice
    office = (
        shutil.which("libreoffice")
        or shutil.which("soffice")
    )

    if not office:
        raise RuntimeError(
            "没有找到LibreOffice，请检查 packages.txt"
        )

    with tempfile.TemporaryDirectory() as temp:

        temp_dir = Path(temp)

        # 保存原始Excel副本
        excel_file = temp_dir / "tree.xlsx"

        excel_file.write_bytes(excel_bytes)

        # PDF输出路径
        pdf_file = temp_dir / "tree.pdf"

        # 独立运行配置，避免进程冲突
        profile = temp_dir / "lo_profile"

        command = [
            office,
            f"-env:UserInstallation={profile.as_uri()}",
            "--headless",
            "--convert-to",
            'pdf:calc_pdf_Export:{"SinglePageSheets":{"type":"boolean","value":"true"}}',
            "--outdir",
            str(temp_dir),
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
                "Excel转换失败：\n"
                + result.stdout
                + "\n"
                + result.stderr
            )

        # 读取PDF
        document = fitz.open(str(pdf_file))

        if document.page_count == 0:
            raise RuntimeError("Excel没有生成有效页面")

        # 将完整工作表转换成高清图片
        page = document[0]

        matrix = fitz.Matrix(2.5, 2.5)

        pixmap = page.get_pixmap(
            matrix=matrix,
            alpha=False
        )

        image_bytes = pixmap.tobytes("png")

        document.close()

        return image_bytes


# ==========================================
# 3. 页面状态
# ==========================================

if "page" not in st.session_state:
    st.session_state.page = "home"


# ==========================================
# 4. 首页
# ==========================================

if st.session_state.page == "home":

    st.markdown("""
    <div style="
        text-align:center;
        padding:80px 10px 35px 10px;
    ">

        <div style="
            font-family:Georgia,serif;
            font-size:clamp(34px,6vw,60px);
            font-weight:bold;
            color:#A51F30;
            letter-spacing:1px;
        ">
            Christmas and Good Luck
        </div>

        <div style="
            font-family:Georgia,serif;
            font-size:17px;
            color:#4F7958;
            letter-spacing:4px;
            margin-top:22px;
        ">
            SEASON'S GREETINGS
        </div>

        <div style="
            color:#929B91;
            font-size:14px;
            margin-top:15px;
        ">
            Wishing You Joy, Happiness and Good Fortune
        </div>

    </div>
    """, unsafe_allow_html=True)

    left, center, right = st.columns([1, 1.5, 1])

    with center:

        if st.button(
            "🎄 Christmas and Good Luck",
            use_container_width=True
        ):
            st.session_state.page = "tree"
            st.rerun()


# ==========================================
# 5. Excel原始内容页面
# ==========================================

elif st.session_state.page == "tree":

    if st.button("← Back to Home"):
        st.session_state.page = "home"
        st.rerun()

    excel_path = Path(__file__).parent / "tree.xlsx"

    if not excel_path.exists():

        st.error("没有找到 tree.xlsx，请检查GitHub文件。")

    else:

        try:

            excel_bytes = excel_path.read_bytes()

            tree_image = convert_excel_to_image(
                excel_bytes
            )

            # 直接显示Excel完整工作表
            st.image(
                tree_image,
                use_container_width=True
            )

        except Exception as e:

            st.error("Excel读取或转换失败")
            st.exception(e)
