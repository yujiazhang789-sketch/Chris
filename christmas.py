from pathlib import Path
import shutil
import subprocess
import tempfile

import fitz
import streamlit as st

BASE_DIR = Path(__file__).resolve().parent
EXCEL_FILE = BASE_DIR / "tree.xlsx"


def _convert_excel_to_png() -> bytes:
    """Render the original workbook through LibreOffice so Excel shapes and formatting remain visible."""
    if not EXCEL_FILE.exists():
        raise FileNotFoundError(
            "tree.xlsx was not found. Put tree.xlsx in the same folder as app.py and christmas.py."
        )

    soffice = shutil.which("libreoffice") or shutil.which("soffice")
    if not soffice:
        raise RuntimeError(
            "LibreOffice is unavailable. Check that packages.txt contains libreoffice-calc."
        )

    with tempfile.TemporaryDirectory(prefix="christmas_tree_") as temp_dir:
        work_dir = Path(temp_dir)
        source_file = work_dir / "tree.xlsx"
        shutil.copy2(EXCEL_FILE, source_file)

        profile_dir = work_dir / "lo_profile"
        profile_dir.mkdir()

        command = [
            soffice,
            "--headless",
            f"-env:UserInstallation={profile_dir.as_uri()}",
            "--convert-to",
            'pdf:calc_pdf_Export:{"SinglePageSheets":{"type":"boolean","value":"true"}}',
            "--outdir",
            str(work_dir),
            str(source_file),
        ]
        result = subprocess.run(
            command,
            capture_output=True,
            text=True,
            timeout=90,
            check=False,
        )

        pdf_file = work_dir / "tree.pdf"
        if result.returncode != 0 or not pdf_file.exists():
            detail = (result.stderr or result.stdout or "No conversion details returned.").strip()
            raise RuntimeError(f"Excel-to-PDF conversion failed: {detail}")

        with fitz.open(pdf_file) as document:
            if document.page_count == 0:
                raise RuntimeError("The workbook exported an empty PDF.")
            page = document.load_page(0)
            pixmap = page.get_pixmap(matrix=fitz.Matrix(3, 3), alpha=False)
            return pixmap.tobytes("png")


def _inject_styles() -> None:
    st.markdown(
        """
        <style>
        #MainMenu, footer, header {visibility: hidden;}
        [data-testid="stAppViewContainer"] {
            background:
                radial-gradient(ellipse at 12% 12%, rgba(34, 105, 78, .34), transparent 34%),
                radial-gradient(ellipse at 88% 78%, rgba(160, 42, 54, .28), transparent 32%),
                linear-gradient(135deg, #071b18 0%, #102b25 48%, #081714 100%);
            color: #fffaf0;
        }
        [data-testid="stHeader"] {background: transparent;}
        .block-container {
            max-width: 1120px;
            padding-top: 2rem;
            padding-bottom: 3rem;
        }
        .hero {
            min-height: 72vh;
            display: flex;
            flex-direction: column;
            justify-content: center;
            align-items: center;
            text-align: center;
            padding: 3.5rem 1.5rem 2.5rem;
            border: 1px solid rgba(230, 198, 126, .42);
            border-radius: 28px;
            background:
                linear-gradient(145deg, rgba(255,255,255,.075), rgba(255,255,255,.018));
            box-shadow: 0 24px 80px rgba(0,0,0,.28), inset 0 1px 0 rgba(255,255,255,.08);
            position: relative;
            overflow: hidden;
        }
        .hero:before, .hero:after {
            content: "✦";
            position: absolute;
            color: rgba(239, 211, 151, .68);
            font-size: 2rem;
        }
        .hero:before {top: 9%; left: 12%;}
        .hero:after {right: 13%; bottom: 12%; font-size: 1.45rem;}
        .eyebrow {
            color: #e8c987;
            font-size: .78rem;
            letter-spacing: .34em;
            text-transform: uppercase;
            margin-bottom: 1.35rem;
        }
        .hero-title {
            font-family: Georgia, 'Times New Roman', serif;
            font-size: clamp(2.8rem, 7vw, 5.8rem);
            line-height: 1.04;
            font-weight: 500;
            letter-spacing: -.045em;
            color: #fff8e8;
            margin: 0;
            text-shadow: 0 5px 28px rgba(0,0,0,.28);
        }
        .hero-subtitle {
            margin-top: 1.35rem;
            color: #e9d9b8;
            font-family: Georgia, 'Times New Roman', serif;
            font-size: clamp(1.25rem, 3vw, 1.8rem);
            letter-spacing: .08em;
        }
        .hero-rule {
            width: 92px;
            height: 1px;
            background: linear-gradient(90deg, transparent, #d9b96f, transparent);
            margin: 2rem auto 1.7rem;
        }
        .hero-note {
            color: rgba(255,248,232,.68);
            font-size: .82rem;
            letter-spacing: .22em;
        }
        div.stButton > button {
            border: 1px solid #d9bd7e;
            border-radius: 999px;
            background: linear-gradient(135deg, #e5c987, #c7a65d);
            color: #15251f;
            font-weight: 700;
            letter-spacing: .12em;
            padding: .78rem 2rem;
            min-height: 3.2rem;
            transition: transform .2s ease, box-shadow .2s ease;
        }
        div.stButton > button:hover {
            color: #10221c;
            transform: translateY(-2px);
            box-shadow: 0 10px 28px rgba(217,189,126,.22);
            border-color: #f3dfae;
        }
        .sheet-heading {
            text-align: center;
            color: #f5e6c4;
            font-family: Georgia, 'Times New Roman', serif;
            letter-spacing: .08em;
            font-size: 1.4rem;
            margin: .2rem 0 1.2rem;
        }
        .sheet-frame {
            background: #fff;
            border: 1px solid rgba(230,198,126,.65);
            border-radius: 12px;
            padding: 10px;
            box-shadow: 0 18px 55px rgba(0,0,0,.35);
        }
        .small-caption {
            color: rgba(255,248,232,.58);
            text-align: center;
            font-size: .78rem;
            letter-spacing: .08em;
            margin-top: .7rem;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


def _render_home() -> None:
    st.markdown(
        """
        <section class="hero">
          <div class="eyebrow">✦ CHRISTMAS 2026 ✦</div>
          <h1 class="hero-title">Christmas<br>and Good Luck</h1>
          <div class="hero-subtitle">For James Xu 2026</div>
          <div class="hero-rule"></div>
          <div class="hero-note">A LITTLE CHRISTMAS MAGIC · A YEAR OF GOOD FORTUNE</div>
        </section>
        """,
        unsafe_allow_html=True,
    )
    st.write("")
    _, center, _ = st.columns([1, 1.2, 1])
    with center:
        if st.button("🎄  OPEN THE CHRISTMAS TREE  ✦", use_container_width=True):
            st.session_state["christmas_page"] = "tree"
            st.rerun()


def _render_tree() -> None:
    top_left, top_mid, top_right = st.columns([1, 2, 1])
    with top_left:
        if st.button("← HOME", use_container_width=True):
            st.session_state["christmas_page"] = "home"
            st.rerun()
    with top_mid:
        st.markdown('<div class="sheet-heading">For James Xu · Christmas 2026</div>', unsafe_allow_html=True)
    with top_right:
        refresh = st.button("↻ REFRESH TREE", use_container_width=True)

    if refresh or "tree_png" not in st.session_state:
        with st.spinner("Refreshing the Christmas tree..."):
            try:
                st.session_state["tree_png"] = _convert_excel_to_png()
            except Exception as exc:
                st.error(str(exc))
                st.info("Please confirm that tree.xlsx, app.py and christmas.py are in the same project folder.")
                return

    st.markdown('<div class="sheet-frame">', unsafe_allow_html=True)
    st.image(st.session_state["tree_png"], use_container_width=True)
    st.markdown("</div>", unsafe_allow_html=True)
    st.markdown(
        '<div class="small-caption">ORIGINAL EXCEL WORKSHEET · REFRESH TO RECALCULATE</div>',
        unsafe_allow_html=True,
    )


def render_christmas_site() -> None:
    _inject_styles()
    if "christmas_page" not in st.session_state:
        st.session_state["christmas_page"] = "home"

    if st.session_state["christmas_page"] == "tree":
        _render_tree()
    else:
        _render_home()
