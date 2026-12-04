import streamlit as st
import openpyxl
from pathlib import Path
from html import escape
from openpyxl.utils import get_column_letter

# ==========================================
# 1. 网站基本设置
# ==========================================

st.set_page_config(
    page_title="Christmas and Good Luck",
    page_icon="🎄",
    layout="wide",
    initial_sidebar_state="collapsed"
)

# 隐藏Streamlit默认菜单
st.markdown("""
<style>
#MainMenu {visibility: hidden;}
footer {visibility: hidden;}
header {visibility: hidden;}

.stApp {
    background-color: #FAFCFA;
}

.block-container {
    padding-top: 3rem;
    padding-bottom: 3rem;
    max-width: 1200px;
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
    border: none;
}
</style>
""", unsafe_allow_html=True)


# ==========================================
# 2. Excel圣诞树读取函数
# ==========================================

def show_excel_tree():

    excel_path = Path(__file__).parent / "tree.xlsx"

    if not excel_path.exists():
        st.error("没有找到 tree.xlsx，请确认文件已上传。")
        return

    try:
        # 读取Excel计算结果
        wb = openpyxl.load_workbook(
            excel_path,
            data_only=True
        )

        # 读取Excel原始格式
        wb_style = openpyxl.load_workbook(
            excel_path,
            data_only=False
        )

        ws = wb["Sheet1"]
        ws_style = wb_style["Sheet1"]

        # Excel主题颜色
        theme_colors = {
            0: "#000000",
            1: "#FFFFFF",
            2: "#0E2841",
            3: "#E8E8E8",
            4: "#156082",
            5: "#E97132",
            6: "#196B24",
            7: "#0F9ED5",
            8: "#A02B93",
            9: "#4EA72E",
            10: "#467886",
            11: "#96607D"
        }

        # 读取颜色
        def get_color(color, default):

            if color is None:
                return default

            if color.type == "rgb":
                return "#" + color.rgb[-6:]

            if color.type == "theme":
                return theme_colors.get(
                    color.theme,
                    default
                )

            return default

        # 记录Excel合并单元格
        merged_skip = set()
        merged_map = {}

        for merged in ws_style.merged_cells.ranges:

            min_row = merged.min_row
            max_row = merged.max_row
            min_col = merged.min_col
            max_col = merged.max_col

            merged_map[(min_row, min_col)] = (
                max_row - min_row + 1,
                max_col - min_col + 1
            )

            for r in range(min_row, max_row + 1):
                for c in range(min_col, max_col + 1):

                    if (r, c) != (min_row, min_col):
                        merged_skip.add((r, c))

        # 开始生成原始单元格表格
        html = """
        <style>
        body {
            margin: 0;
            padding: 0;
            background: white;
        }

        .excel-wrapper {
            width: 100%;
            overflow-x: auto;
            padding: 10px 0;
        }

        .excel-table {
            border-collapse: collapse;
            table-layout: fixed;
            margin: 0 auto;
            background: white;
        }

        .excel-table td {
            padding: 0;
            text-align: center;
            vertical-align: middle;
            white-space: nowrap;
            overflow: hidden;
            box-sizing: border-box;
        }
        </style>

        <div class="excel-wrapper">
        <table class="excel-table">
        """

        # 遍历Excel所有行列
        for row in range(1, ws.max_row + 1):

            row_height = (
                ws_style.row_dimensions[row].height or 15
            )

            html += (
                f'<tr style="height:{row_height * 1.333:.1f}px;">'
            )

            for col in range(1, ws.max_column + 1):

                if (row, col) in merged_skip:
                    continue

                cell = ws.cell(row, col)
                original = ws_style.cell(row, col)

                # Excel原始数据
                value = cell.value

                if value is None:
                    value = ""
                else:
                    value = escape(str(value))

                # 背景颜色
                if original.fill.fill_type == "solid":
                    bg = get_color(
                        original.fill.fgColor,
                        "#FFFFFF"
                    )
                else:
                    bg = "#FFFFFF"

                # 字体颜色
                font_color = get_color(
                    original.font.color,
                    "#333333"
                )

                # 字体格式
                font_size = original.font.sz or 11

                font_weight = (
                    "bold" if original.font.bold
                    else "normal"
                )

                font_style = (
                    "italic" if original.font.italic
                    else "normal"
                )

                # Excel原始列宽
                col_letter = get_column_letter(col)

                col_width = (
                    ws_style.column_dimensions[
                        col_letter
                    ].width or 8.43
                )

                width_px = col_width * 7.2

                # 合并单元格
                rowspan, colspan = merged_map.get(
                    (row, col),
                    (1, 1)
                )

                # 单元格边框
                def border_style(side):

                    if side.style:
                        return "1px solid #808080"

                    return "none"

                top = border_style(original.border.top)
                bottom = border_style(original.border.bottom)
                left = border_style(original.border.left)
                right = border_style(original.border.right)

                # 对齐方式
                align = (
                    original.alignment.horizontal or "center"
                )

                vertical = (
                    original.alignment.vertical or "center"
                )

                html += f"""
                <td
                    rowspan="{rowspan}"
                    colspan="{colspan}"
                    style="
                        width:{width_px}px;
                        min-width:{width_px}px;
                        height:{row_height * 1.333:.1f}px;
                        background:{bg};
                        color:{font_color};
                        font-size:{font_size}px;
                        font-weight:{font_weight};
                        font-style:{font_style};
                        text-align:{align};
                        vertical-align:{vertical};
                        border-top:{top};
                        border-bottom:{bottom};
                        border-left:{left};
                        border-right:{right};
                    "
                >{value}</td>
                """

            html += "</tr>"

        html += """
        </table>
        </div>
        """

        # 计算表格高度
        total_height = sum(
            (ws_style.row_dimensions[r].height or 15) * 1.333
            for r in range(1, ws.max_row + 1)
        )

        # 显示Excel原表格
        st.components.v1.html(
            html,
            height=int(total_height + 50),
            scrolling=True
        )

        wb.close()
        wb_style.close()

    except Exception as e:
        st.error("Excel读取失败，请检查文件格式。")
        st.exception(e)


# ==========================================
# 3. 网站首页与页面跳转
# ==========================================

if "page" not in st.session_state:
    st.session_state.page = "home"


# 首页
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
            "🎄  Christmas and Good Luck",
            use_container_width=True
        ):
            st.session_state.page = "tree"
            st.rerun()


# 圣诞树页面
elif st.session_state.page == "tree":

    if st.button("← Back to Home"):
        st.session_state.page = "home"
        st.rerun()

    show_excel_tree()
