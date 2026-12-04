
import streamlit as st
import openpyxl
from pathlib import Path
from html import escape
from openpyxl.utils import get_column_letter


def show_christmas_tree():

    st.markdown("""
    <h2 style="
        text-align:center;
        color:#A51F30;
        font-family:Georgia,serif;
        margin-top:15px;
        margin-bottom:25px;
    ">
        Christmas and Good Luck
    </h2>
    """, unsafe_allow_html=True)

    # Excel文件路径
    excel_path = Path(__file__).parent / "tree.xlsx"

    if not excel_path.exists():
        st.error("未找到 tree.xlsx，请检查项目文件。")
        return

    try:
        # 读取公式计算结果
        wb_values = openpyxl.load_workbook(
            excel_path,
            data_only=True
        )

        # 读取Excel原始格式
        wb_styles = openpyxl.load_workbook(
            excel_path,
            data_only=False
        )

        ws = wb_values["Sheet1"]
        ws_style = wb_styles["Sheet1"]

        # Excel主题色映射
        theme_colors = {
            0: "000000",
            1: "FFFFFF",
            2: "0E2841",
            3: "E8E8E8",
            4: "156082",
            5: "E97132",
            6: "196B24",
            7: "0F9ED5",
            8: "A02B93",
            9: "4EA72E",
            10: "467886",
            11: "96607D",
        }

        def color_to_hex(color, default="#FFFFFF"):

            if color is None:
                return default

            if color.type == "rgb":
                return "#" + color.rgb[-6:]

            if color.type == "theme":
                return "#" + theme_colors.get(
                    color.theme,
                    "FFFFFF"
                )

            if color.type == "indexed":
                indexed = {
                    0: "#000000",
                    1: "#FFFFFF",
                    3: "#00FF00",
                    4: "#0000FF",
                    5: "#FFFF00",
                }
                return indexed.get(color.indexed, default)

            return default

        # 处理合并单元格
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

        # HTML表格
        html = """
        <style>

        .excel-scroll {
            width:100%;
            overflow-x:auto;
            display:flex;
            justify-content:center;
            padding:15px 0 25px 0;
        }

        .excel-original {
            border-collapse:collapse;
            table-layout:fixed;
            background:white;
            margin:auto;
        }

        .excel-original td {
            box-sizing:border-box;
            padding:0;
            text-align:center;
            vertical-align:middle;
            white-space:nowrap;
            overflow:hidden;
        }

        </style>

        <div class="excel-scroll">
        <table class="excel-original">
        """

        # 读取Excel原始行列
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
                style = ws_style.cell(row, col)

                # 单元格内容：使用Excel保存的计算结果
                value = cell.value

                if value is None:
                    value = ""
                else:
                    value = escape(str(value))

                # 背景颜色
                if style.fill.fill_type == "solid":
                    bg = color_to_hex(
                        style.fill.fgColor
                    )
                else:
                    bg = "#FFFFFF"

                # 字体
                font_color = color_to_hex(
                    style.font.color,
                    "#333333"
                )

                font_weight = (
                    "bold" if style.font.bold else "normal"
                )

                font_style = (
                    "italic" if style.font.italic else "normal"
                )

                font_size = style.font.sz or 11

                # 列宽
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

                # Excel边框
                def get_border(side):

                    if side.style:
                        return "1px solid #808080"

                    return "none"

                border_top = get_border(style.border.top)
                border_bottom = get_border(style.border.bottom)
                border_left = get_border(style.border.left)
                border_right = get_border(style.border.right)

                # 对齐方式
                alignment = style.alignment.horizontal or "center"

                vertical = style.alignment.vertical or "center"

                html += f"""
                <td
                    rowspan="{rowspan}"
                    colspan="{colspan}"
                    style="
                        width:{width_px}px;
                        min-width:{width_px}px;
                        height:{row_height * 1.333:.1f}px;
                        background-color:{bg};
                        color:{font_color};
                        font-size:{font_size}px;
                        font-weight:{font_weight};
                        font-style:{font_style};
                        text-align:{alignment};
                        vertical-align:{vertical};
                        border-top:{border_top};
                        border-bottom:{border_bottom};
                        border-left:{border_left};
                        border-right:{border_right};
                    "
                >
                    {value}
                </td>
                """

            html += "</tr>"

        html += """
        </table>
        </div>
        """

        # 显示原始Excel表格
        total_height = sum(
            (ws_style.row_dimensions[r].height or 15) * 1.333
            for r in range(1, ws.max_row + 1)
        )

        st.components.v1.html(
            html,
            height=int(total_height + 75),
            scrolling=True
        )

        wb_values.close()
        wb_styles.close()

    except Exception as e:
        st.error(f"Excel读取失败：{e}")
