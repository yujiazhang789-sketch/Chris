import random
import time
import openpyxl
import streamlit as st

st.set_page_config(page_title="Christmas and good luck", layout="centered")

if "entered" not in st.session_state:
    st.session_state.entered = False


@st.cache_data
def load_tree_sheet(path: str):
    wb = openpyxl.load_workbook(path, data_only=False)
    ws = wb["Sheet1"] if "Sheet1" in wb.sheetnames else wb.active

    # 记录合并单元格（如 L13:M14 树干）
    merged_spans = {}
    merged_skip = set()
    for rng in ws.merged_cells.ranges:
        merged_spans[(rng.min_row, rng.min_col)] = (
            rng.max_row - rng.min_row + 1,
            rng.max_col - rng.min_col + 1,
        )
        for r in range(rng.min_row, rng.max_row + 1):
            for c in range(rng.min_col, rng.max_col + 1):
                if (r, c) != (rng.min_row, rng.min_col):
                    merged_skip.add((r, c))

    # 裁剪到有内容/有填充/有合并的行列范围
    min_r, max_r = ws.max_row, 1
    min_c, max_c = ws.max_column, 1
    for r in range(1, ws.max_row + 1):
        for c in range(1, ws.max_column + 1):
            cell = ws.cell(r, c)
            has_fill = bool(cell.fill and cell.fill.fill_type)
            if cell.value is not None or has_fill or (r, c) in merged_spans or (r, c) in merged_skip:
                min_r, max_r = min(min_r, r), max(max_r, r)
                min_c, max_c = min(min_c, c), max(max_c, c)

    cells = []
    for r in range(min_r, max_r + 1):
        row_list = []
        for c in range(min_c, max_c + 1):
            if (r, c) in merged_skip:
                continue
            cell = ws.cell(r, c)
            rs, cs = merged_spans.get((r, c), (1, 1))

            bg = "#FFFFFF"
            if cell.fill and cell.fill.fill_type == "solid":
                fg = cell.fill.start_color
                if fg.type == "theme" and fg.theme == 9:
                    bg = "#548235"
                elif fg.type == "rgb" and isinstance(fg.rgb, str):
                    bg = f"#{fg.rgb[-6:]}"

            val = cell.value
            is_rand = isinstance(val, str) and "RANDBETWEEN" in val.upper()
            row_list.append(
                {
                    "r": r,
                    "c": c,
                    "bg": bg,
                    "val": val,
                    "is_rand": is_rand,
                    "rs": rs,
                    "cs": cs,
                }
            )
        cells.append(row_list)

    return cells, min_c, max_c


def sign_icon(num: int) -> str:
    # 对应 Excel 3Signs 条件格式（1..12 分三段：1-4 红菱形，5-8 黄三角，9-12 绿圆点）
    if num <= 4:
        return "♦"
    if num <= 8:
        return "▲"
    return "●"


# 第一层级：只显示英文字
if not st.session_state.entered:
    if st.button("Christmas and good luck", use_container_width=True):
        st.session_state.entered = True
        st.rerun()

# 第二层级：同步表格内容与闪烁
else:
    c1, c2, c3, c4 = st.columns([1, 1, 1.4, 1.2])
    with c1:
        if st.button("返回"):
            st.session_state.entered = False
            st.rerun()
    with c2:
        blink = st.toggle("闪烁", value=True)
    with c3:
        interval = st.slider("间隔(秒)", 0.2, 2.0, 0.6, 0.1)
    with c4:
        show_num = st.checkbox("显示数字", value=True)

    try:
        grid, min_c, max_c = load_tree_sheet("tree.xlsx")

        th_style = "border:1px solid #d9d9d9; background:#f5f5f5; color:#333; padding:4px 8px; font-size:12px;"
        col_headers = "".join(
            f"<th style='{th_style}'>{openpyxl.utils.get_column_letter(c)}</th>"
            for c in range(min_c, max_c + 1)
        )
        html = [
            "<div style='overflow-x:auto;'>",
            "<table style='border-collapse:collapse; margin:8px auto; text-align:center;'>",
            f"<tr><th style='{th_style}'></th>{col_headers}</tr>",
        ]

        for row in grid:
            row_num = row[0]["r"] if row else ""
            html.append(f"<tr><td style='{th_style}'>{row_num}</td>")
            for item in row:
                rs, cs = item["rs"], item["cs"]
                bg = item["bg"]
                content = ""

                if item["is_rand"]:
                    key = f"cell_{item['r']}_{item['c']}"
                    if blink or key not in st.session_state:
                        st.session_state[key] = random.randint(1, 12)
                    n = st.session_state[key]
                    icon = sign_icon(n)
                    content = f"{icon} {n}" if show_num else icon
                elif item["val"] is not None:
                    content = str(item["val"])

                td_style = (
                    f"border:1px solid #d9d9d9; background:{bg}; color:#111; "
                    f"min-width:{34 * cs}px; height:{28 * rs}px; padding:2px 4px; "
                    f"font-size:13px; vertical-align:middle;"
                )
                span_attr = ""
                if rs > 1:
                    span_attr += f" rowspan='{rs}'"
                if cs > 1:
                    span_attr += f" colspan='{cs}'"
                html.append(f"<td{span_attr} style='{td_style}'>{content}</td>")
            html.append("</tr>")

        html.append("</table></div>")
        st.markdown("".join(html), unsafe_allow_html=True)

    except FileNotFoundError:
        st.error("未找到 tree.xlsx")

    if blink:
        time.sleep(interval)
        st.rerun()
