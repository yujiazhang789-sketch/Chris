import random
import time
import openpyxl
import streamlit as st

# 1. 页面配置
st.set_page_config(
    page_title="Christmas & Good Luck 🎄",
    page_icon="🎄",
    layout="centered",
)

# 2. 节日氛围样式与美观排版
st.markdown(
    """
    <style>
    .stApp {
        background: radial-gradient(circle at top, #182635 0%, #090e16 100%);
        color: #ffffff;
    }
    .block-container {
        padding-top: 2rem;
        padding-bottom: 2rem;
    }
    .tree-card {
        background: rgba(255, 255, 255, 0.03);
        border: 1px solid rgba(255, 215, 0, 0.25);
        border-radius: 22px;
        padding: 28px 20px;
        box-shadow: 0 12px 40px rgba(0, 0, 0, 0.65);
        display: flex;
        flex-direction: column;
        align-items: center;
        overflow-x: auto;
        margin: 12px 0 24px 0;
    }
    .star-top {
        font-size: 28px;
        line-height: 1;
        margin-bottom: 4px;
        filter: drop-shadow(0 0 10px #ffd700);
        animation: pulse 1.5s infinite alternate;
    }
    @keyframes pulse {
        from { transform: scale(0.95); filter: drop-shadow(0 0 6px #ffd700); }
        to { transform: scale(1.12); filter: drop-shadow(0 0 16px #fff3b0); }
    }
    .blessing-box {
        text-align: center;
        padding: 10px 20px;
    }
    .blessing-title {
        font-family: 'Georgia', 'Times New Roman', serif;
        font-size: 2.3rem;
        font-weight: bold;
        letter-spacing: 2px;
        background: linear-gradient(90deg, #ffd700, #fff3b0, #ff9a9e, #ffd700);
        -webkit-background-clip: text;
        -webkit-text-fill-color: transparent;
        text-shadow: 0 0 22px rgba(255, 215, 0, 0.25);
        margin-bottom: 8px;
    }
    .blessing-sub {
        font-family: 'Segoe UI', sans-serif;
        font-size: 0.95rem;
        color: #b0c4de;
        letter-spacing: 3px;
        text-transform: uppercase;
    }
    </style>
    """,
    unsafe_allow_html=True,
)


# 3. 适配你的 tree.xlsx（支持主题绿、合并树干 L13:M14、RANDBETWEEN 彩灯）
@st.cache_data
def parse_your_tree(file_path):
    wb = openpyxl.load_workbook(file_path, data_only=False)
    ws = wb.active

    # 记录合并单元格信息（如 L13:M14 树干）
    merged_top_left = {}
    merged_skip = set()
    for m_range in ws.merged_cells.ranges:
        merged_top_left[(m_range.min_row, m_range.min_col)] = (
            m_range.max_row - m_range.min_row + 1,
            m_range.max_col - m_range.min_col + 1,
        )
        for r in range(m_range.min_row, m_range.max_row + 1):
            for c in range(m_range.min_col, m_range.max_col + 1):
                if (r, c) != (m_range.min_row, m_range.min_col):
                    merged_skip.add((r, c))

    # 锁定树所在的有效范围（第5行到第14行，第6列到第20列）
    min_r, max_r = 5, 14
    min_c, max_c = 6, 20

    grid = []
    for r in range(min_r, max_r + 1):
        row_items = []
        for c in range(min_c, max_c + 1):
            if (r, c) in merged_skip:
                continue

            cell = ws.cell(r, c)
            rowspan, colspan = merged_top_left.get((r, c), (1, 1))

            # 识别背景颜色（适配 Excel 主题色 theme=9 森林绿 & 树干棕色 RGB）
            bg_color = "transparent"
            if cell.fill and cell.fill.fill_type == "solid":
                fg = cell.fill.start_color
                if fg.type == "theme" and fg.theme == 9:
                    bg_color = "#548235"  # Excel 默认主题色9（经典圣诞树绿）
                elif fg.type == "rgb" and isinstance(fg.rgb, str):
                    bg_color = f"#{fg.rgb[-6:]}"

            # 识别 =RANDBETWEEN(1,12) 彩灯格子
            val = cell.value
            is_ornament = isinstance(val, str) and "RANDBETWEEN" in val.upper()

            row_items.append(
                {
                    "bg": bg_color,
                    "is_ornament": is_ornament,
                    "rowspan": rowspan,
                    "colspan": colspan,
                }
            )
        grid.append(row_items)
    return grid


# 4. 顶部控制栏
col1, col2, col3 = st.columns([1.2, 1.5, 1])
with col1:
    is_blinking = st.toggle("✨ 彩灯闪烁", value=True)
with col2:
    speed = st.slider("闪烁频率", 0.2, 1.5, 0.5, 0.1, label_visibility="collapsed")
with col3:
    cell_size = st.selectbox(
        "尺寸",
        [20, 24, 28],
        index=1,
        format_func=lambda x: f"格子 {x}px",
        label_visibility="collapsed",
    )

# 5. 还原 Excel 3Signs 条件格式彩灯（红菱形、黄三角、绿圆灯 + 节日发光）
ORNAMENT_ICONS = [
    ("♦", "#FF3B30", "0 0 8px #FF3B30"),   # 1~4: 红色菱形灯
    ("▲", "#FFD700", "0 0 8px #FFD700"),   # 5~8: 金黄三角灯
    ("●", "#7CFC00", "0 0 8px #7CFC00"),   # 9~12: 亮绿圆灯
]

try:
    tree_grid = parse_your_tree("tree.xlsx")

    html = ['<div class="tree-card">']
    html.append('<div class="star-top">⭐</div>')
    html.append('<table style="border-collapse: separate; border-spacing: 2px; border: none;">')

    for row in tree_grid:
        html.append("<tr>")
        for item in row:
            bg = item["bg"]
            rs = item["rowspan"]
            cs = item["colspan"]

            icon = ""
            icon_color = "transparent"
            glow = "none"

            # 模拟按 Shift + F9 重新计算 RANDBETWEEN(1, 12)
            if item["is_ornament"]:
                rand_val = random.randint(1, 12) if is_blinking else 6
                if rand_val <= 4:
                    icon, icon_color, glow = ORNAMENT_ICONS[0]
                elif rand_val <= 8:
                    icon, icon_color, glow = ORNAMENT_ICONS[1]
                else:
                    icon, icon_color, glow = ORNAMENT_ICONS[2]

            w = cell_size * cs + (cs - 1) * 2
            h = cell_size * rs + (rs - 1) * 2
            radius = "6px" if (rs > 1 or cs > 1) else "4px"

            style = (
                f"width:{w}px; height:{h}px; background-color:{bg}; "
                f"color:{icon_color}; text-shadow:{glow}; "
                f"font-size:{int(cell_size * 0.65)}px; font-weight:bold; "
                f"text-align:center; vertical-align:middle; "
                f"border-radius:{radius}; padding:0; border:none;"
            )
            html.append(f'<td rowspan="{rs}" colspan="{cs}" style="{style}">{icon}</td>')
        html.append("</tr>")

    html.append("</table></div>")
    st.markdown("".join(html), unsafe_allow_html=True)

except FileNotFoundError:
    st.error("❌ 请确保 `tree.xlsx` 与 `app.py` 放在同一个文件夹中。")

# 6. 底部美观祝福语
st.markdown(
    """
    <div class="blessing-box">
        <div class="blessing-title">🎄 Christmas and Good Luck ✨</div>
        <div class="blessing-sub">May your days be merry, bright, and full of luck</div>
    </div>
    """,
    unsafe_allow_html=True,
)

# 7. 自动触发重算循环
if is_blinking:
    time.sleep(speed)
    st.rerun()
