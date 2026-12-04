import random
import time
import openpyxl
import pandas as pd
import streamlit as st

st.set_page_config(page_title="Christmas and good luck", layout="centered")

# 初始化层级状态：False 为第一层，True 为进入表格层
if "entered" not in st.session_state:
    st.session_state.entered = False


@st.cache_data
def load_raw_grid(file_path: str):
    wb = openpyxl.load_workbook(file_path, data_only=False)
    ws = wb["Sheet1"] if "Sheet1" in wb.sheetnames else wb.active
    rows = []
    for r in range(1, ws.max_row + 1):
        rows.append([ws.cell(r, c).value for c in range(1, ws.max_column + 1)])
    return rows


def evaluate_grid(raw_rows: list[list], blink: bool) -> pd.DataFrame:
    evaluated = []
    for r_idx, row in enumerate(raw_rows):
        new_row = []
        for c_idx, val in enumerate(row):
            if isinstance(val, str) and "RANDBETWEEN" in val.upper():
                if blink:
                    new_row.append(random.randint(1, 12))
                else:
                    # 暂停闪烁时固定显示该格当前帧或中值，避免停在随机跳动中
                    key = f"rand_{r_idx}_{c_idx}"
                    if key not in st.session_state:
                        st.session_state[key] = random.randint(1, 12)
                    new_row.append(st.session_state[key])
            else:
                new_row.append("" if val is None else val)
        evaluated.append(new_row)

    df = pd.DataFrame(evaluated)
    # 去掉完全空白的行和列，保留表格实际内容区域
    df = df.replace("", pd.NA).dropna(how="all", axis=0).dropna(how="all", axis=1).fillna("")
    df.index = [f"第{i + 1}行" for i in range(len(df))]
    df.columns = [openpyxl.utils.get_column_letter(c + 1) for c in range(len(df.columns))]
    return df


# 第一层级：只显示英文字，点击后进入表格
if not st.session_state.entered:
    if st.button("Christmas and good luck", use_container_width=True):
        st.session_state.entered = True
        st.rerun()

# 第二层级：点进去后展示表格内容与闪烁重算
else:
    col_back, col_blink, col_speed = st.columns([1, 1, 1.5])
    with col_back:
        if st.button("返回"):
            st.session_state.entered = False
            st.rerun()
    with col_blink:
        blink = st.toggle("闪烁 (Shift+F9)", value=True)
    with col_speed:
        interval = st.slider("刷新间隔(秒)", min_value=0.2, max_value=2.0, value=0.6, step=0.1)

    try:
        raw_rows = load_raw_grid("tree.xlsx")
        df = evaluate_grid(raw_rows, blink=blink)
        st.dataframe(df, use_container_width=True, hide_index=False)
    except FileNotFoundError:
        st.error("未找到 tree.xlsx")

    if blink:
        time.sleep(interval)
        st.rerun()
