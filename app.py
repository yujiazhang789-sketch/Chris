import streamlit as st
from christmas import render_christmas_site

st.set_page_config(
    page_title="Christmas and Good Luck",
    page_icon="🎄",
    layout="wide",
    initial_sidebar_state="collapsed",
)

render_christmas_site()
