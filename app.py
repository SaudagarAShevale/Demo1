from __future__ import annotations

import streamlit as st

from components.home.page import render_home
from components.panelboard.page import render_panelboard
from components.shared.theme import apply_theme


st.set_page_config(
    page_title="Tools Hub",
    page_icon="\u26a1",
    layout="wide",
    initial_sidebar_state="collapsed",
)

if "_fresh_start_initialized" not in st.session_state:
    st.session_state.clear()
    st.session_state["_fresh_start_initialized"] = True

apply_theme()

routes = {
    "home": render_home,
    "panelboard": render_panelboard,
}
active_route = st.session_state.get("active_tool", "home")
routes.get(active_route, render_home)()
