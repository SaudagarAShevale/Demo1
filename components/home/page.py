from __future__ import annotations

import streamlit as st

from components.history.page import show_pdf_history
from components.shared.theme import creator_car_image_data


def render_home() -> None:
    creator_car_image = creator_car_image_data()
    st.markdown(
        '<div class="tools-hero"><h1>🧰 &nbsp;Tools Hub</h1>'
        "<p>Open a tool in its own workspace. More tools can be added here as they are ready.</p></div>",
        unsafe_allow_html=True,
    )
    st.markdown("## Your tools")
    panelboard_column, swdb_column = st.columns(2)
    with panelboard_column:
        with st.container(border=True):
            st.markdown("### ⚡ PanelBoard Auto Doc Fetch")
            st.write(
                "Import panel schedules, match instruction and curve documents, "
                "and create bookmarked PDF packages."
            )
            if st.button(
                "Open PanelBoard Auto Doc Fetch",
                key="open_panelboard",
                type="primary",
                width="stretch",
            ):
                st.session_state["active_tool"] = "panelboard"
                st.rerun()
    with swdb_column:
        with st.container(border=True):
            st.markdown("### SWDB")
            st.write(
                "Planned tool. It can have its own inputs and workflow when its requirements are defined."
            )
            st.button(
                "Coming soon",
                key="open_swdb",
                disabled=True,
                width="stretch",
            )

    st.divider()
    if st.button("🕘 PDF Package History", key="open_history_home", width="stretch"):
        show_pdf_history()
    creator_credit_html = (
        '<div class="app-footer"><div class="creator-credit">'
        '<img class="creator-car-image" src="data:image/png;base64,__CREATOR_CAR_IMAGE__" '
        'alt="Classic car illustration" />'
        '<span>Created by <strong>Saudagar A. Shevale</strong></span></div></div>'
    ).replace("__CREATOR_CAR_IMAGE__", creator_car_image)
    st.markdown(
        creator_credit_html,
        unsafe_allow_html=True,
    )
