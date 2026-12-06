from __future__ import annotations

import base64
from pathlib import Path

import streamlit as st


_PROJECT_ROOT = Path(__file__).resolve().parents[2]


def creator_car_image_data() -> str:
    image_path = _PROJECT_ROOT / "assets" / "creator-car-art.png"
    return base64.b64encode(image_path.read_bytes()).decode("ascii")


def apply_theme() -> None:
    background_image = base64.b64encode(
        (_PROJECT_ROOT / "assets" / "panelboard-background.png").read_bytes()
    ).decode("ascii")
    creator_car_image = base64.b64encode(
        (_PROJECT_ROOT / "assets" / "creator-car-art.png").read_bytes()
    ).decode("ascii")

    st.markdown(
        """
        <style>
        .stApp {
            background: transparent !important;
        }
        .stApp::before {
            content: "";
            position: fixed;
            inset: -14px;
            z-index: 0;
            background-image:
                linear-gradient(rgba(245, 248, 252, .82), rgba(237, 243, 249, .82)),
                url("data:image/png;base64,__PANELBOARD_BACKGROUND__");
            background-size: cover;
            background-position: center;
            background-repeat: no-repeat;
            filter: blur(15px);
            pointer-events: none;
        }
        [data-testid="stAppViewContainer"],
        [data-testid="stMain"],
        [data-testid="stHeader"],
        [data-testid="stBottom"] {
            background: transparent !important;
            z-index: 1;
        }
        .block-container { max-width: 1160px; padding-top: 1.4rem; }
        .hero {
            background: linear-gradient(110deg, #003366, #006db2);
            color: white; border-radius: 16px; padding: 22px 34px;
            margin-bottom: 20px; box-shadow: 0 8px 18px #172f4a30;
        }
        .hero h1 { font-size: 1.6rem; margin: 0; color: white; }
        .hero p { margin: 8px 0 0 46px; color: #d3e6f8; font-size: .82rem; }
        @media (max-width: 640px) {
            .hero { padding: 20px 22px; }
            .hero h1 { font-size: 1.35rem; line-height: 1.25; }
            .hero p { margin-left: 0; }
        }
        .st-key-open_history button {
            min-height: 88px;
            background: linear-gradient(145deg, #ffffff, #eaf4fb);
            color: #064b79;
            border-color: #c6dcec;
            border-radius: 16px;
            text-align: center;
            font-weight: 750;
            box-shadow: 0 7px 18px #172f4a18;
        }
        .st-key-open_history button:hover {
            background: linear-gradient(145deg, #f0f8fd, #dceefa);
            color: #043c62;
            border-color: #94bfd9;
        }
        @media (max-width: 640px) {
            .st-key-open_history button { min-height: 48px; }
        }
        .app-footer {
            border-top: 1px solid rgba(148, 163, 184, .35);
            margin-top: 1.4rem;
            padding: 1rem .25rem .25rem;
            color: #64748b;
            font-size: .78rem;
        }
        .app-footer strong { color: #1e3a5f; }
        .creator-credit { display: flex; align-items: center; gap: .7rem; }
        .creator-car-image {
            width: 58px; height: 58px; flex: 0 0 auto;
            object-fit: contain; border-radius: 8px;
        }
        .tools-hero {
            background: linear-gradient(110deg, #003366, #006db2);
            color: white; border-radius: 18px; padding: 28px 34px;
            margin: 20px 0 24px; box-shadow: 0 8px 18px #172f4a30;
        }
        .tools-hero h1 { font-size: 1.8rem; margin: 0; color: white; }
        .tools-hero p { margin: 9px 0 0; color: #d3e6f8; }
        .st-key-open_panelboard button {
            min-height: 58px; background: linear-gradient(120deg, #0072c6, #005493);
            color: white; border-color: #005493; font-weight: 750;
        }
        .st-key-open_panelboard button:hover {
            background: linear-gradient(120deg, #005493, #003f70);
            color: white; border-color: #003f70;
        }
        .step {
            display: flex; align-items: center; gap: 12px;
            margin: 18px 0 10px; color: #243248; font-weight: 650;
        }
        .step span {
            display: inline-block; color: white; font-size: .72rem;
            padding: 5px 13px; border-radius: 18px; min-width: 76px;
            text-align: center;
        }
        .step-blue span { background: #0072c6; }
        .step-green span { background: #00966e; }
        .step-orange span { background: #d66000; }
        .stButton > button, .stDownloadButton > button {
            min-height: 62px; width: 100%; text-align: left;
            background: white; color: #1d2b3d; border: 1px solid #dfe5ec;
            border-radius: 14px; box-shadow: 0 4px 11px #26384d20;
            padding: 8px 14px; font-weight: 650; white-space: pre-wrap;
        }
        .stButton > button:hover, .stDownloadButton > button:hover {
            border-color: #75b8e4; color: #005493; box-shadow: 0 6px 15px #26384d2e;
        }
        .st-key-run_il button,
        .st-key-run_il_curves button,
        .st-key-run_td button,
        .st-key-run_td_curves button {
            min-height: 82px;
            padding: 12px 18px;
            border-radius: 16px;
            border-width: 1px 1px 1px 5px;
            font-size: .96rem;
            font-weight: 700;
            line-height: 1.45;
            box-shadow: 0 7px 18px #172f4a18;
            transition: transform 160ms ease, box-shadow 160ms ease;
        }
        .st-key-run_il button {
            background: linear-gradient(120deg, #ecfdf5, #ffffff 78%);
            color: #065f46;
            border-color: #a7f3d0;
            border-left-color: #059669;
        }
        .st-key-run_il_curves button {
            background: linear-gradient(120deg, #f0fdfa, #ffffff 78%);
            color: #115e59;
            border-color: #99f6e4;
            border-left-color: #0f766e;
        }
        .st-key-run_td button {
            background: linear-gradient(120deg, #eff6ff, #ffffff 78%);
            color: #1e40af;
            border-color: #bfdbfe;
            border-left-color: #2563eb;
        }
        .st-key-run_td_curves button {
            background: linear-gradient(120deg, #f5f3ff, #ffffff 78%);
            color: #5b21b6;
            border-color: #ddd6fe;
            border-left-color: #7c3aed;
        }
        .st-key-run_il button:hover {
            background: linear-gradient(120deg, #d1fae5, #ffffff 78%);
            color: #064e3b;
            border-color: #6ee7b7;
            border-left-color: #047857;
        }
        .st-key-run_il_curves button:hover {
            background: linear-gradient(120deg, #ccfbf1, #ffffff 78%);
            color: #134e4a;
            border-color: #5eead4;
            border-left-color: #0f766e;
        }
        .st-key-run_td button:hover {
            background: linear-gradient(120deg, #dbeafe, #ffffff 78%);
            color: #1e3a8a;
            border-color: #93c5fd;
            border-left-color: #1d4ed8;
        }
        .st-key-run_td_curves button:hover {
            background: linear-gradient(120deg, #ede9fe, #ffffff 78%);
            color: #4c1d95;
            border-color: #c4b5fd;
            border-left-color: #6d28d9;
        }
        .st-key-run_il button:hover,
        .st-key-run_il_curves button:hover,
        .st-key-run_td button:hover,
        .st-key-run_td_curves button:hover {
            transform: translateY(-2px);
            box-shadow: 0 10px 22px #172f4a26;
        }
        .st-key-run_il button:focus-visible,
        .st-key-run_il_curves button:focus-visible,
        .st-key-run_td button:focus-visible,
        .st-key-run_td_curves button:focus-visible {
            outline: 3px solid #94a3b8;
            outline-offset: 3px;
        }
        .st-key-download_pdf button {
            min-height: 84px;
            background: #16a34a;
            color: white;
            border-color: #15803d;
            font-size: 1.1rem;
            font-weight: 750;
        }
        .st-key-download_pdf button:hover {
            background: #15803d;
            border-color: #166534;
            color: white;
        }
        div[data-testid="stPopover"] > button {
            min-height: 32px; width: auto; padding: 4px 12px;
            border-radius: 18px; box-shadow: none; font-size: .82rem;
        }
        .hint { color: #64748b; font-size: .78rem; margin: -7px 0 8px 56px; }
        div[data-testid="stFileUploader"] { background: white; border-radius: 12px; }
        </style>
        """.replace("__PANELBOARD_BACKGROUND__", background_image).replace(
            "__CREATOR_CAR_IMAGE__", creator_car_image
        ),
        unsafe_allow_html=True,
    )
