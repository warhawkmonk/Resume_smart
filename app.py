"""Novoresume Studio — Streamlined multi-page resume & cover letter builder."""

from __future__ import annotations

import streamlit as st

from resume_models import default_cover_letter, get_presets

st.set_page_config(
    page_icon=":material/description:",
    layout="wide",
    initial_sidebar_state="collapsed",
)


def init_state() -> None:
    """Initialize shared session state once per user session."""
    if "resume" not in st.session_state:
        st.session_state.resume = get_presets()["Software engineer"]
    if "cover_letter" not in st.session_state:
        st.session_state.cover_letter = default_cover_letter(st.session_state.resume)
    st.session_state.setdefault("doc_version", 0)
    st.session_state.setdefault("cover_version", 0)
    st.session_state.setdefault("job_description", "")
    st.session_state.setdefault("applied_upload_sig", None)
    st.session_state.setdefault("applied_photo_sig", None)


init_state()

pages = [
    st.Page(
        "app_pages/resume_editor.py",
        title="Resume",
        icon=":material/description:",
        default=True,
        help=(
            "Build and style your resume with live paper preview, Novoresume templates, "
            "ATS optimization drawer, and instant PDF/Word export."
        ),
    ),
    st.Page(
        "app_pages/cover_letter.py",
        title="Cover letter",
        icon=":material/mail:",
        help=(
            "Write a matching cover letter styled with your active resume header, "
            "accent palette, font, and paper size."
        ),
    ),
]

page = st.navigation(pages, position="top")
page.run()
