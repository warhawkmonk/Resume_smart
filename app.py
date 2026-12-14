"""Novoresume Studio — Streamlined multi-page resume & cover letter builder."""

from __future__ import annotations

import importlib
import os
import sys

import streamlit as st

_LOCAL_MODULES: tuple[str, ...] = (
    "resume_models",
    "resume_exporters",
    "resume_pdf_parser",
    "resume_canvas_component",
)


def _refresh_stale_modules() -> None:
    """Reload cached local modules when files change on disk (e.g., Streamlit Cloud git pull)."""
    dependency_reloaded = False
    for mod_name in _LOCAL_MODULES:
        mod = sys.modules.get(mod_name)
        if mod is None:
            continue
        mod_file = getattr(mod, "__file__", None)
        if not mod_file or not os.path.exists(mod_file):
            continue
        disk_mtime = os.path.getmtime(mod_file)
        loaded_mtime = getattr(mod, "__loaded_mtime__", None)
        if dependency_reloaded or loaded_mtime != disk_mtime:
            mod = importlib.reload(mod)
            setattr(mod, "__loaded_mtime__", disk_mtime)
            dependency_reloaded = True


def _stamp_loaded_modules() -> None:
    """Record on-disk mtimes for imported local modules so unchanged reruns skip reloads."""
    for mod_name in _LOCAL_MODULES:
        mod = sys.modules.get(mod_name)
        if mod is None:
            continue
        mod_file = getattr(mod, "__file__", None)
        if mod_file and os.path.exists(mod_file) and getattr(mod, "__loaded_mtime__", None) is None:
            setattr(mod, "__loaded_mtime__", os.path.getmtime(mod_file))


_refresh_stale_modules()

from resume_models import default_cover_letter, get_presets  # noqa: E402

st.set_page_config(
    page_icon=":material/description:",
    layout="wide",
    initial_sidebar_state="collapsed",
)


def init_state() -> None:
    """Initialize shared session state once per user session."""
    if "resume" not in st.session_state:
        st.session_state.resume = get_presets()["Dummy profile"]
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
try:
    page.run()
finally:
    _stamp_loaded_modules()
