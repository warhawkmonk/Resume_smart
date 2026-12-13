"""Streamlined Cover Letter builder styled with the active resume theme & font."""

from __future__ import annotations

from copy import deepcopy
from typing import Any

import streamlit as st

from resume_exporters import (
    render_cover_letter_docx,
    render_cover_letter_html,
    render_cover_letter_pdf,
    safe_filename_stem,
)
from resume_models import get_cover_letter_presets

resume: dict[str, Any] = st.session_state.resume
cover: dict[str, Any] = st.session_state.cover_letter
cv: int = st.session_state.cover_version

toolbar_slot = st.container()
left_col, right_col = st.columns([0.92, 1.08], gap="large")

with left_col:
    with st.container(border=True):
        st.subheader("Letter content")
        cover["subject"] = st.text_input(
            "Subject line",
            value=cover.get("subject", ""),
            key=f"cv{cv}_subject",
        )
        cover["salutation"] = st.text_input(
            "Salutation",
            value=cover.get("salutation", ""),
            key=f"cv{cv}_salutation",
        )
        cover["opening"] = st.text_area(
            "Opening paragraph",
            value=cover.get("opening", ""),
            height=90,
            key=f"cv{cv}_opening",
        )
        cover["body"] = st.text_area(
            "Body paragraphs (blank line between paragraphs)",
            value=cover.get("body", ""),
            height=180,
            key=f"cv{cv}_body",
        )
        cover["closing"] = st.text_area(
            "Closing paragraph",
            value=cover.get("closing", ""),
            height=70,
            key=f"cv{cv}_closing",
        )

        with st.expander("Recipient & signature details", icon=":material/contact_mail:"):
            r1, r2 = st.columns(2)
            with r1:
                cover["recipient_name"] = st.text_input(
                    "Recipient name",
                    value=cover.get("recipient_name", ""),
                    key=f"cv{cv}_rec_name",
                )
                cover["company"] = st.text_input(
                    "Company",
                    value=cover.get("company", ""),
                    key=f"cv{cv}_company",
                )
                cover["date"] = st.text_input(
                    "Date",
                    value=cover.get("date", ""),
                    key=f"cv{cv}_date",
                )
                cover["sign_off"] = st.text_input(
                    "Sign-off",
                    value=cover.get("sign_off", "Sincerely,"),
                    key=f"cv{cv}_sign_off",
                )
            with r2:
                cover["recipient_title"] = st.text_input(
                    "Recipient title",
                    value=cover.get("recipient_title", ""),
                    key=f"cv{cv}_rec_title",
                )
                cover["company_address"] = st.text_input(
                    "Company location",
                    value=cover.get("company_address", ""),
                    key=f"cv{cv}_comp_addr",
                )
                cover["signature_name"] = st.text_input(
                    "Signature name",
                    value=cover.get("signature_name", ""),
                    key=f"cv{cv}_sig_name",
                )

cl_html = render_cover_letter_html(resume, cover)
cl_pdf = render_cover_letter_pdf(resume, cover)
cl_docx = render_cover_letter_docx(resume, cover)
file_stem = safe_filename_stem(resume.get("basics", {}).get("full_name", ""))

with right_col:
    st.caption(
        f"Matched to your {resume.get('settings', {}).get('template', 'Modern')} resume style · "
        f"{resume.get('settings', {}).get('font_family', 'Ubuntu')} · "
        f"{resume.get('settings', {}).get('page_size', 'A4')}"
    )
    st.iframe(
        cl_html,
        height=840,
        alt="Live formatted cover letter preview matching the active resume theme",
    )

with toolbar_slot:
    with st.container(border=True):
        with st.container(horizontal=True, vertical_alignment="center"):
            with st.popover("Templates", icon=":material/auto_fix_high:"):
                cl_presets = get_cover_letter_presets(resume)
                cl_choice = st.selectbox(
                    "Cover letter starter",
                    options=list(cl_presets.keys()),
                    key="cl_preset_selector",
                )
                if st.button("Apply template", type="primary", width="stretch", key="apply_cl_preset_btn"):
                    st.session_state.cover_letter = deepcopy(cl_presets[cl_choice])
                    st.session_state.cover_version += 1
                    st.toast(f"Applied {cl_choice}", icon=":material/check_circle:")
                    st.rerun()

            if st.button("Sync name from resume", icon=":material/sync:", key="sync_cl_name_btn"):
                cover["signature_name"] = resume.get("basics", {}).get("full_name", "") or cover.get("signature_name", "")
                st.session_state.cover_version += 1
                st.rerun()

            st.space("stretch")

            st.download_button(
                "Word (.docx)",
                data=cl_docx,
                file_name=f"{file_stem}_cover_letter.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                icon=":material/article:",
                key="page_dl_cl_docx",
            )
            st.download_button(
                "Download PDF",
                data=cl_pdf,
                file_name=f"{file_stem}_cover_letter.pdf",
                mime="application/pdf",
                type="primary",
                icon=":material/download:",
                key="page_dl_cl_pdf",
            )
