"""Novoresume-style Direct On-Canvas Resume Editor with contextual right-side drawers."""

from __future__ import annotations

import json
from typing import Any

import streamlit as st

from resume_canvas_component import apply_inline_edit, resume_canvas
from resume_exporters import (
    encode_profile_photo,
    export_resume_json,
    render_resume_docx,
    render_resume_html,
    render_resume_markdown,
    render_resume_pdf,
    safe_filename_stem,
)
from resume_models import (
    ACCENT_PRESETS,
    ACTION_VERBS,
    COMPACT_GRID_SECTIONS,
    DEFAULT_SECTION_ORDER,
    FLOW_ORIENTATIONS,
    FONT_FAMILIES,
    FONT_SCALES,
    GRID_CAPABLE_SECTIONS,
    LANGUAGE_LEVELS,
    LAYOUT_MODES,
    LINE_SPACINGS,
    PAGE_MARGINS,
    PAGE_SIZES,
    PAGE_VIEW_MODES,
    SIDEBAR_RATIOS,
    SKILL_STYLES,
    TEMPLATE_DESCRIPTIONS,
    TEMPLATES,
    analyze_resume,
    audit_bullets,
    clone_resume,
    create_empty_achievement,
    create_empty_certification,
    create_empty_custom_item,
    create_empty_custom_section,
    create_empty_education,
    create_empty_experience,
    create_empty_language,
    create_empty_project,
    create_empty_publication,
    create_empty_skill_group,
    create_empty_volunteering,
    get_presets,
    normalize_resume,
)
import resume_pdf_parser

QUICK_SECTIONS: list[tuple[str, str, str]] = [
    ("Basics", "Header & contacts", ":material/person:"),
    ("Summary", "Summary", ":material/subject:"),
    ("Experience", "Experience", ":material/work:"),
    ("Education", "Education", ":material/school:"),
    ("Skills", "Skills", ":material/psychology:"),
    ("Projects", "Projects", ":material/rocket_launch:"),
    ("Languages", "Languages", ":material/translate:"),
    ("Certifications", "Certificates", ":material/workspace_premium:"),
    ("Achievements", "Achievements", ":material/emoji_events:"),
    ("Volunteering", "Volunteering", ":material/volunteer_activism:"),
    ("Publications", "Publications", ":material/menu_book:"),
    ("Interests", "Interests", ":material/interests:"),
]


def _move_item(items: list[dict[str, Any]], idx: int, delta: int) -> None:
    target = idx + delta
    if 0 <= target < len(items):
        items[idx], items[target] = items[target], items[idx]


def _move_section(order: list[str], idx: int, delta: int) -> None:
    target = idx + delta
    if 0 <= target < len(order):
        order[idx], order[target] = order[target], order[idx]


def _clear_flow_widget_keys(sec_name: str = "", custom_id: str = "") -> None:
    ver = st.session_state.get("doc_version", 0)
    if sec_name:
        st.session_state.pop(f"v{ver}_sec_flow_{sec_name}", None)
    if custom_id:
        st.session_state.pop(f"v{ver}_cs_layout_{custom_id}", None)


def _toggle_section_flow(settings_dict: dict[str, Any], sec_name: str) -> None:
    layouts = settings_dict.setdefault("section_layouts", {})
    cur = layouts.get(sec_name, "Vertical")
    layouts[sec_name] = "Vertical" if cur == "Horizontal" else "Horizontal"
    _clear_flow_widget_keys(sec_name=sec_name)


def _toggle_custom_flow(sec_dict: dict[str, Any]) -> None:
    cur = sec_dict.get("layout", "Vertical")
    sec_dict["layout"] = "Vertical" if cur == "Horizontal" else "Horizontal"
    _clear_flow_widget_keys(custom_id=str(sec_dict.get("id", "")))


def _set_bulk_section_flow(
    resume_dict: dict[str, Any],
    sections: tuple[str, ...],
    mode: str,
    *,
    include_custom: bool = False,
) -> None:
    layouts = resume_dict.setdefault("settings", {}).setdefault("section_layouts", {})
    for sec in sections:
        layouts[sec] = mode
        _clear_flow_widget_keys(sec_name=sec)
    if include_custom:
        for cs in resume_dict.get("custom_sections", []):
            cs["layout"] = mode
            _clear_flow_widget_keys(custom_id=str(cs.get("id", "")))


def _section_flow_control(active_settings: dict[str, Any], sec_name: str, ver: int) -> None:
    if sec_name not in GRID_CAPABLE_SECTIONS:
        return
    layouts = active_settings.setdefault("section_layouts", {})
    cur_flow = layouts.get(sec_name, "Vertical")
    if cur_flow not in FLOW_ORIENTATIONS:
        cur_flow = "Vertical"
    chosen = st.segmented_control(
        "Items layout",
        options=FLOW_ORIENTATIONS,
        default=cur_flow,
        selection_mode="single",
        key=f"v{ver}_sec_flow_{sec_name}",
    )
    layouts[sec_name] = chosen or cur_flow


def _apply_accent_preset(version: int) -> None:
    choice = st.session_state.get(f"v{version}_accent_swatch")
    if choice in ACCENT_PRESETS:
        primary_hex, secondary_hex = ACCENT_PRESETS[choice]
        st.session_state.resume["settings"]["accent_color"] = primary_hex
        st.session_state.resume["settings"]["secondary_color"] = secondary_hex
        st.session_state[f"v{version}_setting_accent"] = primary_hex
        st.session_state[f"v{version}_setting_secondary"] = secondary_hex


def _sync_cover_letter_name(resume_doc: dict[str, Any]) -> None:
    extracted_name = str(resume_doc.get("basics", {}).get("full_name", "")).strip()
    if extracted_name and "cover_letter" in st.session_state:
        if st.session_state.cover_letter.get("signature_name") != extracted_name:
            st.session_state.cover_letter["signature_name"] = extracted_name
            st.session_state.cover_version += 1


@st.dialog("Choose a template", width="large", position="right")
def open_templates_drawer() -> None:
    active_resume = st.session_state.resume
    active_tpl = active_resume.get("settings", {}).get("template", "Modern")
    st.caption("Click any template below to apply it to your live resume.")
    for row_start in range(0, len(TEMPLATES), 2):
        cols = st.columns(2, gap="medium")
        for offset, col in enumerate(cols):
            idx = row_start + offset
            if idx >= len(TEMPLATES):
                break
            tpl = TEMPLATES[idx]
            is_active = tpl == active_tpl
            with col:
                with st.container(border=True):
                    with st.container(horizontal=True, vertical_alignment="center"):
                        st.markdown(f"**{tpl}**")
                        if is_active:
                            st.badge("Active", icon=":material/check_circle:", color="green")
                        st.space("stretch")
                        if st.button(
                            "Current" if is_active else "Apply",
                            type="secondary" if is_active else "primary",
                            disabled=is_active,
                            key=f"drawer_use_tpl_{tpl}",
                        ):
                            st.session_state.resume["settings"]["template"] = tpl
                            st.session_state.doc_version += 1
                            st.toast(f"Template set to {tpl}", icon=":material/check_circle:")
                            st.rerun()
                    st.caption(TEMPLATE_DESCRIPTIONS.get(tpl, ""))
                    preview_doc = clone_resume(active_resume)
                    preview_doc["settings"]["template"] = tpl
                    st.iframe(
                        render_resume_html(preview_doc, standalone=True, compact_preview=True),
                        height=330,
                        alt=f"{tpl} resume template preview",
                    )


@st.dialog("ATS & job match", width="large", position="right")
def open_ats_drawer() -> None:
    active_resume = st.session_state.resume
    analysis = analyze_resume(active_resume, st.session_state.job_description)
    score_label = "Strong" if analysis["score"] >= 80 else ("Fair" if analysis["score"] >= 55 else "Needs work")
    st.progress(
        analysis["score"] / 100.0,
        text=f"ATS readiness: {analysis['score']}/100 ({score_label}) · {analysis['word_count']} words (~{analysis['estimated_pages']} page)",
    )

    tab_chk, tab_jd, tab_bullets = st.tabs(["Checklist", "Job match", "Bullet audit"])
    with tab_chk:
        for chk in analysis["checks"]:
            with st.container(horizontal=True, vertical_alignment="center"):
                if chk["passed"]:
                    st.badge("Pass", icon=":material/check_circle:", color="green")
                else:
                    st.badge("Improve", icon=":material/info:", color="orange")
                st.markdown(f"**{chk['label']}** — {chk['detail']}")

    with tab_jd:
        jd_text = st.text_area(
            "Paste target job description",
            value=st.session_state.job_description,
            height=150,
            placeholder="Paste a job posting to compare required keywords against your resume...",
            key="drawer_jd_input",
        )
        st.session_state.job_description = jd_text
        job_match = analyze_resume(active_resume, jd_text)["job_match"]
        if job_match is None:
            st.caption("Paste a job description above to check keyword overlap.")
        else:
            st.progress(
                job_match["score"] / 100.0,
                text=f"Keyword overlap: {job_match['score']}% ({len(job_match['matched_keywords'])}/{job_match['total_keywords']} terms)",
            )
            if job_match["matched_keywords"]:
                st.markdown("**Matched**")
                st.markdown(" ".join(f":green-badge[{kw}]" for kw in job_match["matched_keywords"][:20]))
            if job_match["missing_keywords"]:
                st.markdown("**Consider adding**")
                st.markdown(" ".join(f":orange-badge[{kw}]" for kw in job_match["missing_keywords"][:20]))

    with tab_bullets:
        audits = audit_bullets(active_resume)
        if not audits:
            st.info("Add experience or project bullets to audit action verbs and metrics.", icon=":material/info:")
        else:
            rows = [
                {
                    "Source": a["source"],
                    "Verb": "Pass" if a["has_verb"] else "Needs verb",
                    "Metric": "Pass" if a["has_metric"] else "Add number",
                    "Bullet": a["text"],
                }
                for a in audits
            ]
            st.dataframe(
                rows,
                width="stretch",
                hide_index=True,
                alt="Bullet-by-bullet audit checking action verbs and quantified impact",
            )


@st.dialog("Auto-fill from PDF", width="medium")
def open_pdf_autofill_dialog() -> None:
    active_resume = st.session_state.resume
    active_settings = active_resume.get("settings", {})
    cur_tpl = active_settings.get("template", "Modern")
    tpl_idx = TEMPLATES.index(cur_tpl) if cur_tpl in TEMPLATES else 0

    st.caption(
        "Upload your existing resume PDF and NVIDIA Nemotron will extract your experience, "
        "education, skills, and projects into the selected template."
    )
    target_tpl = st.selectbox(
        "Fill into template",
        options=TEMPLATES,
        index=tpl_idx,
        key="pdf_target_template",
    )
    uploaded_pdf = st.file_uploader(
        "Upload resume PDF",
        type=["pdf"],
        key="pdf_autofill_uploader",
    )

    has_configured_key = bool(resume_pdf_parser.resolve_nvidia_api_key())
    custom_key = ""
    save_new_key = False
    if has_configured_key:
        with st.expander("API key (encoded & saved)", icon=":material/key:"):
            custom_key = st.text_input(
                "Override NVIDIA API key (optional)",
                type="password",
                placeholder="Using encoded key from .streamlit/secrets.toml",
                key="pdf_api_key_override",
            )
            save_new_key = st.checkbox(
                "Save override key encoded to .streamlit/secrets.toml",
                value=False,
                key="pdf_save_override_key",
            )
    else:
        custom_key = st.text_input(
            "NVIDIA API key",
            type="password",
            placeholder="nvapi-...",
            key="pdf_api_key_input",
        )
        save_new_key = st.checkbox(
            "Encode & save key locally in .streamlit/secrets.toml",
            value=True,
            key="pdf_save_new_key",
        )

    with st.container(horizontal=True, horizontal_alignment="right"):
        if st.button("Cancel", key="cancel_pdf_autofill"):
            st.rerun()
        if st.button(
            "Auto-fill resume",
            type="primary",
            icon=":material/auto_awesome:",
            disabled=(uploaded_pdf is None),
            key="run_pdf_autofill_btn",
        ):
            assert uploaded_pdf is not None
            try:
                if custom_key.strip() and save_new_key:
                    resume_pdf_parser.save_encoded_nvidia_api_key(custom_key)
                with st.status("Reading PDF and filling template...", expanded=True) as status:
                    st.write("Rendering PDF pages and extracting text...")
                    filled = resume_pdf_parser.parse_resume_pdf_with_nemotron(
                        uploaded_pdf.getvalue(),
                        target_template=target_tpl,
                        base_settings=active_settings,
                        api_key=custom_key,
                    )
                    status.update(label="Resume auto-filled!", state="complete")
                st.session_state.resume = filled
                _sync_cover_letter_name(filled)
                st.session_state.applied_photo_sig = None
                st.session_state.doc_version += 1
                st.toast(f"Auto-filled into {target_tpl} template", icon=":material/check_circle:")
                st.rerun()
            except Exception as exc:
                st.error(f"Could not auto-fill from PDF: {exc}", title="PDF import failed")


@st.dialog("Replace current resume?")
def confirm_load_preset(preset_name: str) -> None:
    st.write(f"Loading the **{preset_name}** sample will replace your current resume edits.")
    with st.container(horizontal=True, horizontal_alignment="right"):
        if st.button("Cancel", key="cancel_preset_load"):
            st.rerun()
        if st.button("Load sample", type="primary", icon=":material/check:", key="confirm_preset_load"):
            st.session_state.resume = clone_resume(get_presets()[preset_name])
            st.session_state.applied_photo_sig = None
            st.session_state.doc_version += 1
            st.toast(f"Loaded {preset_name}", icon=":material/check_circle:")
            st.rerun()


@st.dialog("Edit resume section", width="medium", position="right", on_dismiss="rerun")
def open_section_editor(section_name: str, item_id: str = "", custom_id: str = "") -> None:
    """Contextual right-side drawer for whichever section the user selected on the resume."""
    active_resume: dict[str, Any] = st.session_state.resume
    ver: int = st.session_state.doc_version
    active_basics: dict[str, Any] = active_resume["basics"]
    active_settings: dict[str, Any] = active_resume["settings"]
    hidden_list: list[str] = active_settings.setdefault("hidden_sections", [])

    if section_name != "Basics" and section_name != "Custom" and section_name in hidden_list:
        with st.container(horizontal=True, vertical_alignment="center"):
            st.info(f"**{section_name}** is currently hidden from the resume.", icon=":material/visibility_off:")
            if st.button("Show section", type="primary", key=f"unhide_{section_name}"):
                hidden_list.remove(section_name)
                st.rerun(scope="fragment")

    if section_name == "Basics":
        st.subheader("Header, contacts & photo")
        c1, c2 = st.columns(2)
        with c1:
            active_basics["full_name"] = st.text_input(
                "Full name",
                value=active_basics.get("full_name", ""),
                placeholder="e.g. John Doe",
                key=f"v{ver}_basics_name",
            )
            active_basics["email"] = st.text_input(
                "Email",
                value=active_basics.get("email", ""),
                placeholder="name@example.com",
                key=f"v{ver}_basics_email",
            )
            active_basics["location"] = st.text_input(
                "Location",
                value=active_basics.get("location", ""),
                placeholder="San Francisco, CA",
                key=f"v{ver}_basics_location",
            )
            active_basics["linkedin"] = st.text_input(
                "LinkedIn",
                value=active_basics.get("linkedin", ""),
                placeholder="linkedin.com/in/username",
                key=f"v{ver}_basics_linkedin",
            )
        with c2:
            active_basics["headline"] = st.text_input(
                "Job title / headline",
                value=active_basics.get("headline", ""),
                placeholder="Senior Software Engineer",
                key=f"v{ver}_basics_headline",
            )
            active_basics["phone"] = st.text_input(
                "Phone",
                value=active_basics.get("phone", ""),
                placeholder="+1 (415) 555-0148",
                key=f"v{ver}_basics_phone",
            )
            active_basics["website"] = st.text_input(
                "Website / portfolio",
                value=active_basics.get("website", ""),
                placeholder="yourdomain.dev",
                key=f"v{ver}_basics_website",
            )
            active_basics["github"] = st.text_input(
                "GitHub",
                value=active_basics.get("github", ""),
                placeholder="github.com/username",
                key=f"v{ver}_basics_github",
            )

        _sync_cover_letter_name(active_resume)

        with st.expander("Profile photo (optional)", icon=":material/account_circle:"):
            p1, p2 = st.columns([2, 1], vertical_alignment="center")
            with p1:
                uploaded_photo = st.file_uploader(
                    "Upload headshot (PNG or JPG)",
                    type=["png", "jpg", "jpeg"],
                    key=f"v{ver}_photo_uploader",
                )
                if uploaded_photo is not None:
                    photo_sig = f"{uploaded_photo.name}:{uploaded_photo.size}"
                    if photo_sig != st.session_state.applied_photo_sig:
                        try:
                            active_basics["photo_base64"] = encode_profile_photo(uploaded_photo.getvalue())
                            st.session_state.applied_photo_sig = photo_sig
                            st.toast("Photo updated", icon=":material/check_circle:")
                        except Exception as exc:
                            st.error(f"Could not process image: {exc}", title="Invalid image")
            with p2:
                if active_basics.get("photo_base64"):
                    st.image(active_basics["photo_base64"], width=76, alt="Candidate profile photo")
                    if st.button("Remove", icon=":material/delete:", key=f"v{ver}_remove_photo"):
                        active_basics["photo_base64"] = ""
                        st.rerun(scope="fragment")
                else:
                    st.caption("Initials badge shown when empty.")

    elif section_name == "Summary":
        st.subheader("Professional summary")
        active_basics["summary"] = st.text_area(
            "Summary paragraph",
            value=active_basics.get("summary", ""),
            height=170,
            placeholder="2–3 sentences highlighting your experience, core strengths, and measurable impact.",
            key=f"v{ver}_basics_summary",
        )
        st.caption("Tip: You can also click directly on the Profile text on the resume to edit inline.")

    elif section_name == "Experience":
        exp_list: list[dict[str, Any]] = active_resume["experience"]
        with st.container(horizontal=True, vertical_alignment="center"):
            st.subheader("Work experience")
            st.space("stretch")
            if st.button("Add role", icon=":material/add:", type="primary", key="add_exp_btn"):
                exp_list.insert(0, create_empty_experience())
                st.rerun(scope="fragment")

        if not exp_list:
            st.caption("No roles added yet. Click **Add role** above to get started.")

        for idx, exp in enumerate(exp_list):
            eid = exp["id"]
            role_label = exp.get("role") or exp.get("company") or f"Role #{idx + 1}"
            company_hint = f" · {exp['company']}" if exp.get("role") and exp.get("company") else ""
            is_expanded = (eid == item_id) if item_id else (idx == 0)
            with st.expander(f"{role_label}{company_hint}", expanded=is_expanded):
                with st.container(horizontal=True, vertical_alignment="center"):
                    st.caption("One bullet per line starting with an action verb.")
                    st.space("stretch")
                    if st.button("", icon=":material/arrow_upward:", disabled=idx == 0, key=f"exp_up_{eid}", help="Move role up"):
                        _move_item(exp_list, idx, -1)
                        st.rerun(scope="fragment")
                    if st.button("", icon=":material/arrow_downward:", disabled=idx == len(exp_list) - 1, key=f"exp_down_{eid}", help="Move role down"):
                        _move_item(exp_list, idx, 1)
                        st.rerun(scope="fragment")
                    if st.button("", icon=":material/delete:", key=f"exp_del_{eid}", help="Delete role"):
                        exp_list.pop(idx)
                        st.rerun(scope="fragment")

                r1c1, r1c2 = st.columns(2)
                with r1c1:
                    exp["role"] = st.text_input("Job title", value=exp.get("role", ""), key=f"v{ver}_exp_role_{eid}")
                    exp["start_date"] = st.text_input("Start date (optional)", value=exp.get("start_date", ""), placeholder="03/2023", key=f"v{ver}_exp_start_{eid}")
                with r1c2:
                    exp["company"] = st.text_input("Company", value=exp.get("company", ""), key=f"v{ver}_exp_company_{eid}")
                    exp["location"] = st.text_input("Location (optional)", value=exp.get("location", ""), placeholder="San Francisco, CA", key=f"v{ver}_exp_loc_{eid}")

                r2c1, r2c2 = st.columns([2, 1], vertical_alignment="bottom")
                with r2c1:
                    exp["end_date"] = st.text_input(
                        "End date (optional)",
                        value="Present" if exp.get("current") else exp.get("end_date", ""),
                        disabled=bool(exp.get("current")),
                        placeholder="02/2025",
                        key=f"v{ver}_exp_end_{eid}",
                    )
                with r2c2:
                    exp["current"] = st.checkbox("Current role", value=bool(exp.get("current", False)), key=f"v{ver}_exp_cur_{eid}")

                bullets_text = st.text_area(
                    "Achievements & responsibilities",
                    value="\n".join(exp.get("bullets", [])),
                    height=120,
                    placeholder="Architected ... reducing latency by 40%.",
                    key=f"v{ver}_exp_bullets_{eid}",
                )
                parsed_bullets = [line.strip() for line in bullets_text.splitlines() if line.strip()]
                exp["bullets"] = parsed_bullets or [""]
                if parsed_bullets:
                    verb_hits = sum(1 for b in parsed_bullets if b.split()[0].strip(",.:;!?").lower() in ACTION_VERBS)
                    st.caption(f"{len(parsed_bullets)} bullets · {verb_hits} open with strong action verbs")

    elif section_name == "Education":
        edu_list: list[dict[str, Any]] = active_resume["education"]
        with st.container(horizontal=True, vertical_alignment="center"):
            st.subheader("Education")
            st.space("stretch")
            if st.button("Add degree", icon=":material/add:", type="primary", key="add_edu_btn"):
                edu_list.append(create_empty_education())
                st.rerun(scope="fragment")

        if not edu_list:
            st.caption("No education entries yet. Click **Add degree** above.")
        _section_flow_control(active_settings, "Education", ver)

        for idx, ed in enumerate(edu_list):
            edid = ed["id"]
            ed_label = ed.get("degree") or ed.get("school") or f"Education #{idx + 1}"
            is_expanded = (edid == item_id) if item_id else (idx == 0)
            with st.expander(ed_label, expanded=is_expanded):
                with st.container(horizontal=True, vertical_alignment="center"):
                    st.space("stretch")
                    if st.button("", icon=":material/arrow_upward:", disabled=idx == 0, key=f"edu_up_{edid}", help="Move education up"):
                        _move_item(edu_list, idx, -1)
                        st.rerun(scope="fragment")
                    if st.button("", icon=":material/arrow_downward:", disabled=idx == len(edu_list) - 1, key=f"edu_down_{edid}", help="Move education down"):
                        _move_item(edu_list, idx, 1)
                        st.rerun(scope="fragment")
                    if st.button("", icon=":material/delete:", key=f"edu_del_{edid}", help="Delete degree"):
                        edu_list.pop(idx)
                        st.rerun(scope="fragment")

                e1, e2 = st.columns(2)
                with e1:
                    ed["degree"] = st.text_input("Degree / program", value=ed.get("degree", ""), key=f"v{ver}_edu_deg_{edid}")
                    ed["start_date"] = st.text_input("Start year (optional)", value=ed.get("start_date", ""), key=f"v{ver}_edu_start_{edid}")
                    ed["gpa"] = st.text_input("GPA (optional)", value=ed.get("gpa", ""), key=f"v{ver}_edu_gpa_{edid}")
                with e2:
                    ed["school"] = st.text_input("Institution", value=ed.get("school", ""), key=f"v{ver}_edu_sch_{edid}")
                    ed["end_date"] = st.text_input("Graduation year (optional)", value=ed.get("end_date", ""), key=f"v{ver}_edu_end_{edid}")
                    ed["location"] = st.text_input("Location (optional)", value=ed.get("location", ""), key=f"v{ver}_edu_loc_{edid}")

                ed["highlights"] = st.text_input(
                    "Honors, thesis, or activities",
                    value=ed.get("highlights", ""),
                    key=f"v{ver}_edu_high_{edid}",
                )

    elif section_name == "Skills":
        skill_list: list[dict[str, Any]] = active_resume["skills"]
        with st.container(horizontal=True, vertical_alignment="center"):
            st.subheader("Skills")
            st.space("stretch")
            if st.button("Add group", icon=":material/add:", type="primary", key="add_skill_btn"):
                skill_list.append(create_empty_skill_group())
                st.rerun(scope="fragment")
        _section_flow_control(active_settings, "Skills", ver)

        for idx, sk in enumerate(skill_list):
            sid = sk["id"]
            with st.container(border=True):
                s1, s2, s3 = st.columns([1.15, 2.1, 0.38], vertical_alignment="bottom")
                with s1:
                    sk["category"] = st.text_input("Category", value=sk.get("category", ""), placeholder="Backend", key=f"v{ver}_sk_cat_{sid}")
                with s2:
                    sk["items"] = st.text_input("Skills (comma-separated)", value=sk.get("items", ""), placeholder="Python, Go, SQL", key=f"v{ver}_sk_items_{sid}")
                with s3:
                    if st.button("", icon=":material/delete:", key=f"sk_del_{sid}", help="Delete skill group"):
                        skill_list.pop(idx)
                        st.rerun(scope="fragment")
                sk["level"] = st.slider(
                    "Proficiency level (shown in Bars / Dots style)",
                    min_value=1,
                    max_value=5,
                    value=int(sk.get("level", 4)),
                    key=f"v{ver}_sk_lvl_{sid}",
                )

    elif section_name == "Languages":
        lang_list: list[dict[str, Any]] = active_resume.setdefault("languages", [])
        with st.container(horizontal=True, vertical_alignment="center"):
            st.subheader("Languages")
            st.space("stretch")
            if st.button("Add language", icon=":material/add:", type="primary", key="add_lang_btn"):
                lang_list.append(create_empty_language())
                st.rerun(scope="fragment")
        _section_flow_control(active_settings, "Languages", ver)

        level_options = list(LANGUAGE_LEVELS.keys())
        for idx, lang in enumerate(lang_list):
            lid = lang["id"]
            l1, l2, l3 = st.columns([1.2, 1.8, 0.4], vertical_alignment="bottom")
            with l1:
                lang["language"] = st.text_input("Language", value=lang.get("language", ""), placeholder="English", key=f"v{ver}_lang_n_{lid}")
            with l2:
                cur_lvl = lang.get("level", "Professional Working")
                lvl_idx = level_options.index(cur_lvl) if cur_lvl in level_options else 2
                lang["level"] = st.selectbox("Proficiency", options=level_options, index=lvl_idx, key=f"v{ver}_lang_l_{lid}")
            with l3:
                if st.button("", icon=":material/delete:", key=f"lang_del_{lid}", help="Delete language"):
                    lang_list.pop(idx)
                    st.rerun(scope="fragment")

    elif section_name == "Projects":
        proj_list: list[dict[str, Any]] = active_resume["projects"]
        with st.container(horizontal=True, vertical_alignment="center"):
            st.subheader("Personal projects")
            st.space("stretch")
            if st.button("Add project", icon=":material/add:", type="primary", key="add_proj_btn"):
                proj_list.append(create_empty_project())
                st.rerun(scope="fragment")
        _section_flow_control(active_settings, "Projects", ver)

        for idx, proj in enumerate(proj_list):
            pid = proj["id"]
            is_expanded = (pid == item_id) if item_id else (idx == 0)
            with st.expander(proj.get("name") or f"Project #{idx + 1}", expanded=is_expanded):
                with st.container(horizontal=True, vertical_alignment="center"):
                    st.space("stretch")
                    if st.button("", icon=":material/delete:", key=f"proj_del_{pid}", help="Delete project"):
                        proj_list.pop(idx)
                        st.rerun(scope="fragment")
                p1, p2 = st.columns(2)
                with p1:
                    proj["name"] = st.text_input("Project name", value=proj.get("name", ""), key=f"v{ver}_proj_name_{pid}")
                    proj["link"] = st.text_input("Link", value=proj.get("link", ""), key=f"v{ver}_proj_link_{pid}")
                with p2:
                    proj["stack"] = st.text_input("Stack", value=proj.get("stack", ""), key=f"v{ver}_proj_stack_{pid}")
                    proj["date"] = st.text_input("Year (optional)", value=proj.get("date", ""), key=f"v{ver}_proj_date_{pid}")
                pb_txt = st.text_area("Highlights (one per line)", value="\n".join(proj.get("bullets", [])), height=90, key=f"v{ver}_proj_bullets_{pid}")
                proj["bullets"] = [line.strip() for line in pb_txt.splitlines() if line.strip()] or [""]

    elif section_name == "Certifications":
        cert_list: list[dict[str, Any]] = active_resume["certifications"]
        with st.container(horizontal=True, vertical_alignment="center"):
            st.subheader("Certificates")
            st.space("stretch")
            if st.button("Add certificate", icon=":material/add:", type="primary", key="add_cert_btn"):
                cert_list.append(create_empty_certification())
                st.rerun(scope="fragment")
        _section_flow_control(active_settings, "Certifications", ver)

        for idx, cert in enumerate(cert_list):
            cid = cert["id"]
            c1, c2, c3, c4 = st.columns([1.8, 1.3, 0.8, 0.4], vertical_alignment="bottom")
            with c1:
                cert["name"] = st.text_input("Certificate", value=cert.get("name", ""), key=f"v{ver}_cert_name_{cid}")
            with c2:
                cert["issuer"] = st.text_input("Issuer", value=cert.get("issuer", ""), key=f"v{ver}_cert_issuer_{cid}")
            with c3:
                cert["date"] = st.text_input("Year (optional)", value=cert.get("date", ""), key=f"v{ver}_cert_date_{cid}")
            with c4:
                if st.button("", icon=":material/delete:", key=f"cert_del_{cid}", help="Delete certificate"):
                    cert_list.pop(idx)
                    st.rerun(scope="fragment")

    elif section_name == "Achievements":
        ach_list: list[dict[str, Any]] = active_resume.setdefault("achievements", [])
        with st.container(horizontal=True, vertical_alignment="center"):
            st.subheader("Achievements")
            st.space("stretch")
            if st.button("Add achievement", icon=":material/add:", type="primary", key="add_ach_btn"):
                ach_list.append(create_empty_achievement())
                st.rerun(scope="fragment")
        _section_flow_control(active_settings, "Achievements", ver)

        for idx, ach in enumerate(ach_list):
            aid = ach["id"]
            a1, a2, a3 = st.columns([1.3, 2.0, 0.4], vertical_alignment="bottom")
            with a1:
                ach["title"] = st.text_input("Headline", value=ach.get("title", ""), key=f"v{ver}_ach_t_{aid}")
            with a2:
                ach["detail"] = st.text_input("Detail", value=ach.get("detail", ""), key=f"v{ver}_ach_d_{aid}")
            with a3:
                if st.button("", icon=":material/delete:", key=f"ach_del_{aid}", help="Delete achievement"):
                    ach_list.pop(idx)
                    st.rerun(scope="fragment")

    elif section_name == "Volunteering":
        vol_list: list[dict[str, Any]] = active_resume.setdefault("volunteering", [])
        with st.container(horizontal=True, vertical_alignment="center"):
            st.subheader("Volunteering")
            st.space("stretch")
            if st.button("Add volunteering", icon=":material/add:", type="primary", key="add_vol_btn"):
                vol_list.append(create_empty_volunteering())
                st.rerun(scope="fragment")
        _section_flow_control(active_settings, "Volunteering", ver)

        for idx, vol in enumerate(vol_list):
            vid = vol["id"]
            with st.container(border=True):
                with st.container(horizontal=True, vertical_alignment="center"):
                    st.markdown(f"**{vol.get('role') or vol.get('organization') or f'Entry #{idx + 1}'}**")
                    st.space("stretch")
                    if st.button("", icon=":material/delete:", key=f"vol_del_{vid}", help="Delete volunteering"):
                        vol_list.pop(idx)
                        st.rerun(scope="fragment")
                vc1, vc2, vc3, vc4 = st.columns([1.4, 1.4, 0.7, 0.7])
                with vc1:
                    vol["role"] = st.text_input("Role", value=vol.get("role", ""), key=f"v{ver}_vol_role_{vid}")
                with vc2:
                    vol["organization"] = st.text_input("Organization", value=vol.get("organization", ""), key=f"v{ver}_vol_org_{vid}")
                with vc3:
                    vol["start_date"] = st.text_input("Start (optional)", value=vol.get("start_date", ""), key=f"v{ver}_vol_start_{vid}")
                with vc4:
                    vol["end_date"] = st.text_input("End (optional)", value=vol.get("end_date", ""), key=f"v{ver}_vol_end_{vid}")
                vol["description"] = st.text_input("Summary", value=vol.get("description", ""), key=f"v{ver}_vol_desc_{vid}")

    elif section_name == "Publications":
        pub_list: list[dict[str, Any]] = active_resume.setdefault("publications", [])
        with st.container(horizontal=True, vertical_alignment="center"):
            st.subheader("Publications")
            st.space("stretch")
            if st.button("Add publication", icon=":material/add:", type="primary", key="add_pub_btn"):
                pub_list.append(create_empty_publication())
                st.rerun(scope="fragment")
        _section_flow_control(active_settings, "Publications", ver)

        for idx, pub in enumerate(pub_list):
            pbid = pub["id"]
            with st.container(border=True):
                pb1, pb2, pb3, pb4, pb5 = st.columns([1.7, 1.2, 0.7, 1.1, 0.4], vertical_alignment="bottom")
                with pb1:
                    pub["title"] = st.text_input("Title", value=pub.get("title", ""), key=f"v{ver}_pub_t_{pbid}")
                with pb2:
                    pub["venue"] = st.text_input("Venue", value=pub.get("venue", ""), key=f"v{ver}_pub_v_{pbid}")
                with pb3:
                    pub["date"] = st.text_input("Year (optional)", value=pub.get("date", ""), key=f"v{ver}_pub_d_{pbid}")
                with pb4:
                    pub["link"] = st.text_input("Link", value=pub.get("link", ""), key=f"v{ver}_pub_l_{pbid}")
                with pb5:
                    if st.button("", icon=":material/delete:", key=f"pub_del_{pbid}", help="Delete publication"):
                        pub_list.pop(idx)
                        st.rerun(scope="fragment")

    elif section_name == "Interests":
        st.subheader("Interests")
        active_resume["interests"] = st.text_input(
            "Interests (comma-separated)",
            value=active_resume.get("interests", ""),
            placeholder="Open-source telemetry, Trail running, Photography",
            key=f"v{ver}_interests",
        )

    elif section_name == "Custom":
        custom_list: list[dict[str, Any]] = active_resume.setdefault("custom_sections", [])
        with st.container(horizontal=True, vertical_alignment="center"):
            st.subheader("Custom sections")
            st.space("stretch")
            if st.button("Add section", icon=":material/add:", type="primary", key="drawer_add_custom_sec_btn"):
                custom_list.append(create_empty_custom_section(f"Custom section {len(custom_list) + 1}"))
                st.rerun(scope="fragment")

        target_list = [
            (s_idx, sec)
            for s_idx, sec in enumerate(custom_list)
            if not custom_id or sec.get("id") == custom_id
        ]
        if not target_list:
            st.caption("No custom sections yet. Click **Add section** above.")

        for s_idx, sec in target_list:
            csid = sec["id"]
            with st.container(border=True):
                cs_top1, cs_top3 = st.columns([2.4, 0.4], vertical_alignment="bottom")
                with cs_top1:
                    sec["title"] = st.text_input("Section title", value=sec.get("title", ""), key=f"v{ver}_cs_title_{csid}")
                with cs_top3:
                    if st.button("", icon=":material/delete:", key=f"cs_del_{csid}", help="Delete custom section"):
                        custom_list.pop(s_idx)
                        st.rerun(scope="fragment")
                cs_opt1, cs_opt2 = st.columns(2)
                with cs_opt1:
                    cur_place = sec.get("placement", "Main")
                    sec["placement"] = (
                        st.segmented_control(
                            "Column",
                            options=["Main", "Side"],
                            default=cur_place if cur_place in ("Main", "Side") else "Main",
                            selection_mode="single",
                            key=f"v{ver}_cs_place_{csid}",
                        )
                        or cur_place
                    )
                with cs_opt2:
                    cur_cs_layout = sec.get("layout", "Vertical")
                    if cur_cs_layout not in FLOW_ORIENTATIONS:
                        cur_cs_layout = "Vertical"
                    sec["layout"] = (
                        st.segmented_control(
                            "Items layout",
                            options=FLOW_ORIENTATIONS,
                            default=cur_cs_layout,
                            selection_mode="single",
                            key=f"v{ver}_cs_layout_{csid}",
                        )
                        or cur_cs_layout
                    )

                items: list[dict[str, Any]] = sec.setdefault("items", [])
                for i_idx, item in enumerate(items):
                    iid = item["id"]
                    ic1, ic2, ic3, ic4 = st.columns([1.5, 1.2, 0.8, 0.4], vertical_alignment="bottom")
                    with ic1:
                        item["heading"] = st.text_input("Heading", value=item.get("heading", ""), key=f"v{ver}_csi_h_{iid}")
                    with ic2:
                        item["subheading"] = st.text_input("Subheading", value=item.get("subheading", ""), key=f"v{ver}_csi_s_{iid}")
                    with ic3:
                        item["date"] = st.text_input("Date (optional)", value=item.get("date", ""), key=f"v{ver}_csi_d_{iid}")
                    with ic4:
                        if st.button("", icon=":material/delete:", key=f"csi_del_{iid}", help="Delete item"):
                            items.pop(i_idx)
                            st.rerun(scope="fragment")
                    item["description"] = st.text_input("Description", value=item.get("description", ""), key=f"v{ver}_csi_desc_{iid}")
                if st.button("Add entry", icon=":material/add:", key=f"csi_add_{csid}"):
                    items.append(create_empty_custom_item())
                    st.rerun(scope="fragment")

    st.space("small")
    with st.container(horizontal=True, horizontal_alignment="right"):
        if st.button("Done", type="primary", icon=":material/check:", key="drawer_save_close"):
            st.rerun()


resume: dict[str, Any] = st.session_state.resume
v: int = st.session_state.doc_version
basics: dict[str, Any] = resume["basics"]
settings: dict[str, Any] = resume["settings"]
hidden_sections: list[str] = settings.setdefault("hidden_sections", [])
section_order: list[str] = settings.setdefault("section_order", list(DEFAULT_SECTION_ORDER))
for default_sec in DEFAULT_SECTION_ORDER:
    if default_sec not in section_order:
        section_order.append(default_sec)
st.session_state.setdefault("last_canvas_nonce", None)

# Reserve top toolbar slot so its download buttons reflect latest inline/drawer edits on the same rerun
toolbar_slot = st.container()

# ---------------------------------------------------------------------------
# Centered Direct-Editable Novoresume Canvas (No Permanent Side Editor)
# ---------------------------------------------------------------------------
_, center_col, _ = st.columns([0.07, 0.86, 0.07])

with center_col:
    meta_slot = st.container()
    canvas_res = resume_canvas(resume, key="resume_canvas")

    inline_payload = getattr(canvas_res, "inline_edit", None)
    if isinstance(inline_payload, dict) and inline_payload.get("nonce") != st.session_state.last_canvas_nonce:
        st.session_state.last_canvas_nonce = inline_payload.get("nonce")
        if apply_inline_edit(resume, inline_payload):
            if inline_payload.get("kind") == "basics" and inline_payload.get("field") == "full_name":
                _sync_cover_letter_name(resume)
            st.rerun()

    selected_payload = getattr(canvas_res, "selected_section", None)
    if isinstance(selected_payload, dict) and selected_payload.get("nonce") != st.session_state.last_canvas_nonce:
        st.session_state.last_canvas_nonce = selected_payload.get("nonce")
        pending_edit = selected_payload.get("pending_edit")
        if isinstance(pending_edit, dict) and apply_inline_edit(resume, pending_edit):
            if pending_edit.get("kind") == "basics" and pending_edit.get("field") == "full_name":
                _sync_cover_letter_name(resume)
        sec_target = str(selected_payload.get("section", "")).strip()
        if sec_target:
            open_section_editor(
                sec_target,
                item_id=str(selected_payload.get("item_id", "")),
                custom_id=str(selected_payload.get("custom_id", "")),
            )

    analysis = analyze_resume(resume, st.session_state.job_description)
    with meta_slot:
        with st.container(horizontal=True, vertical_alignment="center"):
            st.caption("Click any text on the resume to edit inline, or click any section to open its editor.")
            st.space("stretch")
            st.caption(
                f"{settings.get('template', 'Modern')} · "
                f"{settings.get('page_size', 'A4')} · "
                f"~{analysis['estimated_pages']} page fit ({analysis['word_count']} words) · "
                f"ATS {analysis['score']}/100"
            )

    with st.container(border=True):
        with st.container(horizontal=True, vertical_alignment="center"):
            st.caption("Edit or add a section")
            st.space("stretch")
            if st.button("Custom section", icon=":material/add:", key="add_custom_sec_btn"):
                custom_sections = resume.setdefault("custom_sections", [])
                new_sec = create_empty_custom_section(f"Custom section {len(custom_sections) + 1}")
                custom_sections.append(new_sec)
                open_section_editor("Custom", custom_id=new_sec["id"])
        with st.container(horizontal=True):
            for sec_key, sec_label, sec_icon in QUICK_SECTIONS:
                if st.button(sec_label, icon=sec_icon, key=f"quick_sec_{sec_key}"):
                    open_section_editor(sec_key)


# ---------------------------------------------------------------------------
# Top Studio Bar (Populated after canvas edits so exports are always fresh)
# ---------------------------------------------------------------------------
html_export = render_resume_html(resume, standalone=True)
md_export = render_resume_markdown(resume)
json_export = export_resume_json(resume)
pdf_bytes = render_resume_pdf(resume)
docx_bytes = render_resume_docx(resume)
file_stem = safe_filename_stem(basics.get("full_name", ""))

with toolbar_slot:
    with st.container(border=True):
        with st.container(horizontal=True, vertical_alignment="center"):
            if st.button("Templates", icon=":material/dashboard:", key="open_templates_btn"):
                open_templates_drawer()

            if st.button("Import PDF", icon=":material/upload_file:", key="open_pdf_import_btn"):
                open_pdf_autofill_dialog()

            with st.popover("Theme & font", icon=":material/palette:"):
                current_hex = settings.get("accent_color", "#EAB308").upper()
                matched_swatch = next(
                    (name for name, (pri, _) in ACCENT_PRESETS.items() if pri.upper() == current_hex),
                    None,
                )
                st.pills(
                    "Color palette",
                    options=list(ACCENT_PRESETS.keys()),
                    default=matched_swatch,
                    selection_mode="single",
                    key=f"v{v}_accent_swatch",
                    on_change=_apply_accent_preset,
                    args=(v,),
                )
                c_pri, c_sec = st.columns(2)
                with c_pri:
                    settings["accent_color"] = st.color_picker(
                        "Accent",
                        value=settings.get("accent_color", "#EAB308"),
                        key=f"v{v}_setting_accent",
                    )
                with c_sec:
                    settings["secondary_color"] = st.color_picker(
                        "Header / rail",
                        value=settings.get("secondary_color", "#09090B"),
                        key=f"v{v}_setting_secondary",
                    )
                f1, f2 = st.columns(2)
                with f1:
                    cur_font = settings.get("font_family", "Ubuntu")
                    font_idx = FONT_FAMILIES.index(cur_font) if cur_font in FONT_FAMILIES else 0
                    settings["font_family"] = st.selectbox(
                        "Font",
                        options=FONT_FAMILIES,
                        index=font_idx,
                        key=f"v{v}_setting_font",
                    )
                with f2:
                    cur_scale = settings.get("font_scale", "Standard")
                    scale_idx = FONT_SCALES.index(cur_scale) if cur_scale in FONT_SCALES else 1
                    settings["font_scale"] = st.selectbox(
                        "Size",
                        options=FONT_SCALES,
                        index=scale_idx,
                        key=f"v{v}_setting_scale",
                    )

            with st.popover("Layout", icon=":material/tune:"):
                l1, l2 = st.columns(2)
                with l1:
                    cur_layout = settings.get("layout_mode", "Two-column")
                    settings["layout_mode"] = (
                        st.segmented_control(
                            "Columns",
                            options=LAYOUT_MODES,
                            default=cur_layout if cur_layout in LAYOUT_MODES else "Two-column",
                            selection_mode="single",
                            key=f"v{v}_setting_layout_mode",
                        )
                        or cur_layout
                    )
                with l2:
                    cur_page_sz = settings.get("page_size", "A4")
                    settings["page_size"] = (
                        st.segmented_control(
                            "Paper",
                            options=PAGE_SIZES,
                            default=cur_page_sz if cur_page_sz in PAGE_SIZES else "A4",
                            selection_mode="single",
                            key=f"v{v}_setting_page_size",
                        )
                        or cur_page_sz
                    )

                cur_page_view = settings.get("page_view", "Stacked")
                settings["page_view"] = (
                    st.segmented_control(
                        "Page view",
                        options=PAGE_VIEW_MODES,
                        default=cur_page_view if cur_page_view in PAGE_VIEW_MODES else "Stacked",
                        selection_mode="single",
                        help="View multi-page resumes stacked vertically or side by side",
                        key=f"v{v}_setting_page_view",
                    )
                    or cur_page_view
                )

                cur_skill_style = settings.get("skill_style", "Pills")
                settings["skill_style"] = (
                    st.segmented_control(
                        "Skill style",
                        options=SKILL_STYLES,
                        default=cur_skill_style if cur_skill_style in SKILL_STYLES else "Pills",
                        selection_mode="single",
                        key=f"v{v}_setting_skill_style",
                    )
                    or cur_skill_style
                )

                st.caption("Section items (Vertical vs Horizontal grid)")
                with st.container(horizontal=True):
                    st.button(
                        "Compact grid",
                        icon=":material/grid_view:",
                        key=f"v{v}_bulk_compact_horiz",
                        help="Arrange Skills, Achievements, Languages, Certificates, and Custom sections in a horizontal grid",
                        on_click=_set_bulk_section_flow,
                        args=(resume, COMPACT_GRID_SECTIONS, "Horizontal"),
                        kwargs={"include_custom": True},
                    )
                    st.button(
                        "All grid",
                        icon=":material/view_comfy_alt:",
                        key=f"v{v}_bulk_all_horiz",
                        help="Arrange all grid-capable sections horizontally",
                        on_click=_set_bulk_section_flow,
                        args=(resume, GRID_CAPABLE_SECTIONS, "Horizontal"),
                        kwargs={"include_custom": True},
                    )
                    st.button(
                        "All vertical",
                        icon=":material/view_agenda:",
                        key=f"v{v}_bulk_all_vert",
                        help="Stack all section items vertically",
                        on_click=_set_bulk_section_flow,
                        args=(resume, GRID_CAPABLE_SECTIONS, "Vertical"),
                        kwargs={"include_custom": True},
                    )

                m1, m2 = st.columns(2)
                with m1:
                    cur_margin = settings.get("page_margins", "Normal")
                    margin_idx = PAGE_MARGINS.index(cur_margin) if cur_margin in PAGE_MARGINS else 1
                    settings["page_margins"] = st.selectbox(
                        "Margins",
                        options=PAGE_MARGINS,
                        index=margin_idx,
                        key=f"v{v}_setting_margins",
                    )
                with m2:
                    cur_space = settings.get("line_spacing", "Normal")
                    space_idx = LINE_SPACINGS.index(cur_space) if cur_space in LINE_SPACINGS else 1
                    settings["line_spacing"] = st.selectbox(
                        "Line spacing",
                        options=LINE_SPACINGS,
                        index=space_idx,
                        key=f"v{v}_setting_line_spacing",
                    )

                cur_ratio = settings.get("sidebar_ratio", "Balanced (38%)")
                ratio_idx = SIDEBAR_RATIOS.index(cur_ratio) if cur_ratio in SIDEBAR_RATIOS else 1
                settings["sidebar_ratio"] = st.selectbox(
                    "Sidebar width",
                    options=SIDEBAR_RATIOS,
                    index=ratio_idx,
                    disabled=(settings.get("layout_mode") == "Single-column" or settings.get("template") == "Simple ATS"),
                    key=f"v{v}_setting_sidebar_ratio",
                )

                tg1, tg2 = st.columns(2)
                with tg1:
                    settings["show_photo"] = st.toggle(
                        "Show photo",
                        value=bool(settings.get("show_photo", True)),
                        key=f"v{v}_setting_show_photo",
                    )
                    settings["show_dates"] = st.toggle(
                        "Show dates",
                        value=bool(settings.get("show_dates", True)),
                        help="Turn off to hide entry dates across the canvas and all exports",
                        key=f"v{v}_setting_show_dates",
                    )
                with tg2:
                    settings["show_page_numbers"] = st.toggle(
                        "Page numbers",
                        value=bool(settings.get("show_page_numbers", False)),
                        key=f"v{v}_setting_page_numbers",
                    )

                section_layouts = settings.setdefault("section_layouts", {})
                with st.expander("Show, reorder & orientation"):
                    for idx, sec_name in enumerate(section_order):
                        with st.container(horizontal=True, vertical_alignment="center"):
                            visible = st.checkbox(
                                sec_name,
                                value=sec_name not in hidden_sections,
                                key=f"v{v}_vis_{sec_name}",
                            )
                            if visible and sec_name in hidden_sections:
                                hidden_sections.remove(sec_name)
                            elif not visible and sec_name not in hidden_sections:
                                hidden_sections.append(sec_name)
                            st.space("stretch")
                            if sec_name in GRID_CAPABLE_SECTIONS:
                                is_horiz = section_layouts.get(sec_name) == "Horizontal"
                                st.button(
                                    "",
                                    icon=":material/grid_view:" if is_horiz else ":material/view_agenda:",
                                    key=f"v{v}_flow_{sec_name}",
                                    help=f"{sec_name}: {'Horizontal grid' if is_horiz else 'Vertical stack'} (click to switch)",
                                    on_click=_toggle_section_flow,
                                    args=(settings, sec_name),
                                )
                            st.button(
                                "",
                                icon=":material/arrow_upward:",
                                disabled=idx == 0,
                                key=f"sec_up_{sec_name}",
                                help=f"Move {sec_name} up",
                                on_click=_move_section,
                                args=(section_order, idx, -1),
                            )
                            st.button(
                                "",
                                icon=":material/arrow_downward:",
                                disabled=idx == len(section_order) - 1,
                                key=f"sec_down_{sec_name}",
                                help=f"Move {sec_name} down",
                                on_click=_move_section,
                                args=(section_order, idx, 1),
                            )
                    for cs in resume.get("custom_sections", []):
                        cs_id = str(cs.get("id", ""))
                        cs_title = str(cs.get("title") or "Custom section")
                        is_cs_horiz = cs.get("layout") == "Horizontal"
                        with st.container(horizontal=True, vertical_alignment="center"):
                            st.caption(cs_title)
                            st.space("stretch")
                            st.button(
                                "Horizontal" if is_cs_horiz else "Vertical",
                                icon=":material/grid_view:" if is_cs_horiz else ":material/view_agenda:",
                                key=f"v{v}_cs_flow_btn_{cs_id}",
                                help=f"Switch {cs_title} between Vertical and Horizontal",
                                on_click=_toggle_custom_flow,
                                args=(cs,),
                            )

            if st.button(f"ATS check ({analysis['score']})", icon=":material/verified:", key="open_ats_btn"):
                open_ats_drawer()

            with st.popover("Samples", icon=":material/folder_open:"):
                presets = get_presets()
                preset_choice = st.selectbox(
                    "Starter sample",
                    options=list(presets.keys()),
                    key="preset_selector",
                )
                if st.button("Load sample", icon=":material/restart_alt:", width="stretch", key="load_preset_btn"):
                    confirm_load_preset(preset_choice)

                uploaded_json = st.file_uploader(
                    "Import saved JSON",
                    type=["json"],
                    key="import_json_uploader",
                )
                if uploaded_json is not None:
                    upload_sig = f"{uploaded_json.name}:{uploaded_json.size}"
                    if upload_sig != st.session_state.applied_upload_sig:
                        if st.button("Apply imported JSON", type="primary", width="stretch", key="apply_import_btn"):
                            try:
                                parsed = json.loads(uploaded_json.getvalue().decode("utf-8"))
                                st.session_state.resume = normalize_resume(parsed)
                                st.session_state.applied_upload_sig = upload_sig
                                st.session_state.applied_photo_sig = None
                                st.session_state.doc_version += 1
                                st.toast("Imported resume JSON", icon=":material/check_circle:")
                                st.rerun()
                            except Exception as exc:
                                st.error(f"Could not import JSON: {exc}", title="Invalid file")

            st.space("stretch")

            with st.popover("More formats", icon=":material/ios_share:"):
                st.download_button(
                    "Word (.docx)",
                    data=docx_bytes,
                    file_name=f"{file_stem}_resume.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    icon=":material/article:",
                    width="stretch",
                    key="dl_docx",
                )
                st.download_button(
                    "HTML",
                    data=html_export,
                    file_name=f"{file_stem}_resume.html",
                    mime="text/html",
                    icon=":material/code:",
                    width="stretch",
                    key="dl_html",
                )
                st.download_button(
                    "Markdown",
                    data=md_export,
                    file_name=f"{file_stem}_resume.md",
                    mime="text/markdown",
                    icon=":material/markdown:",
                    width="stretch",
                    key="dl_md",
                )
                st.download_button(
                    "JSON backup",
                    data=json_export,
                    file_name=f"{file_stem}_resume.json",
                    mime="application/json",
                    icon=":material/data_object:",
                    width="stretch",
                    key="dl_json",
                )

            st.download_button(
                "Download PDF",
                data=pdf_bytes,
                file_name=f"{file_stem}_resume.pdf",
                mime="application/pdf",
                type="primary",
                icon=":material/download:",
                key="dl_pdf",
            )
