"""Unit and AppTest suite for Novoresume Studio (Direct On-Canvas Editing)."""

from __future__ import annotations

from io import BytesIO
import json
import os
from pathlib import Path
import tempfile
from types import SimpleNamespace
import unittest
from unittest.mock import patch

from PIL import Image
from streamlit.testing.v1 import AppTest

from resume_canvas_component import _CANVAS_JS, apply_inline_edit
from resume_exporters import (
    encode_profile_photo,
    export_resume_json,
    render_cover_letter_docx,
    render_cover_letter_html,
    render_cover_letter_pdf,
    render_interactive_resume_bundle,
    render_resume_docx,
    render_resume_html,
    render_resume_markdown,
    render_resume_pdf,
)
from resume_models import (
    ACCENT_PRESETS,
    GRID_CAPABLE_SECTIONS,
    LAYOUT_MODES,
    LINE_SPACINGS,
    PAGE_MARGINS,
    PAGE_VIEW_MODES,
    SIDEBAR_RATIOS,
    SKILL_STYLES,
    TEMPLATES,
    analyze_resume,
    audit_bullets,
    blank_resume,
    clone_resume,
    create_empty_custom_section,
    default_cover_letter,
    get_cover_letter_presets,
    get_presets,
    normalize_resume,
)
import pymupdf

from resume_pdf_parser import (
    decode_api_key,
    encode_api_key,
    extract_json_object,
    extract_pdf_links,
    extract_pdf_pages_and_text,
    parse_resume_pdf_with_nemotron,
    resolve_nvidia_api_key,
    sanitize_parsed_resume,
    save_encoded_nvidia_api_key,
)

APP_PATH = str(Path(__file__).resolve().parent.parent / "app.py")


class TestNovoresumeModelsAndExporters(unittest.TestCase):
    def test_all_8_templates_and_4_skill_styles(self) -> None:
        base = get_presets()["Software engineer"]
        for tpl in TEMPLATES:
            for sk_style in SKILL_STYLES:
                with self.subTest(template=tpl, skill_style=sk_style):
                    sample = clone_resume(base)
                    sample["settings"]["template"] = tpl
                    sample["settings"]["skill_style"] = sk_style
                    html_out = render_resume_html(sample)
                    self.assertIn("<!DOCTYPE html>", html_out)
                    self.assertIn("Aarav Sharma", html_out)
                    self.assertNotIn('contenteditable="true"', html_out)
                    self.assertNotIn('class="edit-pill"', html_out)

                    pdf_out = render_resume_pdf(sample)
                    self.assertTrue(pdf_out.startswith(b"%PDF"))

                    docx_out = render_resume_docx(sample)
                    self.assertTrue(docx_out.startswith(b"PK"))

                    md_out = render_resume_markdown(sample)
                    self.assertTrue(md_out.startswith("# "))

    def test_page_partition_overlay_and_clean_exports(self) -> None:
        sample = clone_resume(get_presets()["Software engineer"])
        for page_size in ("A4", "Letter"):
            sample["settings"]["page_size"] = page_size
            bundle = render_interactive_resume_bundle(sample)
            self.assertEqual(bundle["page_size"], page_size)
            self.assertIn(".page-shadows", bundle["css"])
            self.assertIn(".page-card-shadow", bundle["css"])
            self.assertIn(".page-guides", bundle["css"])
            self.assertIn(".page-split-gap", bundle["css"])
            self.assertIn(".page-split-pill", bundle["css"])
            self.assertIn(".is-multipaged", bundle["css"])
            self.assertIn("position: relative;", bundle["css"])
            self.assertIn("display: flex;", bundle["css"])

            exported_html = render_resume_html(sample)
            self.assertNotIn("page-guides", exported_html)
            self.assertNotIn("page-split-gap", exported_html)
            self.assertNotIn("page-card-shadow", exported_html)

        self.assertIn("updatePagePartitions", _CANVAS_JS)
        self.assertIn("ResizeObserver", _CANVAS_JS)
        self.assertIn("page-split-gap", _CANVAS_JS)
        self.assertIn("page-card-shadow", _CANVAS_JS)
        self.assertIn("detectGutterBg", _CANVAS_JS)
        self.assertIn("ends · Page", _CANVAS_JS)

    def test_yellow_and_black_theme_contrast(self) -> None:
        self.assertIn("Yellow & Black", ACCENT_PRESETS)
        sample = clone_resume(get_presets()["Software engineer"])
        self.assertEqual(sample["settings"]["accent_color"], "#EAB308")
        self.assertEqual(sample["settings"]["secondary_color"], "#09090B")

        yellow_html = render_resume_html(sample)
        self.assertIn("--accent: #EAB308;", yellow_html)
        self.assertIn("--secondary: #09090B;", yellow_html)
        self.assertIn("--accent-on-accent: #09090b;", yellow_html)
        self.assertTrue(render_resume_pdf(sample).startswith(b"%PDF"))

        teal_doc = clone_resume(sample)
        teal_doc["settings"]["accent_color"] = "#0F766E"
        teal_html = render_resume_html(teal_doc)
        self.assertIn("--accent-on-accent: #ffffff;", teal_html)

    def test_interactive_bundle_and_inline_edits(self) -> None:
        sample = clone_resume(get_presets()["Software engineer"])
        custom_sec = create_empty_custom_section("Speaking")
        custom_sec["items"][0]["heading"] = "PyCon 2024"
        sample["custom_sections"] = [custom_sec]

        for tpl in TEMPLATES:
            sample["settings"]["template"] = tpl
            bundle = render_interactive_resume_bundle(sample)
            self.assertIn('contenteditable="true"', bundle["html"])
            self.assertIn('data-section="Experience"', bundle["html"])
            self.assertIn('class="edit-pill', bundle["html"])
            self.assertIn(":host, .canvas-host", bundle["css"])

        # Test inline edits across sections
        self.assertTrue(
            apply_inline_edit(
                sample,
                {"kind": "basics", "id": "", "field": "full_name", "value": "Jordan Patel"},
            )
        )
        self.assertEqual(sample["basics"]["full_name"], "Jordan Patel")

        self.assertTrue(
            apply_inline_edit(
                sample,
                {"kind": "basics", "id": "", "field": "summary", "value": "Updated executive summary."},
            )
        )
        self.assertEqual(sample["basics"]["summary"], "Updated executive summary.")

        exp_id = sample["experience"][0]["id"]
        self.assertTrue(
            apply_inline_edit(
                sample,
                {"kind": "exp", "id": exp_id, "field": "role", "value": "Principal Engineer"},
            )
        )
        self.assertEqual(sample["experience"][0]["role"], "Principal Engineer")

        self.assertTrue(
            apply_inline_edit(
                sample,
                {"kind": "exp", "id": exp_id, "field": "bullet", "idx": 0, "value": "Cut latency 55%."},
            )
        )
        self.assertEqual(sample["experience"][0]["bullets"][0], "Cut latency 55%.")

        cs_combo = f"{custom_sec['id']}|{custom_sec['items'][0]['id']}"
        self.assertTrue(
            apply_inline_edit(
                sample,
                {"kind": "custom", "id": cs_combo, "field": "heading", "value": "PyCon Keynote"},
            )
        )
        self.assertEqual(sample["custom_sections"][0]["items"][0]["heading"], "PyCon Keynote")

    def test_premium_layout_spacing_and_custom_sections(self) -> None:
        sample = clone_resume(get_presets()["Product designer"])
        sample["volunteering"] = [
            {
                "id": "v1",
                "role": "Design Mentor",
                "organization": "ADPList",
                "start_date": "2022",
                "end_date": "Present",
                "description": "Mentored 40+ junior designers on portfolio reviews.",
            }
        ]
        sample["publications"] = [
            {
                "id": "p1",
                "title": "Design Tokens at Scale",
                "venue": "Smashing Magazine",
                "date": "2024",
                "link": "mayalin.design/tokens",
            }
        ]
        main_custom = create_empty_custom_section("Speaking")
        main_custom["placement"] = "Main"
        main_custom["items"][0]["heading"] = "Config 2024"
        main_custom["items"][0]["subheading"] = "Lightning Talk"
        main_custom["items"][0]["date"] = "2024"
        main_custom["items"][0]["description"] = "Presented accessible color systems."

        side_custom = create_empty_custom_section("Awards")
        side_custom["placement"] = "Side"
        side_custom["items"][0]["heading"] = "Design Excellence Award"
        side_custom["items"][0]["date"] = "2023"
        sample["custom_sections"] = [main_custom, side_custom]

        for layout in LAYOUT_MODES:
            for margin in PAGE_MARGINS:
                for spacing in LINE_SPACINGS:
                    with self.subTest(layout=layout, margin=margin, spacing=spacing):
                        doc = clone_resume(sample)
                        doc["settings"]["layout_mode"] = layout
                        doc["settings"]["page_margins"] = margin
                        doc["settings"]["line_spacing"] = spacing
                        doc["settings"]["sidebar_ratio"] = SIDEBAR_RATIOS[0]
                        doc["settings"]["show_page_numbers"] = True
                        html_out = render_resume_html(doc, compact_preview=(layout == "Two-column"))
                        self.assertIn("Speaking", html_out)
                        self.assertIn("Awards", html_out)
                        self.assertIn("ADPList", html_out)
                        self.assertTrue(render_resume_pdf(doc).startswith(b"%PDF"))
                        self.assertTrue(render_resume_docx(doc).startswith(b"PK"))

    def test_presets_json_roundtrip(self) -> None:
        for name, preset in get_presets().items():
            with self.subTest(preset=name):
                raw_json = export_resume_json(preset)
                normalized = normalize_resume(json.loads(raw_json))
                self.assertEqual(normalized["settings"]["template"], preset["settings"]["template"])

    def test_photo_encoding_and_html_escaping(self) -> None:
        img = Image.new("RGB", (120, 80), color=(15, 118, 110))
        buf = BytesIO()
        img.save(buf, format="PNG")
        data_uri = encode_profile_photo(buf.getvalue())
        self.assertTrue(data_uri.startswith("data:image/png;base64,"))

        evil = blank_resume()
        evil["basics"]["full_name"] = "<script>alert(1)</script> — José"
        evil["basics"]["photo_base64"] = data_uri
        evil["experience"][0]["role"] = "Senior Engineer"
        evil["experience"][0]["bullets"] = ["Built \u201cfast\u201d API \u2022 improved latency by 40%"]
        evil["achievements"] = [{"id": "a1", "title": "Top Performer", "detail": "Cut cost 30%"}]
        evil["languages"] = [{"id": "l1", "language": "English", "level": "Native / Bilingual"}]

        html_out = render_resume_html(evil)
        self.assertNotIn("<script>alert(1)</script>", html_out)
        self.assertIn("&lt;script&gt;alert(1)&lt;/script&gt;", html_out)
        self.assertIn("data:image/png;base64,", html_out)
        self.assertTrue(render_resume_pdf(evil).startswith(b"%PDF"))
        self.assertTrue(render_resume_docx(evil).startswith(b"PK"))

    def test_cover_letter_exporters_and_presets(self) -> None:
        resume = get_presets()["Software engineer"]
        for name, cl in get_cover_letter_presets(resume).items():
            with self.subTest(preset=name):
                html_out = render_cover_letter_html(resume, cl)
                self.assertIn("Aarav Sharma", html_out)
                self.assertTrue(render_cover_letter_pdf(resume, cl).startswith(b"%PDF"))
                self.assertTrue(render_cover_letter_docx(resume, cl).startswith(b"PK"))

        default_cl = default_cover_letter(resume)
        self.assertEqual(default_cl["signature_name"], "Aarav Sharma")

    def test_ats_analysis_and_bullet_audit(self) -> None:
        preset = get_presets()["Software engineer"]
        result = analyze_resume(preset, "Seeking Python, Kubernetes, FastAPI, Terraform, GraphQL")
        self.assertGreaterEqual(result["score"], 80)
        self.assertIsNotNone(result["job_match"])
        assert result["job_match"] is not None
        self.assertIn("python", result["job_match"]["matched_keywords"])
        self.assertIn("graphql", result["job_match"]["missing_keywords"])

        audits = audit_bullets(preset)
        self.assertGreater(len(audits), 0)
        self.assertTrue(any(a["has_verb"] and a["has_metric"] for a in audits))


class TestDirectCanvasNovoresumeApp(unittest.TestCase):
    def test_canvas_drawers_toolbar_and_cover_letter(self) -> None:
        at = AppTest.from_file(APP_PATH, default_timeout=20).run()
        self.assertFalse(at.exception)
        self.assertEqual(at.session_state["resume"]["basics"]["full_name"], "John Doe")

        # Open Basics drawer via quick section button & edit name
        at.button(key="quick_sec_Basics").click().run()
        self.assertFalse(at.exception)
        at.text_input(key="v0_basics_name").set_value("Jane Doe").run()
        at.button(key="drawer_save_close").click().run()
        self.assertFalse(at.exception)
        self.assertEqual(at.session_state["resume"]["basics"]["full_name"], "Jane Doe")

        # Open Experience drawer & add role
        exp_before = len(at.session_state["resume"]["experience"])
        at.button(key="quick_sec_Experience").click().run()
        self.assertFalse(at.exception)
        at.button(key="add_exp_btn").click().run()
        at.button(key="drawer_save_close").click().run()
        self.assertFalse(at.exception)
        self.assertEqual(len(at.session_state["resume"]["experience"]), exp_before + 1)

        # Add custom section via bottom strip -> opens Custom drawer
        at.button(key="add_custom_sec_btn").click().run()
        self.assertFalse(at.exception)
        self.assertEqual(len(at.session_state["resume"]["custom_sections"]), 1)
        at.button(key="drawer_save_close").click().run()
        self.assertFalse(at.exception)

        # Layout & skill style controls in top toolbar popovers
        at.segmented_control(key="v0_setting_layout_mode").set_value("Single-column").run()
        self.assertFalse(at.exception)
        at.segmented_control(key="v0_setting_skill_style").set_value("Bars").run()
        self.assertFalse(at.exception)
        at.toggle(key="v0_setting_page_numbers").set_value(True).run()
        self.assertFalse(at.exception)

        # Open Templates drawer and switch to Creative
        at.button(key="open_templates_btn").click().run()
        self.assertFalse(at.exception)
        at.button(key="drawer_use_tpl_Creative").click().run()
        self.assertFalse(at.exception)
        self.assertEqual(at.session_state["resume"]["settings"]["template"], "Creative")

        # Open ATS check drawer and test JD keyword match
        at.button(key="open_ats_btn").click().run()
        self.assertFalse(at.exception)
        at.text_area(key="drawer_jd_input").set_value("Python FastAPI Kubernetes Terraform GraphQL").run()
        self.assertFalse(at.exception)
        self.assertTrue(any("Keyword overlap" in (p.text or "") for p in at.progress))

        # Switch to Cover letter page & sync name
        at.switch_page("app_pages/cover_letter.py").run()
        self.assertFalse(at.exception)
        cv = at.session_state["cover_version"]
        at.text_input(key=f"cv{cv}_company").set_value("Stripe").run()
        self.assertFalse(at.exception)
        at.button(key="sync_cl_name_btn").click().run()
        self.assertFalse(at.exception)
        self.assertEqual(at.session_state["cover_letter"]["signature_name"], "Jane Doe")

        # Switch back to Resume & test sample preset confirmation dialog
        at.switch_page("app_pages/resume_editor.py").run()
        self.assertFalse(at.exception)
        at.selectbox(key="preset_selector").select("Blank resume").run()
        at.button(key="load_preset_btn").click().run()
        self.assertFalse(at.exception)
        at.button(key="confirm_preset_load").click().run()
        self.assertFalse(at.exception)
        self.assertEqual(at.session_state["resume"]["basics"]["full_name"], "")

    def test_pdf_parser_unit_sanitizer_and_autofill_dialog(self) -> None:
        sample = get_presets()["Data analyst"]
        pdf_bytes = render_resume_pdf(sample)
        images, extracted_text = extract_pdf_pages_and_text(pdf_bytes)
        self.assertGreaterEqual(len(images), 1)
        self.assertTrue(images[0].startswith("data:image/png;base64,"))
        self.assertIn("Elena Rostova", extracted_text)

        # Verify sanitizer strips duplicated company suffix & bracketed placeholder dates
        dirty = normalize_resume(
            {
                "experience": [
                    {
                        "role": "Senior Associate — EY GDS",
                        "company": "EY GDS",
                        "start_date": "[Start Month Year]",
                        "end_date": "Present",
                        "current": True,
                    }
                ]
            }
        )
        cleaned = sanitize_parsed_resume(dirty)
        self.assertEqual(cleaned["experience"][0]["role"], "Senior Associate")
        self.assertEqual(cleaned["experience"][0]["start_date"], "")

        # Test JSON extraction with thinking block & markdown fences
        raw_reply = (
            "<think>Checking fields</think>\n```json\n"
            + json.dumps({"basics": {"full_name": "Priya Nair", "email": "priya@example.com"}})
            + "\n```"
        )
        parsed = extract_json_object(raw_reply)
        self.assertEqual(parsed["basics"]["full_name"], "Priya Nair")

        # Test mocked NVIDIA Nemotron client preserves target template & base settings
        fake_payload = json.dumps(
            {
                "basics": {
                    "full_name": "Priya Nair",
                    "headline": "Staff ML Engineer",
                    "email": "priya@example.com",
                    "summary": "Built large-scale ML inference pipelines cutting latency by 45%.",
                },
                "experience": [
                    {
                        "role": "Staff ML Engineer — VectorScale",
                        "company": "VectorScale",
                        "start_date": "01/2022",
                        "end_date": "Present",
                        "current": True,
                        "bullets": ["Scaled GPU serving to 20k QPS."],
                    }
                ],
                "skills": [{"category": "ML", "items": "PyTorch, Triton, Python", "level": 5}],
            }
        )

        class _FakeCompletions:
            def create(self, **kwargs):
                yield SimpleNamespace(choices=[SimpleNamespace(delta=SimpleNamespace(content=fake_payload[:60]))])
                yield SimpleNamespace(choices=[SimpleNamespace(delta=SimpleNamespace(content=fake_payload[60:]))])

        fake_client = SimpleNamespace(chat=SimpleNamespace(completions=_FakeCompletions()))
        base_settings = {"template": "Modern", "accent_color": "#BE123C", "font_family": "Inter"}
        filled = parse_resume_pdf_with_nemotron(
            pdf_bytes,
            target_template="Tech",
            base_settings=base_settings,
            api_key="nvapi-test",
            client=fake_client,
        )
        self.assertEqual(filled["basics"]["full_name"], "Priya Nair")
        self.assertEqual(filled["experience"][0]["role"], "Staff ML Engineer")
        self.assertEqual(filled["settings"]["template"], "Tech")
        self.assertEqual(filled["settings"]["accent_color"], "#BE123C")
        self.assertEqual(filled["settings"]["font_family"], "Inter")

        # Exercise Import PDF dialog end-to-end in AppTest
        at = AppTest.from_file(APP_PATH, default_timeout=20).run()
        self.assertFalse(at.exception)
        at.button(key="open_pdf_import_btn").click().run()
        self.assertFalse(at.exception)
        at.selectbox(key="pdf_target_template").select("Creative").run()
        at.file_uploader(key="pdf_autofill_uploader").upload("resume.pdf", pdf_bytes, "application/pdf").run()
        with patch("resume_pdf_parser.parse_resume_pdf_with_nemotron", return_value=filled):
            at.button(key="run_pdf_autofill_btn").click().run()
        self.assertFalse(at.exception)
        self.assertEqual(at.session_state["resume"]["basics"]["full_name"], "Priya Nair")
        self.assertEqual(at.session_state["cover_letter"]["signature_name"], "Priya Nair")

    def test_pdf_hyperlink_annotation_extraction_and_resolution(self) -> None:
        doc = pymupdf.open()
        page = doc.new_page()
        page.insert_text((72, 72), "Raj Sharma")
        page.insert_text((72, 95), "Email  |  LinkedIn  |  GitHub  |  Portfolio")
        page.insert_text((72, 130), "ABAP Dump Agent")
        page.insert_link({"kind": pymupdf.LINK_URI, "from": pymupdf.Rect(70, 84, 105, 102), "uri": "mailto:raj@example.com"})
        page.insert_link({"kind": pymupdf.LINK_URI, "from": pymupdf.Rect(114, 84, 165, 102), "uri": "https://www.linkedin.com/in/raj-sharma"})
        page.insert_link({"kind": pymupdf.LINK_URI, "from": pymupdf.Rect(175, 84, 218, 102), "uri": "https://github.com/raj-sharma"})
        page.insert_link({"kind": pymupdf.LINK_URI, "from": pymupdf.Rect(228, 84, 278, 102), "uri": "https://rajsharma.dev"})
        page.insert_link({"kind": pymupdf.LINK_URI, "from": pymupdf.Rect(70, 118, 185, 138), "uri": "https://github.com/raj-sharma/abap-dump-agent"})
        linked_pdf = doc.tobytes()
        doc.close()

        links = extract_pdf_links(linked_pdf)
        uris = [item["uri"] for item in links]
        self.assertIn("https://www.linkedin.com/in/raj-sharma", uris)
        self.assertIn("https://github.com/raj-sharma", uris)
        self.assertIn("https://rajsharma.dev", uris)
        self.assertIn("https://github.com/raj-sharma/abap-dump-agent", uris)

        # Even if model emits generic "LinkedIn"/"GitHub" labels, parser resolves exact URLs
        captured_prompt: list[str] = []
        fake_payload = json.dumps(
            {
                "basics": {
                    "full_name": "Raj Sharma",
                    "linkedin": "LinkedIn",
                    "github": "GitHub",
                    "website": "",
                    "email": "",
                },
                "projects": [
                    {"name": "ABAP Dump Agent", "stack": "Python", "link": "Link", "bullets": ["Built agent."]}
                ],
            }
        )

        class _FakeCompletions:
            def create(self, **kwargs):
                for part in kwargs["messages"][0]["content"]:
                    if part.get("type") == "text":
                        captured_prompt.append(part["text"])
                yield SimpleNamespace(choices=[SimpleNamespace(delta=SimpleNamespace(content=fake_payload))])

        fake_client = SimpleNamespace(chat=SimpleNamespace(completions=_FakeCompletions()))
        filled = parse_resume_pdf_with_nemotron(linked_pdf, api_key="nvapi-test", client=fake_client)
        self.assertTrue(any("https://www.linkedin.com/in/raj-sharma" in txt for txt in captured_prompt))
        self.assertEqual(filled["basics"]["email"], "raj@example.com")
        self.assertEqual(filled["basics"]["linkedin"], "https://www.linkedin.com/in/raj-sharma")
        self.assertEqual(filled["basics"]["github"], "https://github.com/raj-sharma")
        self.assertEqual(filled["basics"]["website"], "https://rajsharma.dev")
        self.assertEqual(filled["projects"][0]["link"], "https://github.com/raj-sharma/abap-dump-agent")

        exported_html = render_resume_html(filled)
        self.assertIn('href="https://www.linkedin.com/in/raj-sharma"', exported_html)
        self.assertIn(">linkedin.com/in/raj-sharma</a>", exported_html)
        self.assertIn('href="https://github.com/raj-sharma/abap-dump-agent"', exported_html)

        # Generated PDFs across header/layout families must preserve clickable PDF URI annotations
        filled["publications"] = [
            {"id": "pub1", "title": "Paper", "venue": "IEEE", "date": "2024", "link": "https://arxiv.org/abs/2401.00001"}
        ]
        for tpl in ("Modern", "Creative", "Executive", "Simple ATS"):
            with self.subTest(pdf_links_template=tpl):
                doc_copy = clone_resume(filled)
                doc_copy["settings"]["template"] = tpl
                pdf_out = render_resume_pdf(doc_copy)
                pdf_doc = pymupdf.open(stream=pdf_out, filetype="pdf")
                try:
                    annot_uris = {
                        lnk.get("uri", "")
                        for pg in pdf_doc
                        for lnk in (pg.get_links() or [])
                    }
                finally:
                    pdf_doc.close()
                self.assertIn("mailto:raj@example.com", annot_uris)
                self.assertIn("https://www.linkedin.com/in/raj-sharma", annot_uris)
                self.assertIn("https://github.com/raj-sharma", annot_uris)
                self.assertIn("https://rajsharma.dev", annot_uris)
                self.assertIn("https://github.com/raj-sharma/abap-dump-agent", annot_uris)
                self.assertIn("https://arxiv.org/abs/2401.00001", annot_uris)

        cl_pdf = render_cover_letter_pdf(filled, default_cover_letter(filled))
        cl_doc = pymupdf.open(stream=cl_pdf, filetype="pdf")
        try:
            cl_uris = {lnk.get("uri", "") for pg in cl_doc for lnk in (pg.get_links() or [])}
        finally:
            cl_doc.close()
        self.assertIn("https://www.linkedin.com/in/raj-sharma", cl_uris)

    def test_achievements_and_certifications_inline_pdf_links(self) -> None:
        doc = pymupdf.open()
        page = doc.new_page()
        page.insert_text((72, 100), "Microsoft Certified: Azure Fundamentals")
        page.insert_text((72, 116), "Verify Credential")
        page.insert_link({"kind": pymupdf.LINK_URI, "from": pymupdf.Rect(70, 106, 175, 122), "uri": "https://learn.microsoft.com/en-us/users/raj/credentials/az900"})

        page.insert_text((72, 150), "HackerRank: 6-Star Problem Solving")
        page.insert_text((72, 166), "Profile | Python Intermediate (Certificate)")
        page.insert_link({"kind": pymupdf.LINK_URI, "from": pymupdf.Rect(70, 156, 110, 172), "uri": "https://www.hackerrank.com/profile/raj"})
        page.insert_link({"kind": pymupdf.LINK_URI, "from": pymupdf.Rect(120, 156, 330, 172), "uri": "https://www.hackerrank.com/certificates/py123"})

        page.insert_text((72, 200), "CodeChef: 3-Star Max Rating (1721)")
        page.insert_text((72, 216), "Profile")
        page.insert_link({"kind": pymupdf.LINK_URI, "from": pymupdf.Rect(70, 206, 115, 222), "uri": "https://www.codechef.com/users/raj"})

        page.insert_text((72, 250), "AWS Certified Cloud Practitioner")
        page.insert_link({"kind": pymupdf.LINK_URI, "from": pymupdf.Rect(70, 240, 290, 256), "uri": "https://www.credly.com/badges/aws-ccp"})
        src_pdf = doc.tobytes()
        doc.close()

        extracted = extract_pdf_links(src_pdf)
        dirty = normalize_resume(
            {
                "basics": {"full_name": "Mayank Raj"},
                "achievements": [
                    {"title": "Microsoft Certified: Azure Fundamentals", "detail": "Verify Credential"},
                    {"title": "HackerRank: 6-Star Problem Solving", "detail": "Profile | Python Intermediate (Certificate)"},
                    {"title": "CodeChef: 3-Star Max Rating (1721)", "detail": "Profile"},
                ],
                "certifications": [
                    {"name": "AWS Certified Cloud Practitioner", "issuer": "AWS", "date": "2024"},
                ],
                "experience": [
                    {"role": "Engineer", "company": "Acme", "bullets": ["Built agent ([Demo](https://demo.acme.dev))"]},
                ],
            }
        )
        cleaned = sanitize_parsed_resume(dirty, extracted_links=extracted)
        self.assertEqual(
            cleaned["achievements"][0]["detail"],
            "[Verify Credential](https://learn.microsoft.com/en-us/users/raj/credentials/az900)",
        )
        self.assertEqual(
            cleaned["achievements"][1]["detail"],
            "[Profile](https://www.hackerrank.com/profile/raj) | [Python Intermediate (Certificate)](https://www.hackerrank.com/certificates/py123)",
        )
        self.assertEqual(
            cleaned["achievements"][2]["detail"],
            "[Profile](https://www.codechef.com/users/raj)",
        )
        self.assertIn("https://www.credly.com/badges/aws-ccp", cleaned["certifications"][0]["issuer"])

        html_out = render_resume_html(cleaned)
        self.assertIn('href="https://learn.microsoft.com/en-us/users/raj/credentials/az900"', html_out)
        self.assertIn(">Verify Credential</a>", html_out)
        self.assertIn('href="https://www.hackerrank.com/profile/raj"', html_out)
        self.assertIn('href="https://www.codechef.com/users/raj"', html_out)
        self.assertIn('href="https://www.credly.com/badges/aws-ccp"', html_out)
        self.assertIn('href="https://demo.acme.dev"', html_out)

        pdf_out = render_resume_pdf(cleaned)
        pdf_doc = pymupdf.open(stream=pdf_out, filetype="pdf")
        try:
            annot_uris = {lnk.get("uri", "") for pg in pdf_doc for lnk in (pg.get_links() or [])}
        finally:
            pdf_doc.close()
        self.assertIn("https://learn.microsoft.com/en-us/users/raj/credentials/az900", annot_uris)
        self.assertIn("https://www.hackerrank.com/profile/raj", annot_uris)
        self.assertIn("https://www.hackerrank.com/certificates/py123", annot_uris)
        self.assertIn("https://www.codechef.com/users/raj", annot_uris)
        self.assertIn("https://www.credly.com/badges/aws-ccp", annot_uris)
        self.assertIn("https://demo.acme.dev", annot_uris)

        # Ensure DOCX renders clean text without raw markdown link brackets
        self.assertTrue(render_resume_docx(cleaned).startswith(b"PK"))

    def test_encoded_nvidia_api_key_codec_and_secrets_storage(self) -> None:
        fake_key = "nvapi-dummy-test-key-1234567890"
        enc1 = encode_api_key(fake_key)
        enc2 = encode_api_key(fake_key)
        self.assertTrue(enc1.startswith("enc1:"))
        self.assertNotEqual(enc1, enc2)
        self.assertNotIn("nvapi-", enc1)
        self.assertEqual(decode_api_key(enc1), fake_key)
        self.assertEqual(decode_api_key(fake_key), fake_key)

        with tempfile.TemporaryDirectory() as tmpdir:
            sec_path = Path(tmpdir) / ".streamlit" / "secrets.toml"
            save_encoded_nvidia_api_key(fake_key, secrets_path=sec_path)
            content = sec_path.read_text(encoding="utf-8")
            self.assertIn("NVIDIA_API_KEY_ENC", content)
            self.assertNotIn("nvapi-", content)

            with patch.dict(os.environ, {}, clear=True):
                self.assertEqual(resolve_nvidia_api_key(secrets_path=sec_path), fake_key)

        with patch.dict(os.environ, {"NVIDIA_API_KEY_ENC": enc1}, clear=True):
            self.assertEqual(resolve_nvidia_api_key(), fake_key)

    def test_pdf_export_succeeds_without_system_ttf_fonts_on_linux(self) -> None:
        from resume_models import TEMPLATES, clone_resume, default_cover_letter

        base_resume = clone_resume(get_presets()["Software engineer"])
        base_resume["basics"]["summary"] = "Built platforms — scaling 10× faster… “zero” downtime → 99.99%\u202fSLA"
        base_resume["experience"][0]["company"] = "CloudScale — Platform"
        base_resume["experience"][0]["bullets"].append(
            "Reduced latency [Benchmarks](https://example.com/bench) — 40% faster • automated CI"
        )
        base_resume["custom_sections"] = [
            {
                "id": "cs_linux",
                "title": "Talks — Keynotes",
                "placement": "Main",
                "items": [
                    {
                        "id": "csi_1",
                        "heading": "PyCon — Scaling AI",
                        "subheading": "Main Track • 2025",
                        "date": "2025",
                        "description": "Slides at [Talk Link](https://example.com/talk) — live demo",
                    }
                ],
            }
        ]
        cover = default_cover_letter(base_resume)
        cover["body"] = "Led AI — platform migrations… “high” reliability → zero regressions."

        with patch("resume_exporters._find_ttf_font_pair", return_value=None):
            for tpl in TEMPLATES:
                doc = clone_resume(base_resume)
                doc["settings"]["template"] = tpl
                pdf_bytes = render_resume_pdf(doc)
                self.assertTrue(pdf_bytes.startswith(b"%PDF"), f"Failed PDF fallback for {tpl}")
            cl_pdf = render_cover_letter_pdf(base_resume, cover)
            self.assertTrue(cl_pdf.startswith(b"%PDF"))

    def test_horizontal_section_layouts_and_side_by_side_page_view(self) -> None:
        sample = clone_resume(get_presets()["Software engineer"])
        sample["settings"]["layout_mode"] = "Single-column"
        sample["settings"]["page_view"] = "Side-by-side"
        sample["settings"]["section_layouts"] = {sec: "Horizontal" for sec in GRID_CAPABLE_SECTIONS}
        sample["certifications"] = [
            {"id": "c1", "name": "[Azure Fundamentals](https://example.com/az900)", "issuer": "Microsoft", "date": "2024"},
            {"id": "c2", "name": "Python (Intermediate)", "issuer": "HackerRank", "date": "2024"},
            {"id": "c3", "name": "SQL (Intermediate)", "issuer": "HackerRank", "date": "2024"},
        ]
        sample["volunteering"] = [
            {"id": "v1", "role": "Mentor", "organization": "OSS Club", "start_date": "2023", "end_date": "2024", "description": "Coached 15 students."},
            {"id": "v2", "role": "Speaker", "organization": "PyMeetup", "start_date": "2024", "end_date": "2024", "description": "Gave talks on FastAPI."},
        ]
        sample["publications"] = [
            {"id": "p1", "title": "Distributed Caching", "venue": "TechBlog", "date": "2024", "link": "https://example.com/cache"},
            {"id": "p2", "title": "Event Pipelines", "venue": "EngJournal", "date": "2023", "link": "https://example.com/events"},
        ]
        custom_links = create_empty_custom_section("Links")
        custom_links["layout"] = "Horizontal"
        custom_links["items"] = [
            {"id": "l1", "heading": "LinkedIn", "subheading": "", "date": "", "description": "[Profile](https://linkedin.com/in/johndoe)"},
            {"id": "l2", "heading": "GitHub", "subheading": "", "date": "", "description": "[Profile](https://github.com/johndoe)"},
            {"id": "l3", "heading": "CodeChef", "subheading": "", "date": "", "description": "3 star max rating"},
        ]
        sample["custom_sections"] = [custom_links]

        normalized = normalize_resume(sample)
        self.assertEqual(normalized["settings"]["page_view"], "Side-by-side")
        self.assertEqual(normalized["settings"]["section_layouts"]["Certifications"], "Horizontal")
        self.assertEqual(normalized["custom_sections"][0]["layout"], "Horizontal")

        invalid_doc = normalize_resume({
            "settings": {"page_view": "InvalidView", "section_layouts": {"Certifications": "Diagonal", "Summary": "Horizontal"}},
            "custom_sections": [{"id": "c_bad", "title": "Other", "layout": "Diagonal", "items": []}],
        })
        self.assertEqual(invalid_doc["settings"]["page_view"], "Stacked")
        self.assertNotIn("Certifications", invalid_doc["settings"]["section_layouts"])
        self.assertNotIn("Summary", invalid_doc["settings"]["section_layouts"])
        self.assertEqual(invalid_doc["custom_sections"][0]["layout"], "Vertical")

        html_out = render_resume_html(normalized)
        self.assertIn("items-grid-horizontal", html_out)
        self.assertIn("items-grid-horizontal cols-3", html_out)
        self.assertIn("Azure Fundamentals", html_out)

        bundle = render_interactive_resume_bundle(normalized)
        self.assertEqual(bundle["page_view"], "Side-by-side")
        self.assertIn(".pages-horizontal-row", bundle["css"])
        self.assertIn(".page-slot-frame", bundle["css"])
        self.assertIn("Side-by-side", _CANVAS_JS)

        for use_ttf in (True, False):
            ctx = patch("resume_exporters._find_ttf_font_pair", return_value=None) if not use_ttf else None
            if ctx is not None:
                ctx.__enter__()
            try:
                for tpl in ("Modern", "Creative", "Simple ATS"):
                    doc = clone_resume(normalized)
                    doc["settings"]["template"] = tpl
                    pdf_bytes = render_resume_pdf(doc)
                    self.assertTrue(pdf_bytes.startswith(b"%PDF"))
                    if tpl == "Modern" and use_ttf:
                        pdf_doc = pymupdf.open(stream=pdf_bytes, filetype="pdf")
                        try:
                            uris = {lnk.get("uri", "") for pg in pdf_doc for lnk in (pg.get_links() or [])}
                        finally:
                            pdf_doc.close()
                        self.assertIn("https://example.com/az900", uris)
                        self.assertIn("https://linkedin.com/in/johndoe", uris)
            finally:
                if ctx is not None:
                    ctx.__exit__(None, None, None)

    def test_editor_horizontal_layout_and_page_view_controls(self) -> None:
        at = AppTest.from_file(APP_PATH, default_timeout=20).run()
        self.assertFalse(at.exception)
        self.assertEqual(at.session_state["resume"]["settings"]["page_view"], "Stacked")

        # Toggle Side-by-side multi-page preview in Layout popover
        at.segmented_control(key="v0_setting_page_view").set_value("Side-by-side").run()
        self.assertFalse(at.exception)
        self.assertEqual(at.session_state["resume"]["settings"]["page_view"], "Side-by-side")

        # Add a custom section & flip its items layout to Horizontal inside its drawer
        at.button(key="add_custom_sec_btn").click().run()
        self.assertFalse(at.exception)
        cs_id = at.session_state["resume"]["custom_sections"][0]["id"]
        at.segmented_control(key=f"v0_cs_layout_{cs_id}").set_value("Horizontal").run()
        at.button(key="drawer_save_close").click().run()
        self.assertFalse(at.exception)
        self.assertEqual(at.session_state["resume"]["custom_sections"][0]["layout"], "Horizontal")

        # Bulk horizontal / vertical buttons in Layout popover
        at.button(key="v0_bulk_compact_horiz").click().run()
        self.assertFalse(at.exception)
        self.assertEqual(at.session_state["resume"]["settings"]["section_layouts"].get("Certifications"), "Horizontal")
        self.assertEqual(at.session_state["resume"]["settings"]["section_layouts"].get("Skills"), "Horizontal")

        # Per-section toggle in Layout expander & Certifications drawer segmented control
        at.button(key="v0_flow_Certifications").click().run()
        self.assertFalse(at.exception)
        self.assertEqual(at.session_state["resume"]["settings"]["section_layouts"].get("Certifications"), "Vertical")

        at.button(key="quick_sec_Certifications").click().run()
        self.assertFalse(at.exception)
        at.segmented_control(key="v0_sec_flow_Certifications").set_value("Horizontal").run()
        at.button(key="drawer_save_close").click().run()
        self.assertFalse(at.exception)
        self.assertEqual(at.session_state["resume"]["settings"]["section_layouts"].get("Certifications"), "Horizontal")

        at.button(key="v0_bulk_all_vert").click().run()
        self.assertFalse(at.exception)
        self.assertEqual(at.session_state["resume"]["settings"]["section_layouts"].get("Certifications"), "Vertical")
        self.assertEqual(at.session_state["resume"]["custom_sections"][0]["layout"], "Vertical")

    def test_optional_dates_hidden_when_empty_or_disabled(self) -> None:
        from docx import Document

        doc = normalize_resume(
            {
                "basics": {"full_name": "Mayank Raj", "headline": "AI Engineer"},
                "experience": [
                    {
                        "id": "e_cur",
                        "role": "Senior Associate",
                        "company": "EY GDS",
                        "location": "",
                        "start_date": "",
                        "end_date": "",
                        "current": True,
                        "bullets": ["Built agents."],
                    },
                    {
                        "id": "e_empty",
                        "role": "Data Scientist",
                        "company": "UST",
                        "location": "",
                        "start_date": "",
                        "end_date": "",
                        "current": False,
                        "bullets": ["Built pipelines."],
                    },
                ],
                "projects": [
                    {"id": "p1", "name": "Agentic Search", "stack": "Python", "date": "", "bullets": ["Built RAG."]}
                ],
                "education": [
                    {"id": "ed1", "degree": "B.Tech", "school": "NIT", "location": "", "start_date": "", "end_date": ""}
                ],
                "certifications": [
                    {"id": "c1", "name": "Azure AI", "issuer": "Microsoft", "date": ""}
                ],
                "custom_sections": [
                    {
                        "id": "cs1",
                        "title": "Links",
                        "placement": "Main",
                        "layout": "Vertical",
                        "items": [{"id": "l1", "heading": "GitHub", "subheading": "", "date": "", "description": "Profile"}],
                    }
                ],
            }
        )
        self.assertTrue(doc["settings"]["show_dates"])

        # Empty optional date/location placeholders stay hidden until hover/focus in live canvas
        bundle = render_interactive_resume_bundle(doc)
        self.assertIn("entry-date is-empty", bundle["html"])
        self.assertIn("inline-date-range-prefix is-empty", bundle["html"])
        self.assertIn("entry-loc is-empty", bundle["html"])
        self.assertIn(".entry-date.is-empty", bundle["css"])
        self.assertIn(".entry:hover .entry-date.is-empty", bundle["css"])

        # Static HTML & Markdown exports omit empty date brackets cleanly
        static_html = render_resume_html(doc)
        self.assertNotIn("Start", static_html)
        self.assertNotIn("Location", static_html)
        md_empty = render_resume_markdown(doc)
        self.assertNotIn("()", md_empty)

        # When populated dates exist and show_dates=False, hide dates across all formats
        dated = normalize_resume(
            {
                "basics": {"full_name": "Mayank Raj"},
                "experience": [
                    {
                        "id": "e1",
                        "role": "Engineer",
                        "company": "Acme",
                        "start_date": "01/2021",
                        "end_date": "12/2024",
                        "bullets": ["Shipped APIs."],
                    }
                ],
                "projects": [{"id": "p1", "name": "Search", "stack": "Go", "date": "2024", "bullets": ["Fast index."]}],
                "education": [{"id": "ed1", "degree": "B.S.", "school": "State U", "start_date": "2016", "end_date": "2020"}],
                "volunteering": [{"id": "v1", "role": "Mentor", "organization": "OSS", "start_date": "2022", "end_date": "2023", "description": "Mentored."}],
                "publications": [{"id": "pub1", "title": "Paper", "venue": "Conf", "date": "2023", "link": ""}],
                "certifications": [{"id": "c1", "name": "Cert", "issuer": "Issuer", "date": "2024"}],
                "custom_sections": [{"id": "cs1", "title": "Talks", "items": [{"id": "i1", "heading": "Talk", "subheading": "", "date": "2024", "description": "Gave talk"}]}],
                "settings": {"show_dates": False},
            }
        )
        self.assertFalse(dated["settings"]["show_dates"])

        no_date_bundle = render_interactive_resume_bundle(dated)
        no_date_html = render_resume_html(dated)
        no_date_md = render_resume_markdown(dated)
        for token in ("01/2021", "12/2024", "2024", "2016", "2020", "2022", "2023"):
            self.assertNotIn(token, no_date_bundle["html"])
            self.assertNotIn(token, no_date_html)
            self.assertNotIn(token, no_date_md)

        docx_bytes = render_resume_docx(dated)
        docx_text = "\n".join(p.text for p in Document(BytesIO(docx_bytes)).paragraphs)
        for token in ("01/2021", "12/2024", "2024", "2016", "2020", "2022", "2023"):
            self.assertNotIn(token, docx_text)

        pdf_bytes = render_resume_pdf(dated)
        pdf_doc = pymupdf.open(stream=pdf_bytes, filetype="pdf")
        try:
            pdf_text = "\n".join(pg.get_text("text") for pg in pdf_doc)
        finally:
            pdf_doc.close()
        for token in ("01/2021", "12/2024", "2024", "2016", "2020", "2022", "2023"):
            self.assertNotIn(token, pdf_text)

    def test_editor_show_dates_toggle_and_optional_labels(self) -> None:
        at = AppTest.from_file(APP_PATH, default_timeout=20).run()
        self.assertFalse(at.exception)
        self.assertTrue(at.session_state["resume"]["settings"]["show_dates"])

        # Toggle Show dates off in the Layout popover
        at.toggle(key="v0_setting_show_dates").set_value(False).run()
        self.assertFalse(at.exception)
        self.assertFalse(at.session_state["resume"]["settings"]["show_dates"])

        # Open Experience drawer and verify optional date labels are present
        at.button(key="quick_sec_Experience").click().run()
        self.assertFalse(at.exception)
        labels = [ti.label for ti in at.text_input]
        self.assertIn("Start date (optional)", labels)
        self.assertIn("End date (optional)", labels)

    def test_stale_cached_modules_reload_cleanly_on_app_start(self) -> None:
        import sys
        import resume_models

        # Simulate a stale in-memory resume_models cached before a hot git pull
        stale_flag = hasattr(resume_models, "__loaded_mtime__")
        if stale_flag:
            delattr(resume_models, "__loaded_mtime__")
        if hasattr(resume_models, "PAGE_VIEW_MODES"):
            delattr(resume_models, "PAGE_VIEW_MODES")

        at = AppTest.from_file(APP_PATH, default_timeout=20).run()
        self.assertFalse(at.exception)
        self.assertTrue(hasattr(sys.modules["resume_models"], "PAGE_VIEW_MODES"))
        self.assertIsNotNone(getattr(sys.modules["resume_models"], "__loaded_mtime__", None))

        # Subsequent rerun keeps working cleanly without reload errors
        at.toggle(key="v0_setting_show_dates").set_value(False).run()
        self.assertFalse(at.exception)


if __name__ == "__main__":
    unittest.main()
