"""HTML, PDF, DOCX, Markdown, and JSON exporters for all 8 Novoresume templates & Cover Letters."""

from __future__ import annotations

import base64
import html
from io import BytesIO
import json
from pathlib import Path
import re
from typing import Any

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from fpdf import FPDF
from PIL import Image, ImageDraw, ImageOps

from resume_models import (
    DEFAULT_SECTION_ORDER,
    LANGUAGE_LEVELS,
    MAIN_COLUMN_SECTIONS,
    SIDE_COLUMN_SECTIONS,
    sanitize_hex_color,
)

_FONT_CSS_MAP: dict[str, tuple[str, str]] = {
    "Ubuntu": (
        "'Ubuntu', -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif",
        "https://fonts.googleapis.com/css2?family=Ubuntu:ital,wght@0,400;0,500;0,700;1,400&display=swap",
    ),
    "Inter": (
        "'Inter', -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif",
        "https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap",
    ),
    "Roboto": (
        "'Roboto', -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif",
        "https://fonts.googleapis.com/css2?family=Roboto:wght@400;500;700&display=swap",
    ),
    "Lato": (
        "'Lato', -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif",
        "https://fonts.googleapis.com/css2?family=Lato:wght@400;700&display=swap",
    ),
    "Merriweather": (
        "'Merriweather', 'Georgia', serif",
        "https://fonts.googleapis.com/css2?family=Merriweather:wght@400;700&display=swap",
    ),
    "Georgia": (
        "'Georgia', 'Times New Roman', serif",
        "",
    ),
}

_FONT_SCALE_MULT: dict[str, float] = {
    "Compact": 0.91,
    "Standard": 1.0,
    "Comfortable": 1.08,
}

_LINE_HEIGHT_MAP: dict[str, float] = {
    "Tight": 1.32,
    "Normal": 1.45,
    "Relaxed": 1.60,
}

_MARGIN_PX_MAP: dict[str, int] = {
    "Narrow": 22,
    "Normal": 30,
    "Wide": 38,
}

_MARGIN_MM_MAP: dict[str, float] = {
    "Narrow": 9.0,
    "Normal": 12.0,
    "Wide": 16.0,
}

_SIDEBAR_RATIO_MAP: dict[str, tuple[str, float]] = {
    "Compact (32%)": ("2.12fr 1fr", 0.32),
    "Balanced (38%)": ("1.63fr 1fr", 0.38),
    "Wide (42%)": ("1.38fr 1fr", 0.42),
}

_UNICODE_TO_LATIN1 = str.maketrans(
    {
        "\u2013": "-",
        "\u2014": "--",
        "\u2018": "'",
        "\u2019": "'",
        "\u201c": '"',
        "\u201d": '"',
        "\u2022": "-",
        "\u25aa": "-",
        "\u2023": "-",
        "\u25e6": "-",
        "\u25cf": "-",
        "\u2192": "->",
        "\u2212": "-",
        "\u2026": "...",
        "\u00a0": " ",
        "\u202f": " ",
        "\u200b": "",
    }
)

_SAFE_DATA_URI_RE = re.compile(r"^data:image/(png|jpeg);base64,[A-Za-z0-9+/=]+$")


def _esc(value: Any) -> str:
    return html.escape(str(value or ""), quote=True)


def _hex_to_rgb(hex_color: str) -> tuple[int, int, int]:
    cleaned = sanitize_hex_color(hex_color).lstrip("#")
    return int(cleaned[0:2], 16), int(cleaned[2:4], 16), int(cleaned[4:6], 16)


def _tint_rgb(rgb: tuple[int, int, int], factor: float) -> tuple[int, int, int]:
    r, g, b = rgb
    if factor >= 0:
        return (
            round(r + (255 - r) * factor),
            round(g + (255 - g) * factor),
            round(b + (255 - b) * factor),
        )
    f = 1.0 + factor
    return (max(0, round(r * f)), max(0, round(g * f)), max(0, round(b * f)))


def _rgb_hex(rgb: tuple[int, int, int]) -> str:
    return f"#{rgb[0]:02x}{rgb[1]:02x}{rgb[2]:02x}"


def _relative_luminance(rgb: tuple[int, int, int]) -> float:
    def _chan(c: int) -> float:
        s = c / 255.0
        return s / 12.92 if s <= 0.03928 else ((s + 0.055) / 1.055) ** 2.4

    return 0.2126 * _chan(rgb[0]) + 0.7152 * _chan(rgb[1]) + 0.0722 * _chan(rgb[2])


def _is_light_color(rgb: tuple[int, int, int]) -> bool:
    return _relative_luminance(rgb) > 0.34


def _clean_bullets(bullets: Any) -> list[str]:
    if not isinstance(bullets, list):
        return []
    return [str(b).strip() for b in bullets if str(b).strip()]


def _format_date_range(start: str, end: str, current: bool = False) -> str:
    s = str(start or "").strip()
    e = "Present" if current else str(end or "").strip()
    if s and e:
        return f"{s} – {e}"
    return s or e


def _initials(full_name: str) -> str:
    parts = [p for p in full_name.strip().split() if p]
    if not parts:
        return "YN"
    if len(parts) == 1:
        return parts[0][:2].upper()
    return (parts[0][0] + parts[-1][0]).upper()


def _contact_items_labeled(basics: dict[str, Any]) -> list[tuple[str, str]]:
    fields = [
        ("email", str(basics.get("email", "")).strip()),
        ("phone", str(basics.get("phone", "")).strip()),
        ("location", str(basics.get("location", "")).strip()),
        ("website", str(basics.get("website", "")).strip()),
        ("linkedin", str(basics.get("linkedin", "")).strip()),
        ("github", str(basics.get("github", "")).strip()),
    ]
    return [(k, v) for k, v in fields if v]


_MD_LINK_RE = re.compile(
    r"\[([^\[\]\n]{1,120})\]\((https?://[^\s<>()\n]+|mailto:[^\s<>()\n]+)\)",
    re.IGNORECASE,
)
_INLINE_RICH_LINK_RE = re.compile(
    r"\[([^\[\]\n]{1,120})\]\((https?://[^\s<>()\n]+|mailto:[^\s<>()\n]+)\)|(https?://[^\s<>()\"'\n]+)",
    re.IGNORECASE,
)


def _display_link_text(val: str) -> str:
    text = str(val or "").strip()
    md_m = _MD_LINK_RE.fullmatch(text)
    if md_m:
        return md_m.group(1).strip()
    cleaned = re.sub(r"^https?://(?:www\.)?", "", text, flags=re.IGNORECASE).rstrip("/")
    return cleaned or text


def _link_href(kind: str, val: str) -> str:
    text = str(val or "").strip()
    if not text:
        return ""
    md_m = _MD_LINK_RE.fullmatch(text)
    if md_m:
        return md_m.group(2).strip()
    if kind == "email":
        return f"mailto:{text}" if "@" in text else ""
    if text.lower().startswith(("http://", "https://")):
        return text
    if "." in text and " " not in text:
        return f"https://{text}"
    return ""


def _split_rich_text_runs(text: str) -> list[tuple[str, str]]:
    """Split text containing Markdown [label](url) or bare https:// URLs into (display, href) runs."""
    raw = str(text or "")
    if not raw:
        return []
    runs: list[tuple[str, str]] = []
    pos = 0
    for m in _INLINE_RICH_LINK_RE.finditer(raw):
        if m.start() > pos:
            runs.append((raw[pos : m.start()], ""))
        if m.group(1) is not None and m.group(2) is not None:
            runs.append((m.group(1).strip(), m.group(2).strip()))
        else:
            raw_url = m.group(3)
            stripped_url = raw_url.rstrip(".,;:!?")
            runs.append((_display_link_text(stripped_url), stripped_url))
            trailing = raw_url[len(stripped_url) :]
            if trailing:
                runs.append((trailing, ""))
        pos = m.end()
    if pos < len(raw):
        runs.append((raw[pos:], ""))
    return [(d, h) for d, h in runs if d]


def _render_rich_text_html(text: str) -> str:
    """Render plain text with embedded [label](url) or bare URLs as escaped HTML with clickable anchors."""
    runs = _split_rich_text_runs(text)
    if not runs:
        return _esc(text)
    parts: list[str] = []
    for disp, href in runs:
        if href:
            parts.append(
                f'<a class="resume-link" href="{_esc(href)}" target="_blank" rel="noopener noreferrer">{_esc(disp)}</a>'
            )
        else:
            parts.append(_esc(disp))
    return "".join(parts)


def _rich_text_plain(text: str) -> str:
    """Convert [label](url) into clean readable text for formats like DOCX without raw markdown brackets."""
    runs = _split_rich_text_runs(text)
    if not runs:
        return str(text or "")
    out: list[str] = []
    for disp, href in runs:
        if href and disp.lower() != _display_link_text(href).lower():
            out.append(f"{disp} ({_display_link_text(href)})")
        else:
            out.append(disp)
    return "".join(out)


def _rich_pdf_segments(text: str, txt_fn: Any) -> list[tuple[str, str]]:
    """Tokenize rich text into PDF segments so prose wraps inline around clickable link segments."""
    segments: list[tuple[str, str]] = []
    for disp, href in _split_rich_text_runs(text):
        if href:
            cleaned = txt_fn(disp)
            if cleaned:
                segments.append((cleaned, href))
        else:
            for chunk in re.findall(r"\S+|\s+", disp):
                cleaned = " " if chunk.isspace() else txt_fn(chunk)
                if cleaned:
                    segments.append((cleaned, ""))
    return segments


def _count_segment_lines(
    pdf: FPDF,
    max_w: float,
    segments: list[tuple[str, str]],
    sep: str,
) -> int:
    clean = [(d, h) for d, h in segments if d]
    if not clean:
        return 0
    lines = 1
    cur_w = 0.0
    sep_w = pdf.get_string_width(sep) if sep else 0.0
    for idx, (disp, _) in enumerate(clean):
        seg_w = pdf.get_string_width(disp)
        needed = (sep_w if idx > 0 and cur_w > 0 else 0.0) + seg_w
        if cur_w > 0 and cur_w + needed > max_w:
            lines += 1
            cur_w = seg_w
        else:
            cur_w += needed
        if cur_w > max_w:
            lines += max(1, int(seg_w // max_w))
            cur_w = 0.0
    return lines


def _pdf_draw_linked_segments(
    pdf: FPDF,
    x_left: float,
    y_start: float,
    max_w: float,
    line_h: float,
    segments: list[tuple[str, str]],
    *,
    sep: str = " | ",
    text_rgb: tuple[int, int, int] = (71, 85, 105),
    link_rgb: tuple[int, int, int] | None = None,
) -> None:
    clean = [(d, h) for d, h in segments if d]
    if not clean:
        return
    active_link_rgb = link_rgb or text_rgb
    cur_x = x_left
    cur_y = y_start
    ended_by_wrap = False
    page_limit = pdf.h - pdf.b_margin

    for idx, (disp, href) in enumerate(clean):
        if not sep and not href and disp.isspace() and cur_x <= x_left + 0.01:
            continue
        sep_w = pdf.get_string_width(sep) if (idx > 0 and sep and cur_x > x_left) else 0.0
        seg_w = pdf.get_string_width(disp)
        if cur_x > x_left and cur_x + sep_w + seg_w > x_left + max_w:
            cur_x = x_left
            cur_y += line_h
            sep_w = 0.0
            if cur_y + line_h > page_limit and pdf.auto_page_break:
                pdf.add_page()
                cur_y = pdf.t_margin
            if not sep and not href and disp.isspace():
                continue
        if sep_w > 0:
            pdf.set_xy(cur_x, cur_y)
            pdf.set_text_color(*text_rgb)
            pdf.cell(sep_w, line_h, sep)
            cur_x += sep_w

        if seg_w <= max_w:
            pdf.set_xy(cur_x, cur_y)
            pdf.set_text_color(*(active_link_rgb if href else text_rgb))
            pdf.cell(seg_w, line_h, disp, link=href or "")
            cur_x += seg_w
            ended_by_wrap = False
        else:
            if cur_x > x_left:
                cur_x = x_left
                cur_y += line_h
                if cur_y + line_h > page_limit and pdf.auto_page_break:
                    pdf.add_page()
                    cur_y = pdf.t_margin
            y_before = cur_y
            pdf.set_xy(x_left, y_before)
            pdf.set_text_color(*(active_link_rgb if href else text_rgb))
            pdf.multi_cell(max_w, line_h, disp)
            y_after = pdf.get_y()
            if href:
                pdf.link(x_left, y_before, max_w, max(line_h, y_after - y_before), href)
            cur_x = x_left
            cur_y = y_after
            ended_by_wrap = True

    pdf.set_y(cur_y if ended_by_wrap else cur_y + line_h)


_SVG_ICONS: dict[str, str] = {
    "email": '<svg viewBox="0 0 24 24" width="12" height="12" fill="none" stroke="currentColor" stroke-width="2"><rect x="2" y="4" width="20" height="16" rx="2"/><path d="m22 7-8.97 5.7a1.94 1.94 0 0 1-2.06 0L2 7"/></svg>',
    "phone": '<svg viewBox="0 0 24 24" width="12" height="12" fill="none" stroke="currentColor" stroke-width="2"><path d="M22 16.92v3a2 2 0 0 1-2.18 2 19.79 19.79 0 0 1-8.63-3.07 19.5 19.5 0 0 1-6-6 19.79 19.79 0 0 1-3.07-8.67A2 2 0 0 1 4.11 2h3a2 2 0 0 1 2 1.72c.127.96.361 1.903.7 2.81a2 2 0 0 1-.45 2.11L8.09 9.91a16 16 0 0 0 6 6l1.27-1.27a2 2 0 0 1 2.11-.45c.907.339 1.85.573 2.81.7A2 2 0 0 1 22 16.92z"/></svg>',
    "location": '<svg viewBox="0 0 24 24" width="12" height="12" fill="none" stroke="currentColor" stroke-width="2"><path d="M20 10c0 6-8 12-8 12s-8-6-8-12a8 8 0 0 1 16 0Z"/><circle cx="12" cy="10" r="3"/></svg>',
    "website": '<svg viewBox="0 0 24 24" width="12" height="12" fill="none" stroke="currentColor" stroke-width="2"><circle cx="12" cy="12" r="10"/><path d="M2 12h20M12 2a15.3 15.3 0 0 1 4 10 15.3 15.3 0 0 1-4 10 15.3 15.3 0 0 1-4-10 15.3 15.3 0 0 1 4-10z"/></svg>',
    "linkedin": '<svg viewBox="0 0 24 24" width="12" height="12" fill="none" stroke="currentColor" stroke-width="2"><path d="M16 8a6 6 0 0 1 6 6v7h-4v-7a2 2 0 0 0-2-2 2 2 0 0 0-2 2v7h-4v-7a6 6 0 0 1 6-6z"/><rect width="4" height="12" x="2" y="9"/><circle cx="4" cy="4" r="2"/></svg>',
    "github": '<svg viewBox="0 0 24 24" width="12" height="12" fill="none" stroke="currentColor" stroke-width="2"><path d="M15 22v-4a4.8 4.8 0 0 0-1-3.5c3 0 6-2 6-5.5.08-1.25-.27-2.48-1-3.5.28-1.15.28-2.35 0-3.5 0 0-1 0-3 1.5-2.64-.5-5.36-.5-8 0C6 2 5 2 5 2c-.3 1.15-.3 2.35 0 3.5A5.403 5.403 0 0 0 4 9c0 3.5 3 5.5 6 5.5-.39.49-.68 1.05-.85 1.65-.17.6-.22 1.23-.15 1.85v4"/><path d="M9 18c-4.51 2-5-2-7-2"/></svg>',
}


def encode_profile_photo(image_bytes: bytes, size: int = 240) -> str:
    """Crop an uploaded photo to a square PNG and return a safe base64 data URI."""
    with Image.open(BytesIO(image_bytes)) as img:
        rgb_img = ImageOps.exif_transpose(img).convert("RGB")
        cropped = ImageOps.fit(rgb_img, (size, size), method=Image.Resampling.LANCZOS)
        out = BytesIO()
        cropped.save(out, format="PNG", optimize=True)
    b64 = base64.b64encode(out.getvalue()).decode("ascii")
    return f"data:image/png;base64,{b64}"


def _decode_safe_photo_png(data_uri: str, circular: bool = False) -> BytesIO | None:
    if not data_uri or not _SAFE_DATA_URI_RE.match(data_uri):
        return None
    try:
        _, b64_part = data_uri.split(",", 1)
        raw = base64.b64decode(b64_part, validate=True)
        with Image.open(BytesIO(raw)) as img:
            rgba = img.convert("RGBA")
            if circular:
                w, h = rgba.size
                mask = Image.new("L", (w, h), 0)
                draw = ImageDraw.Draw(mask)
                draw.ellipse((0, 0, w - 1, h - 1), fill=255)
                rgba.putalpha(mask)
            buf = BytesIO()
            rgba.save(buf, format="PNG")
            buf.seek(0)
            return buf
    except Exception:
        return None


def _sec_attrs(interactive: bool, section: str, custom_id: str = "") -> str:
    if not interactive:
        return ""
    extra = f' data-custom-id="{_esc(custom_id)}"' if custom_id else ""
    return f' data-section="{_esc(section)}"{extra}'


def _edit_pill(interactive: bool, section: str, label: str = "Edit", custom_id: str = "") -> str:
    if not interactive:
        return ""
    extra = f' data-custom-id="{_esc(custom_id)}"' if custom_id else ""
    return (
        f'<button type="button" class="edit-pill" data-action="edit-section" '
        f'data-section="{_esc(section)}"{extra}>{_esc(label)}</button>'
    )


def _inline_attrs(
    interactive: bool,
    kind: str,
    *,
    field: str,
    item_id: str = "",
    idx: int | None = None,
    singleline: bool = True,
    placeholder: str = "",
) -> str:
    if not interactive:
        return ""
    parts = [
        'contenteditable="true"',
        'spellcheck="true"',
        f'data-edit-kind="{_esc(kind)}"',
        f'data-field="{_esc(field)}"',
        f'data-singleline="{"true" if singleline else "false"}"',
    ]
    if item_id:
        parts.append(f'data-id="{_esc(item_id)}"')
    if idx is not None:
        parts.append(f'data-idx="{idx}"')
    if placeholder:
        parts.append(f'data-placeholder="{_esc(placeholder)}"')
    return " " + " ".join(parts)


def _entry_date_html(
    interactive: bool,
    kind: str,
    item_id: str,
    start: Any,
    end: Any,
    current: bool = False,
    *,
    show_dates: bool = True,
) -> str:
    if not show_dates:
        return ""
    s = str(start or "").strip()
    e = str(end or "").strip()
    if not interactive:
        dates = _format_date_range(s, e, current)
        return f'<div class="entry-date">{_esc(dates)}</div>' if dates else ""

    if not s and not e and not current:
        return (
            f'<div class="entry-date is-empty">'
            f'<span class="inline-date"{_inline_attrs(True, kind, field="start_date", item_id=item_id, singleline=True, placeholder="Start")}>{_esc(s)}</span>'
            f' – '
            f'<span class="inline-date"{_inline_attrs(True, kind, field="end_date", item_id=item_id, singleline=True, placeholder="End")}>{_esc(e)}</span>'
            f"</div>"
        )
    end_span = (
        '<span class="inline-present" title="Open Experience drawer to toggle current role">Present</span>'
        if current
        else f'<span class="inline-date"{_inline_attrs(True, kind, field="end_date", item_id=item_id, singleline=True, placeholder="End")}>{_esc(e)}</span>'
    )
    start_span = (
        f'<span class="inline-date"{_inline_attrs(True, kind, field="start_date", item_id=item_id, singleline=True, placeholder="Start")}>{_esc(s)}</span>'
    )
    if not s and current:
        prefix_html = f'<span class="inline-date-range-prefix is-empty">{start_span} – </span>'
    else:
        prefix_html = f"{start_span} – "
    return f'<div class="entry-date">{prefix_html}{end_span}</div>'


def _section_layout_mode(resume: dict[str, Any], section: str) -> str:
    layouts = resume.get("settings", {}).get("section_layouts", {})
    if isinstance(layouts, dict) and layouts.get(section) == "Horizontal":
        return "Horizontal"
    return "Vertical"


def _wrap_items_container(
    items_html: str,
    *,
    horizontal: bool,
    cols_3: bool = False,
    base_cls: str = "",
) -> str:
    if not horizontal:
        return f'<div class="{base_cls}">{items_html}</div>' if base_cls else items_html
    cls_parts = [p for p in (base_cls, "items-grid-horizontal", "cols-3" if cols_3 else "") if p]
    return f'<div class="{" ".join(cls_parts)}">{items_html}</div>'


def _render_custom_section_html(
    sec: dict[str, Any],
    *,
    interactive: bool = False,
    is_single_col: bool = False,
    show_dates: bool = True,
) -> str:
    sec_id = str(sec.get("id", "")).strip()
    title = str(sec.get("title", "")).strip() or "Custom section"
    items = [
        it for it in sec.get("items", [])
        if str(it.get("heading", "")).strip() or str(it.get("description", "")).strip()
    ]
    if not items:
        return ""
    is_horiz = sec.get("layout") == "Horizontal"
    blocks: list[str] = []
    for it in items:
        iid = str(it.get("id", "")).strip()
        combo_id = f"{sec_id}|{iid}"
        heading = str(it.get("heading", "")).strip()
        sub = str(it.get("subheading", "")).strip()
        dt = str(it.get("date", "")).strip()
        desc = str(it.get("description", "")).strip()
        role_attrs = _inline_attrs(interactive, "custom", field="heading" if heading or interactive else "subheading", item_id=combo_id, singleline=True, placeholder="Heading")
        date_attrs = _inline_attrs(interactive, "custom", field="date", item_id=combo_id, singleline=True, placeholder="Date")
        sub_attrs = _inline_attrs(interactive, "custom", field="subheading", item_id=combo_id, singleline=True, placeholder="Subheading")
        desc_attrs = _inline_attrs(interactive, "custom", field="description", item_id=combo_id, singleline=False, placeholder="Description")
        show_date = show_dates and (bool(dt) or interactive)
        date_cls = "entry-date is-empty" if (interactive and not dt) else "entry-date"
        show_sub = bool((heading and sub) or (interactive and sub))
        blocks.append(
            f"""
            <div class="entry" data-item-id="{_esc(iid)}">
                <div class="entry-top">
                    <div class="entry-role"{role_attrs}>{_esc(heading or ("" if interactive else sub))}</div>
                    {f'<div class="{date_cls}"{date_attrs}>{_esc(dt)}</div>' if show_date else ''}
                </div>
                {f'<div class="entry-sub"><span class="entry-org"{sub_attrs}>{_esc(sub)}</span></div>' if show_sub else ''}
                {f'<p class="summary-text" style="margin-top:3px"{desc_attrs}>{_esc(desc) if interactive else _render_rich_text_html(desc)}</p>' if (desc or interactive) else ''}
            </div>
            """
        )
    body_html = _wrap_items_container(
        "".join(blocks),
        horizontal=is_horiz,
        cols_3=(is_single_col and len(items) >= 3),
    )
    return f"""
    <section class="resume-section"{_sec_attrs(interactive, "Custom", sec_id)}>
        {_edit_pill(interactive, "Custom", "Edit", sec_id)}
        <h2 class="section-title">{_esc(title)}</h2>
        {body_html}
    </section>
    """


def _render_section_html(
    section: str,
    resume: dict[str, Any],
    *,
    skill_style: str,
    dark_surface: bool = False,
    interactive: bool = False,
    is_single_col: bool = False,
    show_dates: bool = True,
) -> str:
    basics = resume.get("basics", {})
    summary = str(basics.get("summary", "")).strip()

    if section == "Summary" and (summary or interactive):
        return f"""
        <section class="resume-section"{_sec_attrs(interactive, "Summary")}>
            {_edit_pill(interactive, "Summary", "Edit")}
            <h2 class="section-title">Profile</h2>
            <p class="summary-text"{_inline_attrs(interactive, "basics", field="summary", singleline=False, placeholder="Click to write your professional summary...")}>{_esc(summary) if interactive else _render_rich_text_html(summary)}</p>
        </section>
        """

    if section == "Experience":
        entries = [
            e for e in resume.get("experience", [])
            if str(e.get("role", "")).strip() or str(e.get("company", "")).strip()
        ]
        if not entries:
            return ""
        items: list[str] = []
        for exp in entries:
            eid = str(exp.get("id", "")).strip()
            role = str(exp.get("role", "")).strip()
            company = str(exp.get("company", "")).strip()
            loc = str(exp.get("location", "")).strip()
            dates_html = _entry_date_html(
                interactive, "exp", eid, exp.get("start_date", ""), exp.get("end_date", ""), bool(exp.get("current")), show_dates=show_dates
            )
            bullets = _clean_bullets(exp.get("bullets", []))
            bullets_html = (
                "<ul class='bullet-list'>"
                + "".join(
                    f"<li{_inline_attrs(interactive, 'exp', field='bullet', item_id=eid, idx=b_idx, singleline=True, placeholder='Describe an impact...')}>{_esc(b) if interactive else _render_rich_text_html(b)}</li>"
                    for b_idx, b in enumerate(bullets)
                )
                + "</ul>"
                if bullets
                else ""
            )
            display_role = role if interactive else (role or company)
            show_company = bool(company) if interactive else bool(role and company)
            loc_cls = "entry-loc is-empty" if (interactive and not loc) else "entry-loc"
            items.append(
                f"""
                <div class="entry timeline-entry" data-item-id="{_esc(eid)}">
                    <div class="entry-top">
                        <div class="entry-role"{_inline_attrs(interactive, "exp", field="role", item_id=eid, singleline=True, placeholder="Job title")}>{_esc(display_role)}</div>
                        {dates_html}
                    </div>
                    <div class="entry-sub">
                        {f'<span class="entry-org"{_inline_attrs(interactive, "exp", field="company", item_id=eid, singleline=True, placeholder="Company")}>{_esc(company)}</span>' if (show_company or interactive) else ''}
                        {f'<span class="{loc_cls}"{_inline_attrs(interactive, "exp", field="location", item_id=eid, singleline=True, placeholder="Location")}>{_esc(loc)}</span>' if (loc or interactive) else ''}
                    </div>
                    {bullets_html}
                </div>
                """
            )
        return f"""
        <section class="resume-section"{_sec_attrs(interactive, "Experience")}>
            {_edit_pill(interactive, "Experience", "Edit / + Role")}
            <h2 class="section-title">Work experience</h2>
            {"".join(items)}
        </section>
        """

    if section == "Projects":
        entries = [p for p in resume.get("projects", []) if str(p.get("name", "")).strip()]
        if not entries:
            return ""
        items = []
        for proj in entries:
            pid = str(proj.get("id", "")).strip()
            name = str(proj.get("name", "")).strip()
            stack = str(proj.get("stack", "")).strip()
            link = str(proj.get("link", "")).strip()
            dt = str(proj.get("date", "")).strip()
            bullets = _clean_bullets(proj.get("bullets", []))
            bullets_html = (
                "<ul class='bullet-list'>"
                + "".join(
                    f"<li{_inline_attrs(interactive, 'proj', field='bullet', item_id=pid, idx=b_idx, singleline=True, placeholder='Project highlight...')}>{_esc(b) if interactive else _render_rich_text_html(b)}</li>"
                    for b_idx, b in enumerate(bullets)
                )
                + "</ul>"
                if bullets
                else ""
            )
            meta_parts = [p for p in (stack, link) if p]
            if interactive:
                sub_html = (
                    f'<div class="entry-sub"><span class="entry-org"{_inline_attrs(True, "proj", field="stack", item_id=pid, singleline=True, placeholder="Tech stack")}>{_esc(stack)}</span>'
                    + (f'<span class="entry-loc"{_inline_attrs(True, "proj", field="link", item_id=pid, singleline=True, placeholder="Link")}>{_esc(link)}</span>' if link else "")
                    + "</div>"
                )
            elif meta_parts:
                proj_href = _link_href("project", link) if link else ""
                link_html = (
                    f'<a class="resume-link" href="{_esc(proj_href)}" target="_blank" rel="noopener noreferrer">{_esc(_display_link_text(link))}</a>'
                    if proj_href
                    else _esc(link)
                )
                joined = " · ".join(p for p in (_esc(stack) if stack else "", link_html if link else "") if p)
                sub_html = f'<div class="entry-sub"><span class="entry-org">{joined}</span></div>'
            else:
                sub_html = ""

            show_proj_date = show_dates and (bool(dt) or interactive)
            proj_date_cls = "entry-date is-empty" if (interactive and not dt) else "entry-date"
            items.append(
                f"""
                <div class="entry" data-item-id="{_esc(pid)}">
                    <div class="entry-top">
                        <div class="entry-role"{_inline_attrs(interactive, "proj", field="name", item_id=pid, singleline=True, placeholder="Project name")}>{_esc(name)}</div>
                        {f'<div class="{proj_date_cls}"{_inline_attrs(interactive, "proj", field="date", item_id=pid, singleline=True, placeholder="Year")}>{_esc(dt)}</div>' if show_proj_date else ''}
                    </div>
                    {sub_html}
                    {bullets_html}
                </div>
                """
            )
        proj_body = _wrap_items_container(
            "".join(items),
            horizontal=(_section_layout_mode(resume, "Projects") == "Horizontal"),
            cols_3=False,
        )
        return f"""
        <section class="resume-section"{_sec_attrs(interactive, "Projects")}>
            {_edit_pill(interactive, "Projects", "Edit")}
            <h2 class="section-title">Personal projects</h2>
            {proj_body}
        </section>
        """

    if section == "Education":
        entries = [
            ed for ed in resume.get("education", [])
            if str(ed.get("degree", "")).strip() or str(ed.get("school", "")).strip()
        ]
        if not entries:
            return ""
        items = []
        for ed in entries:
            edid = str(ed.get("id", "")).strip()
            degree = str(ed.get("degree", "")).strip()
            school = str(ed.get("school", "")).strip()
            loc = str(ed.get("location", "")).strip()
            dates_html = _entry_date_html(interactive, "edu", edid, ed.get("start_date", ""), ed.get("end_date", ""), False, show_dates=show_dates)
            gpa = str(ed.get("gpa", "")).strip()
            highlights = str(ed.get("highlights", "")).strip()
            sub_parts = [p for p in (school, loc) if p]
            extra = [p for p in (f"GPA: {gpa}" if gpa else "", highlights) if p]
            if interactive:
                edu_loc_cls = "entry-loc is-empty" if not loc else "entry-loc"
                sub_html = (
                    f'<div class="entry-sub">'
                    f'<span class="entry-org"{_inline_attrs(True, "edu", field="school", item_id=edid, singleline=True, placeholder="School / University")}>{_esc(school)}</span>'
                    f'<span class="{edu_loc_cls}"{_inline_attrs(True, "edu", field="location", item_id=edid, singleline=True, placeholder="Location")}>{_esc(loc)}</span>'
                    f"</div>"
                )
                extra_html = (
                    f'<div class="edu-extra">'
                    + (f'<span>GPA: {_esc(gpa)} · </span>' if gpa else "")
                    + f'<span{_inline_attrs(True, "edu", field="highlights", item_id=edid, singleline=True, placeholder="Honors, coursework...")}>{_esc(highlights)}</span>'
                    + "</div>"
                    if (gpa or highlights)
                    else ""
                )
            else:
                sub_html = f'<div class="entry-sub"><span class="entry-org">{_esc(", ".join(sub_parts))}</span></div>' if (degree and sub_parts) else ""
                extra_html = f'<div class="edu-extra">{_esc(" · ".join(extra))}</div>' if extra else ""

            items.append(
                f"""
                <div class="entry" data-item-id="{_esc(edid)}">
                    <div class="entry-top">
                        <div class="entry-role"{_inline_attrs(interactive, "edu", field="degree", item_id=edid, singleline=True, placeholder="Degree / program")}>{_esc(degree if interactive else (degree or school))}</div>
                        {dates_html}
                    </div>
                    {sub_html}
                    {extra_html}
                </div>
                """
            )
        edu_body = _wrap_items_container(
            "".join(items),
            horizontal=(_section_layout_mode(resume, "Education") == "Horizontal"),
            cols_3=False,
        )
        return f"""
        <section class="resume-section"{_sec_attrs(interactive, "Education")}>
            {_edit_pill(interactive, "Education", "Edit")}
            <h2 class="section-title">Education</h2>
            {edu_body}
        </section>
        """

    if section == "Volunteering":
        entries = [
            v for v in resume.get("volunteering", [])
            if str(v.get("role", "")).strip() or str(v.get("organization", "")).strip()
        ]
        if not entries:
            return ""
        items = []
        for vol in entries:
            vid = str(vol.get("id", "")).strip()
            role = str(vol.get("role", "")).strip()
            org = str(vol.get("organization", "")).strip()
            dates_html = _entry_date_html(interactive, "vol", vid, vol.get("start_date", ""), vol.get("end_date", ""), False, show_dates=show_dates)
            desc = str(vol.get("description", "")).strip()
            items.append(
                f"""
                <div class="entry" data-item-id="{_esc(vid)}">
                    <div class="entry-top">
                        <div class="entry-role"{_inline_attrs(interactive, "vol", field="role", item_id=vid, singleline=True, placeholder="Role")}>{_esc(role if interactive else (role or org))}</div>
                        {dates_html}
                    </div>
                    {f'<div class="entry-sub"><span class="entry-org"{_inline_attrs(interactive, "vol", field="organization", item_id=vid, singleline=True, placeholder="Organization")}>{_esc(org)}</span></div>' if ((role and org) or interactive) else ''}
                    {f'<p class="summary-text" style="margin-top:3px"{_inline_attrs(interactive, "vol", field="description", item_id=vid, singleline=False, placeholder="Impact...")}>{_esc(desc) if interactive else _render_rich_text_html(desc)}</p>' if (desc or interactive) else ''}
                </div>
                """
            )
        vol_body = _wrap_items_container(
            "".join(items),
            horizontal=(_section_layout_mode(resume, "Volunteering") == "Horizontal"),
            cols_3=False,
        )
        return f"""
        <section class="resume-section"{_sec_attrs(interactive, "Volunteering")}>
            {_edit_pill(interactive, "Volunteering", "Edit")}
            <h2 class="section-title">Volunteering</h2>
            {vol_body}
        </section>
        """

    if section == "Publications":
        entries = [p for p in resume.get("publications", []) if str(p.get("title", "")).strip()]
        if not entries:
            return ""
        items = []
        for pub in entries:
            pbid = str(pub.get("id", "")).strip()
            title = str(pub.get("title", "")).strip()
            venue = str(pub.get("venue", "")).strip()
            dt = str(pub.get("date", "")).strip()
            link = str(pub.get("link", "")).strip()
            sub = " · ".join(p for p in (venue, link) if p)
            if interactive:
                sub_html = f'<div class="entry-sub"><span class="entry-org"{_inline_attrs(True, "pub", field="venue", item_id=pbid, singleline=True, placeholder="Venue")}>{_esc(venue)}</span></div>'
            elif sub:
                pub_href = _link_href("publication", link) if link else ""
                link_html = (
                    f'<a class="resume-link" href="{_esc(pub_href)}" target="_blank" rel="noopener noreferrer">{_esc(_display_link_text(link))}</a>'
                    if pub_href
                    else _esc(link)
                )
                joined = " · ".join(p for p in (_esc(venue) if venue else "", link_html if link else "") if p)
                sub_html = f'<div class="entry-sub"><span class="entry-org">{joined}</span></div>'
            else:
                sub_html = ""
            show_pub_date = show_dates and (bool(dt) or interactive)
            pub_date_cls = "entry-date is-empty" if (interactive and not dt) else "entry-date"
            items.append(
                f"""
                <div class="entry" data-item-id="{_esc(pbid)}">
                    <div class="entry-top">
                        <div class="entry-role"{_inline_attrs(interactive, "pub", field="title", item_id=pbid, singleline=True, placeholder="Title")}>{_esc(title)}</div>
                        {f'<div class="{pub_date_cls}"{_inline_attrs(interactive, "pub", field="date", item_id=pbid, singleline=True, placeholder="Year")}>{_esc(dt)}</div>' if show_pub_date else ''}
                    </div>
                    {sub_html}
                </div>
                """
            )
        pub_body = _wrap_items_container(
            "".join(items),
            horizontal=(_section_layout_mode(resume, "Publications") == "Horizontal"),
            cols_3=False,
        )
        return f"""
        <section class="resume-section"{_sec_attrs(interactive, "Publications")}>
            {_edit_pill(interactive, "Publications", "Edit")}
            <h2 class="section-title">Publications</h2>
            {pub_body}
        </section>
        """

    if section == "Skills":
        entries = [
            s for s in resume.get("skills", [])
            if str(s.get("category", "")).strip() or str(s.get("items", "")).strip()
        ]
        if not entries:
            return ""
        rows: list[str] = []
        for sk in entries:
            cat = str(sk.get("category", "")).strip()
            items_str = str(sk.get("items", "")).strip()
            level = max(1, min(5, int(sk.get("level", 4)))) if str(sk.get("level", "")).isdigit() else 4
            tokens = [tok.strip() for tok in items_str.split(",") if tok.strip()]

            if skill_style == "Pills" and tokens:
                pills_html = "".join(f'<span class="skill-chip">{_esc(t)}</span>' for t in tokens)
                rows.append(
                    f"""
                    <div class="skill-group">
                        {f'<div class="skill-cat">{_esc(cat)}</div>' if cat else ''}
                        <div class="skill-chips">{pills_html}</div>
                    </div>
                    """
                )
            elif skill_style == "Bars":
                pct = level * 20
                rows.append(
                    f"""
                    <div class="skill-group">
                        <div class="skill-bar-head">
                            <span class="skill-cat">{_esc(cat or items_str)}</span>
                            <span class="skill-lvl">{level}/5</span>
                        </div>
                        <div class="skill-track"><div class="skill-fill" style="width:{pct}%"></div></div>
                        {f'<div class="skill-sub">{_esc(items_str)}</div>' if cat and items_str else ''}
                    </div>
                    """
                )
            elif skill_style == "Dots":
                dots_html = "".join(f'<span class="dot {"filled" if i < level else ""}"></span>' for i in range(5))
                rows.append(
                    f"""
                    <div class="skill-group">
                        <div class="skill-bar-head">
                            <span class="skill-cat">{_esc(cat or items_str)}</span>
                            <div class="lang-dots">{dots_html}</div>
                        </div>
                        {f'<div class="skill-sub">{_esc(items_str)}</div>' if cat and items_str else ''}
                    </div>
                    """
                )
            else:
                rows.append(
                    f"""
                    <div class="skill-line">
                        {f'<strong>{_esc(cat)}:</strong> ' if cat else ''}{_esc(items_str)}
                    </div>
                    """
                )
        skills_horiz = _section_layout_mode(resume, "Skills") == "Horizontal"
        skills_cls = " ".join(
            p for p in (
                "skills-wrap",
                "dark-surface" if dark_surface else "",
                "items-grid-horizontal" if skills_horiz else "",
                "cols-3" if (skills_horiz and is_single_col and len(entries) >= 3) else "",
            ) if p
        )
        return f"""
        <section class="resume-section"{_sec_attrs(interactive, "Skills")}>
            {_edit_pill(interactive, "Skills", "Edit")}
            <h2 class="section-title">Skills</h2>
            <div class="{skills_cls}">{"".join(rows)}</div>
        </section>
        """

    if section == "Achievements":
        entries = [
            a for a in resume.get("achievements", [])
            if str(a.get("title", "")).strip() or str(a.get("detail", "")).strip()
        ]
        if not entries:
            return ""
        items = []
        for ach in entries:
            aid = str(ach.get("id", "")).strip()
            title = str(ach.get("title", "")).strip()
            detail = str(ach.get("detail", "")).strip()
            items.append(
                f"""
                <div class="ach-card" data-item-id="{_esc(aid)}">
                    <div class="ach-title"{_inline_attrs(interactive, "ach", field="title", item_id=aid, singleline=True, placeholder="Achievement")}>{_esc(title) if interactive else _render_rich_text_html(title)}</div>
                    {f'<div class="ach-detail"{_inline_attrs(interactive, "ach", field="detail", item_id=aid, singleline=False, placeholder="Detail")}>{_esc(detail) if interactive else _render_rich_text_html(detail)}</div>' if (detail or interactive) else ''}
                </div>
                """
            )
        ach_horiz = _section_layout_mode(resume, "Achievements") == "Horizontal"
        ach_cls = " ".join(
            p for p in (
                "ach-list",
                "items-grid-horizontal" if ach_horiz else "",
                "cols-3" if (ach_horiz and is_single_col and len(entries) >= 3) else "",
            ) if p
        )
        return f"""
        <section class="resume-section"{_sec_attrs(interactive, "Achievements")}>
            {_edit_pill(interactive, "Achievements", "Edit")}
            <h2 class="section-title">Achievements</h2>
            <div class="{ach_cls}">{"".join(items)}</div>
        </section>
        """

    if section == "Languages":
        entries = [l for l in resume.get("languages", []) if str(l.get("language", "")).strip()]
        if not entries:
            return ""
        items = []
        for lang in entries:
            lname = str(lang.get("language", "")).strip()
            lvl_label = str(lang.get("level", "Professional Working"))
            dots_filled = LANGUAGE_LEVELS.get(lvl_label, 3)
            dots_html = "".join(
                f'<span class="dot {"filled" if i < dots_filled else ""}"></span>' for i in range(5)
            )
            items.append(
                f"""
                <div class="lang-row">
                    <div>
                        <div class="lang-name">{_esc(lname)}</div>
                        <div class="lang-level">{_esc(lvl_label)}</div>
                    </div>
                    <div class="lang-dots">{dots_html}</div>
                </div>
                """
            )
        lang_horiz = _section_layout_mode(resume, "Languages") == "Horizontal"
        lang_cls = " ".join(
            p for p in (
                "lang-list",
                "items-grid-horizontal" if lang_horiz else "",
                "cols-3" if (lang_horiz and is_single_col and len(entries) >= 3) else "",
            ) if p
        )
        return f"""
        <section class="resume-section"{_sec_attrs(interactive, "Languages")}>
            {_edit_pill(interactive, "Languages", "Edit")}
            <h2 class="section-title">Languages</h2>
            <div class="{lang_cls}">{"".join(items)}</div>
        </section>
        """

    if section == "Certifications":
        entries = [c for c in resume.get("certifications", []) if str(c.get("name", "")).strip()]
        if not entries:
            return ""
        items = []
        for cert in entries:
            cid = str(cert.get("id", "")).strip()
            cname = str(cert.get("name", "")).strip()
            issuer = str(cert.get("issuer", "")).strip()
            cdate = str(cert.get("date", "")).strip() if show_dates else ""
            sub = " · ".join(p for p in (issuer, cdate) if p)
            items.append(
                f"""
                <div class="cert-item" data-item-id="{_esc(cid)}">
                    <div class="cert-name"{_inline_attrs(interactive, "cert", field="name", item_id=cid, singleline=True, placeholder="Certificate")}>{_esc(cname) if interactive else _render_rich_text_html(cname)}</div>
                    {f'<div class="cert-sub">{_render_rich_text_html(sub)}</div>' if sub else ''}
                </div>
                """
            )
        certs_horiz = _section_layout_mode(resume, "Certifications") == "Horizontal"
        certs_body = _wrap_items_container(
            "".join(items),
            horizontal=certs_horiz,
            cols_3=(is_single_col and len(entries) >= 3),
            base_cls="cert-list" if certs_horiz else "",
        )
        return f"""
        <section class="resume-section"{_sec_attrs(interactive, "Certifications")}>
            {_edit_pill(interactive, "Certifications", "Edit")}
            <h2 class="section-title">Certificates</h2>
            {certs_body}
        </section>
        """

    if section == "Interests":
        raw_int = str(resume.get("interests", "")).strip()
        if not raw_int:
            return ""
        tags = [t.strip() for t in raw_int.split(",") if t.strip()]
        tags_html = "".join(f'<span class="interest-tag">{_esc(t)}</span>' for t in tags)
        return f"""
        <section class="resume-section"{_sec_attrs(interactive, "Interests")}>
            {_edit_pill(interactive, "Interests", "Edit")}
            <h2 class="section-title">Interests</h2>
            <div class="interests-wrap">{tags_html}</div>
        </section>
        """

    return ""


def _ordered_for_template(section_order: list[str], template: str) -> list[str]:
    if template == "Functional":
        priority = ["Summary", "Skills", "Achievements", "Experience", "Projects", "Education"]
        return [s for s in priority if s in section_order] + [s for s in section_order if s not in priority]
    return section_order


def _build_resume_document(
    resume: dict[str, Any],
    *,
    standalone: bool = True,
    compact_preview: bool = False,
    interactive: bool = False,
    shadow_dom: bool = False,
) -> tuple[str, str, str]:
    """Build sheet inner markup, stylesheet, and optional Google Font URL."""
    basics = resume.get("basics", {})
    settings = resume.get("settings", {})
    template = str(settings.get("template", "Modern"))
    accent = sanitize_hex_color(settings.get("accent_color"), "#EAB308")
    secondary = sanitize_hex_color(settings.get("secondary_color"), "#09090B")
    accent_rgb = _hex_to_rgb(accent)
    accent_soft = _rgb_hex(_tint_rgb(accent_rgb, 0.90))
    accent_dark = _rgb_hex(_tint_rgb(accent_rgb, -0.45 if _is_light_color(accent_rgb) else -0.35))
    accent_ink = accent_dark if _is_light_color(accent_rgb) else accent
    accent_on_accent = "#09090b" if _is_light_color(accent_rgb) else "#ffffff"
    sidebar_bg = secondary if template == "Creative" else _rgb_hex(_tint_rgb(accent_rgb, -0.45))

    font_key = str(settings.get("font_family", "Ubuntu"))
    font_stack, google_font_url = _FONT_CSS_MAP.get(font_key, _FONT_CSS_MAP["Ubuntu"])
    font_scale = _FONT_SCALE_MULT.get(str(settings.get("font_scale", "Standard")), 1.0)
    line_height = _LINE_HEIGHT_MAP.get(str(settings.get("line_spacing", "Normal")), 1.45)
    pad_px = _MARGIN_PX_MAP.get(str(settings.get("page_margins", "Normal")), 30)
    grid_cols_css, _ = _SIDEBAR_RATIO_MAP.get(str(settings.get("sidebar_ratio", "Balanced (38%)")), ("1.63fr 1fr", 0.38))
    if template == "Hybrid":
        grid_cols_css = "1.2fr 1fr"

    page_size = str(settings.get("page_size", "A4"))
    layout_mode = "Single-column" if template == "Simple ATS" else str(settings.get("layout_mode", "Two-column"))
    skill_style = str(settings.get("skill_style", "Pills"))
    show_photo = bool(settings.get("show_photo", True))
    show_dates = bool(settings.get("show_dates", True))
    hidden = set(settings.get("hidden_sections", []))
    raw_order = [s for s in (settings.get("section_order") or DEFAULT_SECTION_ORDER) if s not in hidden]
    section_order = _ordered_for_template(raw_order, template)
    custom_sections = resume.get("custom_sections", [])

    raw_full_name = str(basics.get("full_name", "")).strip()
    full_name = raw_full_name if interactive else (raw_full_name or "Your Name")
    headline = str(basics.get("headline", "")).strip()
    contacts = _contact_items_labeled(basics)
    photo_uri = str(basics.get("photo_base64", "")).strip()
    has_valid_photo = bool(photo_uri and _SAFE_DATA_URI_RE.match(photo_uri))

    avatar_html = ""
    if show_photo and template != "Simple ATS":
        if has_valid_photo:
            avatar_html = f'<div class="avatar-ring"><img src="{photo_uri}" alt="Profile photo" class="avatar-img" /></div>'
        else:
            avatar_html = f'<div class="avatar-ring"><div class="avatar-initials">{_esc(_initials(full_name or "YN"))}</div></div>'

    def _render_contact(kind: str, raw_val: str) -> str:
        disp = _display_link_text(raw_val) if kind in ("website", "linkedin", "github") else raw_val
        href = "" if interactive else _link_href(kind, raw_val)
        label_html = (
            f'<a class="resume-link" href="{_esc(href)}" target="_blank" rel="noopener noreferrer">{_esc(disp)}</a>'
            if href
            else f"<span>{_esc(disp)}</span>"
        )
        return f'<div class="contact-item"><span class="contact-ico">{_SVG_ICONS[kind]}</span>{label_html}</div>'

    contacts_html = "".join(_render_contact(k, v) for k, v in contacts)
    if interactive and not contacts_html:
        contacts_html = '<div class="contact-item contact-placeholder">Click to add email, phone, location &amp; links</div>'

    is_single_col = layout_mode == "Single-column"
    main_custom_html = "".join(
        _render_custom_section_html(cs, interactive=interactive, is_single_col=is_single_col, show_dates=show_dates)
        for cs in custom_sections
        if cs.get("placement") != "Side"
    )
    side_custom_html = "".join(
        _render_custom_section_html(cs, interactive=interactive, is_single_col=is_single_col, show_dates=show_dates)
        for cs in custom_sections
        if cs.get("placement") == "Side"
    )

    name_attrs = _inline_attrs(interactive, "basics", field="full_name", singleline=True, placeholder="Your Name")
    hl_attrs = _inline_attrs(interactive, "basics", field="headline", singleline=True, placeholder="Target job title / headline")
    basics_attrs = _sec_attrs(interactive, "Basics")
    basics_pill = _edit_pill(interactive, "Basics", "Edit header")

    page_width = "210mm" if page_size == "A4" else "8.5in"
    min_height = "297mm" if page_size == "A4" else "11in"

    if layout_mode == "Single-column":
        all_html = "".join(
            _render_section_html(
                s, resume, skill_style=skill_style, interactive=interactive, is_single_col=True, show_dates=show_dates
            )
            for s in section_order
        ) + main_custom_html + side_custom_html

        header_cls = "modern-banner" if template in ("Modern", "Tech") else "ats-header"
        name_cls = "candidate-name light" if template in ("Modern", "Tech") else "candidate-name"
        hl_cls = "candidate-headline banner-hl" if template in ("Modern", "Tech") else "candidate-headline"
        contacts_cls = "banner-contacts" if template in ("Modern", "Tech") else "ats-contacts"

        sheet_inner = f"""
        <header class="{header_cls}"{basics_attrs}>
            {basics_pill}
            <div class="banner-top">
                {avatar_html}
                <div class="banner-title">
                    <h1 class="{name_cls}"{name_attrs}>{_esc(full_name)}</h1>
                    {f'<div class="{hl_cls}"{hl_attrs}>{_esc(headline)}</div>' if (headline or interactive) else ''}
                </div>
            </div>
            {f'<div class="{contacts_cls}">{contacts_html}</div>' if contacts_html else ''}
        </header>
        <main class="ats-body">
            {all_html}
        </main>
        """
    elif template == "Creative":
        sidebar_sections = "".join(
            _render_section_html(s, resume, skill_style=skill_style, dark_surface=True, interactive=interactive, show_dates=show_dates)
            for s in section_order
            if s in SIDE_COLUMN_SECTIONS
        ) + side_custom_html
        main_sections = "".join(
            _render_section_html(s, resume, skill_style=skill_style, interactive=interactive, show_dates=show_dates)
            for s in section_order
            if s in MAIN_COLUMN_SECTIONS
        ) + main_custom_html
        sheet_inner = f"""
        <div class="novo-sidebar-grid">
            <aside class="novo-left-rail">
                <div class="rail-identity"{basics_attrs}>
                    {_edit_pill(interactive, "Basics", "Edit profile")}
                    {avatar_html}
                    <h1 class="candidate-name light"{name_attrs}>{_esc(full_name)}</h1>
                    {f'<div class="candidate-headline light"{hl_attrs}>{_esc(headline)}</div>' if (headline or interactive) else ''}
                </div>
                {f'<div class="rail-contacts"{basics_attrs}>{contacts_html}</div>' if contacts_html else ''}
                {sidebar_sections}
            </aside>
            <main class="novo-right-main">
                {main_sections}
            </main>
        </div>
        """
    elif template in ("Executive", "Minimalist", "Hybrid"):
        main_sections = "".join(
            _render_section_html(s, resume, skill_style=skill_style, interactive=interactive, show_dates=show_dates)
            for s in section_order
            if s in MAIN_COLUMN_SECTIONS
        ) + main_custom_html
        side_sections = "".join(
            _render_section_html(s, resume, skill_style=skill_style, interactive=interactive, show_dates=show_dates)
            for s in section_order
            if s in SIDE_COLUMN_SECTIONS
        ) + side_custom_html
        header_mod = "minimal-header" if template == "Minimalist" else "exec-header"
        sheet_inner = f"""
        <header class="{header_mod}"{basics_attrs}>
            {basics_pill}
            <div class="exec-id">
                {avatar_html}
                <div>
                    <h1 class="candidate-name"{name_attrs}>{_esc(full_name)}</h1>
                    {f'<div class="candidate-headline"{hl_attrs}>{_esc(headline)}</div>' if (headline or interactive) else ''}
                </div>
            </div>
            {f'<div class="exec-contacts">{contacts_html}</div>' if contacts_html else ''}
        </header>
        <div class="novo-two-col">
            <main class="col-main">{main_sections}</main>
            <aside class="col-side {'clean-side' if template == 'Minimalist' else 'tinted'}">{side_sections}</aside>
        </div>
        """
    else:
        # Modern, Tech, Functional -> Dark banner header + 2-column body
        main_sections = "".join(
            _render_section_html(s, resume, skill_style=skill_style, interactive=interactive, show_dates=show_dates)
            for s in section_order
            if s in MAIN_COLUMN_SECTIONS
        ) + main_custom_html
        side_sections = "".join(
            _render_section_html(s, resume, skill_style=skill_style, interactive=interactive, show_dates=show_dates)
            for s in section_order
            if s in SIDE_COLUMN_SECTIONS
        ) + side_custom_html

        if template == "Functional":
            top_focus = "".join(
                _render_section_html(
                    s, resume, skill_style=skill_style, interactive=interactive, is_single_col=True, show_dates=show_dates
                )
                for s in section_order
                if s in ("Summary", "Skills", "Achievements")
            )
            rest_main = "".join(
                _render_section_html(s, resume, skill_style=skill_style, interactive=interactive, show_dates=show_dates)
                for s in section_order
                if s in ("Experience", "Projects", "Education", "Volunteering", "Publications")
            ) + main_custom_html
            rest_side = "".join(
                _render_section_html(s, resume, skill_style=skill_style, interactive=interactive, show_dates=show_dates)
                for s in section_order
                if s in ("Languages", "Certifications", "Interests")
            ) + side_custom_html
            body_markup = f"""
            <div class="func-focus">{top_focus}</div>
            <div class="novo-two-col">
                <main class="col-main">{rest_main}</main>
                <aside class="col-side tinted">{rest_side}</aside>
            </div>
            """
        else:
            body_markup = f"""
            <div class="novo-two-col">
                <main class="col-main">{main_sections}</main>
                <aside class="col-side tinted">{side_sections}</aside>
            </div>
            """

        banner_cls = "modern-banner tech-banner" if template == "Tech" else "modern-banner"
        sheet_inner = f"""
        <header class="{banner_cls}"{basics_attrs}>
            {basics_pill}
            <div class="banner-top">
                {avatar_html}
                <div class="banner-title">
                    <h1 class="candidate-name light"{name_attrs}>{_esc(full_name)}</h1>
                    {f'<div class="candidate-headline banner-hl"{hl_attrs}>{_esc(headline)}</div>' if (headline or interactive) else ''}
                </div>
            </div>
            {f'<div class="banner-contacts">{contacts_html}</div>' if contacts_html else ''}
        </header>
        {body_markup}
        """

    base_px = round(11.5 * font_scale, 2)
    scale_wrap_css = (
        "transform: scale(0.54); transform-origin: top center; margin-bottom: -44%;"
        if compact_preview
        else ""
    )
    vars_selector = ":host, .canvas-host" if shadow_dom else ":root"
    root_selector = ".canvas-host" if shadow_dom else "body"
    root_bg = "transparent" if shadow_dom else ("#e8edf3" if standalone else "#ffffff")
    root_pad = "6px 4px 18px 4px" if shadow_dom else ("12px 8px" if standalone and not compact_preview else "4px")
    font_import_css = f'@import url("{google_font_url}");\n' if (shadow_dom and google_font_url) else ""

    interactive_css = ""
    if interactive:
        interactive_css = """
        [data-section] {
            position: relative;
            border-radius: 6px;
            transition: box-shadow 0.14s ease, background-color 0.14s ease;
        }
        [data-section]:hover {
            box-shadow: 0 0 0 1.5px var(--accent);
        }
        .modern-banner[data-section]:hover,
        .rail-identity[data-section]:hover,
        .rail-contacts[data-section]:hover,
        .novo-left-rail [data-section]:hover {
            box-shadow: 0 0 0 1.5px rgba(255, 255, 255, 0.72);
        }
        .edit-pill {
            position: absolute;
            top: 4px;
            right: 6px;
            z-index: 6;
            background: #0f172a;
            color: #ffffff;
            border: 1px solid rgba(255, 255, 255, 0.28);
            border-radius: 999px;
            padding: 2px 9px;
            font-family: inherit;
            font-size: 10.5px;
            font-weight: 600;
            line-height: 1.5;
            cursor: pointer;
            opacity: 0;
            box-shadow: 0 2px 8px rgba(15, 23, 42, 0.22);
            transition: opacity 0.14s ease, transform 0.12s ease, background-color 0.12s ease;
        }
        .header-pill { top: 8px; right: 10px; }
        [data-section]:hover > .edit-pill,
        [data-section]:focus-within > .edit-pill,
        .edit-pill:focus-visible {
            opacity: 1;
        }
        .edit-pill:hover {
            background: var(--accent);
            color: var(--accent-on-accent);
            transform: translateY(-1px);
        }
        [data-section] .section-title,
        .contact-item,
        .avatar-ring,
        .skill-chip,
        .lang-row {
            cursor: pointer;
        }
        [contenteditable="true"] {
            cursor: text;
            border-radius: 3px;
            outline: none;
            transition: background-color 0.12s ease, box-shadow 0.12s ease;
        }
        [contenteditable="true"]:hover {
            background-color: rgba(15, 118, 110, 0.08);
        }
        .modern-banner [contenteditable="true"]:hover,
        .novo-left-rail [contenteditable="true"]:hover {
            background-color: rgba(255, 255, 255, 0.14);
        }
        [contenteditable="true"]:focus {
            background-color: rgba(15, 118, 110, 0.09);
            box-shadow: 0 0 0 1.5px var(--accent);
        }
        .modern-banner [contenteditable="true"]:focus,
        .novo-left-rail [contenteditable="true"]:focus {
            background-color: rgba(255, 255, 255, 0.18);
            box-shadow: 0 0 0 1.5px #ffffff;
        }
        [contenteditable="true"]:empty::before {
            content: attr(data-placeholder);
            opacity: 0.55;
            font-style: italic;
        }
        .inline-date { display: inline-block; min-width: 18px; }
        .inline-present { cursor: pointer; }
        .entry-date.is-empty,
        .inline-date-range-prefix.is-empty,
        .entry-loc.is-empty {
            display: none;
        }
        .entry:hover .entry-date.is-empty,
        .entry:focus-within .entry-date.is-empty,
        .entry:hover .entry-loc.is-empty,
        .entry:focus-within .entry-loc.is-empty {
            display: inline-block;
        }
        .entry:hover .inline-date-range-prefix.is-empty,
        .entry:focus-within .inline-date-range-prefix.is-empty {
            display: inline;
        }
        .contact-placeholder { opacity: 0.72; font-style: italic; }
        .resume-sheet.is-multipaged {
            background: transparent;
            box-shadow: none;
            border-radius: 0;
            overflow: visible;
        }
        .resume-sheet.is-multipaged > header,
        .resume-sheet.is-multipaged > .ats-body,
        .resume-sheet.is-multipaged > .func-focus,
        .resume-sheet.is-multipaged > .novo-two-col,
        .resume-sheet.is-multipaged > .novo-sidebar-grid {
            position: relative;
            z-index: 1;
        }
        .resume-sheet.is-multipaged > header:first-child {
            border-top-left-radius: 5px;
            border-top-right-radius: 5px;
        }
        .resume-sheet.is-multipaged > .novo-sidebar-grid > .novo-left-rail {
            border-top-left-radius: 5px;
        }
        .page-shadows {
            position: absolute;
            inset: 0;
            pointer-events: none;
            z-index: 0;
        }
        .page-card-shadow {
            position: absolute;
            left: 0;
            right: 0;
            background: #ffffff;
            border-radius: 5px;
            box-shadow: 0 10px 28px rgba(15, 23, 42, 0.14), 0 0 0 1px rgba(15, 23, 42, 0.06);
            pointer-events: none;
        }
        .page-guides {
            position: absolute;
            inset: 0;
            pointer-events: none;
            user-select: none;
            z-index: 20;
        }
        .page-split-gap {
            position: absolute;
            left: -6px;
            right: -6px;
            background: var(--gutter-bg, #09090b);
            display: flex;
            align-items: center;
            justify-content: center;
        }
        .page-edge-top {
            position: absolute;
            top: 0;
            left: 6px;
            right: 6px;
            height: 1px;
            background: rgba(250, 204, 21, 0.28);
            box-shadow: 0 4px 10px rgba(0, 0, 0, 0.42);
        }
        .page-edge-bottom {
            position: absolute;
            bottom: 0;
            left: 6px;
            right: 6px;
            height: 1px;
            background: rgba(250, 204, 21, 0.28);
            box-shadow: 0 -2px 8px rgba(0, 0, 0, 0.30);
        }
        .page-split-pill {
            background: #09090b;
            color: #facc15;
            border: 1px solid rgba(250, 204, 21, 0.45);
            border-radius: 999px;
            padding: 2px 12px;
            font-size: 10px;
            font-weight: 600;
            letter-spacing: 0.03em;
            white-space: nowrap;
            box-shadow: 0 2px 6px rgba(0, 0, 0, 0.45);
        }
        .pages-horizontal-row {
            display: flex;
            flex-direction: row;
            align-items: flex-start;
            justify-content: center;
            gap: 18px;
            width: 100%;
            overflow-x: auto;
            padding: 4px 4px 10px 4px;
        }
        .pages-horizontal-row.is-overflowing {
            justify-content: flex-start;
        }
        .page-slot {
            display: flex;
            flex-direction: column;
            align-items: center;
            flex: 0 0 auto;
        }
        .page-slot-badge {
            margin-bottom: 8px;
            background: #09090b;
            color: #facc15;
            border: 1px solid rgba(250, 204, 21, 0.45);
            border-radius: 999px;
            padding: 2px 11px;
            font-size: 10.5px;
            font-weight: 600;
            letter-spacing: 0.03em;
            white-space: nowrap;
        }
        .page-slot-frame {
            position: relative;
            overflow: hidden;
            background: #ffffff;
            border-radius: 5px;
            box-shadow: 0 10px 28px rgba(15, 23, 42, 0.18), 0 0 0 1px rgba(250, 204, 21, 0.22);
        }
        .page-slot-scaler {
            transform-origin: top left;
        }
        """

    css = f"""{font_import_css}
    {vars_selector} {{
        --accent: {accent};
        --secondary: {secondary};
        --accent-soft: {accent_soft};
        --accent-dark: {accent_dark};
        --accent-ink: {accent_ink};
        --accent-on-accent: {accent_on_accent};
        --sidebar-bg: {sidebar_bg};
        --ink: #1e293b;
        --muted: #475569;
        --line: #e2e8f0;
    }}
    * {{ box-sizing: border-box; }}
    {root_selector} {{
        margin: 0;
        padding: {root_pad};
        background: {root_bg};
        color: var(--ink);
        font-family: {font_stack};
        font-size: {base_px}px;
        line-height: {line_height};
        -webkit-font-smoothing: antialiased;
    }}
    .page-wrapper {{
        display: flex;
        justify-content: center;
    }}
    .resume-sheet {{
        position: relative;
        display: flex;
        flex-direction: column;
        width: 100%;
        max-width: {page_width};
        min-height: {min_height};
        background: #ffffff;
        box-shadow: 0 10px 28px rgba(15, 23, 42, 0.14);
        border-radius: 4px;
        overflow: hidden;
        {scale_wrap_css}
    }}

    /* Avatar */
    .avatar-ring {{
        flex-shrink: 0;
        width: 70px;
        height: 70px;
        border-radius: 50%;
        border: 2.5px solid var(--accent);
        background: var(--accent-soft);
        display: flex;
        align-items: center;
        justify-content: center;
        overflow: hidden;
    }}
    .avatar-img {{ width: 100%; height: 100%; object-fit: cover; }}
    .avatar-initials {{
        font-size: 22px;
        font-weight: 700;
        color: var(--accent-dark);
        letter-spacing: 0.04em;
    }}

    /* Headers */
    .modern-banner {{
        background: var(--secondary);
        color: #f8fafc;
        padding: {max(18, pad_px - 6)}px {pad_px}px {max(14, pad_px - 10)}px {pad_px}px;
        border-bottom: 4px solid var(--accent);
    }}
    .tech-banner {{
        border-bottom: 4px solid var(--accent);
        background: linear-gradient(135deg, var(--secondary) 0%, #0f172a 100%);
    }}
    .banner-top {{ display: flex; align-items: center; gap: 18px; }}
    .candidate-name {{
        margin: 0;
        font-size: {round(24.5 * font_scale, 1)}px;
        font-weight: 700;
        letter-spacing: -0.02em;
        color: #0f172a;
        line-height: 1.15;
    }}
    .candidate-name.light {{ color: #ffffff; }}
    .candidate-headline {{
        margin-top: 4px;
        font-size: {round(12.8 * font_scale, 1)}px;
        font-weight: 500;
        color: var(--accent-ink);
    }}
    .candidate-headline.light {{ color: rgba(255, 255, 255, 0.9); }}
    .candidate-headline.banner-hl {{ color: #cbd5e1; }}
    .banner-contacts {{
        margin-top: 12px;
        padding-top: 10px;
        border-top: 1px solid rgba(255, 255, 255, 0.16);
        display: flex;
        flex-wrap: wrap;
        gap: 6px 16px;
        font-size: {round(10.6 * font_scale, 1)}px;
        color: #e2e8f0;
    }}
    .contact-item {{
        display: inline-flex;
        align-items: center;
        gap: 6px;
        word-break: break-word;
    }}
    .resume-link {{ color: inherit; text-decoration: none; }}
    .resume-link:hover {{ text-decoration: underline; }}
    .summary-text .resume-link,
    .bullet-list .resume-link,
    .entry-org .resume-link,
    .ach-title .resume-link,
    .ach-detail .resume-link,
    .cert-name .resume-link,
    .cert-sub .resume-link {{
        color: var(--accent-ink);
        text-decoration: underline;
        text-underline-offset: 2px;
    }}
    .novo-left-rail .resume-link {{
        color: inherit;
        text-decoration: underline;
        text-underline-offset: 2px;
    }}
    .contact-ico {{ display: inline-flex; color: var(--accent-ink); flex-shrink: 0; }}
    .modern-banner .contact-ico, .novo-left-rail .contact-ico {{ color: #ffffff; opacity: 0.88; }}

    .exec-header {{
        border-top: 6px solid var(--accent);
        padding: {max(18, pad_px - 6)}px {pad_px}px 16px {pad_px}px;
        border-bottom: 1px solid var(--line);
        display: flex;
        justify-content: space-between;
        align-items: center;
        gap: 18px;
    }}
    .minimal-header {{
        padding: {pad_px}px {pad_px}px 12px {pad_px}px;
        display: flex;
        justify-content: space-between;
        align-items: flex-start;
        gap: 18px;
    }}
    .exec-id {{ display: flex; align-items: center; gap: 16px; }}
    .exec-contacts {{
        display: flex;
        flex-direction: column;
        gap: 4px;
        font-size: {round(10.4 * font_scale, 1)}px;
        color: var(--muted);
    }}

    .ats-header {{
        padding: {pad_px}px {pad_px}px 14px {pad_px}px;
        border-bottom: 2px solid #0f172a;
    }}
    .ats-contacts {{
        margin-top: 8px;
        display: flex;
        flex-wrap: wrap;
        gap: 5px 14px;
        font-size: {round(10.6 * font_scale, 1)}px;
        color: var(--muted);
    }}
    .ats-body {{ padding: 16px {pad_px}px {pad_px}px {pad_px}px; flex: 1; }}

    .func-focus {{
        padding: 16px {pad_px}px 8px {pad_px}px;
        border-bottom: 1px solid var(--line);
        background: #fafbfc;
    }}

    /* Columns */
    .novo-two-col {{
        display: grid;
        grid-template-columns: {grid_cols_css};
        flex: 1;
        min-height: 0;
    }}
    .col-main {{ padding: 18px 22px {pad_px}px {pad_px}px; }}
    .col-side {{ padding: 18px {pad_px}px {pad_px}px 18px; }}
    .col-side.tinted {{ background: #f8fafc; border-left: 1px solid var(--line); }}
    .col-side.clean-side {{ background: #ffffff; }}

    /* Creative Left Rail */
    .novo-sidebar-grid {{
        display: grid;
        grid-template-columns: 0.94fr 1.76fr;
        flex: 1;
        min-height: 0;
    }}
    .novo-left-rail {{
        background: var(--sidebar-bg);
        color: #f8fafc;
        padding: {pad_px}px 20px;
    }}
    .rail-identity {{
        display: flex;
        flex-direction: column;
        align-items: flex-start;
        gap: 10px;
        margin-bottom: 14px;
    }}
    .novo-left-rail .avatar-ring {{ border-color: rgba(255, 255, 255, 0.65); }}
    .rail-contacts {{
        display: flex;
        flex-direction: column;
        gap: 7px;
        padding: 12px 0;
        border-top: 1px solid rgba(255, 255, 255, 0.2);
        border-bottom: 1px solid rgba(255, 255, 255, 0.2);
        font-size: {round(10.5 * font_scale, 1)}px;
        color: rgba(255, 255, 255, 0.92);
        margin-bottom: 12px;
    }}
    .novo-right-main {{ padding: {pad_px}px {pad_px}px {pad_px}px 24px; }}
    .novo-left-rail .section-title {{ color: #ffffff; border-bottom-color: rgba(255, 255, 255, 0.24); }}
    .novo-left-rail .skill-cat,
    .novo-left-rail .lang-name,
    .novo-left-rail .cert-name,
    .novo-left-rail .ach-title,
    .novo-left-rail .skill-line {{ color: #ffffff; }}
    .novo-left-rail .lang-level,
    .novo-left-rail .cert-sub,
    .novo-left-rail .ach-detail,
    .novo-left-rail .skill-sub,
    .novo-left-rail .skill-lvl {{ color: rgba(255, 255, 255, 0.78); }}
    .novo-left-rail .skill-chip,
    .novo-left-rail .interest-tag {{
        background: rgba(255, 255, 255, 0.16);
        color: #ffffff;
        border-color: rgba(255, 255, 255, 0.28);
    }}
    .novo-left-rail .ach-card {{ background: rgba(255, 255, 255, 0.1); border-left-color: #ffffff; }}
    .novo-left-rail .skill-track {{ background: rgba(255, 255, 255, 0.22); }}
    .novo-left-rail .skill-fill {{ background: #ffffff; }}
    .novo-left-rail .dot {{ border-color: rgba(255, 255, 255, 0.65); }}
    .novo-left-rail .dot.filled {{ background: #ffffff; border-color: #ffffff; }}

    /* Sections & Entries */
    .resume-section {{ margin-bottom: 14px; }}
    .resume-section:last-child {{ margin-bottom: 0; }}
    .section-title {{
        margin: 0 0 8px 0;
        font-size: {round(11.6 * font_scale, 1)}px;
        font-weight: 700;
        text-transform: uppercase;
        letter-spacing: 0.08em;
        color: var(--accent-ink);
        border-bottom: 1.5px solid var(--line);
        padding-bottom: 3px;
    }}
    .summary-text {{ margin: 0; color: #334155; }}
    .entry {{ margin-bottom: 10px; }}
    .timeline-entry {{ border-left: 2px solid var(--accent-soft); padding-left: 10px; }}
    .entry-top {{ display: flex; justify-content: space-between; align-items: baseline; gap: 10px; }}
    .entry-role {{ font-size: {round(12.4 * font_scale, 1)}px; font-weight: 700; color: #0f172a; }}
    .entry-date {{
        font-size: {round(10.2 * font_scale, 1)}px;
        font-weight: 600;
        color: var(--accent-dark);
        background: var(--accent-soft);
        padding: 1px 6px;
        border-radius: 3px;
        white-space: nowrap;
    }}
    .entry-sub {{
        display: flex;
        justify-content: space-between;
        gap: 8px;
        margin-top: 2px;
        font-size: {round(11.0 * font_scale, 1)}px;
        color: var(--muted);
    }}
    .entry-org {{ font-weight: 500; }}
    .entry-loc {{ font-style: italic; }}
    .bullet-list {{ margin: 4px 0 0 0; padding-left: 15px; }}
    .bullet-list li {{ color: #1e293b; margin-bottom: 2.5px; }}
    .edu-extra {{ margin-top: 3px; font-size: {round(10.6 * font_scale, 1)}px; color: var(--muted); }}

    /* Skills */
    .skills-wrap {{ display: flex; flex-direction: column; gap: 9px; }}
    .skill-cat {{ font-size: {round(10.6 * font_scale, 1)}px; font-weight: 700; color: #0f172a; margin-bottom: 4px; }}
    .skill-chips {{ display: flex; flex-wrap: wrap; gap: 4px; }}
    .skill-chip {{
        display: inline-block;
        background: var(--accent);
        color: var(--accent-on-accent);
        border-radius: 4px;
        padding: 2.5px 7px;
        font-size: {round(10.0 * font_scale, 1)}px;
        font-weight: 500;
    }}
    .skill-bar-head {{ display: flex; justify-content: space-between; align-items: center; }}
    .skill-lvl {{ font-size: {round(9.8 * font_scale, 1)}px; color: var(--muted); font-weight: 600; }}
    .skill-track {{ width: 100%; height: 6px; background: #e2e8f0; border-radius: 999px; overflow: hidden; margin: 2px 0 3px 0; }}
    .skill-fill {{ height: 100%; background: var(--accent); border-radius: 999px; }}
    .skill-sub {{ font-size: {round(10.0 * font_scale, 1)}px; color: var(--muted); }}
    .skill-line {{ font-size: {round(10.8 * font_scale, 1)}px; }}

    /* Achievements */
    .ach-list {{ display: flex; flex-direction: column; gap: 7px; }}
    .ach-card {{ background: var(--accent-soft); border-left: 3px solid var(--accent); padding: 6px 8px; border-radius: 0 4px 4px 0; }}
    .ach-title {{ font-size: {round(11.0 * font_scale, 1)}px; font-weight: 700; color: #0f172a; }}
    .ach-detail {{ font-size: {round(10.2 * font_scale, 1)}px; color: var(--muted); margin-top: 2px; line-height: 1.35; }}

    /* Languages & Dots */
    .lang-list {{ display: flex; flex-direction: column; gap: 7px; }}
    .lang-row {{ display: flex; justify-content: space-between; align-items: center; gap: 8px; }}
    .lang-name {{ font-size: {round(11.0 * font_scale, 1)}px; font-weight: 600; color: #0f172a; }}
    .lang-level {{ font-size: {round(9.8 * font_scale, 1)}px; color: var(--muted); }}
    .lang-dots {{ display: flex; gap: 4px; }}
    .dot {{ width: 8px; height: 8px; border-radius: 50%; border: 1.5px solid var(--accent); }}
    .dot.filled {{ background: var(--accent); }}

    /* Certs & Interests */
    .cert-item {{ margin-bottom: 6px; }}
    .cert-name {{ font-size: {round(10.8 * font_scale, 1)}px; font-weight: 600; color: #0f172a; }}
    .cert-sub {{ font-size: {round(10.0 * font_scale, 1)}px; color: var(--muted); }}
    .items-grid-horizontal {{
        display: grid;
        grid-template-columns: repeat(2, minmax(0, 1fr));
        gap: 9px 14px;
        align-items: start;
    }}
    .items-grid-horizontal.cols-3 {{
        grid-template-columns: repeat(3, minmax(0, 1fr));
    }}
    .items-grid-horizontal > .entry,
    .items-grid-horizontal > .cert-item,
    .items-grid-horizontal > .ach-card,
    .items-grid-horizontal > .lang-row,
    .items-grid-horizontal > .skill-group,
    .items-grid-horizontal > .skill-line {{
        margin-bottom: 0;
        min-width: 0;
    }}
    .interests-wrap {{ display: flex; flex-wrap: wrap; gap: 5px; }}
    .interest-tag {{
        display: inline-block;
        border: 1px solid var(--line);
        background: #ffffff;
        color: var(--ink);
        padding: 2px 7px;
        border-radius: 999px;
        font-size: {round(10.0 * font_scale, 1)}px;
    }}
    {interactive_css}

    @page {{ size: {page_size}; margin: 0; }}
    @media print {{
        body {{ background: #ffffff; padding: 0; }}
        .resume-sheet {{ box-shadow: none; border-radius: 0; max-width: 100%; min-height: auto; transform: none; margin: 0; }}
    }}
    """
    return sheet_inner, css, google_font_url


def render_resume_html(resume: dict[str, Any], *, standalone: bool = True, compact_preview: bool = False) -> str:
    """Render any of the 8 Novoresume templates as a crisp, printable HTML document."""
    basics = resume.get("basics", {})
    full_name = str(basics.get("full_name", "")).strip() or "Your Name"
    sheet_inner, css, google_font_url = _build_resume_document(
        resume,
        standalone=standalone,
        compact_preview=compact_preview,
        interactive=False,
        shadow_dom=False,
    )
    font_link = f'<link rel="stylesheet" href="{google_font_url}">' if google_font_url else ""
    return f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>{_esc(full_name)} — Resume</title>
{font_link}
<style>{css}</style>
</head>
<body>
<div class="page-wrapper">
    <article class="resume-sheet">
        {sheet_inner}
    </article>
</div>
</body>
</html>"""


def render_interactive_resume_bundle(resume: dict[str, Any]) -> dict[str, str]:
    """Return interactive HTML/CSS bundle for Shadow-DOM direct-on-canvas resume editing."""
    sheet_inner, css, google_font_url = _build_resume_document(
        resume,
        standalone=True,
        compact_preview=False,
        interactive=True,
        shadow_dom=True,
    )
    sheet_html = f'<div class="page-wrapper"><article class="resume-sheet">{sheet_inner}</article></div>'
    settings = resume.get("settings", {})
    page_size = str(settings.get("page_size", "A4"))
    page_view = str(settings.get("page_view", "Stacked"))
    return {
        "html": sheet_html,
        "css": css,
        "font_url": google_font_url,
        "page_size": page_size,
        "page_view": page_view if page_view in ("Stacked", "Side-by-side") else "Stacked",
    }


def _find_ttf_font_pair(font_family: str) -> tuple[Path, Path] | None:
    if font_family in ("Georgia", "Merriweather"):
        candidates = [
            (Path("C:/Windows/Fonts/georgia.ttf"), Path("C:/Windows/Fonts/georgiab.ttf")),
            (Path("/usr/share/fonts/truetype/dejavu/DejaVuSerif.ttf"), Path("/usr/share/fonts/truetype/dejavu/DejaVuSerif-Bold.ttf")),
            (Path("/usr/share/fonts/TTF/DejaVuSerif.ttf"), Path("/usr/share/fonts/TTF/DejaVuSerif-Bold.ttf")),
            (Path("/usr/share/fonts/truetype/liberation/LiberationSerif-Regular.ttf"), Path("/usr/share/fonts/truetype/liberation/LiberationSerif-Bold.ttf")),
            (Path("/usr/share/fonts/truetype/noto/NotoSerif-Regular.ttf"), Path("/usr/share/fonts/truetype/noto/NotoSerif-Bold.ttf")),
        ]
    else:
        candidates = [
            (Path("C:/Windows/Fonts/calibri.ttf"), Path("C:/Windows/Fonts/calibrib.ttf")),
            (Path("C:/Windows/Fonts/arial.ttf"), Path("C:/Windows/Fonts/arialbd.ttf")),
            (Path("C:/Windows/Fonts/segoeui.ttf"), Path("C:/Windows/Fonts/segoeuib.ttf")),
            (Path("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"), Path("/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf")),
            (Path("/usr/share/fonts/TTF/DejaVuSans.ttf"), Path("/usr/share/fonts/TTF/DejaVuSans-Bold.ttf")),
            (Path("/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf"), Path("/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf")),
            (Path("/usr/share/fonts/truetype/noto/NotoSans-Regular.ttf"), Path("/usr/share/fonts/truetype/noto/NotoSans-Bold.ttf")),
        ]
    for reg, bold in candidates:
        if reg.is_file() and bold.is_file():
            return reg, bold
    return None


def _safe_pdf_text(text: str, unicode_enabled: bool) -> str:
    if unicode_enabled:
        return text
    return text.translate(_UNICODE_TO_LATIN1).encode("latin-1", "replace").decode("latin-1")


class _NumberedPDF(FPDF):
    def __init__(self, show_page_numbers: bool = False, **kwargs: Any) -> None:
        super().__init__(**kwargs)
        self._show_page_numbers = show_page_numbers

    def footer(self) -> None:
        if not self._show_page_numbers:
            return
        self.set_y(-9)
        self.set_font(self.font_family or "Helvetica", "", 8)
        self.set_text_color(100, 116, 139)
        self.cell(0, 5, f"Page {self.page_no()}/{{nb}}", align="R")


def render_resume_pdf(resume: dict[str, Any]) -> bytes:
    """Render all 8 Novoresume templates & custom sections to PDF."""
    basics = resume.get("basics", {})
    settings = resume.get("settings", {})
    template = str(settings.get("template", "Modern"))
    accent = sanitize_hex_color(settings.get("accent_color"), "#EAB308")
    secondary = sanitize_hex_color(settings.get("secondary_color"), "#09090B")
    accent_rgb = _hex_to_rgb(accent)
    accent_ink_rgb = _tint_rgb(accent_rgb, -0.45) if _is_light_color(accent_rgb) else accent_rgb
    accent_on_accent_rgb = (9, 9, 11) if _is_light_color(accent_rgb) else (255, 255, 255)
    secondary_rgb = _hex_to_rgb(secondary)
    sidebar_bg = secondary_rgb if template == "Creative" else _tint_rgb(accent_rgb, -0.45)

    font_key = str(settings.get("font_family", "Ubuntu"))
    font_scale = _FONT_SCALE_MULT.get(str(settings.get("font_scale", "Standard")), 1.0)
    margin_mm = _MARGIN_MM_MAP.get(str(settings.get("page_margins", "Normal")), 12.0)
    _, side_frac = _SIDEBAR_RATIO_MAP.get(str(settings.get("sidebar_ratio", "Balanced (38%)")), ("1.63fr 1fr", 0.38))
    if template == "Hybrid":
        side_frac = 0.44

    page_size = str(settings.get("page_size", "A4"))
    layout_mode = "Single-column" if template == "Simple ATS" else str(settings.get("layout_mode", "Two-column"))
    skill_style = str(settings.get("skill_style", "Pills"))
    show_photo = bool(settings.get("show_photo", True))
    show_dates = bool(settings.get("show_dates", True))
    show_page_numbers = bool(settings.get("show_page_numbers", False))
    hidden = set(settings.get("hidden_sections", []))
    raw_order = [s for s in (settings.get("section_order") or DEFAULT_SECTION_ORDER) if s not in hidden]
    section_order = _ordered_for_template(raw_order, template)
    custom_sections = resume.get("custom_sections", [])

    pdf = _NumberedPDF(
        show_page_numbers=show_page_numbers,
        orientation="P",
        unit="mm",
        format="A4" if page_size == "A4" else "Letter",
    )
    pdf.set_auto_page_break(auto=True, margin=margin_mm)
    pdf.set_margins(left=margin_mm, top=margin_mm, right=margin_mm)
    pdf.add_page()

    ttf_pair = _find_ttf_font_pair(font_key)
    unicode_ok = False
    if ttf_pair is not None:
        reg_path, bold_path = ttf_pair
        pdf.add_font("BodyFont", "", str(reg_path))
        pdf.add_font("BodyFont", "B", str(bold_path))
        font_name = "BodyFont"
        unicode_ok = True
    else:
        font_name = "Times" if font_key in ("Georgia", "Merriweather") else "Helvetica"

    def txt(val: Any) -> str:
        return _safe_pdf_text(str(val or "").strip(), unicode_ok)

    photo_buf = _decode_safe_photo_png(str(basics.get("photo_base64", "")), circular=True) if show_photo else None
    full_name = txt(basics.get("full_name")) or "Your Name"
    headline = txt(basics.get("headline"))
    contact_segments = [
        (txt(_display_link_text(v) if k in ("website", "linkedin", "github") else v), _link_href(k, v))
        for k, v in _contact_items_labeled(basics)
    ]
    contact_segments = [(d, h) for d, h in contact_segments if d]
    dark_link_rgb = (254, 240, 138) if _is_light_color(accent_rgb) else (226, 232, 240)

    def _ensure_col_space(needed_mm: float, x_left: float, col_w: float, dark_bg: bool = False) -> None:
        if pdf.get_y() + needed_mm > pdf.h - margin_mm:
            pdf.add_page()
            if dark_bg:
                pdf.set_fill_color(*sidebar_bg)
                pdf.rect(0, 0, x_left + col_w + 6, pdf.h, style="F")
            pdf.set_y(margin_mm)

    def _draw_grid_rows(
        items: list[Any],
        ncols: int,
        x_left: float,
        col_w: float,
        dark_bg: bool,
        row_est_fn: Any,
        draw_item_fn: Any,
    ) -> None:
        gap = 4.2
        cell_w = (col_w - gap * (ncols - 1)) / ncols
        max_page_h = max(24.0, pdf.h - 2 * margin_mm - 2.0)
        for i in range(0, len(items), ncols):
            chunk = items[i : i + ncols]
            est_h = min(max_page_h, max(row_est_fn(it, cell_w) for it in chunk))
            _ensure_col_space(est_h, x_left, col_w, dark_bg)
            start_page = pdf.page
            row_y = pdf.get_y()
            max_page = start_page
            max_y = row_y
            for col_idx, it in enumerate(chunk):
                cell_x = x_left + col_idx * (cell_w + gap)
                pdf.page = start_page
                pdf.set_xy(cell_x, row_y)
                draw_item_fn(it, cell_x, cell_w)
                end_page = pdf.page
                end_y = pdf.get_y()
                if end_page > max_page:
                    max_page = end_page
                    max_y = end_y
                elif end_page == max_page and end_y > max_y:
                    max_y = end_y
            pdf.page = max_page
            pdf.set_y(max_y + 1.8)

    def draw_custom_section(sec: dict[str, Any], x_left: float, col_w: float, dark_bg: bool = False) -> None:
        items = [
            it for it in sec.get("items", [])
            if str(it.get("heading", "")).strip() or str(it.get("description", "")).strip()
        ]
        if not items:
            return
        heading_color = (255, 255, 255) if dark_bg else accent_ink_rgb
        ink_color = (248, 250, 252) if dark_bg else (30, 41, 59)
        muted_color = (203, 213, 225) if dark_bg else (71, 85, 105)
        rule_color = (148, 163, 184) if dark_bg else (226, 232, 240)

        _ensure_col_space(15.0, x_left, col_w, dark_bg)
        pdf.set_x(x_left)
        pdf.set_font(font_name, "B", round(9.5 * font_scale, 1))
        pdf.set_text_color(*heading_color)
        pdf.cell(col_w, 5, txt(sec.get("title") or "Custom").upper(), new_x="LMARGIN", new_y="NEXT")
        pdf.set_draw_color(*rule_color)
        pdf.line(x_left, pdf.get_y(), x_left + col_w, pdf.get_y())
        pdf.ln(2.2)

        def draw_custom_item(it: dict[str, Any], cx: float, cw: float) -> None:
            heading = txt(it.get("heading"))
            sub = txt(it.get("subheading"))
            dt = txt(it.get("date")) if show_dates else ""
            raw_desc = str(it.get("description") or "").strip()
            if heading or dt:
                pdf.set_x(cx)
                pdf.set_font(font_name, "B", round(9.2 * font_scale, 1))
                pdf.set_text_color(*ink_color)
                line_title = f"{heading} ({dt})" if heading and dt else (heading or dt)
                pdf.multi_cell(cw, 4.2, line_title)
            if sub:
                pdf.set_x(cx)
                pdf.set_font(font_name, "", round(8.5 * font_scale, 1))
                pdf.set_text_color(*muted_color)
                pdf.multi_cell(cw, 4.0, sub)
            if raw_desc:
                pdf.set_font(font_name, "", round(8.6 * font_scale, 1))
                desc_segs = _rich_pdf_segments(raw_desc, txt)
                if any(h for _, h in desc_segs):
                    _pdf_draw_linked_segments(
                        pdf,
                        cx,
                        pdf.get_y(),
                        cw,
                        4.1,
                        desc_segs,
                        sep="",
                        text_rgb=ink_color,
                        link_rgb=dark_link_rgb if dark_bg else accent_ink_rgb,
                    )
                else:
                    pdf.set_x(cx)
                    pdf.set_text_color(*ink_color)
                    pdf.multi_cell(cw, 4.1, txt(raw_desc))

        if sec.get("layout") == "Horizontal":
            ncols = 3 if (layout_mode == "Single-column" and len(items) >= 3) else 2
            _draw_grid_rows(
                items,
                ncols,
                x_left,
                col_w,
                dark_bg,
                lambda it, _cw: 14.0 + (6.0 if str(it.get("description") or "").strip() else 0.0),
                draw_custom_item,
            )
            pdf.ln(0.6)
        else:
            for it in items:
                _ensure_col_space(12.0, x_left, col_w, dark_bg)
                draw_custom_item(it, x_left, col_w)
                pdf.ln(1.8)

    def draw_section_in_col(section: str, x_left: float, col_w: float, *, dark_bg: bool = False) -> None:
        heading_color = (255, 255, 255) if dark_bg else accent_ink_rgb
        ink_color = (248, 250, 252) if dark_bg else (30, 41, 59)
        muted_color = (203, 213, 225) if dark_bg else (71, 85, 105)
        rule_color = (148, 163, 184) if dark_bg else (226, 232, 240)
        col_link_rgb = dark_link_rgb if dark_bg else accent_ink_rgb

        def ensure_space(needed_mm: float = 16.0) -> None:
            _ensure_col_space(needed_mm, x_left, col_w, dark_bg)

        def draw_rich_or_plain(raw_val: str, x: float, w: float, lh: float, text_color: tuple[int, int, int]) -> None:
            segs = _rich_pdf_segments(raw_val, txt)
            if any(h for _, h in segs):
                _pdf_draw_linked_segments(
                    pdf,
                    x,
                    pdf.get_y(),
                    w,
                    lh,
                    segs,
                    sep="",
                    text_rgb=text_color,
                    link_rgb=col_link_rgb,
                )
            else:
                pdf.set_x(x)
                pdf.set_text_color(*text_color)
                pdf.multi_cell(w, lh, txt(raw_val))

        def heading(title: str) -> None:
            ensure_space(15)
            pdf.set_x(x_left)
            pdf.set_font(font_name, "B", round(9.5 * font_scale, 1))
            pdf.set_text_color(*heading_color)
            pdf.cell(col_w, 5, txt(title.upper()), new_x="LMARGIN", new_y="NEXT")
            pdf.set_draw_color(*rule_color)
            pdf.set_line_width(0.35)
            pdf.line(x_left, pdf.get_y(), x_left + col_w, pdf.get_y())
            pdf.ln(2.2)

        is_horiz = _section_layout_mode(resume, section) == "Horizontal"

        if section == "Summary":
            raw_summary = str(basics.get("summary") or "").strip()
            if not raw_summary:
                return
            heading("Profile")
            pdf.set_font(font_name, "", round(9.0 * font_scale, 1))
            draw_rich_or_plain(raw_summary, x_left, col_w, 4.3, ink_color)
            pdf.ln(2.5)

        elif section == "Experience":
            entries = [
                e for e in resume.get("experience", [])
                if str(e.get("role", "")).strip() or str(e.get("company", "")).strip()
            ]
            if not entries:
                return
            heading("Work experience")
            for exp in entries:
                ensure_space(16)
                role = txt(exp.get("role"))
                company = txt(exp.get("company"))
                loc = txt(exp.get("location"))
                dates = txt(_format_date_range(exp.get("start_date", ""), exp.get("end_date", ""), bool(exp.get("current")))) if show_dates else ""
                y_start = pdf.get_y()
                date_w = 34 if dates else 0
                pdf.set_xy(x_left, y_start)
                pdf.set_font(font_name, "B", round(9.8 * font_scale, 1))
                pdf.set_text_color(*ink_color)
                pdf.multi_cell(col_w - date_w, 4.4, role or company)
                y_after = pdf.get_y()
                if dates:
                    pdf.set_xy(x_left + col_w - date_w, y_start)
                    pdf.set_font(font_name, "B", round(8.0 * font_scale, 1))
                    pdf.set_text_color(*accent_ink_rgb)
                    pdf.cell(date_w, 4.4, dates, align="R")
                    pdf.set_y(max(y_after, y_start + 4.4))
                if role and (company or loc):
                    pdf.set_x(x_left)
                    pdf.set_font(font_name, "", round(8.8 * font_scale, 1))
                    pdf.set_text_color(*muted_color)
                    pdf.multi_cell(col_w, 4.0, txt((" — " if unicode_ok else " - ").join(p for p in (company, loc) if p)))
                bullet_glyph = "•" if unicode_ok else "-"
                pdf.set_font(font_name, "", round(8.8 * font_scale, 1))
                pdf.set_text_color(*ink_color)
                for b in _clean_bullets(exp.get("bullets", [])):
                    ensure_space(8)
                    pdf.set_x(x_left + 1.5)
                    pdf.set_text_color(*ink_color)
                    pdf.cell(3.5, 4.2, bullet_glyph)
                    draw_rich_or_plain(b, x_left + 5.0, col_w - 5.0, 4.2, ink_color)
                pdf.ln(2.0)

        elif section == "Projects":
            entries = [p for p in resume.get("projects", []) if str(p.get("name", "")).strip()]
            if not entries:
                return
            heading("Personal projects")

            def draw_proj_item(proj: dict[str, Any], cx: float, cw: float, *, check_bullets: bool = True) -> None:
                name = txt(proj.get("name"))
                dt = txt(proj.get("date")) if show_dates else ""
                raw_stack = str(proj.get("stack", "")).strip()
                raw_link = str(proj.get("link", "")).strip()
                meta_segments: list[tuple[str, str]] = []
                if raw_stack:
                    meta_segments.append((txt(raw_stack), ""))
                if raw_link:
                    meta_segments.append((txt(_display_link_text(raw_link)), _link_href("project", raw_link)))
                y_start = pdf.get_y()
                date_w = min(24.0, cw * 0.34) if dt else 0
                pdf.set_xy(cx, y_start)
                pdf.set_font(font_name, "B", round(9.6 * font_scale, 1))
                pdf.set_text_color(*ink_color)
                pdf.multi_cell(cw - date_w, 4.3, name)
                y_after = pdf.get_y()
                if dt:
                    pdf.set_xy(cx + cw - date_w, y_start)
                    pdf.set_font(font_name, "", round(8.2 * font_scale, 1))
                    pdf.set_text_color(*muted_color)
                    pdf.cell(date_w, 4.3, dt, align="R")
                    pdf.set_y(max(y_after, y_start + 4.3))
                if meta_segments:
                    pdf.set_font(font_name, "", round(8.5 * font_scale, 1))
                    _pdf_draw_linked_segments(
                        pdf,
                        cx,
                        pdf.get_y(),
                        cw,
                        4.0,
                        meta_segments,
                        sep=" · " if unicode_ok else " | ",
                        text_rgb=muted_color,
                        link_rgb=accent_ink_rgb,
                    )
                bullet_glyph = "•" if unicode_ok else "-"
                pdf.set_font(font_name, "", round(8.8 * font_scale, 1))
                pdf.set_text_color(*ink_color)
                for b in _clean_bullets(proj.get("bullets", [])):
                    if check_bullets:
                        ensure_space(8)
                    pdf.set_x(cx + 1.5)
                    pdf.set_text_color(*ink_color)
                    pdf.cell(3.5, 4.2, bullet_glyph)
                    draw_rich_or_plain(b, cx + 5.0, cw - 5.0, 4.2, ink_color)

            if is_horiz:
                _draw_grid_rows(
                    entries,
                    2,
                    x_left,
                    col_w,
                    dark_bg,
                    lambda p, _cw: 16.0 + 4.5 * len(_clean_bullets(p.get("bullets", []))),
                    lambda p, cx, cw: draw_proj_item(p, cx, cw, check_bullets=False),
                )
            else:
                for proj in entries:
                    ensure_space(13)
                    draw_proj_item(proj, x_left, col_w, check_bullets=True)
                    pdf.ln(1.8)

        elif section == "Education":
            entries = [
                ed for ed in resume.get("education", [])
                if str(ed.get("degree", "")).strip() or str(ed.get("school", "")).strip()
            ]
            if not entries:
                return
            heading("Education")

            def draw_edu_item(ed: dict[str, Any], cx: float, cw: float) -> None:
                degree = txt(ed.get("degree"))
                school = txt(ed.get("school"))
                loc = txt(ed.get("location"))
                dates = txt(_format_date_range(ed.get("start_date", ""), ed.get("end_date", ""))) if show_dates else ""
                y_start = pdf.get_y()
                date_w = min(28.0, cw * 0.36) if dates else 0
                pdf.set_xy(cx, y_start)
                pdf.set_font(font_name, "B", round(9.6 * font_scale, 1))
                pdf.set_text_color(*ink_color)
                pdf.multi_cell(cw - date_w, 4.3, degree or school)
                y_after = pdf.get_y()
                if dates:
                    pdf.set_xy(cx + cw - date_w, y_start)
                    pdf.set_font(font_name, "", round(8.2 * font_scale, 1))
                    pdf.set_text_color(*muted_color)
                    pdf.cell(date_w, 4.3, dates, align="R")
                    pdf.set_y(max(y_after, y_start + 4.3))
                if degree and (school or loc):
                    pdf.set_x(cx)
                    pdf.set_font(font_name, "", round(8.7 * font_scale, 1))
                    pdf.set_text_color(*muted_color)
                    pdf.multi_cell(cw, 4.0, ", ".join(p for p in (school, loc) if p))
                gpa = txt(ed.get("gpa"))
                hi = txt(ed.get("highlights"))
                extra = txt((" · " if unicode_ok else " | ").join(p for p in (f"GPA: {gpa}" if gpa else "", hi) if p))
                if extra:
                    pdf.set_x(cx)
                    pdf.set_font(font_name, "", round(8.4 * font_scale, 1))
                    pdf.set_text_color(*muted_color)
                    pdf.multi_cell(cw, 4.0, extra)

            if is_horiz:
                _draw_grid_rows(entries, 2, x_left, col_w, dark_bg, lambda _ed, _cw: 18.0, draw_edu_item)
            else:
                for ed in entries:
                    ensure_space(12)
                    draw_edu_item(ed, x_left, col_w)
                    pdf.ln(1.8)

        elif section == "Volunteering":
            entries = [v for v in resume.get("volunteering", []) if str(v.get("role", "")).strip() or str(v.get("organization", "")).strip()]
            if not entries:
                return
            heading("Volunteering")

            def draw_vol_item(vol: dict[str, Any], cx: float, cw: float) -> None:
                role = txt(vol.get("role"))
                org = txt(vol.get("organization"))
                dates = txt(_format_date_range(vol.get("start_date", ""), vol.get("end_date", ""))) if show_dates else ""
                raw_desc = str(vol.get("description") or "").strip()
                pdf.set_x(cx)
                pdf.set_font(font_name, "B", round(9.3 * font_scale, 1))
                pdf.set_text_color(*ink_color)
                pdf.multi_cell(cw, 4.2, f"{role or org}" + (f" ({dates})" if dates else ""))
                if role and org:
                    pdf.set_x(cx)
                    pdf.set_font(font_name, "", round(8.6 * font_scale, 1))
                    pdf.set_text_color(*muted_color)
                    pdf.multi_cell(cw, 4.0, org)
                if raw_desc:
                    pdf.set_font(font_name, "", round(8.6 * font_scale, 1))
                    draw_rich_or_plain(raw_desc, cx, cw, 4.0, ink_color)

            if is_horiz:
                _draw_grid_rows(
                    entries,
                    2,
                    x_left,
                    col_w,
                    dark_bg,
                    lambda v, _cw: 16.0 + (6.0 if str(v.get("description") or "").strip() else 0.0),
                    draw_vol_item,
                )
            else:
                for vol in entries:
                    ensure_space(12)
                    draw_vol_item(vol, x_left, col_w)
                    pdf.ln(1.6)

        elif section == "Publications":
            entries = [p for p in resume.get("publications", []) if str(p.get("title", "")).strip()]
            if not entries:
                return
            heading("Publications")

            def draw_pub_item(pub: dict[str, Any], cx: float, cw: float) -> None:
                pdf.set_x(cx)
                pdf.set_font(font_name, "B", round(9.2 * font_scale, 1))
                pdf.set_text_color(*ink_color)
                pdf.multi_cell(cw, 4.2, txt(pub.get("title")))
                raw_venue = str(pub.get("venue", "")).strip()
                raw_date = str(pub.get("date", "")).strip() if show_dates else ""
                raw_link = str(pub.get("link", "")).strip()
                sub_segments: list[tuple[str, str]] = []
                if raw_venue:
                    sub_segments.append((txt(raw_venue), ""))
                if raw_date:
                    sub_segments.append((txt(raw_date), ""))
                if raw_link:
                    sub_segments.append((txt(_display_link_text(raw_link)), _link_href("publication", raw_link)))
                if sub_segments:
                    pdf.set_font(font_name, "", round(8.4 * font_scale, 1))
                    _pdf_draw_linked_segments(
                        pdf,
                        cx,
                        pdf.get_y(),
                        cw,
                        4.0,
                        sub_segments,
                        sep=" · " if unicode_ok else " | ",
                        text_rgb=muted_color,
                        link_rgb=accent_ink_rgb,
                    )

            if is_horiz:
                _draw_grid_rows(entries, 2, x_left, col_w, dark_bg, lambda _p, _cw: 14.0, draw_pub_item)
            else:
                for pub in entries:
                    ensure_space(10)
                    draw_pub_item(pub, x_left, col_w)
                    pdf.ln(1.4)

        elif section == "Skills":
            entries = [
                s for s in resume.get("skills", [])
                if str(s.get("category", "")).strip() or str(s.get("items", "")).strip()
            ]
            if not entries:
                return
            heading("Skills")

            def draw_skill_item(sk: dict[str, Any], cx_left: float, cw: float) -> None:
                cat = txt(sk.get("category"))
                items_str = txt(sk.get("items"))
                lvl = max(1, min(5, int(sk.get("level", 4)))) if str(sk.get("level", "")).isdigit() else 4
                if cat:
                    pdf.set_x(cx_left)
                    pdf.set_font(font_name, "B", round(8.6 * font_scale, 1))
                    pdf.set_text_color(*ink_color)
                    pdf.multi_cell(cw, 4.0, cat)
                if skill_style == "Bars":
                    y_bar = pdf.get_y() + 0.5
                    pdf.set_fill_color(*(255, 255, 255) if dark_bg else (226, 232, 240))
                    pdf.rect(cx_left, y_bar, cw, 1.8, style="F")
                    pdf.set_fill_color(*(255, 255, 255) if dark_bg else accent_rgb)
                    pdf.rect(cx_left, y_bar, cw * (lvl / 5.0), 1.8, style="F")
                    pdf.set_y(y_bar + 2.8)
                elif skill_style == "Dots":
                    y_d = pdf.get_y() + 1.2
                    for i in range(5):
                        pdf.set_draw_color(*(255, 255, 255) if dark_bg else accent_rgb)
                        if i < lvl:
                            pdf.set_fill_color(*(255, 255, 255) if dark_bg else accent_rgb)
                            pdf.circle(cx_left + 1.5 + i * 3.6, y_d, 1.2, style="FD")
                        else:
                            pdf.circle(cx_left + 1.5 + i * 3.6, y_d, 1.2, style="D")
                    pdf.set_y(y_d + 2.4)

                if items_str:
                    if skill_style == "Pills" and not dark_bg:
                        cx = cx_left
                        cy = pdf.get_y() + 0.5
                        pdf.set_font(font_name, "", round(8.0 * font_scale, 1))
                        for tok in [t.strip() for t in items_str.split(",") if t.strip()]:
                            tw = pdf.get_string_width(tok) + 4.2
                            if cx + tw > cx_left + cw and cx > cx_left:
                                cx = cx_left
                                cy += 5.4
                            pdf.set_fill_color(*accent_rgb)
                            pdf.set_text_color(*accent_on_accent_rgb)
                            pdf.set_xy(cx, cy)
                            pdf.cell(min(tw, cw), 4.4, tok, fill=True, align="C")
                            cx += min(tw, cw) + 1.5
                        pdf.set_y(cy + 5.6)
                    else:
                        pdf.set_x(cx_left)
                        pdf.set_font(font_name, "", round(8.4 * font_scale, 1))
                        pdf.set_text_color(*muted_color)
                        pdf.multi_cell(cw, 4.0, items_str)

            if is_horiz:
                ncols = 3 if (layout_mode == "Single-column" and len(entries) >= 3) else 2
                _draw_grid_rows(
                    entries,
                    ncols,
                    x_left,
                    col_w,
                    dark_bg,
                    lambda s, cw: 12.0 + (5.5 * max(1, (len(str(s.get("items") or "")) + max(12, int(cw * 0.45)) - 1) // max(12, int(cw * 0.45))) if skill_style == "Pills" else 4.0),
                    draw_skill_item,
                )
            else:
                for sk in entries:
                    ensure_space(12)
                    draw_skill_item(sk, x_left, col_w)
                    pdf.ln(1.3)
            pdf.ln(1.2)

        elif section == "Achievements":
            entries = [
                a for a in resume.get("achievements", [])
                if str(a.get("title", "")).strip() or str(a.get("detail", "")).strip()
            ]
            if not entries:
                return
            heading("Achievements")

            def draw_ach_item(ach: dict[str, Any], cx: float, cw: float) -> None:
                raw_title = str(ach.get("title") or "").strip()
                raw_detail = str(ach.get("detail") or "").strip()
                if raw_title:
                    pdf.set_font(font_name, "B", round(8.8 * font_scale, 1))
                    draw_rich_or_plain(raw_title, cx, cw, 4.0, ink_color)
                if raw_detail:
                    pdf.set_font(font_name, "", round(8.2 * font_scale, 1))
                    draw_rich_or_plain(raw_detail, cx, cw, 3.8, muted_color)

            if is_horiz:
                ncols = 3 if (layout_mode == "Single-column" and len(entries) >= 3) else 2
                _draw_grid_rows(entries, ncols, x_left, col_w, dark_bg, lambda _a, _cw: 14.0, draw_ach_item)
            else:
                for ach in entries:
                    ensure_space(10)
                    draw_ach_item(ach, x_left, col_w)
                    pdf.ln(1.4)

        elif section == "Languages":
            entries = [l for l in resume.get("languages", []) if str(l.get("language", "")).strip()]
            if not entries:
                return
            heading("Languages")

            def draw_lang_item(lang: dict[str, Any], cx: float, cw: float) -> None:
                lname = txt(lang.get("language"))
                lvl = str(lang.get("level", "Professional Working"))
                dots_filled = LANGUAGE_LEVELS.get(lvl, 3)
                y_r = pdf.get_y()
                pdf.set_xy(cx, y_r)
                pdf.set_font(font_name, "B", round(8.8 * font_scale, 1))
                pdf.set_text_color(*ink_color)
                if cw >= 42.0:
                    pdf.cell(cw - 20, 4.2, lname)
                    dot_x = cx + cw - 18
                    dot_y = y_r + 1.3
                    lvl_y = y_r + 4.1
                else:
                    pdf.multi_cell(cw, 4.0, lname)
                    dot_x = cx + 1.5
                    dot_y = pdf.get_y() + 1.2
                    lvl_y = dot_y + 2.4
                for i in range(5):
                    pdf.set_draw_color(*(255, 255, 255) if dark_bg else accent_rgb)
                    if i < dots_filled:
                        pdf.set_fill_color(*(255, 255, 255) if dark_bg else accent_rgb)
                        pdf.circle(dot_x + i * 3.6, dot_y, 1.3, style="FD")
                    else:
                        pdf.circle(dot_x + i * 3.6, dot_y, 1.3, style="D")
                pdf.set_xy(cx, lvl_y)
                pdf.set_font(font_name, "", round(7.8 * font_scale, 1))
                pdf.set_text_color(*muted_color)
                pdf.cell(cw, 3.6, txt(lvl), new_x="LMARGIN", new_y="NEXT")

            if is_horiz:
                ncols = 3 if (layout_mode == "Single-column" and len(entries) >= 3) else 2
                _draw_grid_rows(entries, ncols, x_left, col_w, dark_bg, lambda _l, _cw: 12.0, draw_lang_item)
            else:
                for lang in entries:
                    ensure_space(10)
                    draw_lang_item(lang, x_left, col_w)
                    pdf.ln(1.0)
            pdf.ln(1.2)

        elif section == "Certifications":
            entries = [c for c in resume.get("certifications", []) if str(c.get("name", "")).strip()]
            if not entries:
                return
            heading("Certificates")

            def draw_cert_item(cert: dict[str, Any], cx: float, cw: float) -> None:
                raw_cname = str(cert.get("name") or "").strip()
                raw_sub = " · ".join(p for p in (str(cert.get("issuer", "")).strip(), str(cert.get("date", "")).strip() if show_dates else "") if p)
                pdf.set_font(font_name, "B", round(8.7 * font_scale, 1))
                draw_rich_or_plain(raw_cname, cx, cw, 4.0, ink_color)
                if raw_sub:
                    pdf.set_font(font_name, "", round(8.0 * font_scale, 1))
                    draw_rich_or_plain(raw_sub, cx, cw, 3.7, muted_color)

            if is_horiz:
                ncols = 3 if (layout_mode == "Single-column" and len(entries) >= 3) else 2
                _draw_grid_rows(entries, ncols, x_left, col_w, dark_bg, lambda _c, _cw: 13.0, draw_cert_item)
            else:
                for cert in entries:
                    ensure_space(10)
                    draw_cert_item(cert, x_left, col_w)
                    pdf.ln(1.2)

        elif section == "Interests":
            raw_int = txt(resume.get("interests"))
            if not raw_int:
                return
            heading("Interests")
            pdf.set_x(x_left)
            pdf.set_font(font_name, "", round(8.4 * font_scale, 1))
            pdf.set_text_color(*muted_color)
            pdf.multi_cell(col_w, 4.1, raw_int)
            pdf.ln(1.2)

    # Render page layout
    contact_sep = " • " if unicode_ok else " | "
    if layout_mode == "Single-column":
        usable_w = pdf.w - 2 * margin_mm
        if template in ("Modern", "Tech"):
            pdf.set_font(font_name, "", round(8.2 * font_scale, 1))
            contact_lines = _count_segment_lines(pdf, usable_w, contact_segments, contact_sep) if contact_segments else 0
            banner_h = (25.5 + contact_lines * 4.0 + 3.5) if contact_segments else 25
            pdf.set_fill_color(*secondary_rgb)
            pdf.rect(0, 0, pdf.w, banner_h, style="F")
            pdf.set_fill_color(*accent_rgb)
            pdf.rect(0, banner_h, pdf.w, 1.4, style="F")
            text_x = margin_mm
            if photo_buf is not None:
                pdf.image(photo_buf, x=margin_mm, y=5, w=19, h=19)
                text_x = margin_mm + 23
            pdf.set_xy(text_x, 6.5)
            pdf.set_font(font_name, "B", round(18 * font_scale, 1))
            pdf.set_text_color(255, 255, 255)
            pdf.cell(pdf.w - text_x - margin_mm, 7.5, full_name, new_x="LMARGIN", new_y="NEXT")
            if headline:
                pdf.set_x(text_x)
                pdf.set_font(font_name, "", round(9.6 * font_scale, 1))
                pdf.set_text_color(203, 213, 225)
                pdf.cell(pdf.w - text_x - margin_mm, 4.8, headline, new_x="LMARGIN", new_y="NEXT")
            if contact_segments:
                pdf.set_font(font_name, "", round(8.2 * font_scale, 1))
                _pdf_draw_linked_segments(
                    pdf,
                    margin_mm,
                    max(22.5, banner_h - contact_lines * 4.0 - 2.0),
                    usable_w,
                    3.8,
                    contact_segments,
                    sep=contact_sep,
                    text_rgb=(226, 232, 240),
                    link_rgb=dark_link_rgb,
                )
            pdf.set_y(banner_h + 6)
        else:
            pdf.set_font(font_name, "B", round(19 * font_scale, 1))
            pdf.set_text_color(15, 23, 42)
            pdf.cell(usable_w, 8, full_name, new_x="LMARGIN", new_y="NEXT")
            if headline:
                pdf.set_font(font_name, "B", round(10.5 * font_scale, 1))
                pdf.set_text_color(*accent_ink_rgb)
                pdf.cell(usable_w, 5, headline, new_x="LMARGIN", new_y="NEXT")
            if contact_segments:
                pdf.set_font(font_name, "", round(8.6 * font_scale, 1))
                _pdf_draw_linked_segments(
                    pdf,
                    margin_mm,
                    pdf.get_y(),
                    usable_w,
                    4.2,
                    contact_segments,
                    sep=contact_sep,
                    text_rgb=(71, 85, 105),
                    link_rgb=accent_ink_rgb,
                )
            pdf.ln(1.5)
            pdf.set_draw_color(15, 23, 42)
            pdf.set_line_width(0.5)
            pdf.line(margin_mm, pdf.get_y(), pdf.w - margin_mm, pdf.get_y())
            pdf.ln(4)

        for sec in section_order:
            draw_section_in_col(sec, margin_mm, usable_w)
        for cs in custom_sections:
            draw_custom_section(cs, margin_mm, usable_w)

    elif template == "Creative":
        rail_w = pdf.w * max(0.32, side_frac * 0.92)
        main_x = rail_w + 7
        main_w = pdf.w - main_x - margin_mm
        pdf.set_fill_color(*sidebar_bg)
        pdf.rect(0, 0, rail_w, pdf.h, style="F")

        pdf.set_xy(8, margin_mm)
        if photo_buf is not None:
            pdf.image(photo_buf, x=8, y=margin_mm, w=21, h=21)
            pdf.set_xy(8, margin_mm + 24)
        pdf.set_font(font_name, "B", round(15 * font_scale, 1))
        pdf.set_text_color(255, 255, 255)
        pdf.multi_cell(rail_w - 14, 6.0, full_name)
        if headline:
            pdf.set_x(8)
            pdf.set_font(font_name, "", round(8.8 * font_scale, 1))
            pdf.set_text_color(226, 232, 240)
            pdf.multi_cell(rail_w - 14, 4.2, headline)
        pdf.ln(2)
        if contact_segments:
            pdf.set_draw_color(148, 163, 184)
            pdf.line(8, pdf.get_y(), rail_w - 6, pdf.get_y())
            pdf.ln(2)
            pdf.set_font(font_name, "", round(8.2 * font_scale, 1))
            for disp, href in contact_segments:
                _pdf_draw_linked_segments(
                    pdf,
                    8,
                    pdf.get_y(),
                    rail_w - 14,
                    4.0,
                    [(disp, href)],
                    sep="",
                    text_rgb=(241, 245, 249),
                    link_rgb=dark_link_rgb,
                )
            pdf.ln(2)

        for sec in section_order:
            if sec in SIDE_COLUMN_SECTIONS:
                draw_section_in_col(sec, 8, rail_w - 14, dark_bg=True)
        for cs in custom_sections:
            if cs.get("placement") == "Side":
                draw_custom_section(cs, 8, rail_w - 14, dark_bg=True)

        pdf.page = 1
        pdf.set_y(margin_mm)
        for sec in section_order:
            if sec in MAIN_COLUMN_SECTIONS:
                draw_section_in_col(sec, main_x, main_w)
        for cs in custom_sections:
            if cs.get("placement") != "Side":
                draw_custom_section(cs, main_x, main_w)

    else:
        # Two-column Modern / Executive / Tech / Functional / Hybrid / Minimalist
        if template in ("Modern", "Tech", "Functional"):
            pdf.set_font(font_name, "", round(8.2 * font_scale, 1))
            contact_lines = _count_segment_lines(pdf, pdf.w - 2 * margin_mm, contact_segments, contact_sep) if contact_segments else 0
            banner_h = (25.5 + contact_lines * 4.0 + 3.5) if contact_segments else 25
            pdf.set_fill_color(*secondary_rgb)
            pdf.rect(0, 0, pdf.w, banner_h, style="F")
            pdf.set_fill_color(*accent_rgb)
            pdf.rect(0, banner_h, pdf.w, 1.4, style="F")
            text_x = margin_mm
            if photo_buf is not None:
                pdf.image(photo_buf, x=margin_mm, y=5, w=19, h=19)
                text_x = margin_mm + 23
            pdf.set_xy(text_x, 6.5)
            pdf.set_font(font_name, "B", round(18 * font_scale, 1))
            pdf.set_text_color(255, 255, 255)
            pdf.cell(pdf.w - text_x - margin_mm, 7.5, full_name, new_x="LMARGIN", new_y="NEXT")
            if headline:
                pdf.set_x(text_x)
                pdf.set_font(font_name, "", round(9.6 * font_scale, 1))
                pdf.set_text_color(203, 213, 225)
                pdf.cell(pdf.w - text_x - margin_mm, 4.8, headline, new_x="LMARGIN", new_y="NEXT")
            if contact_segments:
                pdf.set_font(font_name, "", round(8.2 * font_scale, 1))
                _pdf_draw_linked_segments(
                    pdf,
                    margin_mm,
                    max(22.5, banner_h - contact_lines * 4.0 - 2.0),
                    pdf.w - 2 * margin_mm,
                    3.8,
                    contact_segments,
                    sep=contact_sep,
                    text_rgb=(226, 232, 240),
                    link_rgb=dark_link_rgb,
                )
            body_top = banner_h + 6
        else:
            if template != "Minimalist":
                pdf.set_fill_color(*accent_rgb)
                pdf.rect(0, 0, pdf.w, 2.5, style="F")
            text_x = margin_mm
            if photo_buf is not None:
                pdf.image(photo_buf, x=margin_mm, y=6, w=18, h=18)
                text_x = margin_mm + 22
            pdf.set_xy(text_x, 7)
            pdf.set_font(font_name, "B", round(18 * font_scale, 1))
            pdf.set_text_color(15, 23, 42)
            pdf.cell(pdf.w - text_x - margin_mm, 7.5, full_name, new_x="LMARGIN", new_y="NEXT")
            if headline:
                pdf.set_x(text_x)
                pdf.set_font(font_name, "B", round(9.8 * font_scale, 1))
                pdf.set_text_color(*accent_ink_rgb)
                pdf.cell(pdf.w - text_x - margin_mm, 4.8, headline, new_x="LMARGIN", new_y="NEXT")
            if contact_segments:
                pdf.set_font(font_name, "", round(8.2 * font_scale, 1))
                _pdf_draw_linked_segments(
                    pdf,
                    margin_mm,
                    25.5,
                    pdf.w - 2 * margin_mm,
                    3.8,
                    contact_segments,
                    sep=contact_sep,
                    text_rgb=(71, 85, 105),
                    link_rgb=accent_ink_rgb,
                )
            y_rule = max(pdf.get_y() + 2, 31.0)
            if template != "Minimalist":
                pdf.set_draw_color(226, 232, 240)
                pdf.line(margin_mm, y_rule, pdf.w - margin_mm, y_rule)
            body_top = y_rule + 5

        usable_w = pdf.w - 2 * margin_mm - 7
        left_x = margin_mm
        left_w = usable_w * (1.0 - side_frac)
        right_x = left_x + left_w + 7
        right_w = usable_w * side_frac

        if template in ("Modern", "Tech", "Functional"):
            pdf.set_fill_color(248, 250, 252)
            pdf.rect(right_x - 3.5, body_top - 4.5, right_w + margin_mm + 3.5, pdf.h - body_top + 4.5, style="F")

        pdf.set_y(body_top)
        for sec in section_order:
            if sec in MAIN_COLUMN_SECTIONS:
                draw_section_in_col(sec, left_x, left_w)
        for cs in custom_sections:
            if cs.get("placement") != "Side":
                draw_custom_section(cs, left_x, left_w)

        pdf.page = 1
        pdf.set_y(body_top)
        for sec in section_order:
            if sec in SIDE_COLUMN_SECTIONS:
                draw_section_in_col(sec, right_x, right_w)
        for cs in custom_sections:
            if cs.get("placement") == "Side":
                draw_custom_section(cs, right_x, right_w)

    return bytes(pdf.output())


def _add_bottom_border(paragraph: Any, hex_color: str) -> None:
    p_pr = paragraph._p.get_or_add_pPr()
    p_bdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "6")
    bottom.set(qn("w:space"), "2")
    bottom.set(qn("w:color"), hex_color.lstrip("#"))
    p_bdr.append(bottom)
    p_pr.append(p_bdr)


def render_resume_docx(resume: dict[str, Any]) -> bytes:
    """Render the resume into an ATS-friendly Microsoft Word (.docx) document."""
    basics = resume.get("basics", {})
    settings = resume.get("settings", {})
    template = str(settings.get("template", "Modern"))
    accent = sanitize_hex_color(settings.get("accent_color"), "#0F766E")
    ar, ag, ab = _hex_to_rgb(accent)
    font_key = str(settings.get("font_family", "Ubuntu"))
    doc_font = "Georgia" if font_key in ("Georgia", "Merriweather") else "Calibri"
    page_size = str(settings.get("page_size", "A4"))
    show_dates = bool(settings.get("show_dates", True))
    hidden = set(settings.get("hidden_sections", []))
    raw_order = [s for s in (settings.get("section_order") or DEFAULT_SECTION_ORDER) if s not in hidden]
    section_order = _ordered_for_template(raw_order, template)
    custom_sections = resume.get("custom_sections", [])

    doc = Document()
    section_cfg = doc.sections[0]
    if page_size == "A4":
        section_cfg.page_width = Inches(8.27)
        section_cfg.page_height = Inches(11.69)
    else:
        section_cfg.page_width = Inches(8.5)
        section_cfg.page_height = Inches(11.0)
    section_cfg.top_margin = Inches(0.55)
    section_cfg.bottom_margin = Inches(0.55)
    section_cfg.left_margin = Inches(0.65)
    section_cfg.right_margin = Inches(0.65)

    right_tab_pos = section_cfg.page_width - section_cfg.left_margin - section_cfg.right_margin
    normal_style = doc.styles["Normal"]
    normal_style.font.name = doc_font
    normal_style.font.size = Pt(10)
    normal_style.font.color.rgb = RGBColor(30, 41, 59)

    name_p = doc.add_paragraph()
    name_p.paragraph_format.space_before = Pt(0)
    name_p.paragraph_format.space_after = Pt(2)
    name_run = name_p.add_run(str(basics.get("full_name", "")).strip() or "Your Name")
    name_run.bold = True
    name_run.font.name = doc_font
    name_run.font.size = Pt(20)
    name_run.font.color.rgb = RGBColor(15, 23, 42)

    headline = str(basics.get("headline", "")).strip()
    if headline:
        hl_p = doc.add_paragraph()
        hl_p.paragraph_format.space_before = Pt(0)
        hl_p.paragraph_format.space_after = Pt(3)
        hl_run = hl_p.add_run(headline)
        hl_run.bold = True
        hl_run.font.name = doc_font
        hl_run.font.size = Pt(10.5)
        hl_run.font.color.rgb = RGBColor(ar, ag, ab)

    contacts = [v for _, v in _contact_items_labeled(basics)]
    if contacts:
        c_p = doc.add_paragraph()
        c_p.paragraph_format.space_before = Pt(0)
        c_p.paragraph_format.space_after = Pt(8)
        c_run = c_p.add_run("  •  ".join(contacts))
        c_run.font.name = doc_font
        c_run.font.size = Pt(9)
        c_run.font.color.rgb = RGBColor(71, 85, 105)
        _add_bottom_border(c_p, "#0F172A" if template == "Simple ATS" else accent)

    def add_section_heading(title: str) -> None:
        h_p = doc.add_paragraph()
        h_p.paragraph_format.space_before = Pt(8)
        h_p.paragraph_format.space_after = Pt(4)
        h_p.paragraph_format.keep_with_next = True
        h_run = h_p.add_run(title.upper())
        h_run.bold = True
        h_run.font.name = doc_font
        h_run.font.size = Pt(10.5)
        h_run.font.color.rgb = RGBColor(15, 23, 42) if template == "Simple ATS" else RGBColor(ar, ag, ab)
        _add_bottom_border(h_p, "#0F172A" if template == "Simple ATS" else "#CBD5E1")

    def add_entry_header(title: str, meta: str, date_str: str) -> None:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(3)
        p.paragraph_format.space_after = Pt(1.5)
        p.paragraph_format.keep_with_next = True
        p.paragraph_format.tab_stops.add_tab_stop(right_tab_pos, WD_TAB_ALIGNMENT.RIGHT)

        r_title = p.add_run(title or meta)
        r_title.bold = True
        r_title.font.size = Pt(10.5)
        r_title.font.color.rgb = RGBColor(15, 23, 42)
        if title and meta:
            r_meta = p.add_run(f" — {meta}")
            r_meta.font.size = Pt(10)
            r_meta.font.color.rgb = RGBColor(71, 85, 105)
        if date_str:
            r_date = p.add_run(f"\t{date_str}")
            r_date.font.size = Pt(9)
            r_date.font.color.rgb = RGBColor(71, 85, 105)

    def add_bullets(bullets: list[str]) -> None:
        for bullet in bullets:
            bp = doc.add_paragraph(style="List Bullet")
            bp.paragraph_format.space_before = Pt(0)
            bp.paragraph_format.space_after = Pt(1.5)
            r = bp.add_run(bullet)
            r.font.name = doc_font
            r.font.size = Pt(9.8)

    summary = str(basics.get("summary", "")).strip()
    for section in section_order:
        if section == "Summary" and summary:
            add_section_heading("Profile")
            sp = doc.add_paragraph(summary)
            sp.paragraph_format.space_after = Pt(4)
        elif section == "Experience":
            entries = [e for e in resume.get("experience", []) if str(e.get("role", "")).strip() or str(e.get("company", "")).strip()]
            if entries:
                add_section_heading("Work experience")
                for exp in entries:
                    role = str(exp.get("role", "")).strip()
                    company = str(exp.get("company", "")).strip()
                    loc = str(exp.get("location", "")).strip()
                    meta = ", ".join(p for p in (company, loc) if p)
                    dates = _format_date_range(exp.get("start_date", ""), exp.get("end_date", ""), bool(exp.get("current"))) if show_dates else ""
                    add_entry_header(role, meta, dates)
                    add_bullets(_clean_bullets(exp.get("bullets", [])))
        elif section == "Projects":
            entries = [p for p in resume.get("projects", []) if str(p.get("name", "")).strip()]
            if entries:
                add_section_heading("Personal projects")
                for proj in entries:
                    meta = " · ".join(p for p in (str(proj.get("stack", "")).strip(), str(proj.get("link", "")).strip()) if p)
                    add_entry_header(str(proj.get("name", "")).strip(), meta, str(proj.get("date", "")).strip() if show_dates else "")
                    add_bullets(_clean_bullets(proj.get("bullets", [])))
        elif section == "Education":
            entries = [ed for ed in resume.get("education", []) if str(ed.get("degree", "")).strip() or str(ed.get("school", "")).strip()]
            if entries:
                add_section_heading("Education")
                for ed in entries:
                    degree = str(ed.get("degree", "")).strip()
                    school = str(ed.get("school", "")).strip()
                    loc = str(ed.get("location", "")).strip()
                    meta = ", ".join(p for p in (school, loc) if p)
                    dates = _format_date_range(ed.get("start_date", ""), ed.get("end_date", "")) if show_dates else ""
                    add_entry_header(degree, meta, dates)
                    gpa = str(ed.get("gpa", "")).strip()
                    hi = str(ed.get("highlights", "")).strip()
                    extra = " · ".join(p for p in (f"GPA: {gpa}" if gpa else "", hi) if p)
                    if extra:
                        doc.add_paragraph(extra)
        elif section == "Volunteering":
            entries = [v for v in resume.get("volunteering", []) if str(v.get("role", "")).strip() or str(v.get("organization", "")).strip()]
            if entries:
                add_section_heading("Volunteering")
                for vol in entries:
                    vol_dates = _format_date_range(vol.get("start_date", ""), vol.get("end_date", "")) if show_dates else ""
                    add_entry_header(str(vol.get("role", "")).strip(), str(vol.get("organization", "")).strip(), vol_dates)
                    if str(vol.get("description", "")).strip():
                        doc.add_paragraph(str(vol.get("description", "")).strip())
        elif section == "Publications":
            entries = [p for p in resume.get("publications", []) if str(p.get("title", "")).strip()]
            if entries:
                add_section_heading("Publications")
                for pub in entries:
                    meta = " · ".join(p for p in (str(pub.get("venue", "")).strip(), str(pub.get("link", "")).strip()) if p)
                    add_entry_header(str(pub.get("title", "")).strip(), meta, str(pub.get("date", "")).strip() if show_dates else "")
        elif section == "Skills":
            entries = [s for s in resume.get("skills", []) if str(s.get("category", "")).strip() or str(s.get("items", "")).strip()]
            if entries:
                add_section_heading("Skills")
                for sk in entries:
                    p = doc.add_paragraph()
                    p.paragraph_format.space_after = Pt(2)
                    cat = str(sk.get("category", "")).strip()
                    if cat:
                        rc = p.add_run(f"{cat}: ")
                        rc.bold = True
                    p.add_run(str(sk.get("items", "")).strip())
        elif section == "Achievements":
            entries = [a for a in resume.get("achievements", []) if str(a.get("title", "")).strip()]
            if entries:
                add_section_heading("Achievements")
                for ach in entries:
                    p = doc.add_paragraph()
                    p.paragraph_format.space_after = Pt(2)
                    rt = p.add_run(_rich_text_plain(str(ach.get("title", "")).strip()))
                    rt.bold = True
                    det = _rich_text_plain(str(ach.get("detail", "")).strip())
                    if det:
                        p.add_run(f" — {det}")
        elif section == "Languages":
            entries = [l for l in resume.get("languages", []) if str(l.get("language", "")).strip()]
            if entries:
                add_section_heading("Languages")
                doc.add_paragraph("  •  ".join(f"{l['language']} ({l.get('level', '')})" for l in entries))
        elif section == "Certifications":
            entries = [c for c in resume.get("certifications", []) if str(c.get("name", "")).strip()]
            if entries:
                add_section_heading("Certificates")
                for cert in entries:
                    add_entry_header(
                        _rich_text_plain(str(cert.get("name", "")).strip()),
                        _rich_text_plain(str(cert.get("issuer", "")).strip()),
                        str(cert.get("date", "")).strip() if show_dates else "",
                    )
        elif section == "Interests":
            raw_int = str(resume.get("interests", "")).strip()
            if raw_int:
                add_section_heading("Interests")
                doc.add_paragraph(raw_int)

    for cs in custom_sections:
        items = [it for it in cs.get("items", []) if str(it.get("heading", "")).strip() or str(it.get("description", "")).strip()]
        if items:
            add_section_heading(str(cs.get("title", "Custom section")))
            for it in items:
                add_entry_header(
                    str(it.get("heading", "")).strip(),
                    str(it.get("subheading", "")).strip(),
                    str(it.get("date", "")).strip() if show_dates else "",
                )
                if str(it.get("description", "")).strip():
                    doc.add_paragraph(str(it.get("description", "")).strip())

    buffer = BytesIO()
    doc.save(buffer)
    return buffer.getvalue()


def render_resume_markdown(resume: dict[str, Any]) -> str:
    basics = resume.get("basics", {})
    settings = resume.get("settings", {})
    show_dates = bool(settings.get("show_dates", True))
    hidden = set(settings.get("hidden_sections", []))
    raw_order = [s for s in (settings.get("section_order") or DEFAULT_SECTION_ORDER) if s not in hidden]
    section_order = _ordered_for_template(raw_order, str(settings.get("template", "Modern")))

    lines: list[str] = []
    full_name = str(basics.get("full_name", "")).strip() or "Your Name"
    lines.append(f"# {full_name}")
    headline = str(basics.get("headline", "")).strip()
    if headline:
        lines.append(f"**{headline}**")
    contacts = [v for _, v in _contact_items_labeled(basics)]
    if contacts:
        lines.append(" | ".join(contacts))
    lines.append("")

    summary = str(basics.get("summary", "")).strip()
    for section in section_order:
        if section == "Summary" and summary:
            lines.extend(["## Profile", summary, ""])
        elif section == "Experience":
            entries = [e for e in resume.get("experience", []) if str(e.get("role", "")).strip() or str(e.get("company", "")).strip()]
            if entries:
                lines.append("## Work experience")
                for exp in entries:
                    role = str(exp.get("role", "")).strip()
                    company = str(exp.get("company", "")).strip()
                    loc = str(exp.get("location", "")).strip()
                    dates = _format_date_range(exp.get("start_date", ""), exp.get("end_date", ""), bool(exp.get("current"))) if show_dates else ""
                    title = f"**{role}**" if role else ""
                    meta = ", ".join(p for p in (company, loc) if p)
                    header = " — ".join(p for p in (title, meta) if p)
                    if dates:
                        header = f"{header} ({dates})"
                    lines.append(header)
                    for b in _clean_bullets(exp.get("bullets", [])):
                        lines.append(f"- {b}")
                    lines.append("")
        elif section == "Projects":
            entries = [p for p in resume.get("projects", []) if str(p.get("name", "")).strip()]
            if entries:
                lines.append("## Personal projects")
                for proj in entries:
                    meta = " · ".join(
                        p for p in (
                            str(proj.get("stack", "")).strip(),
                            str(proj.get("link", "")).strip(),
                            str(proj.get("date", "")).strip() if show_dates else "",
                        )
                        if p
                    )
                    lines.append(f"**{proj['name']}**" + (f" ({meta})" if meta else ""))
                    for b in _clean_bullets(proj.get("bullets", [])):
                        lines.append(f"- {b}")
                    lines.append("")
        elif section == "Education":
            entries = [ed for ed in resume.get("education", []) if str(ed.get("degree", "")).strip() or str(ed.get("school", "")).strip()]
            if entries:
                lines.append("## Education")
                for ed in entries:
                    degree = str(ed.get("degree", "")).strip()
                    school = str(ed.get("school", "")).strip()
                    dates = _format_date_range(ed.get("start_date", ""), ed.get("end_date", "")) if show_dates else ""
                    header = " — ".join(p for p in (f"**{degree}**" if degree else "", school) if p)
                    if dates:
                        header = f"{header} ({dates})"
                    lines.append(header)
                    lines.append("")
        elif section == "Volunteering":
            entries = [v for v in resume.get("volunteering", []) if str(v.get("role", "")).strip() or str(v.get("organization", "")).strip()]
            if entries:
                lines.append("## Volunteering")
                for vol in entries:
                    lines.append(f"- **{vol.get('role') or vol.get('organization')}** — {vol.get('organization', '')}: {vol.get('description', '')}")
                lines.append("")
        elif section == "Publications":
            entries = [p for p in resume.get("publications", []) if str(p.get("title", "")).strip()]
            if entries:
                lines.append("## Publications")
                for pub in entries:
                    pub_meta = ", ".join(
                        p for p in (
                            str(pub.get("venue", "")).strip(),
                            str(pub.get("date", "")).strip() if show_dates else "",
                        )
                        if p
                    )
                    lines.append(f"- **{pub['title']}**" + (f" ({pub_meta})" if pub_meta else ""))
                lines.append("")
        elif section == "Skills":
            entries = [s for s in resume.get("skills", []) if str(s.get("category", "")).strip() or str(s.get("items", "")).strip()]
            if entries:
                lines.append("## Skills")
                for sk in entries:
                    cat = str(sk.get("category", "")).strip()
                    items = str(sk.get("items", "")).strip()
                    lines.append(f"- **{cat}:** {items}" if cat else f"- {items}")
                lines.append("")
        elif section == "Achievements":
            entries = [a for a in resume.get("achievements", []) if str(a.get("title", "")).strip()]
            if entries:
                lines.append("## Achievements")
                for ach in entries:
                    det = str(ach.get("detail", "")).strip()
                    lines.append(f"- **{ach['title']}**" + (f": {det}" if det else ""))
                lines.append("")
        elif section == "Languages":
            entries = [l for l in resume.get("languages", []) if str(l.get("language", "")).strip()]
            if entries:
                lines.append("## Languages")
                for lang in entries:
                    lines.append(f"- **{lang['language']}** — {lang.get('level', '')}")
                lines.append("")
        elif section == "Certifications":
            entries = [c for c in resume.get("certifications", []) if str(c.get("name", "")).strip()]
            if entries:
                lines.append("## Certificates")
                for cert in entries:
                    c_issuer = str(cert.get("issuer", "")).strip()
                    c_date = str(cert.get("date", "")).strip() if show_dates else ""
                    c_line = f"- **{cert['name']}**"
                    if c_issuer:
                        c_line += f" — {c_issuer}"
                    if c_date:
                        c_line += f" ({c_date})"
                    lines.append(c_line)
                lines.append("")
        elif section == "Interests":
            raw_int = str(resume.get("interests", "")).strip()
            if raw_int:
                lines.extend(["## Interests", raw_int, ""])

    for cs in resume.get("custom_sections", []):
        items = [it for it in cs.get("items", []) if str(it.get("heading", "")).strip() or str(it.get("description", "")).strip()]
        if items:
            lines.append(f"## {cs.get('title', 'Custom section')}")
            for it in items:
                lines.append(f"- **{it.get('heading', '')}** {it.get('description', '')}".strip())
            lines.append("")

    return "\n".join(lines).strip() + "\n"


def export_resume_json(resume: dict[str, Any]) -> str:
    return json.dumps(resume, indent=2, ensure_ascii=False)


def safe_filename_stem(full_name: str) -> str:
    cleaned = re.sub(r"[^A-Za-z0-9_-]+", "_", full_name.strip()).strip("_")
    return cleaned or "resume"


# ---------------------------------------------------------------------------
# Matching Cover Letter Exporters (Novoresume Premium)
# ---------------------------------------------------------------------------
def render_cover_letter_html(resume: dict[str, Any], cover: dict[str, Any]) -> str:
    """Render a cover letter visually matched to the active resume theme & font."""
    basics = resume.get("basics", {})
    settings = resume.get("settings", {})
    accent = sanitize_hex_color(settings.get("accent_color"), "#EAB308")
    secondary = sanitize_hex_color(settings.get("secondary_color"), "#09090B")
    accent_rgb = _hex_to_rgb(accent)
    accent_ink = _rgb_hex(_tint_rgb(accent_rgb, -0.45)) if _is_light_color(accent_rgb) else accent
    font_key = str(settings.get("font_family", "Ubuntu"))
    font_stack, google_font_url = _FONT_CSS_MAP.get(font_key, _FONT_CSS_MAP["Ubuntu"])
    page_size = str(settings.get("page_size", "A4"))
    page_width = "210mm" if page_size == "A4" else "8.5in"
    min_height = "297mm" if page_size == "A4" else "11in"

    full_name = str(basics.get("full_name", "")).strip() or "Your Name"
    headline = str(basics.get("headline", "")).strip()
    contacts = _contact_items_labeled(basics)
    def _render_cl_contact(kind: str, raw_val: str) -> str:
        disp = _display_link_text(raw_val) if kind in ("website", "linkedin", "github") else raw_val
        href = _link_href(kind, raw_val)
        inner = (
            f'<a class="resume-link" href="{_esc(href)}" target="_blank" rel="noopener noreferrer">{_esc(disp)}</a>'
            if href
            else f"<span>{_esc(disp)}</span>"
        )
        return f'<span class="contact-item"><span class="contact-ico">{_SVG_ICONS[kind]}</span>{inner}</span>'

    contacts_html = "".join(_render_cl_contact(k, v) for k, v in contacts)

    paragraphs = [p.strip() for p in str(cover.get("body", "")).split("\n\n") if p.strip()]
    body_html = "".join(f"<p>{_esc(p)}</p>" for p in paragraphs)

    css = f"""
    :root {{ --accent: {accent}; --accent-ink: {accent_ink}; --secondary: {secondary}; }}
    * {{ box-sizing: border-box; }}
    body {{
        margin: 0;
        padding: 12px 8px;
        background: #09090b;
        font-family: {font_stack};
        color: #1e293b;
        font-size: 12px;
        line-height: 1.55;
    }}
    .page-wrapper {{ display: flex; justify-content: center; }}
    .sheet {{
        width: 100%;
        max-width: {page_width};
        min-height: {min_height};
        background: #ffffff;
        box-shadow: 0 10px 28px rgba(0, 0, 0, 0.35);
        border-radius: 3px;
        overflow: hidden;
    }}
    .banner {{
        background: var(--secondary);
        color: #ffffff;
        padding: 26px 36px 20px 36px;
        border-bottom: 4px solid var(--accent);
    }}
    .name {{ margin: 0; font-size: 24px; font-weight: 700; }}
    .hl {{ margin-top: 4px; font-size: 13px; color: #cbd5e1; }}
    .contacts {{
        margin-top: 12px;
        padding-top: 10px;
        border-top: 1px solid rgba(255,255,255,0.16);
        display: flex;
        flex-wrap: wrap;
        gap: 6px 16px;
        font-size: 11px;
        color: #e2e8f0;
    }}
    .contact-item {{ display: inline-flex; align-items: center; gap: 5px; }}
    .contact-ico {{ display: inline-flex; opacity: 0.9; }}
    .content {{ padding: 32px 40px; }}
    .meta-row {{ display: flex; justify-content: space-between; align-items: flex-start; margin-bottom: 22px; color: #475569; font-size: 11.5px; }}
    .recipient strong {{ color: #0f172a; font-size: 12.5px; }}
    .subject {{ font-weight: 700; color: var(--accent-ink); font-size: 13px; margin-bottom: 14px; }}
    p {{ margin: 0 0 12px 0; }}
    .signature {{ margin-top: 22px; }}
    .sig-name {{ font-weight: 700; color: #0f172a; font-size: 13px; margin-top: 6px; }}
    @page {{ size: {page_size}; margin: 0; }}
    @media print {{
        body {{ background: #ffffff; padding: 0; }}
        .sheet {{ box-shadow: none; max-width: 100%; min-height: auto; }}
    }}
    """
    font_link = f'<link rel="stylesheet" href="{google_font_url}">' if google_font_url else ""
    return f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8" />
<title>{_esc(full_name)} — Cover Letter</title>
{font_link}
<style>{css}</style>
</head>
<body>
<div class="page-wrapper">
    <article class="sheet">
        <header class="banner">
            <h1 class="name">{_esc(full_name)}</h1>
            {f'<div class="hl">{_esc(headline)}</div>' if headline else ''}
            {f'<div class="contacts">{contacts_html}</div>' if contacts else ''}
        </header>
        <main class="content">
            <div class="meta-row">
                <div class="recipient">
                    <div><strong>{_esc(cover.get('recipient_name', ''))}</strong></div>
                    {f"<div>{_esc(cover.get('recipient_title', ''))}</div>" if cover.get('recipient_title') else ''}
                    {f"<div>{_esc(cover.get('company', ''))}</div>" if cover.get('company') else ''}
                    {f"<div>{_esc(cover.get('company_address', ''))}</div>" if cover.get('company_address') else ''}
                </div>
                <div>{_esc(cover.get('date', ''))}</div>
            </div>
            {f"<div class='subject'>{_esc(cover.get('subject', ''))}</div>" if cover.get('subject') else ''}
            <p><strong>{_esc(cover.get('salutation', ''))}</strong></p>
            <p>{_esc(cover.get('opening', ''))}</p>
            {body_html}
            <p>{_esc(cover.get('closing', ''))}</p>
            <div class="signature">
                <div>{_esc(cover.get('sign_off', 'Sincerely,'))}</div>
                <div class="sig-name">{_esc(cover.get('signature_name') or full_name)}</div>
            </div>
        </main>
    </article>
</div>
</body>
</html>"""


def render_cover_letter_pdf(resume: dict[str, Any], cover: dict[str, Any]) -> bytes:
    basics = resume.get("basics", {})
    settings = resume.get("settings", {})
    accent_rgb = _hex_to_rgb(sanitize_hex_color(settings.get("accent_color"), "#EAB308"))
    accent_ink_rgb = _tint_rgb(accent_rgb, -0.45) if _is_light_color(accent_rgb) else accent_rgb
    secondary_rgb = _hex_to_rgb(sanitize_hex_color(settings.get("secondary_color"), "#09090B"))
    page_size = str(settings.get("page_size", "A4"))
    font_key = str(settings.get("font_family", "Ubuntu"))

    pdf = FPDF(orientation="P", unit="mm", format="A4" if page_size == "A4" else "Letter")
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.set_margins(left=16, top=14, right=16)
    pdf.add_page()

    ttf_pair = _find_ttf_font_pair(font_key)
    unicode_ok = False
    if ttf_pair is not None:
        pdf.add_font("BodyFont", "", str(ttf_pair[0]))
        pdf.add_font("BodyFont", "B", str(ttf_pair[1]))
        font_name = "BodyFont"
        unicode_ok = True
    else:
        font_name = "Times" if font_key in ("Georgia", "Merriweather") else "Helvetica"

    def txt(val: Any) -> str:
        return _safe_pdf_text(str(val or "").strip(), unicode_ok)

    full_name = txt(basics.get("full_name")) or "Your Name"
    headline = txt(basics.get("headline"))
    contact_segments = [
        (txt(_display_link_text(v) if k in ("website", "linkedin", "github") else v), _link_href(k, v))
        for k, v in _contact_items_labeled(basics)
    ]
    contact_segments = [(d, h) for d, h in contact_segments if d]
    contact_sep = " • " if unicode_ok else " | "
    dark_link_rgb = (254, 240, 138) if _is_light_color(accent_rgb) else (226, 232, 240)

    pdf.set_font(font_name, "", 8.5)
    contact_lines = _count_segment_lines(pdf, pdf.w - 32, contact_segments, contact_sep) if contact_segments else 0
    banner_h = (25 + contact_lines * 4.2 + 3.0) if contact_segments else 24
    pdf.set_fill_color(*secondary_rgb)
    pdf.rect(0, 0, pdf.w, banner_h, style="F")
    pdf.set_fill_color(*accent_rgb)
    pdf.rect(0, banner_h, pdf.w, 1.4, style="F")

    pdf.set_xy(16, 6.5)
    pdf.set_font(font_name, "B", 18)
    pdf.set_text_color(255, 255, 255)
    pdf.cell(pdf.w - 32, 7.5, full_name, new_x="LMARGIN", new_y="NEXT")
    if headline:
        pdf.set_x(16)
        pdf.set_font(font_name, "", 10)
        pdf.set_text_color(203, 213, 225)
        pdf.cell(pdf.w - 32, 5, headline, new_x="LMARGIN", new_y="NEXT")
    if contact_segments:
        pdf.set_font(font_name, "", 8.5)
        _pdf_draw_linked_segments(
            pdf,
            16,
            max(22.5, banner_h - contact_lines * 4.2 - 1.5),
            pdf.w - 32,
            4.0,
            contact_segments,
            sep=contact_sep,
            text_rgb=(226, 232, 240),
            link_rgb=dark_link_rgb,
        )

    pdf.set_y(banner_h + 10)
    usable_w = pdf.w - 32
    y_meta = pdf.get_y()
    pdf.set_font(font_name, "B", 10)
    pdf.set_text_color(15, 23, 42)
    pdf.cell(usable_w - 45, 5, txt(cover.get("recipient_name")), new_x="LMARGIN", new_y="NEXT")
    pdf.set_font(font_name, "", 9.5)
    pdf.set_text_color(71, 85, 105)
    for k in ("recipient_title", "company", "company_address"):
        val = txt(cover.get(k))
        if val:
            pdf.cell(usable_w - 45, 4.6, val, new_x="LMARGIN", new_y="NEXT")
    y_after = pdf.get_y()

    pdf.set_xy(16 + usable_w - 45, y_meta)
    pdf.cell(45, 5, txt(cover.get("date")), align="R")
    pdf.set_y(max(y_after + 5, y_meta + 18))

    subj = txt(cover.get("subject"))
    if subj:
        pdf.set_font(font_name, "B", 10.5)
        pdf.set_text_color(*accent_ink_rgb)
        pdf.multi_cell(usable_w, 5.2, subj)
        pdf.ln(3)

    pdf.set_font(font_name, "B", 10)
    pdf.set_text_color(15, 23, 42)
    pdf.multi_cell(usable_w, 5, txt(cover.get("salutation")))
    pdf.ln(2.5)

    pdf.set_font(font_name, "", 10)
    pdf.set_text_color(30, 41, 59)
    if txt(cover.get("opening")):
        pdf.multi_cell(usable_w, 5.2, txt(cover.get("opening")))
        pdf.ln(3)
    for para in [p.strip() for p in str(cover.get("body", "")).split("\n\n") if p.strip()]:
        pdf.multi_cell(usable_w, 5.2, txt(para))
        pdf.ln(3)
    if txt(cover.get("closing")):
        pdf.multi_cell(usable_w, 5.2, txt(cover.get("closing")))
        pdf.ln(5)

    pdf.multi_cell(usable_w, 5, txt(cover.get("sign_off") or "Sincerely,"))
    pdf.ln(2)
    pdf.set_font(font_name, "B", 10.5)
    pdf.set_text_color(15, 23, 42)
    pdf.multi_cell(usable_w, 5, txt(cover.get("signature_name")) or full_name)

    return bytes(pdf.output())


def render_cover_letter_docx(resume: dict[str, Any], cover: dict[str, Any]) -> bytes:
    basics = resume.get("basics", {})
    settings = resume.get("settings", {})
    accent = sanitize_hex_color(settings.get("accent_color"), "#0F766E")
    ar, ag, ab = _hex_to_rgb(accent)
    page_size = str(settings.get("page_size", "A4"))
    font_key = str(settings.get("font_family", "Ubuntu"))
    doc_font = "Georgia" if font_key in ("Georgia", "Merriweather") else "Calibri"

    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Inches(8.27 if page_size == "A4" else 8.5)
    sec.page_height = Inches(11.69 if page_size == "A4" else 11.0)
    sec.top_margin = Inches(0.7)
    sec.bottom_margin = Inches(0.7)
    sec.left_margin = Inches(0.75)
    sec.right_margin = Inches(0.75)

    doc.styles["Normal"].font.name = doc_font
    doc.styles["Normal"].font.size = Pt(10.5)

    full_name = str(basics.get("full_name", "")).strip() or "Your Name"
    p_name = doc.add_paragraph()
    r = p_name.add_run(full_name)
    r.bold = True
    r.font.size = Pt(18)
    r.font.color.rgb = RGBColor(15, 23, 42)

    contacts = [v for _, v in _contact_items_labeled(basics)]
    if contacts:
        pc = doc.add_paragraph("  •  ".join(contacts))
        _add_bottom_border(pc, accent)

    doc.add_paragraph(str(cover.get("date", "")))
    rec_lines = [
        str(cover.get("recipient_name", "")).strip(),
        str(cover.get("recipient_title", "")).strip(),
        str(cover.get("company", "")).strip(),
        str(cover.get("company_address", "")).strip(),
    ]
    doc.add_paragraph("\n".join(x for x in rec_lines if x))

    subj = str(cover.get("subject", "")).strip()
    if subj:
        ps = doc.add_paragraph()
        rs = ps.add_run(subj)
        rs.bold = True
        rs.font.color.rgb = RGBColor(ar, ag, ab)

    doc.add_paragraph(str(cover.get("salutation", "")))
    if str(cover.get("opening", "")).strip():
        doc.add_paragraph(str(cover.get("opening", "")).strip())
    for para in [p.strip() for p in str(cover.get("body", "")).split("\n\n") if p.strip()]:
        doc.add_paragraph(para)
    if str(cover.get("closing", "")).strip():
        doc.add_paragraph(str(cover.get("closing", "")).strip())

    sig_p = doc.add_paragraph(f"{cover.get('sign_off', 'Sincerely,')}\n")
    rsig = sig_p.add_run(str(cover.get("signature_name") or full_name))
    rsig.bold = True

    buf = BytesIO()
    doc.save(buf)
    return buf.getvalue()
