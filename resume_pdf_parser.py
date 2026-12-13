"""PDF-to-Resume extraction powered by PyMuPDF and NVIDIA Nemotron Vision-Language API."""

from __future__ import annotations

import base64
from copy import deepcopy
import hashlib
import json
import os
from pathlib import Path
import re
import secrets
import tomllib
from typing import Any

import pymupdf
from openai import OpenAI

from resume_models import LANGUAGE_LEVELS, TEMPLATES, normalize_resume

NVIDIA_BASE_URL = "https://integrate.api.nvidia.com/v1"
NVIDIA_MODEL = "nvidia/nemotron-3.5-super-vl-120b-a12b"

_SCHEMA_GUIDE = """{
  "basics": {
    "full_name": "string",
    "headline": "string (current job title or target role)",
    "email": "string",
    "phone": "string",
    "location": "string",
    "website": "string",
    "linkedin": "string",
    "github": "string",
    "summary": "string (professional summary / profile paragraph)"
  },
  "experience": [
    {
      "role": "string",
      "company": "string",
      "location": "string",
      "start_date": "string (e.g. 03/2023)",
      "end_date": "string (e.g. Present or 02/2025)",
      "current": true,
      "bullets": ["string (achievement or responsibility bullet)"]
    }
  ],
  "education": [
    {
      "degree": "string",
      "school": "string",
      "location": "string",
      "start_date": "string",
      "end_date": "string",
      "gpa": "string",
      "highlights": "string"
    }
  ],
  "projects": [
    {
      "name": "string",
      "stack": "string (comma-separated tools/tech)",
      "link": "string",
      "date": "string",
      "bullets": ["string"]
    }
  ],
  "skills": [
    {
      "category": "string (group name like Languages, Cloud, Design)",
      "items": "string (comma-separated skills)",
      "level": 4
    }
  ],
  "achievements": [
    {
      "title": "string",
      "detail": "string"
    }
  ],
  "languages": [
    {
      "language": "string",
      "level": "Native / Bilingual | Full Professional | Professional Working | Limited Working | Elementary"
    }
  ],
  "certifications": [
    {
      "name": "string",
      "issuer": "string",
      "date": "string"
    }
  ],
  "volunteering": [
    {
      "role": "string",
      "organization": "string",
      "start_date": "string",
      "end_date": "string",
      "description": "string"
    }
  ],
  "publications": [
    {
      "title": "string",
      "venue": "string",
      "date": "string",
      "link": "string"
    }
  ],
  "interests": "string (comma-separated)",
  "custom_sections": [
    {
      "title": "string",
      "placement": "Main | Side",
      "items": [
        {
          "heading": "string",
          "subheading": "string",
          "date": "string",
          "description": "string"
        }
      ]
    }
  ]
}"""


_ENC_PREFIX = "enc1:"
_ENC_PEPPER = b"novoresume-studio-nvidia-key-codec-v1"
_DEFAULT_SECRETS_PATH = Path(__file__).resolve().parent / ".streamlit" / "secrets.toml"


def _derive_keystream(salt: bytes, length: int) -> bytes:
    blocks: list[bytes] = []
    counter = 0
    total = 0
    while total < length:
        digest = hashlib.sha256(salt + counter.to_bytes(4, "big") + _ENC_PEPPER).digest()
        blocks.append(digest)
        total += len(digest)
        counter += 1
    return b"".join(blocks)[:length]


def encode_api_key(plain_key: str, *, salt: bytes | None = None) -> str:
    """Encode an API key into an opaque 'enc1:...' string so plaintext is never stored."""
    cleaned = str(plain_key or "").strip()
    if not cleaned:
        return ""
    if cleaned.startswith(_ENC_PREFIX):
        return cleaned
    raw_salt = salt if salt is not None else secrets.token_bytes(16)
    if len(raw_salt) != 16:
        raise ValueError("Salt must be 16 bytes.")
    plain_bytes = cleaned.encode("utf-8")
    stream = _derive_keystream(raw_salt, len(plain_bytes))
    cipher = bytes(b ^ k for b, k in zip(plain_bytes, stream))
    token = base64.urlsafe_b64encode(raw_salt + cipher).decode("ascii")
    return f"{_ENC_PREFIX}{token}"


def decode_api_key(token: str) -> str:
    """Decode an 'enc1:...' key at API-call time; returns plain strings unchanged."""
    cleaned = str(token or "").strip()
    if not cleaned or not cleaned.startswith(_ENC_PREFIX):
        return cleaned
    try:
        raw = base64.urlsafe_b64decode(cleaned[len(_ENC_PREFIX) :].encode("ascii"))
        if len(raw) <= 16:
            raise ValueError("Truncated key payload.")
        raw_salt, cipher = raw[:16], raw[16:]
        stream = _derive_keystream(raw_salt, len(cipher))
        return bytes(b ^ k for b, k in zip(cipher, stream)).decode("utf-8")
    except Exception as exc:
        raise ValueError("Encoded NVIDIA API key is invalid or corrupted.") from exc


def save_encoded_nvidia_api_key(
    plain_key: str,
    *,
    secrets_path: Path | None = None,
) -> Path:
    """Encode the API key and persist only the encoded token into gitignored secrets.toml."""
    encoded = encode_api_key(plain_key)
    if not encoded:
        raise ValueError("API key cannot be empty.")
    target = secrets_path or _DEFAULT_SECRETS_PATH
    target.parent.mkdir(parents=True, exist_ok=True)
    preserved: list[str] = []
    if target.is_file():
        for line in target.read_text(encoding="utf-8").splitlines():
            stripped = line.strip()
            if stripped.startswith(("NVIDIA_API_KEY=", "NVIDIA_API_KEY =", "NVIDIA_API_KEY_ENC=", "NVIDIA_API_KEY_ENC =")):
                continue
            preserved.append(line)
    preserved.append(f'NVIDIA_API_KEY_ENC = "{encoded}"')
    target.write_text("\n".join(preserved).strip() + "\n", encoding="utf-8")
    return target


def _read_secrets_file_key(secrets_path: Path | None = None) -> str:
    target = secrets_path or _DEFAULT_SECRETS_PATH
    if not target.is_file():
        return ""
    try:
        data = tomllib.loads(target.read_text(encoding="utf-8"))
    except Exception:
        return ""
    for k in ("NVIDIA_API_KEY_ENC", "NVIDIA_API_KEY"):
        val = str(data.get(k, "")).strip()
        if val:
            return decode_api_key(val)
    return ""


def resolve_nvidia_api_key(
    explicit_key: str = "",
    *,
    secrets_path: Path | None = None,
) -> str:
    """Resolve and decode NVIDIA API key from explicit input, environment, or Streamlit secrets."""
    if explicit_key and explicit_key.strip():
        return decode_api_key(explicit_key.strip())
    for env_name in ("NVIDIA_API_KEY_ENC", "NVIDIA_API_KEY"):
        env_val = os.environ.get(env_name, "").strip()
        if env_val:
            return decode_api_key(env_val)
    if secrets_path is None:
        try:
            import streamlit as st

            for sec_name in ("NVIDIA_API_KEY_ENC", "NVIDIA_API_KEY"):
                sec_val = str(st.secrets.get(sec_name, "")).strip()
                if sec_val:
                    return decode_api_key(sec_val)
        except Exception:
            pass
    return _read_secrets_file_key(secrets_path)


_URL_TEXT_RE = re.compile(
    r"(https?://[^\s<>()\"']+|(?:www\.)?(?:linkedin\.com/in|github\.com)/[^\s<>()\"']+)",
    re.IGNORECASE,
)


def _extract_anchor_for_rect(page: Any, rect: Any, words: list[tuple[Any, ...]]) -> str:
    """Return exact visible text overlapping a PDF link annotation rectangle."""
    x0, y0, x1, y1 = float(rect.x0), float(rect.y0), float(rect.x1), float(rect.y1)
    pad_x0, pad_y0, pad_x1, pad_y1 = x0 - 2.0, y0 - 2.0, x1 + 2.0, y1 + 2.0
    matched: list[tuple[float, float, str]] = []
    for w in words:
        wx0, wy0, wx1, wy1, text = float(w[0]), float(w[1]), float(w[2]), float(w[3]), str(w[4])
        cx = (wx0 + wx1) * 0.5
        cy = (wy0 + wy1) * 0.5
        if pad_x0 <= cx <= pad_x1 and pad_y0 <= cy <= pad_y1:
            matched.append((wy0, wx0, text))

    if not matched:
        rect_cy = (y0 + y1) * 0.5
        rect_cx = (x0 + x1) * 0.5
        nearest: list[tuple[float, str]] = []
        for w in words:
            wx0, wy0, wx1, wy1, text = float(w[0]), float(w[1]), float(w[2]), float(w[3]), str(w[4])
            cy = (wy0 + wy1) * 0.5
            if abs(cy - rect_cy) <= 7.0:
                dx = max(0.0, x0 - wx1, wx0 - x1)
                if dx <= 55.0:
                    nearest.append((abs(((wx0 + wx1) * 0.5) - rect_cx), text))
        if nearest:
            nearest.sort(key=lambda item: item[0])
            return nearest[0][1].strip()
        return ""

    matched.sort(key=lambda item: (round(item[0], 1), item[1]))
    return " ".join(item[2] for item in matched).strip()


def _extract_context_for_rect(rect: Any, words: list[tuple[Any, ...]]) -> str:
    """Return text from the same/preceding line near a PDF link annotation rectangle."""
    y0, y1 = float(rect.y0), float(rect.y1)
    ctx_words: list[tuple[float, float, str]] = []
    for w in words:
        wx0, wy0, wx1, wy1, text = float(w[0]), float(w[1]), float(w[2]), float(w[3]), str(w[4])
        cy = (wy0 + wy1) * 0.5
        if (y0 - 22.0) <= cy <= (y1 + 4.0):
            ctx_words.append((wy0, wx0, text))
    ctx_words.sort(key=lambda item: (round(item[0], 1), item[1]))
    return " ".join(item[2] for item in ctx_words)[:180].strip()


def extract_pdf_links(pdf_bytes: bytes) -> list[dict[str, str]]:
    """Extract URI link annotations and visible URLs with surrounding anchor/context text from a PDF."""
    if not pdf_bytes:
        return []

    doc = pymupdf.open(stream=pdf_bytes, filetype="pdf")
    results: list[dict[str, str]] = []
    seen_pairs: set[tuple[str, str]] = set()
    seen_uris: set[str] = set()

    try:
        for page_idx in range(doc.page_count):
            page = doc.load_page(page_idx)
            words = page.get_text("words") or []
            for lnk in page.get_links() or []:
                uri = str(lnk.get("uri") or "").strip()
                if not uri:
                    continue
                lower_uri = uri.lower()
                if not (
                    lower_uri.startswith(("http://", "https://", "mailto:"))
                    or ("." in uri and " " not in uri)
                ):
                    continue
                rect = lnk.get("from")
                anchor = _extract_anchor_for_rect(page, rect, words) if rect is not None else ""
                context = _extract_context_for_rect(rect, words) if rect is not None else ""
                pair_key = (lower_uri, anchor.lower())
                if pair_key not in seen_pairs:
                    seen_pairs.add(pair_key)
                    seen_uris.add(lower_uri)
                    results.append(
                        {
                            "page": str(page_idx + 1),
                            "anchor": anchor,
                            "uri": uri,
                            "context": context,
                        }
                    )

            txt = page.get_text("text") or ""
            for m in _URL_TEXT_RE.finditer(txt):
                raw_url = m.group(1).rstrip(".,;:")
                norm_url = raw_url if raw_url.lower().startswith(("http://", "https://")) else f"https://{raw_url}"
                if norm_url.lower() not in seen_uris and raw_url.lower() not in seen_uris:
                    seen_uris.add(norm_url.lower())
                    results.append({"page": str(page_idx + 1), "anchor": "", "uri": norm_url, "context": ""})
    finally:
        doc.close()

    return results


def extract_pdf_pages_and_text(
    pdf_bytes: bytes,
    *,
    max_pages: int = 3,
    dpi: int = 150,
) -> tuple[list[str], str]:
    """Render PDF pages to base64 PNG data URIs and extract embedded plain text."""
    if not pdf_bytes:
        raise ValueError("Uploaded PDF is empty.")

    doc = pymupdf.open(stream=pdf_bytes, filetype="pdf")
    try:
        if doc.page_count == 0:
            raise ValueError("Uploaded PDF has no pages.")

        zoom = dpi / 72.0
        matrix = pymupdf.Matrix(zoom, zoom)
        image_uris: list[str] = []
        text_chunks: list[str] = []

        for page_idx in range(doc.page_count):
            page = doc.load_page(page_idx)
            txt = page.get_text("text").strip()
            if txt:
                text_chunks.append(f"--- Page {page_idx + 1} ---\n{txt}")
            if page_idx < max_pages:
                pix = page.get_pixmap(matrix=matrix, alpha=False)
                b64 = base64.b64encode(pix.tobytes("png")).decode("ascii")
                image_uris.append(f"data:image/png;base64,{b64}")

        full_text = "\n\n".join(text_chunks)[:14000]
        return image_uris, full_text
    finally:
        doc.close()


def extract_json_object(raw_text: str) -> dict[str, Any]:
    """Parse a JSON object from model output, stripping thinking tags or code fences."""
    cleaned = re.sub(r"<think>.*?</think>", "", str(raw_text or ""), flags=re.DOTALL).strip()

    fence_match = re.search(r"```(?:json)?\s*(\{.*\})\s*```", cleaned, flags=re.DOTALL | re.IGNORECASE)
    if fence_match:
        cleaned = fence_match.group(1).strip()

    try:
        parsed = json.loads(cleaned)
        if isinstance(parsed, dict):
            return parsed
    except json.JSONDecodeError:
        pass

    start = cleaned.find("{")
    end = cleaned.rfind("}")
    if start != -1 and end != -1 and end > start:
        parsed = json.loads(cleaned[start : end + 1])
        if isinstance(parsed, dict):
            return parsed

    raise ValueError("Model response did not contain a valid JSON resume object.")


_BRACKET_PLACEHOLDER_RE = re.compile(r"^\[[^\[\]]{2,48}\]$")
_EMBEDDED_URI_RE = re.compile(r"(?:https?://[^\s<>()\"'\]]+|mailto:[^\s<>()\"'\]]+)", re.IGNORECASE)
_GENERIC_LINK_LABELS = {
    "", "link", "url", "linkedin", "github", "portfolio", "website", "site",
    "profile", "demo", "live", "live demo", "repo", "repository", "code", "view",
    "verify", "verify credential", "credential", "certificate", "cert",
}
_NOISE_URL_TOKENS = {
    "https", "http", "www", "com", "org", "net", "github", "linkedin",
    "profile", "verify", "credential", "certificate", "cert", "link", "view",
    "intermediate", "basic", "advanced",
}


def _is_generic_or_empty_link(value: Any) -> bool:
    val = str(value or "").strip().lower()
    if val in _GENERIC_LINK_LABELS:
        return True
    if _EMBEDDED_URI_RE.search(val):
        return False
    return "." not in val and "/" not in val


def _url_tokens(text: str) -> set[str]:
    return {
        tok
        for tok in re.findall(r"[a-z0-9]{3,}", text.lower())
        if tok not in _NOISE_URL_TOKENS
    }


def _collect_existing_uris(resume: dict[str, Any]) -> set[str]:
    used: set[str] = set()
    for match in _EMBEDDED_URI_RE.finditer(json.dumps(resume, ensure_ascii=False)):
        used.add(match.group(0).rstrip(".,;:").lower())
    return used


def _match_best_link(title: str, links: list[dict[str, str]], used_uris: set[str]) -> str:
    title_tokens = _url_tokens(title)
    if not title_tokens:
        return ""
    best_uri = ""
    best_score = 0
    for item in links:
        uri = item.get("uri", "")
        if not uri or uri.lower() in used_uris or uri.lower().startswith("mailto:"):
            continue
        if "linkedin.com/in/" in uri.lower():
            continue
        candidate_tokens = _url_tokens(
            f"{item.get('anchor', '')} {item.get('context', '')} {uri}"
        )
        score = len(title_tokens & candidate_tokens)
        if score > best_score:
            best_score = score
            best_uri = uri
    return best_uri if best_score > 0 else ""


def _match_inline_segment_link(
    segment: str,
    entry_title: str,
    links: list[dict[str, str]],
    used_uris: set[str],
) -> str:
    seg_clean = segment.strip()
    seg_low = seg_clean.lower()
    if not seg_clean or _EMBEDDED_URI_RE.search(seg_clean) or "](" in seg_clean:
        return ""

    seg_tokens = _url_tokens(seg_clean)
    title_tokens = _url_tokens(entry_title)
    best_uri = ""
    best_score = 0

    for item in links:
        uri = item.get("uri", "")
        if not uri or uri.lower() in used_uris or uri.lower().startswith("mailto:"):
            continue
        if "linkedin.com/in/" in uri.lower():
            continue
        anchor = str(item.get("anchor", "")).strip()
        anchor_low = anchor.lower()
        context = str(item.get("context", "")).strip()

        score = 0
        if anchor_low:
            if seg_low == anchor_low:
                score += 20
            elif len(anchor_low) >= 4 and (seg_low in anchor_low or anchor_low in seg_low):
                score += 10
            anchor_tokens = _url_tokens(anchor)
            score += 4 * len(seg_tokens & anchor_tokens)

        cand_tokens = _url_tokens(f"{anchor} {context} {uri}")
        title_overlap = len(title_tokens & cand_tokens)
        seg_overlap = len(seg_tokens & cand_tokens)
        score += 5 * title_overlap + 3 * seg_overlap

        qualifies = (
            score >= 10
            or (len(seg_tokens & _url_tokens(anchor)) >= 1 and score >= 8)
            or (seg_low in _GENERIC_LINK_LABELS and title_overlap >= 1 and score >= 5)
        )
        if qualifies and score > best_score:
            best_score = score
            best_uri = uri

    return best_uri


def _hydrate_inline_links(
    text: str,
    entry_title: str,
    links: list[dict[str, str]],
    used_uris: set[str],
) -> str:
    raw = str(text or "").strip()
    if not raw or not links:
        return raw

    parts = re.split(r"(\s*[|·]\s*)", raw)
    out: list[str] = []
    changed = False
    for idx, part in enumerate(parts):
        if idx % 2 == 1:
            out.append(part)
            continue
        seg = part.strip()
        if not seg:
            out.append(part)
            continue
        matched_uri = _match_inline_segment_link(seg, entry_title, links, used_uris)
        if matched_uri:
            used_uris.add(matched_uri.lower())
            out.append(f"[{seg}]({matched_uri})")
            changed = True
        else:
            out.append(part)
    return "".join(out) if changed else raw


def sanitize_parsed_resume(
    resume: dict[str, Any],
    *,
    extracted_links: list[dict[str, str]] | None = None,
) -> dict[str, Any]:
    """Strip placeholder strings, duplicated company suffixes, and resolve extracted PDF links."""
    def _clean_date(val: Any) -> str:
        text = str(val or "").strip()
        if _BRACKET_PLACEHOLDER_RE.match(text):
            return ""
        return text

    for exp in resume.get("experience", []):
        if not isinstance(exp, dict):
            continue
        role = str(exp.get("role", "")).strip()
        company = str(exp.get("company", "")).strip()
        if role and company:
            pattern = re.compile(rf"\s*(?:—|–|-|\|)\s*{re.escape(company)}\s*$", re.IGNORECASE)
            cleaned_role = pattern.sub("", role).strip()
            if cleaned_role:
                exp["role"] = cleaned_role
        exp["start_date"] = _clean_date(exp.get("start_date", ""))
        exp["end_date"] = _clean_date(exp.get("end_date", ""))

    for ed in resume.get("education", []):
        if isinstance(ed, dict):
            ed["start_date"] = _clean_date(ed.get("start_date", ""))
            ed["end_date"] = _clean_date(ed.get("end_date", ""))

    for vol in resume.get("volunteering", []):
        if isinstance(vol, dict):
            vol["start_date"] = _clean_date(vol.get("start_date", ""))
            vol["end_date"] = _clean_date(vol.get("end_date", ""))

    for collection in ("projects", "certifications", "publications"):
        for item in resume.get(collection, []):
            if isinstance(item, dict) and "date" in item:
                item["date"] = _clean_date(item.get("date", ""))

    for sec in resume.get("custom_sections", []):
        if isinstance(sec, dict):
            for item in sec.get("items", []):
                if isinstance(item, dict) and "date" in item:
                    item["date"] = _clean_date(item.get("date", ""))

    # Deterministic link hydration from PDF URI annotations & visible URLs
    if extracted_links:
        basics = resume.setdefault("basics", {})
        used_uris = _collect_existing_uris(resume)

        # 1. Email from mailto:
        if not str(basics.get("email", "")).strip():
            for item in extracted_links:
                uri = item.get("uri", "")
                if uri.lower().startswith("mailto:"):
                    basics["email"] = uri[7:].split("?")[0].strip()
                    used_uris.add(uri.lower())
                    break

        # 2. LinkedIn URL
        linkedin_candidates = [
            item["uri"] for item in extracted_links
            if "linkedin.com/" in item.get("uri", "").lower()
        ]
        if linkedin_candidates and _is_generic_or_empty_link(basics.get("linkedin")):
            preferred = next((u for u in linkedin_candidates if "/in/" in u.lower()), linkedin_candidates[0])
            basics["linkedin"] = preferred
            used_uris.add(preferred.lower())

        # 3. GitHub profile URL (prefer top-level profile github.com/<username> over repo links)
        github_candidates = [
            item for item in extracted_links
            if "github.com/" in item.get("uri", "").lower()
        ]
        if github_candidates and _is_generic_or_empty_link(basics.get("github")):
            def _is_profile_github(u: str) -> bool:
                path = re.sub(r"^https?://(?:www\.)?github\.com/", "", u.strip(), flags=re.IGNORECASE).strip("/")
                return bool(path) and "/" not in path

            profile_gh = next((it["uri"] for it in github_candidates if _is_profile_github(it["uri"])), "")
            if not profile_gh:
                profile_gh = next(
                    (it["uri"] for it in github_candidates if "github" in it.get("anchor", "").lower()),
                    github_candidates[0]["uri"],
                )
            basics["github"] = profile_gh
            used_uris.add(profile_gh.lower())

        # 4. Website / portfolio URL
        if _is_generic_or_empty_link(basics.get("website")):
            for item in extracted_links:
                uri = item.get("uri", "")
                low = uri.lower()
                anchor_low = item.get("anchor", "").lower()
                if low in used_uris or low.startswith("mailto:") or "linkedin.com/" in low or "github.com/" in low:
                    continue
                if any(k in anchor_low for k in ("portfolio", "website", "site", "blog", "web", "homepage")):
                    basics["website"] = uri
                    used_uris.add(low)
                    break

        # 5. Projects & Publications links matched by title/anchor/repo overlap
        for proj in resume.get("projects", []):
            if isinstance(proj, dict) and _is_generic_or_empty_link(proj.get("link")):
                matched = _match_best_link(str(proj.get("name", "")), extracted_links, used_uris)
                if matched:
                    proj["link"] = matched
                    used_uris.add(matched.lower())

        for pub in resume.get("publications", []):
            if isinstance(pub, dict) and _is_generic_or_empty_link(pub.get("link")):
                matched = _match_best_link(
                    f"{pub.get('title', '')} {pub.get('venue', '')}", extracted_links, used_uris
                )
                if matched:
                    pub["link"] = matched
                    used_uris.add(matched.lower())

        # 6. Inline links inside Achievements, Certifications, Volunteering & Custom sections
        for ach in resume.get("achievements", []):
            if isinstance(ach, dict) and str(ach.get("detail", "")).strip():
                ach["detail"] = _hydrate_inline_links(
                    str(ach.get("detail", "")),
                    str(ach.get("title", "")),
                    extracted_links,
                    used_uris,
                )

        for cert in resume.get("certifications", []):
            if isinstance(cert, dict):
                cname = str(cert.get("name", "")).strip()
                issuer = str(cert.get("issuer", "")).strip()
                if issuer:
                    cert["issuer"] = _hydrate_inline_links(
                        issuer, cname, extracted_links, used_uris
                    )
                if not _EMBEDDED_URI_RE.search(str(cert.get("issuer", ""))):
                    matched = _match_inline_segment_link(cname, cname, extracted_links, used_uris)
                    if matched:
                        used_uris.add(matched.lower())
                        cert["issuer"] = (
                            f"{issuer} · [Verify]({matched})" if issuer else f"[Verify]({matched})"
                        )

        for vol in resume.get("volunteering", []):
            if isinstance(vol, dict) and str(vol.get("description", "")).strip():
                vol["description"] = _hydrate_inline_links(
                    str(vol.get("description", "")),
                    f"{vol.get('role', '')} {vol.get('organization', '')}",
                    extracted_links,
                    used_uris,
                )

        for sec in resume.get("custom_sections", []):
            if isinstance(sec, dict):
                for item in sec.get("items", []):
                    if isinstance(item, dict) and str(item.get("description", "")).strip():
                        item["description"] = _hydrate_inline_links(
                            str(item.get("description", "")),
                            f"{item.get('heading', '')} {item.get('subheading', '')}",
                            extracted_links,
                            used_uris,
                        )

    return resume


def parse_resume_pdf_with_nemotron(
    pdf_bytes: bytes,
    *,
    target_template: str = "Modern",
    base_settings: dict[str, Any] | None = None,
    api_key: str = "",
    client: Any | None = None,
    enable_thinking: bool = False,
) -> dict[str, Any]:
    """Extract structured resume JSON from a PDF using NVIDIA Nemotron Vision-Language API."""
    resolved_key = resolve_nvidia_api_key(api_key)
    if client is None and not resolved_key:
        raise RuntimeError(
            "NVIDIA API key is missing. Add NVIDIA_API_KEY in .streamlit/secrets.toml or paste it in Import PDF."
        )

    image_uris, extracted_text = extract_pdf_pages_and_text(pdf_bytes)
    extracted_links = extract_pdf_links(pdf_bytes)
    tpl = target_template if target_template in TEMPLATES else "Modern"

    prompt = (
        f"You are an expert resume parser for a Novoresume-style builder using the '{tpl}' template.\n"
        "Extract ALL facts accurately from the attached resume PDF page image(s)"
        + (" and extracted text.\n" if extracted_text else ".\n")
        + "Rules:\n"
        "1. Output ONLY valid JSON matching the exact schema below—no markdown prose.\n"
        "2. Do not invent facts, metrics, dates, or employers not present in the resume.\n"
        "3. Preserve strong action-oriented bullet phrasing verbatim or cleanly joined across wrapped lines.\n"
        "4. Group skills logically into 2-5 categories with comma-separated items and integer level 1-5.\n"
        f"5. Map language proficiency strictly to one of: {', '.join(LANGUAGE_LEVELS.keys())}.\n"
        "6. Put any extra sections (e.g. Awards, Patents, Speaking, Coursework) into custom_sections.\n"
        "7. Keep 'role' strictly as the job title without appending '— Company' or '- Company'; put the company name only in 'company'. Never emit bracketed placeholders like '[Start Month Year]'—use \"\" if missing.\n"
        "8. Map ALL embedded PDF hyperlinks (listed below) to exact URLs: put raw URLs in basics.linkedin, basics.github, basics.website, basics.email, projects[].link, and publications[].link; for links inside achievements[].detail, certifications[].issuer, volunteering[].description, or custom_sections[].items[].description, format them as Markdown links [Label](https://...) (e.g. [Verify Credential](https://...)). Never leave bare labels like 'LinkedIn', 'GitHub', 'Verify Credential', 'Profile', or 'Certificate' without their URL when a matching embedded hyperlink exists.\n\n"
        f"Target JSON schema:\n{_SCHEMA_GUIDE}"
    )

    content_parts: list[dict[str, Any]] = [{"type": "text", "text": prompt}]
    if extracted_links:
        link_lines = [
            f"- Page {item['page']} | Anchor: {item['anchor'] or '(none)'} -> {item['uri']}"
            for item in extracted_links[:40]
        ]
        content_parts.append(
            {
                "type": "text",
                "text": "Embedded PDF hyperlinks (use exact URLs):\n" + "\n".join(link_lines),
            }
        )
    if extracted_text:
        content_parts.append(
            {"type": "text", "text": f"Extracted PDF text for exact spelling/URLs:\n{extracted_text}"}
        )
    for uri in image_uris:
        content_parts.append({"type": "image_url", "image_url": {"url": uri}})

    active_client = client or OpenAI(
        base_url=NVIDIA_BASE_URL,
        api_key=resolved_key,
        timeout=90.0,
    )

    completion = active_client.chat.completions.create(
        model=NVIDIA_MODEL,
        messages=[{"role": "user", "content": content_parts}],
        temperature=0.2,
        top_p=0.95,
        max_tokens=8192,
        seed=42,
        extra_body={"chat_template_kwargs": {"enable_thinking": enable_thinking}},
        stream=True,
    )

    chunks: list[str] = []
    for chunk in completion:
        if not getattr(chunk, "choices", None):
            continue
        delta = chunk.choices[0].delta
        piece = getattr(delta, "content", None)
        if piece is not None:
            chunks.append(piece)

    raw_output = "".join(chunks)
    parsed_dict = extract_json_object(raw_output)
    normalized = sanitize_parsed_resume(
        normalize_resume(parsed_dict),
        extracted_links=extracted_links,
    )

    # Preserve active studio styling and apply the selected target template
    if isinstance(base_settings, dict):
        merged_settings = deepcopy(base_settings)
        merged_settings["template"] = tpl
        normalized["settings"] = normalize_resume({"settings": merged_settings})["settings"]
    else:
        normalized["settings"]["template"] = tpl

    return normalized
