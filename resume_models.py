"""Data models, Novoresume Premium templates, sections, cover letter, and ATS optimizer."""

from __future__ import annotations

from copy import deepcopy
from datetime import date
import re
from typing import Any
import uuid

DEFAULT_SECTION_ORDER: list[str] = [
    "Summary",
    "Experience",
    "Projects",
    "Education",
    "Volunteering",
    "Publications",
    "Skills",
    "Achievements",
    "Languages",
    "Certifications",
    "Interests",
]

MAIN_COLUMN_SECTIONS: set[str] = {
    "Summary",
    "Experience",
    "Projects",
    "Education",
    "Volunteering",
    "Publications",
}

SIDE_COLUMN_SECTIONS: set[str] = {
    "Skills",
    "Achievements",
    "Languages",
    "Certifications",
    "Interests",
}

TEMPLATES: list[str] = [
    "Modern",
    "Creative",
    "Executive",
    "Tech",
    "Functional",
    "Hybrid",
    "Minimalist",
    "Simple ATS",
]

TEMPLATE_DESCRIPTIONS: dict[str, str] = {
    "Modern": "Dark header banner with circular avatar and two-column timeline.",
    "Creative": "Full-height colored left sidebar with crisp contact icons and dot meters.",
    "Executive": "Split executive header with accent top stripe and highlighted achievement cards.",
    "Tech": "Engineering-focused layout with stack chips, project links, and crisp mono accents.",
    "Functional": "Leads with core competencies, achievements, and skills before work history.",
    "Hybrid": "Balanced 55/45 split layout ideal for senior generalists and managers.",
    "Minimalist": "Nordic whitespace-first typography with subtle muted labels.",
    "Simple ATS": "Strict single-column recruiter-safe layout for legacy ATS portals.",
}

FONT_FAMILIES: list[str] = ["Ubuntu", "Inter", "Roboto", "Lato", "Merriweather", "Georgia"]
FONT_SCALES: list[str] = ["Compact", "Standard", "Comfortable"]
PAGE_SIZES: list[str] = ["A4", "Letter"]
LAYOUT_MODES: list[str] = ["Two-column", "Single-column"]
PAGE_VIEW_MODES: list[str] = ["Stacked", "Side-by-side"]
FLOW_ORIENTATIONS: list[str] = ["Vertical", "Horizontal"]
GRID_CAPABLE_SECTIONS: tuple[str, ...] = (
    "Skills",
    "Projects",
    "Education",
    "Achievements",
    "Languages",
    "Certifications",
    "Volunteering",
    "Publications",
)
COMPACT_GRID_SECTIONS: tuple[str, ...] = (
    "Skills",
    "Achievements",
    "Languages",
    "Certifications",
)
SIDEBAR_RATIOS: list[str] = ["Compact (32%)", "Balanced (38%)", "Wide (42%)"]
PAGE_MARGINS: list[str] = ["Narrow", "Normal", "Wide"]
LINE_SPACINGS: list[str] = ["Tight", "Normal", "Relaxed"]
SKILL_STYLES: list[str] = ["Pills", "Bars", "Dots", "Compact list"]

LANGUAGE_LEVELS: dict[str, int] = {
    "Native / Bilingual": 5,
    "Full Professional": 4,
    "Professional Working": 3,
    "Limited Working": 2,
    "Elementary": 1,
}

ACCENT_PRESETS: dict[str, tuple[str, str]] = {
    "Yellow & Black": ("#EAB308", "#09090B"),
    "Novoresume Teal": ("#0F766E", "#1E293B"),
    "Ocean Cyan": ("#0284C7", "#0F172A"),
    "Cobalt Blue": ("#1D4ED8", "#1E293B"),
    "Royal Indigo": ("#4338CA", "#1E1B4B"),
    "Emerald": ("#047857", "#064E3B"),
    "Violet": ("#6D28D9", "#2E1065"),
    "Crimson": ("#BE123C", "#1F2937"),
    "Terracotta": ("#C2410C", "#292524"),
    "Charcoal": ("#334155", "#0F172A"),
}

ACTION_VERBS: set[str] = {
    "accelerated", "achieved", "architected", "automated", "built", "collaborated",
    "consolidated", "created", "decreased", "delivered", "designed", "developed",
    "devised", "directed", "drove", "eliminated", "engineered", "established",
    "executed", "expanded", "generated", "grew", "implemented", "improved",
    "increased", "initiated", "integrated", "launched", "led", "managed",
    "mentored", "migrated", "modernized", "optimized", "orchestrated", "owned",
    "pioneered", "planned", "produced", "reduced", "refactored", "redesigned",
    "released", "resolved", "scaled", "shipped", "simplified", "spearheaded",
    "standardized", "streamlined", "strengthened", "transformed",
}

STOPWORDS: set[str] = {
    "a", "about", "above", "across", "after", "all", "also", "an", "and", "any", "are", "as",
    "at", "be", "because", "been", "being", "both", "build", "building", "but", "by", "can",
    "candidate", "company", "core", "cross", "day", "deep", "demonstrated", "desired", "do",
    "during", "each", "end", "ensure", "etc", "excellent", "experience", "fast", "for", "from",
    "good", "great", "have", "help", "high", "highly", "ideal", "in", "including", "into", "is",
    "it", "its", "job", "join", "key", "knowledge", "level", "like", "looking", "make", "may",
    "more", "most", "must", "new", "nice", "not", "of", "on", "one", "only", "or", "other",
    "our", "out", "over", "own", "part", "people", "plus", "preferred", "qualifications",
    "required", "requirements", "responsibilities", "role", "same", "seeking", "should",
    "skills", "so", "some", "strong", "such", "take", "team", "teams", "that", "the", "their",
    "them", "then", "there", "these", "they", "this", "those", "through", "time", "to", "up",
    "use", "using", "very", "was", "we", "well", "what", "when", "where", "which", "while",
    "who", "will", "with", "within", "work", "working", "world", "would", "year", "years",
    "you", "your",
}

_HEX_COLOR_RE = re.compile(r"^#[0-9A-Fa-f]{6}$")
_METRIC_RE = re.compile(r"(\d+(?:\.\d+)?\s*%|\$\s*\d|\d+\s*(?:x|k|m|b|\+)\b|\b\d{2,}\b)", re.IGNORECASE)


def new_id() -> str:
    """Return a short unique identifier."""
    return uuid.uuid4().hex[:8]


def sanitize_hex_color(color: str | None, fallback: str = "#0F766E") -> str:
    """Validate a 6-digit hex color string or return fallback."""
    if isinstance(color, str) and _HEX_COLOR_RE.match(color.strip()):
        return color.strip()
    return fallback


def create_empty_experience() -> dict[str, Any]:
    return {
        "id": new_id(),
        "role": "",
        "company": "",
        "location": "",
        "start_date": "",
        "end_date": "",
        "current": False,
        "bullets": [""],
    }


def create_empty_education() -> dict[str, Any]:
    return {
        "id": new_id(),
        "degree": "",
        "school": "",
        "location": "",
        "start_date": "",
        "end_date": "",
        "gpa": "",
        "highlights": "",
    }


def create_empty_project() -> dict[str, Any]:
    return {
        "id": new_id(),
        "name": "",
        "stack": "",
        "link": "",
        "date": "",
        "bullets": [""],
    }


def create_empty_skill_group() -> dict[str, Any]:
    return {
        "id": new_id(),
        "category": "",
        "items": "",
        "level": 4,
    }


def create_empty_achievement() -> dict[str, Any]:
    return {
        "id": new_id(),
        "title": "",
        "detail": "",
    }


def create_empty_language() -> dict[str, Any]:
    return {
        "id": new_id(),
        "language": "",
        "level": "Professional Working",
    }


def create_empty_certification() -> dict[str, Any]:
    return {
        "id": new_id(),
        "name": "",
        "issuer": "",
        "date": "",
    }


def create_empty_volunteering() -> dict[str, Any]:
    return {
        "id": new_id(),
        "role": "",
        "organization": "",
        "start_date": "",
        "end_date": "",
        "description": "",
    }


def create_empty_publication() -> dict[str, Any]:
    return {
        "id": new_id(),
        "title": "",
        "venue": "",
        "date": "",
        "link": "",
    }


def create_empty_custom_section(title: str = "Custom section") -> dict[str, Any]:
    return {
        "id": new_id(),
        "title": title,
        "placement": "Main",
        "layout": "Vertical",
        "items": [
            {
                "id": new_id(),
                "heading": "",
                "subheading": "",
                "date": "",
                "description": "",
            }
        ],
    }


def create_empty_custom_item() -> dict[str, Any]:
    return {
        "id": new_id(),
        "heading": "",
        "subheading": "",
        "date": "",
        "description": "",
    }


def blank_resume() -> dict[str, Any]:
    return {
        "basics": {
            "full_name": "",
            "headline": "",
            "email": "",
            "phone": "",
            "location": "",
            "website": "",
            "linkedin": "",
            "github": "",
            "summary": "",
            "photo_base64": "",
        },
        "experience": [create_empty_experience()],
        "education": [create_empty_education()],
        "projects": [],
        "skills": [create_empty_skill_group()],
        "achievements": [],
        "languages": [],
        "certifications": [],
        "volunteering": [],
        "publications": [],
        "interests": "",
        "custom_sections": [],
        "settings": {
            "template": "Modern",
            "accent_color": "#EAB308",
            "secondary_color": "#09090B",
            "font_family": "Ubuntu",
            "font_scale": "Standard",
            "page_size": "A4",
            "layout_mode": "Two-column",
            "sidebar_ratio": "Balanced (38%)",
            "page_margins": "Normal",
            "line_spacing": "Normal",
            "skill_style": "Pills",
            "show_photo": True,
            "show_dates": True,
            "show_page_numbers": False,
            "page_view": "Stacked",
            "section_layouts": {},
            "hidden_sections": [],
            "section_order": list(DEFAULT_SECTION_ORDER),
        },
    }


def software_engineer_preset() -> dict[str, Any]:
    return {
        "basics": {
            "full_name": "Aarav Sharma",
            "headline": "Senior Software Engineer — Distributed Systems & Cloud",
            "email": "aarav.sharma@example.com",
            "phone": "+1 (415) 555-0148",
            "location": "San Francisco, CA",
            "website": "aaravsharma.dev",
            "linkedin": "linkedin.com/in/aaravsharma",
            "github": "github.com/aaravsharma",
            "summary": (
                "Senior Software Engineer with 6+ years of experience architecting high-throughput "
                "backend services, data pipelines, and cloud-native developer platforms. Proven track "
                "record cutting infrastructure spend by 32% while scaling APIs past 45k RPS."
            ),
            "photo_base64": "",
        },
        "experience": [
            {
                "id": new_id(),
                "role": "Senior Software Engineer",
                "company": "Northstar Cloud",
                "location": "San Francisco, CA",
                "start_date": "03/2023",
                "end_date": "Present",
                "current": True,
                "bullets": [
                    "Architected an event-driven billing pipeline in Python and Go, cutting invoice reconciliation latency by 68% across 120k active accounts.",
                    "Reduced Kubernetes compute costs by $180k annually by rightsizing autoscaling policies and introducing tiered Redis caching.",
                    "Mentored 5 engineers through architecture reviews, automated CI/CD checks, and zero-downtime PostgreSQL migrations.",
                ],
            },
            {
                "id": new_id(),
                "role": "Software Engineer II",
                "company": "FinPulse Technologies",
                "location": "Seattle, WA",
                "start_date": "07/2020",
                "end_date": "02/2023",
                "current": False,
                "bullets": [
                    "Engineered real-time fraud scoring APIs handling 18k requests/sec at p99 latency under 25ms.",
                    "Led migration from monolithic Flask services to typed FastAPI microservices, improving deployment frequency by 3x.",
                    "Automated end-to-end contract testing in GitHub Actions, lowering production regression incidents by 44%.",
                ],
            },
        ],
        "education": [
            {
                "id": new_id(),
                "degree": "B.S. in Computer Science",
                "school": "University of Washington",
                "location": "Seattle, WA",
                "start_date": "2016",
                "end_date": "2020",
                "gpa": "3.85 / 4.0",
                "highlights": "Dean's List, Distributed Systems Teaching Assistant",
            }
        ],
        "projects": [
            {
                "id": new_id(),
                "name": "TraceLite",
                "stack": "Python, OpenTelemetry, DuckDB",
                "link": "github.com/aaravsharma/tracelite",
                "date": "2024",
                "bullets": [
                    "Built a lightweight local trace analyzer querying 2M+ OpenTelemetry spans in under 150ms using DuckDB.",
                ],
            }
        ],
        "skills": [
            {"id": new_id(), "category": "Backend & Languages", "items": "Python, Go, TypeScript, SQL, FastAPI, gRPC", "level": 5},
            {"id": new_id(), "category": "Cloud & Infrastructure", "items": "Kubernetes, Docker, Terraform, AWS, GitHub Actions", "level": 4},
            {"id": new_id(), "category": "Data & Observability", "items": "PostgreSQL, Redis, Kafka, OpenTelemetry, DuckDB", "level": 4},
        ],
        "achievements": [
            {
                "id": new_id(),
                "title": "$180k Annual Cloud Savings",
                "detail": "Rightsized Kubernetes cluster workloads and tiered caching across 14 production services.",
            },
            {
                "id": new_id(),
                "title": "3x Faster Release Cadence",
                "detail": "Spearheaded microservice decomposition and contract test automation.",
            },
        ],
        "languages": [
            {"id": new_id(), "language": "English", "level": "Native / Bilingual"},
            {"id": new_id(), "language": "Hindi", "level": "Native / Bilingual"},
            {"id": new_id(), "language": "Spanish", "level": "Limited Working"},
        ],
        "certifications": [
            {
                "id": new_id(),
                "name": "AWS Certified Solutions Architect",
                "issuer": "Amazon Web Services",
                "date": "2023",
            }
        ],
        "volunteering": [
            {
                "id": new_id(),
                "role": "Backend Mentor",
                "organization": "CodePath",
                "start_date": "2022",
                "end_date": "Present",
                "description": "Guided 25+ undergraduate students through distributed systems capstone projects.",
            }
        ],
        "publications": [],
        "interests": "Open-source telemetry, Trail running, Mechanical keyboards",
        "custom_sections": [],
        "settings": {
            "template": "Modern",
            "accent_color": "#EAB308",
            "secondary_color": "#09090B",
            "font_family": "Ubuntu",
            "font_scale": "Standard",
            "page_size": "A4",
            "layout_mode": "Two-column",
            "sidebar_ratio": "Balanced (38%)",
            "page_margins": "Normal",
            "line_spacing": "Normal",
            "skill_style": "Pills",
            "show_photo": True,
            "show_page_numbers": False,
            "hidden_sections": [],
            "section_order": list(DEFAULT_SECTION_ORDER),
        },
    }


def product_designer_preset() -> dict[str, Any]:
    return {
        "basics": {
            "full_name": "Maya Lin",
            "headline": "Lead Product Designer — B2B SaaS & Design Systems",
            "email": "maya.lin@example.com",
            "phone": "+1 (212) 555-0193",
            "location": "New York, NY",
            "website": "mayalin.design",
            "linkedin": "linkedin.com/in/mayalin",
            "github": "",
            "summary": (
                "Product Designer with 7 years of experience crafting intuitive enterprise workflows "
                "and scalable multi-brand design systems. Focused on bridging user research, "
                "WCAG accessibility, and measurable product growth."
            ),
            "photo_base64": "",
        },
        "experience": [
            {
                "id": new_id(),
                "role": "Lead Product Designer",
                "company": "LedgerFlow",
                "location": "New York, NY",
                "start_date": "01/2022",
                "end_date": "Present",
                "current": True,
                "bullets": [
                    "Redesigned the core onboarding and reconciliation workspace, lifting 14-day activation from 48% to 71%.",
                    "Established a token-driven Figma and React design system adopted across 6 product squads, cutting UI handoff time by 40%.",
                    "Conducted 50+ customer usability sessions to simplify complex permissions and audit workflows.",
                ],
            },
            {
                "id": new_id(),
                "role": "Senior UX Designer",
                "company": "Studio Craft",
                "location": "Boston, MA",
                "start_date": "06/2019",
                "end_date": "12/2021",
                "current": False,
                "bullets": [
                    "Designed responsive analytics dashboards for healthcare operations teams serving 80k monthly users.",
                    "Standardized WCAG AA color contrast and keyboard navigation patterns across all flagship web applications.",
                ],
            },
        ],
        "education": [
            {
                "id": new_id(),
                "degree": "B.F.A. in Interaction Design",
                "school": "Rhode Island School of Design",
                "location": "Providence, RI",
                "start_date": "2015",
                "end_date": "2019",
                "gpa": "",
                "highlights": "Senior Capstone Honors",
            }
        ],
        "projects": [
            {
                "id": new_id(),
                "name": "A11y Contrast Kit",
                "stack": "Figma Plugin, TypeScript",
                "link": "mayalin.design/a11y-kit",
                "date": "2024",
                "bullets": [
                    "Created an open-source Figma plugin with 14k+ installs that audits design tokens against WCAG contrast thresholds.",
                ],
            }
        ],
        "skills": [
            {"id": new_id(), "category": "Design & Systems", "items": "Figma, Design Systems, Interaction Design, Motion Specs", "level": 5},
            {"id": new_id(), "category": "UX Research & A11y", "items": "Usability Testing, User Interviews, Information Architecture, WCAG AA", "level": 5},
            {"id": new_id(), "category": "Frontend Handoff", "items": "HTML, CSS, Design Tokens, React Collaboration", "level": 4},
        ],
        "achievements": [
            {"id": new_id(), "title": "+23% Activation Lift", "detail": "Onboarding redesign recognized as top growth initiative of FY24."},
            {"id": new_id(), "title": "14k+ Plugin Installs", "detail": "A11y Contrast Kit featured in Figma Community Accessibility Picks."},
        ],
        "languages": [
            {"id": new_id(), "language": "English", "level": "Native / Bilingual"},
            {"id": new_id(), "language": "Mandarin", "level": "Full Professional"},
        ],
        "certifications": [
            {"id": new_id(), "name": "IAAP Certified Professional in Accessibility Core Competencies", "issuer": "IAAP", "date": "2023"}
        ],
        "volunteering": [],
        "publications": [
            {"id": new_id(), "title": "Scaling Token-First Design Systems", "venue": "Smashing Magazine", "date": "2024", "link": "mayalin.design/tokens"}
        ],
        "interests": "Editorial typography, Ceramic pottery, Urban sketching",
        "custom_sections": [],
        "settings": {
            "template": "Creative",
            "accent_color": "#1D4ED8",
            "secondary_color": "#1E293B",
            "font_family": "Inter",
            "font_scale": "Standard",
            "page_size": "Letter",
            "layout_mode": "Two-column",
            "sidebar_ratio": "Balanced (38%)",
            "page_margins": "Normal",
            "line_spacing": "Normal",
            "skill_style": "Bars",
            "show_photo": True,
            "show_page_numbers": False,
            "hidden_sections": [],
            "section_order": list(DEFAULT_SECTION_ORDER),
        },
    }


def data_analyst_preset() -> dict[str, Any]:
    return {
        "basics": {
            "full_name": "Elena Rostova",
            "headline": "Senior Data Analyst — Product & Growth Analytics",
            "email": "elena.rostova@example.com",
            "phone": "+1 (312) 555-0174",
            "location": "Chicago, IL",
            "website": "elenarostova.io",
            "linkedin": "linkedin.com/in/elenarostova",
            "github": "github.com/erostova",
            "summary": (
                "Data Analyst with 5+ years turning product telemetry and financial data into "
                "executive decisions. Built self-serve dbt + BI pipelines used daily by 140+ "
                "stakeholders and led experimentation programs generating $2.4M in incremental ARR."
            ),
            "photo_base64": "",
        },
        "experience": [
            {
                "id": new_id(),
                "role": "Senior Data Analyst",
                "company": "MetricWave",
                "location": "Chicago, IL",
                "start_date": "04/2022",
                "end_date": "Present",
                "current": True,
                "bullets": [
                    "Designed 35+ A/B pricing and activation experiments, driving $2.4M in incremental annual recurring revenue.",
                    "Modeled 40+ clean dbt data marts in Snowflake, cutting executive reporting turnaround from 3 days to real-time.",
                    "Partnered with Product and Finance to define North Star retention cohorts, improving churn forecast accuracy by 18%.",
                ],
            },
            {
                "id": new_id(),
                "role": "Business Intelligence Analyst",
                "company": "Harbor Retail Group",
                "location": "Chicago, IL",
                "start_date": "08/2019",
                "end_date": "03/2022",
                "current": False,
                "bullets": [
                    "Automated weekly inventory and margin dashboards in SQL and Python, saving 15 hours of manual reporting per week.",
                    "Identified $420k in slow-moving SKU markdown savings through regional demand clustering.",
                ],
            },
        ],
        "education": [
            {
                "id": new_id(),
                "degree": "M.S. in Analytics",
                "school": "Northwestern University",
                "location": "Evanston, IL",
                "start_date": "2018",
                "end_date": "2019",
                "gpa": "3.9 / 4.0",
                "highlights": "Applied Statistics & Experimentation Track",
            }
        ],
        "projects": [
            {
                "id": new_id(),
                "name": "CohortPulse",
                "stack": "Python, DuckDB, Streamlit",
                "link": "github.com/erostova/cohortpulse",
                "date": "2024",
                "bullets": [
                    "Built an interactive SaaS retention and LTV explorer processing 1M+ subscription events locally.",
                ],
            }
        ],
        "skills": [
            {"id": new_id(), "category": "SQL & Modeling", "items": "SQL, dbt, Snowflake, BigQuery, DuckDB", "level": 5},
            {"id": new_id(), "category": "Python & Stats", "items": "Python, Pandas, SciPy, A/B Testing, Causal Inference", "level": 4},
            {"id": new_id(), "category": "BI & Visualization", "items": "Looker, Tableau, Power BI, Streamlit", "level": 5},
        ],
        "achievements": [
            {"id": new_id(), "title": "$2.4M Experimentation Impact", "detail": "Led pricing and onboarding experimentation across 4 self-serve tiers."},
        ],
        "languages": [
            {"id": new_id(), "language": "English", "level": "Full Professional"},
            {"id": new_id(), "language": "Russian", "level": "Native / Bilingual"},
        ],
        "certifications": [
            {"id": new_id(), "name": "dbt Analytics Engineering Certification", "issuer": "dbt Labs", "date": "2024"}
        ],
        "volunteering": [],
        "publications": [],
        "interests": "Chess, Data journalism, Distance cycling",
        "custom_sections": [],
        "settings": {
            "template": "Executive",
            "accent_color": "#6D28D9",
            "secondary_color": "#2E1065",
            "font_family": "Roboto",
            "font_scale": "Standard",
            "page_size": "A4",
            "layout_mode": "Two-column",
            "sidebar_ratio": "Balanced (38%)",
            "page_margins": "Normal",
            "line_spacing": "Normal",
            "skill_style": "Dots",
            "show_photo": True,
            "show_page_numbers": False,
            "hidden_sections": [],
            "section_order": list(DEFAULT_SECTION_ORDER),
        },
    }


def dummy_profile_preset() -> dict[str, Any]:
    return {
        "basics": {
            "full_name": "John Doe",
            "headline": "Sample Title — Senior Engineer (Dummy Profile)",
            "email": "john.doe@example.com",
            "phone": "+1 (000) 555-0100",
            "location": "City, Country",
            "website": "example.dev",
            "linkedin": "linkedin.com/in/sample-profile",
            "github": "github.com/sample-user",
            "summary": (
                "Dummy profile summary: Replace this paragraph with 2–3 sentences highlighting "
                "your years of experience, core technical or domain strengths, and a headline "
                "measurable achievement (e.g., cutting latency by 45% across 100k+ users)."
            ),
            "photo_base64": "",
        },
        "experience": [
            {
                "id": new_id(),
                "role": "Senior Role Title (Sample)",
                "company": "Example Corp",
                "location": "City, Country",
                "start_date": "01/2023",
                "end_date": "Present",
                "current": True,
                "bullets": [
                    "Dummy achievement: Delivered a sample platform migration that reduced processing time by 45% across 100k active users.",
                    "Built automated testing and deployment pipelines, lowering release errors by 35% and saving 10+ hours weekly.",
                    "Mentored 4 team members through architecture reviews, documentation, and iterative delivery.",
                ],
            },
            {
                "id": new_id(),
                "role": "Previous Role Title (Sample)",
                "company": "Demo Tech Inc.",
                "location": "City, Country",
                "start_date": "06/2020",
                "end_date": "12/2022",
                "current": False,
                "bullets": [
                    "Engineered sample backend services handling 15k requests/sec with 99.9% uptime.",
                    "Collaborated with product and design teams to launch 3 customer-facing features ahead of schedule.",
                ],
            },
        ],
        "education": [
            {
                "id": new_id(),
                "degree": "B.S. in Sample Field (e.g., Computer Science)",
                "school": "Example University",
                "location": "City, Country",
                "start_date": "2016",
                "end_date": "2020",
                "gpa": "3.8 / 4.0",
                "highlights": "Sample Honors / Relevant Coursework",
            }
        ],
        "projects": [
            {
                "id": new_id(),
                "name": "Sample Project Name",
                "stack": "Python, SQL, Cloud",
                "link": "github.com/sample-user/project",
                "date": "2024",
                "bullets": [
                    "Dummy project highlight: Built an example tool processing 50k+ records in under 200ms.",
                ],
            }
        ],
        "skills": [
            {"id": new_id(), "category": "Core Skills (Sample)", "items": "Python, SQL, TypeScript, REST APIs, Git", "level": 5},
            {"id": new_id(), "category": "Tools & Platforms", "items": "Docker, Cloud, CI/CD, Linux, Analytics", "level": 4},
        ],
        "achievements": [
            {
                "id": new_id(),
                "title": "Sample Achievement (+45%)",
                "detail": "Placeholder metric showing measurable impact in a recent project.",
            },
        ],
        "languages": [
            {"id": new_id(), "language": "English", "level": "Native / Bilingual"},
            {"id": new_id(), "language": "Second Language", "level": "Professional Working"},
        ],
        "certifications": [
            {
                "id": new_id(),
                "name": "Sample Certification Name",
                "issuer": "Issuing Organization",
                "date": "2024",
            }
        ],
        "volunteering": [
            {
                "id": new_id(),
                "role": "Sample Volunteer Role",
                "organization": "Community Org",
                "start_date": "2022",
                "end_date": "Present",
                "description": "Placeholder description for mentoring or community contributions.",
            }
        ],
        "publications": [],
        "interests": "Sample interest 1, Sample interest 2, Open source",
        "custom_sections": [],
        "settings": {
            "template": "Modern",
            "accent_color": "#EAB308",
            "secondary_color": "#09090B",
            "font_family": "Ubuntu",
            "font_scale": "Standard",
            "page_size": "A4",
            "layout_mode": "Two-column",
            "sidebar_ratio": "Balanced (38%)",
            "page_margins": "Normal",
            "line_spacing": "Normal",
            "skill_style": "Pills",
            "show_photo": True,
            "show_page_numbers": False,
            "hidden_sections": [],
            "section_order": list(DEFAULT_SECTION_ORDER),
        },
    }


def get_presets() -> dict[str, dict[str, Any]]:
    return {
        "Dummy profile": dummy_profile_preset(),
        "Software engineer": software_engineer_preset(),
        "Product designer": product_designer_preset(),
        "Data analyst": data_analyst_preset(),
        "Blank resume": blank_resume(),
    }


def default_cover_letter(resume: dict[str, Any] | None = None) -> dict[str, Any]:
    name = (resume or {}).get("basics", {}).get("full_name", "") or "John Doe"
    if name == "John Doe":
        return {
            "recipient_name": "Hiring Manager",
            "recipient_title": "Hiring Team",
            "company": "Example Corp",
            "company_address": "City, Country",
            "date": date.today().strftime("%B %d, %Y"),
            "subject": "Application for Sample Role Title",
            "salutation": "Dear Hiring Manager,",
            "opening": (
                "Dummy cover letter opening: Replace this with the target role at Example Corp and "
                "1–2 sentences summarizing your relevant years of experience and core strengths."
            ),
            "body": (
                "At Example Corp, I delivered a sample platform migration that reduced processing time "
                "by 45% across 100k active users and built automated CI/CD pipelines that cut release errors by 35%.\n\n"
                "Replace this paragraph with another concrete example showing how your background aligns with "
                "the team's priorities and goals."
            ),
            "closing": "Thank you for your time and consideration. I look forward to speaking with you.",
            "sign_off": "Sincerely,",
            "signature_name": name,
        }
    return {
        "recipient_name": "Hiring Manager",
        "recipient_title": "Engineering Leadership",
        "company": "Acme Cloud Inc.",
        "company_address": "San Francisco, CA",
        "date": date.today().strftime("%B %d, %Y"),
        "subject": "Application for Senior Software Engineer",
        "salutation": "Dear Hiring Team,",
        "opening": (
            "I am excited to apply for the Senior Software Engineer role at Acme Cloud. "
            "Over the past six years, I have architected high-throughput backend platforms, "
            "cut cloud compute costs by 32%, and led cross-functional migrations supporting 45k+ requests per second."
        ),
        "body": (
            "At Northstar Cloud, I designed an event-driven billing pipeline in Python and Go that "
            "reduced invoice reconciliation latency by 68% across 120k active accounts while saving "
            "$180k annually in Kubernetes infrastructure. Previously at FinPulse Technologies, I scaled "
            "real-time fraud scoring APIs under 25ms p99 latency and automated contract testing to cut "
            "production regressions by 44%.\n\n"
            "I thrive in collaborative engineering cultures that pair pragmatic architecture with clear "
            "operational ownership. I would welcome the chance to discuss how my distributed systems "
            "experience can help Acme Cloud deliver its next wave of platform reliability."
        ),
        "closing": "Thank you for your time and consideration. I look forward to speaking with you.",
        "sign_off": "Sincerely,",
        "signature_name": name,
    }


def get_cover_letter_presets(resume: dict[str, Any] | None = None) -> dict[str, dict[str, Any]]:
    base = default_cover_letter(resume)
    career_switch = deepcopy(base)
    career_switch["subject"] = "Application — Transitioning Into Product & Platform Engineering"
    career_switch["opening"] = (
        "I am writing to express my strong interest in joining your team. While my recent roles "
        "focused on adjacent technical operations, my hands-on projects and measurable process "
        "automation impact align directly with the challenges your team is tackling."
    )
    referral = deepcopy(base)
    referral["subject"] = "Referred Application for Senior Role"
    referral["salutation"] = "Dear Hiring Manager,"
    referral["opening"] = (
        "Following a great conversation with [Colleague Name], I am thrilled to submit my "
        "application for the open position on your team. My background scaling reliable backend "
        "systems and mentoring engineers maps closely to your roadmap."
    )
    return {
        "Standard job application": base,
        "Career transition": career_switch,
        "Employee referral": referral,
    }


def normalize_resume(raw: Any) -> dict[str, Any]:
    """Validate and normalize arbitrary parsed JSON into a complete resume dict."""
    if not isinstance(raw, dict):
        raise ValueError("Resume JSON must be an object at the top level.")

    base = blank_resume()

    raw_basics = raw.get("basics")
    if isinstance(raw_basics, dict):
        for key in base["basics"]:
            val = raw_basics.get(key, "")
            base["basics"][key] = str(val) if val is not None else ""

    def _norm_bullets(bullets: Any) -> list[str]:
        if isinstance(bullets, list):
            cleaned = [str(b) for b in bullets if b is not None]
            return cleaned if cleaned else [""]
        if isinstance(bullets, str):
            lines = [line.strip() for line in bullets.splitlines() if line.strip()]
            return lines if lines else [""]
        return [""]

    raw_exp = raw.get("experience")
    if isinstance(raw_exp, list):
        base["experience"] = [
            {
                "id": str(item.get("id") or new_id()),
                "role": str(item.get("role") or ""),
                "company": str(item.get("company") or ""),
                "location": str(item.get("location") or ""),
                "start_date": str(item.get("start_date") or ""),
                "end_date": str(item.get("end_date") or ""),
                "current": bool(item.get("current", False)),
                "bullets": _norm_bullets(item.get("bullets")),
            }
            for item in raw_exp
            if isinstance(item, dict)
        ]

    raw_edu = raw.get("education")
    if isinstance(raw_edu, list):
        base["education"] = [
            {
                "id": str(item.get("id") or new_id()),
                "degree": str(item.get("degree") or ""),
                "school": str(item.get("school") or ""),
                "location": str(item.get("location") or ""),
                "start_date": str(item.get("start_date") or ""),
                "end_date": str(item.get("end_date") or ""),
                "gpa": str(item.get("gpa") or ""),
                "highlights": str(item.get("highlights") or ""),
            }
            for item in raw_edu
            if isinstance(item, dict)
        ]

    raw_proj = raw.get("projects")
    if isinstance(raw_proj, list):
        base["projects"] = [
            {
                "id": str(item.get("id") or new_id()),
                "name": str(item.get("name") or ""),
                "stack": str(item.get("stack") or ""),
                "link": str(item.get("link") or ""),
                "date": str(item.get("date") or ""),
                "bullets": _norm_bullets(item.get("bullets")),
            }
            for item in raw_proj
            if isinstance(item, dict)
        ]

    raw_skills = raw.get("skills")
    if isinstance(raw_skills, list):
        base["skills"] = [
            {
                "id": str(item.get("id") or new_id()),
                "category": str(item.get("category") or ""),
                "items": str(item.get("items") or ""),
                "level": max(1, min(5, int(item.get("level", 4)))) if str(item.get("level", "")).isdigit() else 4,
            }
            for item in raw_skills
            if isinstance(item, dict)
        ]

    raw_ach = raw.get("achievements")
    if isinstance(raw_ach, list):
        base["achievements"] = [
            {
                "id": str(item.get("id") or new_id()),
                "title": str(item.get("title") or ""),
                "detail": str(item.get("detail") or ""),
            }
            for item in raw_ach
            if isinstance(item, dict)
        ]

    raw_langs = raw.get("languages")
    if isinstance(raw_langs, list):
        base["languages"] = [
            {
                "id": str(item.get("id") or new_id()),
                "language": str(item.get("language") or ""),
                "level": str(item.get("level")) if item.get("level") in LANGUAGE_LEVELS else "Professional Working",
            }
            for item in raw_langs
            if isinstance(item, dict)
        ]

    raw_certs = raw.get("certifications")
    if isinstance(raw_certs, list):
        base["certifications"] = [
            {
                "id": str(item.get("id") or new_id()),
                "name": str(item.get("name") or ""),
                "issuer": str(item.get("issuer") or ""),
                "date": str(item.get("date") or ""),
            }
            for item in raw_certs
            if isinstance(item, dict)
        ]

    raw_vol = raw.get("volunteering")
    if isinstance(raw_vol, list):
        base["volunteering"] = [
            {
                "id": str(item.get("id") or new_id()),
                "role": str(item.get("role") or ""),
                "organization": str(item.get("organization") or ""),
                "start_date": str(item.get("start_date") or ""),
                "end_date": str(item.get("end_date") or ""),
                "description": str(item.get("description") or ""),
            }
            for item in raw_vol
            if isinstance(item, dict)
        ]

    raw_pub = raw.get("publications")
    if isinstance(raw_pub, list):
        base["publications"] = [
            {
                "id": str(item.get("id") or new_id()),
                "title": str(item.get("title") or ""),
                "venue": str(item.get("venue") or ""),
                "date": str(item.get("date") or ""),
                "link": str(item.get("link") or ""),
            }
            for item in raw_pub
            if isinstance(item, dict)
        ]

    if raw.get("interests") is not None:
        base["interests"] = str(raw.get("interests"))

    raw_custom = raw.get("custom_sections")
    if isinstance(raw_custom, list):
        custom_out: list[dict[str, Any]] = []
        for sec in raw_custom:
            if not isinstance(sec, dict):
                continue
            items_in = sec.get("items") if isinstance(sec.get("items"), list) else []
            custom_out.append(
                {
                    "id": str(sec.get("id") or new_id()),
                    "title": str(sec.get("title") or "Custom section"),
                    "placement": "Side" if sec.get("placement") == "Side" else "Main",
                    "layout": "Horizontal" if sec.get("layout") == "Horizontal" else "Vertical",
                    "items": [
                        {
                            "id": str(it.get("id") or new_id()),
                            "heading": str(it.get("heading") or ""),
                            "subheading": str(it.get("subheading") or ""),
                            "date": str(it.get("date") or ""),
                            "description": str(it.get("description") or ""),
                        }
                        for it in items_in
                        if isinstance(it, dict)
                    ]
                    or [create_empty_custom_item()],
                }
            )
        base["custom_sections"] = custom_out

    raw_settings = raw.get("settings")
    if isinstance(raw_settings, dict):
        tpl = raw_settings.get("template")
        if tpl in TEMPLATES:
            base["settings"]["template"] = tpl
        base["settings"]["accent_color"] = sanitize_hex_color(
            raw_settings.get("accent_color"), base["settings"]["accent_color"]
        )
        base["settings"]["secondary_color"] = sanitize_hex_color(
            raw_settings.get("secondary_color"), base["settings"]["secondary_color"]
        )
        for key, valid in (
            ("font_family", FONT_FAMILIES),
            ("font_scale", FONT_SCALES),
            ("page_size", PAGE_SIZES),
            ("layout_mode", LAYOUT_MODES),
            ("page_view", PAGE_VIEW_MODES),
            ("sidebar_ratio", SIDEBAR_RATIOS),
            ("page_margins", PAGE_MARGINS),
            ("line_spacing", LINE_SPACINGS),
            ("skill_style", SKILL_STYLES),
        ):
            if raw_settings.get(key) in valid:
                base["settings"][key] = raw_settings[key]
        raw_sec_layouts = raw_settings.get("section_layouts")
        if isinstance(raw_sec_layouts, dict):
            base["settings"]["section_layouts"] = {
                str(k): "Horizontal"
                for k, val in raw_sec_layouts.items()
                if k in GRID_CAPABLE_SECTIONS and val == "Horizontal"
            }
        if "show_photo" in raw_settings:
            base["settings"]["show_photo"] = bool(raw_settings["show_photo"])
        if "show_dates" in raw_settings:
            base["settings"]["show_dates"] = bool(raw_settings["show_dates"])
        if "show_page_numbers" in raw_settings:
            base["settings"]["show_page_numbers"] = bool(raw_settings["show_page_numbers"])
        hidden = raw_settings.get("hidden_sections")
        if isinstance(hidden, list):
            base["settings"]["hidden_sections"] = [s for s in hidden if s in DEFAULT_SECTION_ORDER]
        order = raw_settings.get("section_order")
        if isinstance(order, list):
            valid_order = [s for s in order if s in DEFAULT_SECTION_ORDER]
            for s in DEFAULT_SECTION_ORDER:
                if s not in valid_order:
                    valid_order.append(s)
            base["settings"]["section_order"] = valid_order

    return base


def clone_resume(resume: dict[str, Any]) -> dict[str, Any]:
    return deepcopy(resume)


def collect_resume_text(resume: dict[str, Any]) -> str:
    """Flatten all visible resume content into a single plain-text string."""
    parts: list[str] = []
    basics = resume.get("basics", {})
    hidden = set(resume.get("settings", {}).get("hidden_sections", []))

    for key in ("full_name", "headline", "email", "phone", "location", "website", "linkedin", "github"):
        val = str(basics.get(key, "")).strip()
        if val:
            parts.append(val)

    if "Summary" not in hidden:
        val = str(basics.get("summary", "")).strip()
        if val:
            parts.append(val)

    if "Experience" not in hidden:
        for exp in resume.get("experience", []):
            for key in ("role", "company", "location", "start_date", "end_date"):
                val = str(exp.get(key, "")).strip()
                if val:
                    parts.append(val)
            for bullet in exp.get("bullets", []):
                if str(bullet).strip():
                    parts.append(str(bullet).strip())

    if "Projects" not in hidden:
        for proj in resume.get("projects", []):
            for key in ("name", "stack", "link", "date"):
                val = str(proj.get(key, "")).strip()
                if val:
                    parts.append(val)
            for bullet in proj.get("bullets", []):
                if str(bullet).strip():
                    parts.append(str(bullet).strip())

    if "Education" not in hidden:
        for edu in resume.get("education", []):
            for key in ("degree", "school", "location", "start_date", "end_date", "gpa", "highlights"):
                val = str(edu.get(key, "")).strip()
                if val:
                    parts.append(val)

    if "Volunteering" not in hidden:
        for vol in resume.get("volunteering", []):
            for key in ("role", "organization", "description"):
                val = str(vol.get(key, "")).strip()
                if val:
                    parts.append(val)

    if "Publications" not in hidden:
        for pub in resume.get("publications", []):
            for key in ("title", "venue", "date"):
                val = str(pub.get(key, "")).strip()
                if val:
                    parts.append(val)

    if "Skills" not in hidden:
        for skill in resume.get("skills", []):
            for key in ("category", "items"):
                val = str(skill.get(key, "")).strip()
                if val:
                    parts.append(val)

    if "Achievements" not in hidden:
        for ach in resume.get("achievements", []):
            for key in ("title", "detail"):
                val = str(ach.get(key, "")).strip()
                if val:
                    parts.append(val)

    if "Languages" not in hidden:
        for lang in resume.get("languages", []):
            val = str(lang.get("language", "")).strip()
            if val:
                parts.append(val)

    if "Certifications" not in hidden:
        for cert in resume.get("certifications", []):
            for key in ("name", "issuer", "date"):
                val = str(cert.get(key, "")).strip()
                if val:
                    parts.append(val)

    if "Interests" not in hidden:
        val = str(resume.get("interests", "")).strip()
        if val:
            parts.append(val)

    for sec in resume.get("custom_sections", []):
        title = str(sec.get("title", "")).strip()
        if title:
            parts.append(title)
        for it in sec.get("items", []):
            for key in ("heading", "subheading", "description"):
                val = str(it.get(key, "")).strip()
                if val:
                    parts.append(val)

    return "\n".join(parts)


def extract_keywords(text: str, limit: int = 35) -> list[str]:
    tokens = re.findall(r"[A-Za-z][A-Za-z0-9+#.\-/]{1,}", text.lower())
    freq: dict[str, int] = {}
    for raw_tok in tokens:
        tok = raw_tok.strip(".-/")
        if len(tok) < 2 or tok in STOPWORDS or tok.isdigit():
            continue
        freq[tok] = freq.get(tok, 0) + 1
    ranked = sorted(freq.items(), key=lambda kv: (-kv[1], -len(kv[0]), kv[0]))
    return [word for word, _ in ranked[:limit]]


def audit_bullets(resume: dict[str, Any]) -> list[dict[str, Any]]:
    """Audit each experience and project bullet for action verbs, metrics, and length."""
    audits: list[dict[str, Any]] = []
    for exp in resume.get("experience", []):
        source = exp.get("role") or exp.get("company") or "Experience"
        for b in exp.get("bullets", []):
            txt = str(b).strip()
            if not txt:
                continue
            first = txt.split()[0].strip(",.:;!?").lower()
            audits.append(
                {
                    "source": source,
                    "text": txt,
                    "has_verb": first in ACTION_VERBS,
                    "has_metric": bool(_METRIC_RE.search(txt)),
                    "word_count": len(txt.split()),
                }
            )
    for proj in resume.get("projects", []):
        source = proj.get("name") or "Project"
        for b in proj.get("bullets", []):
            txt = str(b).strip()
            if not txt:
                continue
            first = txt.split()[0].strip(",.:;!?").lower()
            audits.append(
                {
                    "source": source,
                    "text": txt,
                    "has_verb": first in ACTION_VERBS,
                    "has_metric": bool(_METRIC_RE.search(txt)),
                    "word_count": len(txt.split()),
                }
            )
    return audits


def analyze_resume(resume: dict[str, Any], job_description: str = "") -> dict[str, Any]:
    """Evaluate ATS readiness, bullet strength, page estimate, and JD keyword overlap."""
    basics = resume.get("basics", {})
    hidden = set(resume.get("settings", {}).get("hidden_sections", []))
    full_text = collect_resume_text(resume)
    words = re.findall(r"\b\w+\b", full_text)
    word_count = len(words)
    estimated_pages = max(1, (word_count + 519) // 520) if word_count else 1

    all_bullets: list[str] = []
    if "Experience" not in hidden:
        for exp in resume.get("experience", []):
            all_bullets.extend(str(b).strip() for b in exp.get("bullets", []) if str(b).strip())
    if "Projects" not in hidden:
        for proj in resume.get("projects", []):
            all_bullets.extend(str(b).strip() for b in proj.get("bullets", []) if str(b).strip())

    bullets_with_metrics = sum(1 for b in all_bullets if _METRIC_RE.search(b))
    bullets_with_verbs = sum(
        1 for b in all_bullets if b.split()[0].strip(",.:;!?").lower() in ACTION_VERBS
    )

    non_empty_exp = [
        e for e in resume.get("experience", []) if str(e.get("role", "")).strip() or str(e.get("company", "")).strip()
    ]
    non_empty_edu = [
        e for e in resume.get("education", []) if str(e.get("degree", "")).strip() or str(e.get("school", "")).strip()
    ]
    skill_items = [
        item.strip()
        for s in resume.get("skills", [])
        for item in str(s.get("items", "")).split(",")
        if item.strip()
    ]

    has_contact = bool(str(basics.get("full_name", "")).strip()) and bool(str(basics.get("email", "")).strip())
    has_links = bool(
        str(basics.get("linkedin", "")).strip()
        or str(basics.get("github", "")).strip()
        or str(basics.get("website", "")).strip()
    )
    summary_words = len(re.findall(r"\b\w+\b", str(basics.get("summary", ""))))
    good_summary = 20 <= summary_words <= 90
    good_word_budget = 220 <= word_count <= 1150
    has_experience = len(non_empty_exp) >= 1
    has_education = len(non_empty_edu) >= 1
    has_skills = len(skill_items) >= 5
    strong_metrics = len(all_bullets) > 0 and (bullets_with_metrics / len(all_bullets)) >= 0.4
    strong_verbs = len(all_bullets) > 0 and (bullets_with_verbs / len(all_bullets)) >= 0.5

    checks = [
        {
            "label": "Contact header",
            "passed": has_contact,
            "detail": "Name and email are filled in." if has_contact else "Add your full name and email address.",
            "points": 15,
        },
        {
            "label": "Portfolio / social links",
            "passed": has_links,
            "detail": "Includes at least one professional link." if has_links else "Add LinkedIn, GitHub, or portfolio URL.",
            "points": 5,
        },
        {
            "label": "Focused summary (20–90 words)",
            "passed": good_summary,
            "detail": f"Summary is {summary_words} words." if good_summary else f"Summary is {summary_words} words (aim for 20–90).",
            "points": 15,
        },
        {
            "label": "Work experience entries",
            "passed": has_experience,
            "detail": f"{len(non_empty_exp)} experience entry(s) included." if has_experience else "Add at least one experience entry.",
            "points": 15,
        },
        {
            "label": "Quantified achievements (>=40% of bullets)",
            "passed": strong_metrics,
            "detail": f"{bullets_with_metrics}/{len(all_bullets)} bullets include numbers or metrics."
            if all_bullets
            else "Add bullet points with measurable outcomes (%, $, time saved).",
            "points": 15,
        },
        {
            "label": "Action-verb lead-ins (>=50% of bullets)",
            "passed": strong_verbs,
            "detail": f"{bullets_with_verbs}/{len(all_bullets)} bullets open with strong action verbs."
            if all_bullets
            else "Start bullets with strong past/present action verbs.",
            "points": 10,
        },
        {
            "label": "Skills inventory (5+ skills)",
            "passed": has_skills,
            "detail": f"{len(skill_items)} skills listed." if has_skills else f"Currently {len(skill_items)} skills (aim for 5+).",
            "points": 10,
        },
        {
            "label": "Education listed",
            "passed": has_education,
            "detail": f"{len(non_empty_edu)} education entry(s) included." if has_education else "Add an education entry.",
            "points": 5,
        },
        {
            "label": "Healthy word density (220–1,150 words)",
            "passed": good_word_budget,
            "detail": f"{word_count} words (~{estimated_pages} page(s))."
            if good_word_budget
            else f"{word_count} words (aim for 220–780 for 1 page, up to 1,150 for 2 pages).",
            "points": 10,
        },
    ]

    score = sum(c["points"] for c in checks if c["passed"])

    job_match: dict[str, Any] | None = None
    if job_description.strip():
        jd_keywords = extract_keywords(job_description, limit=30)
        resume_lower = full_text.lower()
        matched = [kw for kw in jd_keywords if re.search(rf"(?<!\w){re.escape(kw)}(?!\w)", resume_lower)]
        missing = [kw for kw in jd_keywords if kw not in matched]
        pct = round((len(matched) / len(jd_keywords)) * 100) if jd_keywords else 0
        job_match = {
            "score": pct,
            "matched_keywords": matched,
            "missing_keywords": missing,
            "total_keywords": len(jd_keywords),
        }

    return {
        "score": score,
        "word_count": word_count,
        "estimated_pages": estimated_pages,
        "checks": checks,
        "bullet_stats": {
            "total": len(all_bullets),
            "with_metrics": bullets_with_metrics,
            "with_action_verbs": bullets_with_verbs,
        },
        "job_match": job_match,
    }
