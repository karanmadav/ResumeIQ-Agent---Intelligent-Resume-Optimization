import json
import re
import difflib
import html
from io import BytesIO
from collections import Counter
from pathlib import Path

import streamlit as st
from docx import Document
from docx.text.paragraph import Paragraph
from docx.table import Table
from docx.oxml.text.paragraph import CT_P
from docx.oxml.table import CT_Tbl
from google import genai
from google.genai import types


# ==================================================
# APPLICATION CONFIGURATION
# ==================================================

MODEL_NAME = "gemini-3.5-flash-lite"
MAX_AUDIT_CHARS = 50000

st.set_page_config(
    page_title="Universal AI Resume Agent",
    page_icon="📄",
    layout="wide"
)


# ==================================================
# PREMIUM UI THEME
# ==================================================

st.markdown("""
<style>

/* ---------- GLOBAL ---------- */

:root {
    --bg: #101112;
    --surface: #191b1d;
    --card: #202326;
    --yellow: #e5ff00;
    --text: #f5f5f5;
    --muted: #a1a1aa;
    --border: rgba(255,255,255,0.08);
}

.stApp {
    background:
        radial-gradient(ellipse at 10% 0%, rgba(229,255,0,0.08), transparent 32%),
        radial-gradient(ellipse at 95% 15%, rgba(229,255,0,0.045), transparent 28%),
        #101112;
    color: var(--text);
}

.block-container {
    max-width: 1320px;
    padding-top: 2.2rem;
    padding-bottom: 4rem;
}

[data-testid="stHeader"] {
    background: transparent;
}

[data-testid="stToolbar"] {
    right: 1rem;
}

/* ---------- TYPOGRAPHY ---------- */

h1, h2, h3 {
    color: #ffffff !important;
    letter-spacing: -0.7px;
}

p, label, .stMarkdown {
    color: #dedede;
}

small, .stCaption {
    color: var(--muted) !important;
}

/* ---------- SIDEBAR ---------- */

[data-testid="stSidebar"] {
    background: linear-gradient(180deg, #17191b, #111213);
    border-right: 1px solid var(--border);
}

[data-testid="stSidebar"] > div {
    padding-top: 2rem;
}

/* ---------- INPUTS ---------- */

.stTextInput input,
.stTextArea textarea,
[data-baseweb="select"] > div {
    background: #17191b !important;
    color: #ffffff !important;
    border: 1px solid #363a3d !important;
    border-radius: 12px !important;
}

.stTextInput input:focus,
.stTextArea textarea:focus {
    border-color: var(--yellow) !important;
    box-shadow: 0 0 0 2px rgba(229,255,0,0.12) !important;
}

.stTextArea textarea {
    min-height: 180px;
}

/* ---------- UPLOAD AREA ---------- */

[data-testid="stFileUploader"] {
    background: linear-gradient(145deg, #202326, #17191b);
    border: 1px dashed rgba(229,255,0,0.42);
    border-radius: 18px;
    padding: 18px;
}

[data-testid="stFileUploader"]:hover {
    border-color: var(--yellow);
    background: #24272a;
}

/* ---------- BUTTONS ---------- */

.stButton > button {
    background: #E5FF00 !important;
    color: #000000 !important;
    -webkit-text-fill-color: #000000 !important;
    border: none !important;
    border-radius: 12px !important;
    min-height: 54px;
    font-weight: 800 !important;
    font-size: 15px !important;
    letter-spacing: .5px;
    transition: all .2s ease;
    box-shadow: 0 0 25px rgba(229,255,0,.13);
}

.stButton > button:hover,
.stDownloadButton > button:hover {
    transform: translateY(-2px);
    box-shadow: 0 7px 28px rgba(229,255,0,0.25);
    border: none !important;
}

/* ---------- CARDS / CONTAINERS ---------- */

[data-testid="stVerticalBlockBorderWrapper"] {
    background: linear-gradient(145deg, rgba(36,39,42,0.96), rgba(25,27,29,0.96));
    border: 1px solid rgba(255,255,255,0.09) !important;
    border-radius: 18px !important;
    box-shadow: 0 12px 35px rgba(0,0,0,0.18);
}

/* ---------- METRICS ---------- */

[data-testid="stMetric"] {
    background: linear-gradient(145deg, #25292c, #1b1e20);
    border: 1px solid rgba(229,255,0,0.13);
    border-radius: 16px;
    padding: 18px 20px;
}

[data-testid="stMetricLabel"] {
    color: #aeb2b5 !important;
}

[data-testid="stMetricValue"] {
    color: var(--yellow) !important;
    font-weight: 800;
}

/* ---------- TABS ---------- */

button[data-baseweb="tab"] {
    color: #aeb2b5 !important;
    font-weight: 650;
}

button[data-baseweb="tab"][aria-selected="true"] {
    color: var(--yellow) !important;
}

div[data-baseweb="tab-highlight"] {
    background-color: var(--yellow) !important;
}

/* ---------- PROGRESS ---------- */

.stProgress > div > div > div > div {
    background: linear-gradient(90deg, #b8cf00, #e5ff00);
}

/* ---------- ALERTS ---------- */

[data-testid="stAlert"] {
    border-radius: 13px;
    border: 1px solid var(--border);
}

/* ---------- DATAFRAMES ---------- */

[data-testid="stDataFrame"] {
    border: 1px solid var(--border);
    border-radius: 14px;
    overflow: hidden;
}

/* ---------- DIVIDERS ---------- */

hr {
    border-color: rgba(255,255,255,0.09) !important;
}

/* ---------- FOOTER ---------- */

footer {
    visibility: hidden;
}

</style>
""", unsafe_allow_html=True)



# ==================================================
# DOCUMENT EXTRACTION
# ==================================================

def iter_block_items(parent):
    """Yield paragraphs and tables in document order, including table cells."""

    if hasattr(parent, "element"):
        parent_element = parent.element.body
    else:
        parent_element = parent._tc

    for child in parent_element.iterchildren():
        if isinstance(child, CT_P):
            yield Paragraph(child, parent)
        elif isinstance(child, CT_Tbl):
            table = Table(child, parent)
            for row in table.rows:
                for cell in row.cells:
                    yield from iter_block_items(cell)


def identify_heading(text):
    cleaned = re.sub(r"[^a-zA-Z ]", "", text).strip().lower()

    headings = {
        "summary": [
            "summary", "professional summary", "profile",
            "professional profile", "career summary"
        ],
        "achievements": [
            "achievements", "key achievements",
            "professional achievements"
        ],
        "skills": [
            "skills", "technical skills", "core competencies",
            "key skills"
        ],
        "experience": [
            "experience", "work experience",
            "professional experience", "employment history"
        ],
        "projects": [
            "projects", "key projects",
            "personal projects", "portfolio projects"
        ],
        "education": [
            "education", "academic qualifications"
        ],
        "certifications": [
            "certifications", "certificates",
            "licenses and certifications"
        ]
    }

    for section, names in headings.items():
        if cleaned in names:
            return section

    return None


def extract_resume_blocks(doc):
    blocks = []
    current_section = "other"

    for paragraph in iter_block_items(doc):
        text = paragraph.text.strip()
        if not text:
            continue

        heading = identify_heading(text)
        if heading:
            current_section = heading

        is_headline = (
            len(blocks) == 1
            and current_section == "other"
            and "|" in text
            and len(text) < 220
        )

        section = "headline" if is_headline else current_section

        blocks.append({
            "id": f"P{len(blocks) + 1}",
            "section": section,
            "text": text
        })

    return blocks


def as_dict(value):
    """Return a dictionary for untrusted AI/session-state values."""
    return value if isinstance(value, dict) else {}


def as_list(value):
    """Return a list for untrusted AI/session-state values."""
    return value if isinstance(value, list) else []


def safe_string(value, default=""):
    """Convert nullable model output into a safe displayable string."""
    if value is None:
        return default
    if isinstance(value, (dict, list)):
        return json.dumps(value, ensure_ascii=False)
    return str(value)


def normalize_text(text):
    return re.sub(r"\s+", " ", str(text)).strip()


def normalize_for_comparison(text):
    return normalize_text(text).casefold()


def extract_numbers(text):
    return re.findall(
        r"(?<![A-Za-z])\d+(?:[.,]\d+)?(?:%|年)?\+?(?![A-Za-z])",
        str(text)
    )


def document_text(blocks):
    return "\n".join(block["text"] for block in blocks)


# ==================================================
# GEMINI CONNECTION
# ==================================================

def get_gemini_client():
    api_key = st.secrets.get("GEMINI_API_KEY")

    if not api_key:
        raise ValueError(
            "GEMINI_API_KEY is missing from "
            ".streamlit/secrets.toml"
        )

    retry_options = types.HttpRetryOptions(
        attempts=5,
        initial_delay=2.0,
        max_delay=30.0,
        exp_base=2.0,
        http_status_codes=[408, 429, 500, 502, 503, 504]
    )

    return genai.Client(
        api_key=api_key,
        http_options=types.HttpOptions(
            timeout=180000,
            retry_options=retry_options
        )
    )


def call_gemini_json(prompt, max_output_tokens=8192):
    client = get_gemini_client()

    response = client.models.generate_content(
        model=MODEL_NAME,
        contents=prompt,
        config=types.GenerateContentConfig(
            temperature=0.1,
            response_mime_type="application/json",
            max_output_tokens=max_output_tokens
        )
    )

    if not response.text:
        raise ValueError("Gemini returned an empty response.")

    raw = response.text.strip()
    raw = re.sub(
        r"^```(?:json)?\s*|\s*```$",
        "",
        raw,
        flags=re.IGNORECASE
    )

    try:
        parsed = json.loads(raw)
    except json.JSONDecodeError as error:
        raise ValueError(
            f"Gemini returned invalid JSON at line {error.lineno}, "
            f"column {error.colno}."
        ) from error

    if not isinstance(parsed, dict):
        raise ValueError("Gemini response must be a JSON object.")

    return parsed


# ==================================================
# JOB DESCRIPTION ANALYSIS AND RESUME TAILORING
# ==================================================


def analyze_resume(resume_blocks, job_description):
    prompt = f"""
You are a senior ATS resume strategist and evidence-based recruitment analyst.
Your task is to produce a detailed, useful JD-to-resume analysis and meaningful
resume-tailoring recommendations using ONLY the supplied Master Resume.

SOURCE OF TRUTH
The Master Resume is the only source of truth for the candidate's experience,
employment, skills, achievements, metrics, education, certifications and projects.
The JD describes the employer's needs; it is never evidence of candidate experience.
Factual accuracy takes priority over keyword matching and apparent role fit.

A. FULL JOB DESCRIPTION DECOMPOSITION
Read the entire JD, including overview, responsibilities, qualifications,
preferred criteria, deliverables, tools, industry context and soft skills.
Interpret experience ranges literally: 'up to X years' is a maximum cap, not a
minimum, and must never be described as a junior-side gap when the candidate is
within the cap. Do not invent a required minimum that the JD does not state.
Extract distinct, non-duplicative requirements. Do not compress a long JD into
only a handful of generic requirements. Normally return 10-20 requirements when
the JD contains that many distinct requirements; use fewer only when justified.
Separate:
- Mandatory qualifications and experience.
- Preferred qualifications and experience.
- Key responsibilities and recurring deliverables.
- Functional/technical skills and tools.
- Industry/domain knowledge.
- Stakeholder, collaboration and leadership expectations.
Keep important keywords as exact or close JD phrases, but do not treat them as
candidate skills unless the resume independently supports them.

B. EVIDENCE-BASED MATCH CLASSIFICATION
For EVERY distinct requirement, return one requirement object:
- Strong: explicit, direct evidence demonstrates the requirement.
- Partial: transferable or related evidence exists but does not fully demonstrate it.
- Missing: no relevant evidence exists in the supplied resume.
Use only exact paragraph IDs from the supplied resume.
- An exact quotation is necessary but not sufficient: the quoted text must
  substantively demonstrate the requirement, not merely contain related words.
- Do not mark Corporate Communications, corporate branding, PR, employee
  communications, investor/media relations, advocacy, regulatory writing or
  ESG/sustainability storytelling Strong based only on general content writing,
  technical writing, SEO, QA, author coordination or stakeholder coordination.
  Use Partial only when the source shows a genuinely transferable activity;
  otherwise use Missing.
- Evaluate compound tool requirements component by component. If Word,
  PowerPoint, Excel, CMS, social platforms, SEO, analytics or AI-assisted tools
  are explicitly present in the Master Resume, do not mark that component
  Missing. Distinguish listed familiarity from demonstrated professional use.
- Do not infer tool proficiency from the JD. Do not mark a tool Missing merely
  because it appears in a Skills section rather than an experience bullet;
  classify the evidence type conservatively instead.
- For an 'up to X years' requirement, X is an upper limit, not a minimum or
  preference for candidates near X. If the candidate's documented experience
  is within the stated limit, do not call it junior or a gap solely because it
  is fewer than X years. Assess relevance separately from the numerical limit.
Use only exact paragraph IDs from the supplied resume.
For Strong/Partial matches, provide the most relevant paragraph IDs and a concise
source-grounded evidence quotation. For Missing, paragraph_ids and evidence must
be empty and explain the gap honestly.
Do not upgrade a match because of keyword overlap alone.
A skill listed only in Skills does not prove professional execution; distinguish
employment evidence, portfolio-only evidence and stated familiarity.

C. STRICT EXPERIENCE DISTINCTIONS
- Client coordination is not editorial calendar ownership.
- Managing multiple clients is not owning editorial calendars.
- Training new joiners is not formal writer mentoring or people management.
- Assistant Team Lead is not automatically a formal manager title.
- QA is not final client approval or sign-off.
- Editing content is not brand voice ownership.
- SEO content creation is not executive communications or PR.
- Stakeholder interaction is not leadership communications.
- General content work is not crisis communications.
- Course lifecycle coordination is not ownership of an editorial system.
- Portfolio projects are not paid employment or client outcomes.
- Do not infer renewable energy, ESG, sustainability or other industry experience
  unless explicitly evidenced in the Master Resume.

D. SMART TAILORING — PRIORITIZE, DO NOT INVENT
Review all paragraphs in Summary, Achievements, Skills, Experience and Projects.
Identify the most relevant existing evidence for the target role and propose
meaningful wording improvements where they materially improve relevance.
Do not limit tailoring to the headline. Consider each section independently:
1. Summary: position documented strengths relevant to the JD without claiming
   unsupported domain expertise, seniority or responsibilities.
2. Achievements: prioritize relevant existing quantified achievements while
   preserving every metric, scope and causal meaning.
3. Experience: clarify and foreground relevant existing writing, editing,
   research, SEO, documentation, coordination, QA and publishing work.
4. Skills: prioritize only already-listed and supported skills; do not add JD
   skills merely because the employer asks for them.
5. Projects: surface relevant existing projects while clearly retaining their
   portfolio/self-directed classification.
A paragraph may be rewritten only when its replacement is materially better,
accurate and supported. Do not add new paragraphs or fabricate achievements.
Do not alter official job titles, employer names, dates, education or certifications.
Do not edit Education or Certifications. Preserve all original numbers and facts.

E. EDIT EVIDENCE AND SAFETY
Every edit must:
- Use the complete exact original paragraph and its valid paragraph ID.
- Identify a valid evidence_paragraph_id.
- Include an exact, continuous quotation copied from that evidence paragraph.
- Be supported by the quotation in meaning, not merely share a keyword.
- Preserve factual scope, responsibility level, numbers and metrics.
- State the JD requirement it helps address.
If no safe meaningful improvement exists, return zero edits. Never create filler edits.
The headline is separate from paragraph edits and must accurately reflect documented
experience. Do not copy the target job title if it implies unsupported expertise.
Prefer Editorial Coordination over Editorial Management unless management ownership
is explicitly established by the source.

F. OUTPUT QUALITY
Before returning the JSON, perform a consistency pass across strengths, gaps,
requirements and keywords. A skill explicitly present in the Master Resume must
not simultaneously be described as absent. If a compound requirement contains
several tools or capabilities, state which components are evidenced and which
are not; do not label the entire compound requirement Missing when some named
components are documented. Keep the numerical years assessment consistent with
an 'up to X years' upper-bound requirement.
Use concise, specific, professional ATS-friendly wording. Avoid keyword stuffing,
repetition, generic filler, inflated verbs, unsupported leadership and false claims.
Do not describe transferable experience as direct domain experience.
Do not claim independent verification or 100% factual accuracy.

RETURN VALID JSON ONLY using exactly this schema:
{{
  "job_title": "",
  "seniority_level": "",
  "resume_headline": "",
  "jd_analysis": {{
    "mandatory_requirements": [],
    "preferred_requirements": [],
    "key_responsibilities": [],
    "important_keywords": []
  }},
  "requirements": [
    {{
      "requirement": "",
      "priority": "Mandatory",
      "match": "Partial",
      "evidence_type": "Related",
      "evidence": "",
      "paragraph_ids": [],
      "match_reason": "",
      "gap": ""
    }}
  ],
  "strengths": [],
  "gaps": [],
  "edits": [
    {{
      "paragraph_id": "",
      "section": "",
      "original_text": "",
      "replacement_text": "",
      "reason": "",
      "supporting_requirement": "",
      "evidence_paragraph_id": "",
      "evidence": ""
    }}
  ],
  "review_notes": [],
  "validation": {{
    "factual_accuracy": "",
    "unsupported_claims_found": [],
    "education_preserved": null,
    "certifications_preserved": null
  }}
}}

CONSISTENCY RULES
- Allowed match values: Strong, Partial, Missing.
- Strong = Direct; Partial = Related; Missing = None.
- Allowed priority values: Mandatory, Preferred, Responsibility, Skill, Domain.
- Missing requirements must have empty paragraph_ids and evidence.
- Every paragraph ID must exactly match an ID in the supplied resume.
- Every edit's original_text must be the complete exact source paragraph.
- Every evidence quotation must be exact and continuous in evidence_paragraph_id.
- Never claim education/certifications were independently verified or preserved
  by this analysis stage; the DOCX audit performs that comparison later.

RESEARCH SKILLS MATCHING RULES
- Do not mark Research Skills as Missing if the Master Resume contains
  direct evidence of research, information gathering, source evaluation,
  subject-matter research, or technical content research.
- Mark Strong only when the resume explicitly demonstrates research work.
- Mark Partial when related evidence supports information gathering or
  simplification of complex subject matter but does not establish direct
  research responsibility.
- Mark Missing only when no relevant evidence exists.
- Use exact supporting resume paragraph IDs and quotations.
- Never infer research experience from the Job Description alone.

SEO MATCHING RULES
- Do not mark SEO as Missing when the Master Resume contains
  direct evidence of SEO writing, SEO optimization, keyword research,
  metadata optimization, SEO catalogs, or SEO content production.
- Mark Strong when direct SEO work is explicitly documented.
- Mark Partial when only related digital content experience is documented.
- Mark Missing only when no relevant SEO evidence exists.
- Use exact supporting paragraph IDs and evidence quotations.
- Do not treat SEO as unsupported merely because the target JD
  describes it as a desirable skill.
  
MS OFFICE AND CMS MATCHING RULES
- Do not mark Microsoft Office or CMS knowledge as Missing when the
  Master Resume explicitly lists or demonstrates relevant tools.
- Recognize Microsoft Word, Excel, PowerPoint, CMS platforms, and
  social-media content platforms individually.
- Mark Strong only for tools explicitly listed or supported by
  demonstrated work in the Master Resume.
- Mark Partial when only related or limited usage is documented.
- Mark Missing only when no relevant evidence exists.
- Do not assume proficiency in a tool merely because it appears
  in the Job Description.
- Use exact supporting paragraph IDs and evidence quotations.

EDITORIAL MANAGEMENT AND OWNERSHIP RULES
- Do not use Editorial Management, Editorial Leadership, or
  Editorial Ownership unless the Master Resume explicitly proves
  responsibility for editorial strategy, decision-making, or final approval.
- Content editing, quality assurance, workflow coordination,
  author communication, and team support do not automatically
  establish editorial management.
- Do not convert Assistant Team Lead or interim coordination
  responsibilities into formal managerial authority.
- Use Editorial Coordination or Content Operations when these
  descriptions accurately reflect the documented responsibilities.
- Distinguish between contributing to a process and owning it.
- Every leadership or ownership claim must have exact supporting
  evidence and a valid Master Resume paragraph ID.
- If ownership evidence is absent, do not make the claim.

WRITING, EDITING AND PROOFREADING MATCHING RULES
- Evaluate writing and editing evidence across ALL Master Resume sections:
  Professional Summary, Skills, Professional Experience and Key Projects.
- Recognize Content Writing, Technical Writing, Copywriting,
  Content Editing, Proofreading, Blog Writing, Article Writing,
  Website Content Writing and Product Description Writing as relevant evidence.
- Recognize documented content creation, editing, review and QA work
  as evidence of practical writing and editing ability.
- Mark Strong when multiple direct examples support the requirement.
- Mark Partial when only limited or related evidence exists.
- Mark Missing only when no relevant evidence exists.
- Do not require the exact phrase "storytelling" when relevant
  writing and audience-focused content evidence is documented.

MS OFFICE AND CMS EVIDENCE SCAN
- Before classifying MS Office, CMS or social-media platform
  requirements, inspect ALL Master Resume sections, including
  Skills, Professional Experience and Key Projects.
- Recognize Advanced Excel, Power Query, Microsoft Word,
  PowerPoint, Power BI, WordPress and CMS Management wherever
  explicitly documented.
- Recognize Word-based SOP creation and Excel-based reporting
  or QA feedback as practical tool evidence.
- Recognize WordPress Website Development, CMS Management,
  Website Content Management and Publishing as direct CMS evidence.
- Evaluate each tool separately. Do not claim PowerPoint proficiency
  unless explicitly supported by the Master Resume.
- Mark Strong for explicitly documented relevant tool experience,
  Partial for related or limited evidence, and Missing only
  when no relevant evidence exists.
- Always attach exact supporting paragraph IDs and evidence.

MASTER RESUME PARAGRAPHS:
{json.dumps(resume_blocks, ensure_ascii=False, indent=2)}

TARGET JOB DESCRIPTION:
{job_description}
"""

    result = call_gemini_json(prompt)

    if not isinstance(result, dict):
        raise ValueError("AI returned an invalid analysis format.")

    # Normalize the model response before validation so incomplete JSON
    # cannot break the analysis or silently remove the deep-analysis panels.
    list_fields = ("requirements", "strengths", "gaps", "edits", "review_notes")
    for field in list_fields:
        if not isinstance(result.get(field), list):
            result[field] = []

    if not isinstance(result.get("jd_analysis"), dict):
        result["jd_analysis"] = {}
    for field in (
        "mandatory_requirements", "preferred_requirements",
        "key_responsibilities", "important_keywords"
    ):
        if not isinstance(result["jd_analysis"].get(field), list):
            result["jd_analysis"][field] = []

    if not isinstance(result.get("validation"), dict):
        result["validation"] = {}
    if not isinstance(result["validation"].get("unsupported_claims_found"), list):
        result["validation"]["unsupported_claims_found"] = []

    valid_ids = {block["id"] for block in resume_blocks}
    source_map = {block["id"]: block for block in resume_blocks}

    valid_sections = {
        "summary", "achievements", "skills", "experience", "projects"
    }

    def normalize_evidence_text(value):
        return " ".join(str(value).casefold().split())

    clean_edits = []
    seen_ids = set()

    for edit in result.get("edits", []):
        if not isinstance(edit, dict):
            continue

        paragraph_id = str(edit.get("paragraph_id", "")).strip()
        match = re.fullmatch(r"P0*(\d+)", paragraph_id, re.IGNORECASE)

        if not match:
            continue

        paragraph_id = f"P{int(match.group(1))}"

        if paragraph_id not in valid_ids or paragraph_id in seen_ids:
            continue

        source = source_map[paragraph_id]

        if source.get("section") not in valid_sections:
            continue

        if normalize_for_comparison(edit.get("original_text", "")) != \
                normalize_for_comparison(source["text"]):
            continue

        replacement = str(edit.get("replacement_text", "")).strip()

        if not replacement:
            continue

        evidence_id = str(
            edit.get("evidence_paragraph_id", "")
        ).strip()

        evidence_source = source_map.get(evidence_id)

        if not evidence_source:
            continue

        evidence_quote = str(edit.get("evidence", "")).strip()

        if not evidence_quote:
            continue

        source_evidence = normalize_evidence_text(
            evidence_source.get("text", "")
        )
        quoted_evidence = normalize_evidence_text(evidence_quote)

        if len(quoted_evidence) < 15:
            continue

        if quoted_evidence not in source_evidence:
            continue

        edit["paragraph_id"] = paragraph_id
        edit["section"] = source["section"]
        edit["evidence_paragraph_id"] = evidence_id

        clean_edits.append(edit)
        seen_ids.add(paragraph_id)

    result["edits"] = clean_edits


    
   
# Validate requirement classifications and paragraph IDs.
    clean_requirements = []

    def find_blocks_for_terms(term_groups):
        """Find source paragraphs containing explicit evidence terms."""
        found = []

        for block in resume_blocks:
            source_text = normalize_evidence_text(
                block.get("text", "")
            )

            if not source_text:
                continue

            for term in term_groups:
                normalized_term = normalize_evidence_text(term)

                if not normalized_term:
                    continue

                if " " in normalized_term:
                    matched = normalized_term in source_text
                else:
                    matched = bool(re.search(
                        r"\b" + re.escape(normalized_term) + r"\b",
                        source_text
                    ))

                if matched:
                    found.append(block)
                    break

        return found

    for item in result.get("requirements", []):
        if not isinstance(item, dict):
            continue

        match_value = item.get("match", "Missing")

        if match_value not in {"Strong", "Partial", "Missing"}:
            match_value = "Missing"

        item["evidence"] = str(item.get("evidence", "")).strip()
        item["match_reason"] = str(
            item.get("match_reason", "")
        ).strip()
        item["gap"] = str(item.get("gap", "")).strip()

        requirement_text = normalize_evidence_text(
            item.get("requirement", "")
        )

        priority = str(
            item.get("priority", "Mandatory")
        ).strip().title()

        allowed_priorities = {
            "Mandatory", "Preferred", "Responsibility",
            "Skill", "Domain"
        }

        item["priority"] = (
            priority if priority in allowed_priorities else "Skill"
        )

        component_status = {}
        evidence_blocks = []
        correction_reason = ""
        component_groups = {}

        # 1. SEO, analytics and AI-assisted writing tools.
        if (
            re.search(r"\bseo\b|search engine optimization", requirement_text)
            and re.search(
                r"analytics|ai.assisted|ai writing|writing tools",
                requirement_text
            )
        ):
            component_groups = {
                "SEO": [
                    "seo", "search engine optimization",
                    "keyword research", "metadata optimization",
                    "seo catalogs", "seo content"
                ],
                "Analytics": [
                    "google analytics", "ga4",
                    "google search console", "gsc",
                    "web analytics", "analytics reporting",
                    "power bi", "tableau"
                ],
                "AI tools": [
                    "chatgpt", "gemini", "copilot",
                    "ai writing tools", "ai-assisted tools"
                ]
            }

        # 2. Microsoft Office and CMS / social platforms.
        elif re.search(
            r"microsoft office|ms office|powerpoint|"
            r"content.management|cms|social.media",
            requirement_text
        ):
            if re.search(r"\bword\b|microsoft word", requirement_text):
                component_groups["Word"] = [
                    "microsoft word", "ms word",
                    "word-based sop"
                ]

            if re.search(r"\bexcel\b", requirement_text):
                component_groups["Excel"] = [
                    "microsoft excel", "ms excel",
                    "advanced excel", "excel"
                ]

            if re.search(r"powerpoint", requirement_text):
                component_groups["PowerPoint"] = [
                    "microsoft powerpoint",
                    "ms powerpoint", "powerpoint"
                ]

            if re.search(
                r"cms|content.management|social.media",
                requirement_text
            ):
                component_groups["CMS / Social"] = [
                    "wordpress", "cms management",
                    "content management system",
                    "website content management",
                    "social media"
                ]

        # 3. Research and simplification are separate abilities.
        elif re.search(
            r"\bresearch\b|information gathering",
            requirement_text
        ):
            component_groups = {
                "Research execution": [
                    "technical research",
                    "content research",
                    "subject matter research",
                    "subject-matter research",
                    "research and analysis",
                    "market research",
                    "product research",
                    "researched technical topics",
                    "researching technical subjects",
                    "information gathering",
                    "source evaluation"
                ],
                "Research skill listing": [
                    "research skills",
                    "research methodology"
                ],
                "Simplifying complex subjects": [
                    "simplified complex subjects",
                    "simplified complex topics",
                    "simplified technical concepts",
                    "simplified complex information",
                    "translated complex concepts",
                    "explained complex technical concepts",
                    "made complex topics easier to understand"
                ]
            }

        # 4. Writing, editing, proofreading and storytelling.
        elif re.search(
            r"writing|editing|proofreading|storytelling",
            requirement_text
        ):
            component_groups = {
                "Writing": [
                    "content writing", "technical writing",
                    "copywriting", "article writing",
                    "blog writing", "website content writing"
                ],
                "Editing": [
                    "content editing", "editing",
                    "content review", "editorial review"
                ],
                "Proofreading": [
                    "proofreading", "proofread",
                    "language review", "grammar review"
                ],
                "Storytelling": [
                    "storytelling", "narrative storytelling",
                    "brand storytelling"
                ]
            }

        # Evaluate every component independently.
        for component, terms in component_groups.items():
            matches = find_blocks_for_terms(terms)

            component_status[component] = bool(matches)
            evidence_blocks.extend(matches)

        # Research listed as a skill is related evidence,
        # not proof of professional research execution.
        if "Research execution" in component_status:
            direct_research = component_status["Research execution"]
            listed_research = component_status["Research skill listing"]
            simplification = component_status[
                "Simplifying complex subjects"
            ]

            supported_count = sum([
                direct_research,
                listed_research,
                simplification
            ])

            if direct_research and simplification:
                match_value = "Strong"
            elif supported_count:
                match_value = "Partial"
            else:
                match_value = "Missing"

        elif component_groups:
            supported_count = sum(component_status.values())
            total_components = len(component_status)

            if supported_count == total_components and total_components:
                match_value = "Strong"
            elif supported_count:
                match_value = "Partial"
            else:
                match_value = "Missing"

        # Prepare the explanation for component-wise assessments.
        if component_groups:
            correction_reason = (
                "Component-wise evidence assessment: "
                + ", ".join(
                    f"{name}: "
                    f"{'evidenced' if supported else 'not established'}"
                    for name, supported in component_status.items()
                )
            )

        # Keep only valid, unique source paragraph references.
        unique_blocks = []
        seen_block_ids = set()

        for block in evidence_blocks:
            block_id = block.get("id")

            if (
                block_id in valid_ids
                and block_id not in seen_block_ids
            ):
                unique_blocks.append(block)
                seen_block_ids.add(block_id)

        # Apply deterministic assessment to the targeted requirements.
        if component_groups:
            item["match"] = match_value
            item["paragraph_ids"] = [
                block["id"] for block in unique_blocks
            ]

            if unique_blocks:
                item["evidence"] = unique_blocks[0]["text"]
            else:
                item["evidence"] = ""

            item["match_reason"] = correction_reason

            if match_value == "Partial":
                item["gap"] = (
                    "Some components of this requirement are not "
                    "explicitly established by the Master Resume."
                )
            elif match_value == "Missing":
                item["gap"] = (
                    "The Master Resume does not contain verifiable "
                    "evidence for this requirement."
                )
            else:
                item["gap"] = ""

        # Normalize and verify paragraph IDs.
        ids = item.get("paragraph_ids", [])

        if not isinstance(ids, list):
            ids = []

        normalized_ids = []

        for pid in ids:
            pid_match = re.fullmatch(
                r"P0*(\d+)", str(pid).strip(), re.IGNORECASE
            )

            if pid_match:
                canonical_id = f"P{int(pid_match.group(1))}"

                if (
                    canonical_id in valid_ids
                    and canonical_id not in normalized_ids
                ):
                    normalized_ids.append(canonical_id)

        item["paragraph_ids"] = normalized_ids

        final_match = item.get("match", "Missing")

        if final_match not in {"Strong", "Partial", "Missing"}:
            final_match = "Missing"

        if final_match == "Missing":
            item["paragraph_ids"] = []
            item["evidence"] = ""

        else:
            quote = normalize_evidence_text(
                item.get("evidence", "")
            )

            cited_texts = [
                normalize_evidence_text(source_map[pid]["text"])
                for pid in normalized_ids
                if pid in source_map
            ]

            quote_is_grounded = (
                bool(quote)
                and any(
                    quote in source_text
                    for source_text in cited_texts
                )
            )

            if not normalized_ids or not quote_is_grounded:
                final_match = "Missing"
                item["paragraph_ids"] = []
                item["evidence"] = ""
                item["match_reason"] = (
                    "No verifiable exact quotation was available "
                    "from the cited Master Resume paragraphs."
                )

        item["match"] = final_match
        item["evidence_type"] = {
            "Strong": "Direct",
            "Partial": "Related",
            "Missing": "None"
        }[final_match]

        clean_requirements.append(item)

    result["requirements"] = clean_requirements




    result["validation"].setdefault(
        "unsupported_claims_found", []
    )
    # These are verified later by the independent DOCX rule-based audit.
    result["validation"]["education_preserved"] = None
    result["validation"]["certifications_preserved"] = None

    return result


# ==================================================
# SAFE DOCX GENERATION
# ==================================================

ALLOWED_SECTIONS = {
    "summary", "achievements", "skills", "experience", "projects"
}


def replace_paragraph_text(paragraph, new_text):
    """Replace paragraph text while retaining the first run's formatting."""
    if paragraph.runs:
        paragraph.runs[0].text = new_text
        for run in paragraph.runs[1:]:
            run.text = ""
    else:
        paragraph.add_run(new_text)



def generate_tailored_docx(original_bytes, resume_blocks, analysis):
    doc = Document(BytesIO(original_bytes))

    paragraph_map = {}
    current_section = "other"
    counter = 0

    for paragraph in iter_block_items(doc):
        text = paragraph.text.strip()
        if not text:
            continue

        heading = identify_heading(text)
        if heading:
            current_section = heading

        counter += 1
        paragraph_map[f"P{counter}"] = {
            "paragraph": paragraph,
            "section": current_section
        }

    applied_edits = 0
    diagnostics = []
    updated_ids = set()

    source_map = {block["id"]: block for block in resume_blocks}

    for edit in analysis.get("edits", []):
        paragraph_id = str(edit.get("paragraph_id", "")).strip()
        item = paragraph_map.get(paragraph_id)
        source = source_map.get(paragraph_id)

        if not item or not source:
            diagnostics.append(
                f"REJECTED: {paragraph_id} not found."
            )
            continue

        if paragraph_id in updated_ids:
            diagnostics.append(
                f"REJECTED: Duplicate edit for {paragraph_id}."
            )
            continue

        if item["section"] not in ALLOWED_SECTIONS:
            diagnostics.append(
                f"REJECTED: {paragraph_id} is in protected section "
                f"'{item['section']}'."
            )
            continue

        original_text = item["paragraph"].text.strip()
        ai_original = str(edit.get("original_text", "")).strip()
        new_text = str(edit.get("replacement_text", "")).strip()

        if normalize_for_comparison(source["text"]) != \
                normalize_for_comparison(original_text):
            diagnostics.append(
                f"REJECTED: {paragraph_id} source block mismatch."
            )
            continue

        if normalize_for_comparison(ai_original) != \
                normalize_for_comparison(original_text):
            diagnostics.append(
                f"REJECTED: {paragraph_id} AI original text mismatch."
            )
            continue

        if not new_text:
            diagnostics.append(
                f"REJECTED: {paragraph_id} replacement is empty."
            )
            continue

        if normalize_for_comparison(original_text) == \
                normalize_for_comparison(new_text):
            diagnostics.append(
                f"SKIPPED: {paragraph_id} unchanged."
            )
            continue

        original_numbers = Counter(extract_numbers(original_text))
        replacement_numbers = Counter(extract_numbers(new_text))

        missing_numbers = original_numbers - replacement_numbers
        invented_numbers = replacement_numbers - original_numbers

        if missing_numbers:
            diagnostics.append(
                f"REJECTED: {paragraph_id} removes original numeric tokens: "
                f"{list(missing_numbers.elements())}."
            )
            continue

        if invented_numbers:
            diagnostics.append(
                f"REJECTED: {paragraph_id} adds unsupported numeric tokens: "
                f"{list(invented_numbers.elements())}."
            )
            continue

        replace_paragraph_text(item["paragraph"], new_text)
        updated_ids.add(paragraph_id)
        applied_edits += 1

        diagnostics.append(
            f"APPROVED: {paragraph_id} passed source and numeric checks."
        )

    # Headline is handled separately; it is not an employment title.
    new_headline = str(analysis.get("resume_headline", "")).strip()

    headline_blocks = [
        block for block in resume_blocks
        if block.get("section") == "headline"
    ]

    if new_headline and headline_blocks:
        headline_id = headline_blocks[0]["id"]
        headline_item = paragraph_map.get(headline_id)
        headline_source = source_map.get(headline_id)

        if headline_item and headline_source:
            old_headline = headline_item["paragraph"].text.strip()

            if normalize_for_comparison(old_headline) != \
                    normalize_for_comparison(headline_source["text"]):
                diagnostics.append(
                    "REJECTED: Headline source mismatch."
                )
            else:
                original_numbers = Counter(
                    extract_numbers(old_headline)
                )
                replacement_numbers = Counter(
                    extract_numbers(new_headline)
                )

                missing_numbers = original_numbers - replacement_numbers
                invented_numbers = replacement_numbers - original_numbers

                if missing_numbers or invented_numbers:
                    diagnostics.append(
                        "REJECTED: Headline numeric validation failed."
                    )
                elif normalize_for_comparison(old_headline) != \
                        normalize_for_comparison(new_headline):
                    replace_paragraph_text(
                        headline_item["paragraph"], new_headline
                    )
                    applied_edits += 1
                    diagnostics.append(
                        f"APPROVED: {headline_id} headline updated."
                    )
                else:
                    diagnostics.append(
                        f"SKIPPED: {headline_id} headline unchanged."
                    )
        else:
            diagnostics.append(
                "REJECTED: Headline paragraph not found."
            )
    elif new_headline:
        diagnostics.append(
            "SKIPPED: No identifiable headline paragraph."
        )

    output = BytesIO()
    doc.save(output)
    output.seek(0)

    return output.getvalue(), applied_edits, diagnostics



# ==================================================
# RULE-BASED DEEP AUDIT
# ==================================================

def get_docx_blocks_from_bytes(file_bytes):
    doc = Document(BytesIO(file_bytes))
    blocks = extract_resume_blocks(doc)
    return doc, blocks


def get_document_format_snapshot(doc):
    paragraph_styles = []
    run_formats = []

    for paragraph in iter_block_items(doc):
        if not paragraph.text.strip():
            continue

        paragraph_styles.append(
            paragraph.style.name if paragraph.style else ""
        )

        for run in paragraph.runs:
            if not run.text.strip():
                continue

            run_formats.append({
                "font": run.font.name,
                "size": (
                    round(run.font.size.pt, 2)
                    if run.font.size else None
                ),
                "bold": run.bold,
                "italic": run.italic,
                "underline": run.underline
            })

    section_settings = []
    for section in doc.sections:
        section_settings.append({
            "page_width": round(section.page_width.inches, 3),
            "page_height": round(section.page_height.inches, 3),
            "top_margin": round(section.top_margin.inches, 3),
            "bottom_margin": round(section.bottom_margin.inches, 3),
            "left_margin": round(section.left_margin.inches, 3),
            "right_margin": round(section.right_margin.inches, 3)
        })

    return {
        "paragraph_styles": paragraph_styles,
        "run_formats": run_formats,
        "section_settings": section_settings,
        "table_count": len(doc.tables)
    }


def run_rule_based_resume_audit(original_bytes, generated_bytes):
    original_doc, original_blocks = get_docx_blocks_from_bytes(original_bytes)
    generated_doc, generated_blocks = get_docx_blocks_from_bytes(generated_bytes)

    report = {
        "passed": [],
        "warnings": [],
        "failed": [],
        "details": [],
        "metrics": {}
    }

    original_texts = [normalize_for_comparison(b["text"]) for b in original_blocks]
    generated_texts = [normalize_for_comparison(b["text"]) for b in generated_blocks]

    # 1. Education and certification protection.
    for section in ("education", "certifications"):
        before = [
            normalize_for_comparison(b["text"])
            for b in original_blocks if b["section"] == section
        ]
        after = [
            normalize_for_comparison(b["text"])
            for b in generated_blocks if b["section"] == section
        ]

        if before == after:
            report["passed"].append(
                f"{section.title()} content is unchanged."
            )
        else:
            report["failed"].append(
                f"{section.title()} content was changed or removed."
            )

    # 2. Employer names retained (exact known strings from source).
    original_all = "\n".join(original_texts)
    generated_all = "\n".join(generated_texts)

    employer_candidates = re.findall(
        r"\b(?:EC-Council|E-Commerce Consultants(?: Pvt\. Ltd\.)?|"
        r"Technosoft Engineering Projects(?: Ltd\.)?)\b",
        "\n".join(b["text"] for b in original_blocks),
        flags=re.IGNORECASE
    )

    unique_employers = sorted(set(x.casefold() for x in employer_candidates))
    missing_employers = [
        employer for employer in unique_employers
        if employer not in generated_all
    ]

    if missing_employers:
        report["failed"].append(
            "Employer name(s) missing or altered: " +
            ", ".join(missing_employers)
        )
    else:
        report["passed"].append(
            "Detected original employer names are retained."
        )

    # 3. Paragraph alignment and content differences.
    matcher = difflib.SequenceMatcher(
        None, original_texts, generated_texts, autojunk=False
    )

    changed_pairs = []
    removed_count = 0
    added_count = 0

    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        if tag == "equal":
            continue

        if tag == "delete":
            removed_count += i2 - i1
            for index in range(i1, i2):
                report["details"].append(
                    "Original paragraph not found: " +
                    original_blocks[index]["text"][:220]
                )

        elif tag == "insert":
            added_count += j2 - j1
            for index in range(j1, j2):
                report["details"].append(
                    "New paragraph detected: " +
                    generated_blocks[index]["text"][:220]
                )

        elif tag == "replace":
            old_group = original_blocks[i1:i2]
            new_group = generated_blocks[j1:j2]
            changed_pairs.append((old_group, new_group))
            removed_count += len(old_group)
            added_count += len(new_group)

    if removed_count == 0 and added_count == 0:
        report["passed"].append(
            "All paragraph text is identical to the Master Resume."
        )
    else:
        report["warnings"].append(
            f"Content differences detected: {removed_count} original "
            f"paragraph(s) changed/removed and {added_count} generated "
            "paragraph(s) added/changed. Review semantic audit."
        )

    # 4. Numeric and date token differences in changed paragraph groups.
    numeric_issues = []
    for old_group, new_group in changed_pairs:
        old_numbers = Counter(
            token
            for block in old_group
            for token in extract_numbers(block["text"])
        )
        new_numbers = Counter(
            token
            for block in new_group
            for token in extract_numbers(block["text"])
        )

        missing = old_numbers - new_numbers
        if missing:
            numeric_issues.extend(list(missing.elements()))

    if numeric_issues:
        report["warnings"].append(
            "Potentially removed or changed numeric facts: " +
            ", ".join(sorted(set(numeric_issues)))
        )
    else:
        report["passed"].append(
            "No original numeric tokens were lost in aligned changed groups."
        )

    # 5. Protected-section paragraph counts and document structure.
    if len(original_blocks) == len(generated_blocks):
        report["passed"].append(
            "Non-empty paragraph count is unchanged."
        )
    else:
        report["warnings"].append(
            f"Non-empty paragraph count changed from {len(original_blocks)} "
            f"to {len(generated_blocks)}."
        )

    # 6. Formatting structure checks.
    original_format = get_document_format_snapshot(original_doc)
    generated_format = get_document_format_snapshot(generated_doc)

    if original_format["section_settings"] == generated_format["section_settings"]:
        report["passed"].append(
            "Page dimensions and margins are unchanged."
        )
    else:
        report["warnings"].append(
            "Page dimensions or margins differ from the Master Resume."
        )

    if original_format["table_count"] == generated_format["table_count"]:
        report["passed"].append("DOCX table count is unchanged.")
    else:
        report["warnings"].append(
            f"Table count changed from {original_format['table_count']} "
            f"to {generated_format['table_count']}."
        )

    if original_format["paragraph_styles"] == generated_format["paragraph_styles"]:
        report["passed"].append("Paragraph style sequence is unchanged.")
    else:
        report["warnings"].append(
            "Paragraph style sequence changed; inspect visual layout."
        )

    if original_format["run_formats"] == generated_format["run_formats"]:
        report["passed"].append("Run-level font formatting is unchanged.")
    else:
        report["warnings"].append(
            "Run-level formatting differs. This can be expected when text "
            "is replaced; visually inspect the generated DOCX."
        )

    report["metrics"] = {
        "original_paragraphs": len(original_blocks),
        "generated_paragraphs": len(generated_blocks),
        "changed_or_removed_paragraphs": removed_count,
        "added_or_changed_paragraphs": added_count,
        "numeric_fact_warnings": len(set(numeric_issues)),
        "passed_checks": len(report["passed"]),
        "warnings": len(report["warnings"]),
        "failed_checks": len(report["failed"])
    }

    return report


# ==================================================
# GEMINI SEMANTIC DEEP AUDIT
# ==================================================

def run_ai_semantic_audit(original_bytes, generated_bytes, job_description,
                          rule_report):
    _, original_blocks = get_docx_blocks_from_bytes(original_bytes)
    _, generated_blocks = get_docx_blocks_from_bytes(generated_bytes)

    original_content = document_text(original_blocks)
    generated_content = document_text(generated_blocks)

    truncated = False

    if len(original_content) > MAX_AUDIT_CHARS:
        original_content = original_content[:MAX_AUDIT_CHARS]
        truncated = True

    if len(generated_content) > MAX_AUDIT_CHARS:
        generated_content = generated_content[:MAX_AUDIT_CHARS]
        truncated = True

    prompt = f"""
You are an independent senior resume auditor and factual accuracy reviewer.

Your task is to perform a strict, evidence-based comparison of:
1. Master Resume
2. Generated Resume
3. Job Description

SOURCE OF TRUTH:
The Master Resume is the only source of truth for candidate employment,
experience, skills, achievements, education, certifications, and projects.

The Job Description is only a target. It is never evidence of candidate
experience.

STRICT FACTUAL VALIDATION:

1. SENIORITY INFLATION
- Check the resume headline for unsupported seniority.
- Identify titles such as Lead, Manager, Head, Director, Senior Strategist
  when the Master Resume does not establish that level.
- Distinguish editorial coordination from editorial management.
- Distinguish Assistant Team Lead from formal people management.
- Do not automatically flag a legitimate official job title.

2. SKILLS EVIDENCE VALIDATION
- Check important professional skills against actual employment evidence.
- A skill listed in the Skills section alone does not prove professional
  execution, but it is still evidence of stated familiarity and must not be
  reported as completely absent from the resume.
- Separate directly demonstrated skills from stated familiarity, related
  exposure and genuinely unsupported skills.
- Only report a keyword as potentially unsupported when that keyword or a
  materially equivalent claim actually appears in the GENERATED RESUME.
  JD-only terms deliberately omitted from the resume are gaps, not fabricated
  resume claims and must not be treated as quality defects.
- Do not flag generic writing/editing/SEO/coordination experience as direct
  corporate communications, branding, PR, ESG or sustainability expertise.
- Do not assume familiarity means professional proficiency.
- Identify skills that appear only in portfolio projects.

3. RESPONSIBILITY INFLATION
- Coordination does not automatically mean ownership.
- QA does not automatically mean final approval or sign-off.
- Training new joiners does not automatically mean mentoring senior writers.
- Stakeholder communication does not automatically mean executive
  communication.
- Course lifecycle coordination does not automatically prove ownership
  of an entire editorial system.

4. EMPLOYMENT AND TIMELINE
- Compare employer names, job titles, dates, and employment sequence.
- Identify missing, altered, or inconsistent dates.
- Do not invent dates or resolve ambiguities through assumptions.

5. ACHIEVEMENT AND METRIC VALIDATION
- Compare numbers, percentages, client counts, project counts, and scope.
- Identify changed, removed, or exaggerated metrics.
- Preserve the original meaning of every achievement.

6. PROJECT CLASSIFICATION
- Personal portfolio projects must remain clearly identified as projects.
- Never present portfolio work as paid employment or client results.

7. CONTENT PRESERVATION
- Identify important source information removed from the generated resume.
- Do not flag harmless wording changes as factual issues.
- Education and certifications must remain unchanged.

8. WRITING QUALITY
- Check grammar, spelling, repetition, clarity, consistency, and tone.
- Identify awkward wording and misleading statements.

9. ATS ALIGNMENT
- Check relevant JD keywords.
- Identify supported, partially supported, and unsupported keywords.
- Never recommend keyword stuffing or adding unsupported skills.

10. FORMATTING
- Review extracted text for broken sentences, suspicious paragraph breaks,
  missing headings, and readability issues.
- Never claim visual formatting is verified from text extraction alone.

RULE-BASED AUDIT RESULTS:
{json.dumps(rule_report, ensure_ascii=False, indent=2)}

MASTER RESUME:
{original_content}

GENERATED RESUME:
{generated_content}

JOB DESCRIPTION:
{job_description}

Was any document text truncated? {truncated}

Return valid JSON only with this exact schema:

{{
  "overall_assessment": "",
  "seniority_inflation_audit": {{
    "headline": "",
    "official_job_titles": [],
    "potential_inflation": [],
    "assessment": ""
  }},
  "skills_evidence_audit": {{
    "directly_supported": [],
    "partially_supported": [],
    "unsupported": [],
    "portfolio_only": [],
    "assessment": ""
  }},
  "responsibility_inflation_audit": [
    {{
      "generated_claim": "",
      "source_evidence": "",
      "risk": "High",
      "explanation": "",
      "recommendation": ""
    }}
  ],
  "factual_issues": [
    {{
      "severity": "High",
      "generated_claim": "",
      "source_evidence": "",
      "explanation": "",
      "recommendation": ""
    }}
  ],
  "missing_important_content": [
    {{
      "missing_content": "",
      "source_evidence": "",
      "importance": "High",
      "explanation": ""
    }}
  ],
  "employment_and_timeline_checks": [
    {{
      "item": "",
      "status": "Pass",
      "source_value": "",
      "generated_value": "",
      "explanation": ""
    }}
  ],
  "skills_and_keyword_audit": {{
    "supported_keywords": [],
    "potentially_unsupported_keywords": [],
    "missing_relevant_keywords": [],
    "keyword_stuffing_risk": ""
  }},
  "writing_quality": {{
    "grammar_issues": [],
    "clarity_issues": [],
    "repetition_issues": [],
    "professional_tone": ""
  }},
  "jd_alignment": {{
    "strengths": [],
    "gaps": [],
    "honest_fit_assessment": ""
  }},
  "formatting_text_review": {{
    "readability_observations": [],
    "possible_layout_issues": [],
    "cannot_verify_visually": true
  }},
  "limitations": [],
  "recommended_actions": []
}}

RULES:
- Severity values: High, Medium, Low.
- Risk values: High, Medium, Low.
- Status values: Pass, Warning, Fail, Not verifiable.
- Use exact evidence from the supplied documents.
- Do not invent problems.
- Empty arrays are acceptable.
- Never claim 100% factual accuracy.
- Never claim external verification.
- If evidence is insufficient, explicitly say so.
"""

    result = call_gemini_json(prompt, max_output_tokens=8192)

    
    # Normalize every model-controlled field. Gemini can occasionally return
    # null or a value of the wrong JSON type even when a schema is requested.
    result = as_dict(result)
    result["seniority_inflation_audit"] = as_dict(result.get("seniority_inflation_audit"))
    result["skills_evidence_audit"] = as_dict(result.get("skills_evidence_audit"))
    result["responsibility_inflation_audit"] = as_list(result.get("responsibility_inflation_audit"))
    result["factual_issues"] = as_list(result.get("factual_issues"))
    result["missing_important_content"] = as_list(result.get("missing_important_content"))
    result["employment_and_timeline_checks"] = as_list(result.get("employment_and_timeline_checks"))
    result["skills_and_keyword_audit"] = as_dict(result.get("skills_and_keyword_audit"))
    result["writing_quality"] = as_dict(result.get("writing_quality"))
    result["jd_alignment"] = as_dict(result.get("jd_alignment"))
    result["formatting_text_review"] = as_dict(result.get("formatting_text_review"))
    result["limitations"] = as_list(result.get("limitations"))
    result["recommended_actions"] = as_list(result.get("recommended_actions"))
    result["seniority_inflation_audit"]["potential_inflation"] = as_list(
        result["seniority_inflation_audit"].get("potential_inflation")
    )
    for section_name, list_names in {
        "skills_evidence_audit": ["directly_supported", "partially_supported", "unsupported", "portfolio_only"],
        "skills_and_keyword_audit": ["supported_keywords", "potentially_unsupported_keywords", "missing_relevant_keywords"],
        "jd_alignment": ["strengths", "gaps"],
        "formatting_text_review": ["readability_observations", "possible_layout_issues"],
        "writing_quality": ["grammar_issues", "clarity_issues", "repetition_issues"],
    }.items():
        for field_name in list_names:
            result[section_name][field_name] = as_list(result[section_name].get(field_name))

    # ----------------------------------
    # SEMANTIC AUDIT CONSISTENCY CHECK
    # ----------------------------------

    factual_issues = result["factual_issues"]

    existing_claims = {
        issue.get("generated_claim", "").strip().lower()
        for issue in factual_issues
        if isinstance(issue, dict)
    }

    # Check seniority inflation
    seniority = result["seniority_inflation_audit"]

    for item in seniority.get("potential_inflation", []):
        if isinstance(item, dict):
            claim = item.get(
                "claim",
                item.get("generated_claim", "")
            )
            severity = item.get(
                "severity",
                item.get("risk", "Medium")
            )
            explanation = item.get("explanation", "")
            recommendation = item.get("recommendation", "")
        else:
            claim = str(item)
            severity = "Medium"
            explanation = (
                "Potential seniority inflation identified "
                "in the seniority audit."
            )
            recommendation = (
                "Review the wording against documented responsibilities."
            )

        claim = claim.strip()

        if claim and claim.lower() not in existing_claims:
            factual_issues.append({
                "severity": severity,
                "generated_claim": claim,
                "source_evidence": (
                    "Master Resume and seniority audit findings"
                ),
                "explanation": explanation or (
                    "The seniority audit identified a potential "
                    "unsupported seniority claim."
                ),
                "recommendation": recommendation or (
                    "Use wording that accurately reflects documented scope."
                )
            })
            existing_claims.add(claim.lower())

    # Check responsibility inflation
    for item in result["responsibility_inflation_audit"]:
        if not isinstance(item, dict):
            continue

        claim = item.get("generated_claim", "").strip()
        risk = item.get("risk", "Low")

        if claim and claim.lower() not in existing_claims:
            factual_issues.append({
                "severity": risk,
                "generated_claim": claim,
                "source_evidence": item.get("source_evidence", ""),
                "explanation": item.get("explanation", ""),
                "recommendation": item.get("recommendation", "")
            })
            existing_claims.add(claim.lower())

    result["factual_issues"] = factual_issues

    if truncated:

        result["limitations"].append(
            "The semantic audit input was truncated because the document "
            "exceeded the configured text limit. Manual review is required."
        )

    result["limitations"].append(
        "Text extraction cannot fully verify visual layout, hidden text, "
        "all hyperlinks, or facts outside the supplied documents."
    )

    return result

# ==================================================
# AUDIT SCORING
# ==================================================




def calculate_quality_score(rule_report, ai_report, generated_text=""):
    """Calculate a cautious heuristic quality indicator from audit findings."""
    rule_report = as_dict(rule_report)
    ai_report = as_dict(ai_report)
    score = 100
    deductions = []
    counted_claims = set()
    severity_deductions = {"high": 15, "medium": 7, "low": 2}

    def norm(value):
        return " ".join(safe_string(value).casefold().split())

    def severity(value, default="low"):
        value = safe_string(value, default).strip().casefold()
        return value if value in severity_deductions else default

    def list_value(container, key):
        return as_list(as_dict(container).get(key))

    def is_supported_false_positive(issue):
        issue = as_dict(issue)
        text = " ".join([
            safe_string(issue.get("explanation")),
            safe_string(issue.get("recommendation"))
        ]).casefold()
        phrases = (
            "directly supported", "fully supported",
            "supported by the master resume",
            "matches the primary source of truth", "preserve as is",
            "preserve as-is", "no factual issue",
            "accurately reflects the source"
        )
        return any(phrase in text for phrase in phrases)

    def apply_deduction(label, amount, claim=None):
        nonlocal score
        if claim:
            key = norm(claim)
            if key in counted_claims:
                return False
            counted_claims.add(key)
        score -= amount
        deductions.append(f"{label}: -{amount}")
        return True

    failed = as_list(rule_report.get("failed"))
    warnings = as_list(rule_report.get("warnings"))
    if failed:
        apply_deduction("Rule-based failures", min(45, len(failed) * 15))
    if warnings:
        apply_deduction("Rule-based warnings", min(20, len(warnings) * 3))

    factual_issues = [x for x in list_value(ai_report, "factual_issues") if isinstance(x, dict)]
    for index, issue in enumerate(factual_issues):
        claim = safe_string(issue.get("generated_claim")).strip()
        if is_supported_false_positive(issue):
            if claim:
                counted_claims.add(norm(claim))
            continue
        level = severity(issue.get("severity"), "low")
        apply_deduction(
            f"AI factual issue ({level.title()})",
            severity_deductions[level],
            claim or f"factual_issue_{index}"
        )

    seniority = as_dict(ai_report.get("seniority_inflation_audit"))
    seniority_issues = as_list(seniority.get("potential_inflation"))
    for index, item in enumerate(seniority_issues):
        if isinstance(item, dict):
            claim = safe_string(item.get("claim", item.get("generated_claim", ""))).strip()
            level = severity(item.get("severity", item.get("risk", "medium")), "medium")
        else:
            claim, level = safe_string(item).strip(), "medium"
        apply_deduction(
            f"Potential seniority inflation ({level.title()})",
            severity_deductions[level],
            claim or f"seniority_{index}"
        )

    skills = as_dict(ai_report.get("skills_evidence_audit"))
    keywords = as_dict(ai_report.get("skills_and_keyword_audit"))
    unsupported_skills = as_list(skills.get("unsupported"))
    unsupported_keywords = as_list(keywords.get("potentially_unsupported_keywords"))
    supported_keywords = {
        norm(item.get("skill", item.get("name", item.get("keyword", ""))))
        if isinstance(item, dict) else norm(item)
        for item in as_list(keywords.get("supported_keywords"))
    }
    for item in unsupported_skills + unsupported_keywords:
        if isinstance(item, dict):
            name = safe_string(item.get("skill", item.get("name", item.get("keyword", "")))).strip()
        else:
            name = safe_string(item).strip()
        key = norm(name)
        # A JD keyword intentionally omitted from the tailored resume is not a
        # resume-quality defect. Deduct only when the unsupported claim is
        # actually present in the generated document text.
        generated_norm = norm(generated_text)
        if key and key not in supported_keywords and key in generated_norm:
            apply_deduction(f"Unsupported skill/keyword ({name})", 5, name)

    responsibility_issues = [
        x for x in list_value(ai_report, "responsibility_inflation_audit")
        if isinstance(x, dict)
    ]
    for index, issue in enumerate(responsibility_issues):
        claim = safe_string(issue.get("generated_claim")).strip()
        if is_supported_false_positive(issue):
            if claim:
                counted_claims.add(norm(claim))
            continue
        level = severity(issue.get("risk", issue.get("severity", "low")), "low")
        apply_deduction(
            f"Responsibility inflation ({level.title()})",
            severity_deductions[level],
            claim or f"responsibility_{index}"
        )

    for index, item in enumerate(list_value(ai_report, "missing_important_content")):
        if not isinstance(item, dict):
            continue
        importance = severity(item.get("importance", "low"), "low")
        deduction = 4 if importance == "high" else 2 if importance == "medium" else 0
        if deduction:
            content = safe_string(item.get("missing_content")).strip()
            apply_deduction(
                f"Important source content omitted ({importance.title()})",
                deduction,
                content or f"missing_{index}"
            )

    score = max(0, min(100, score))
    high_factual = any(severity(x.get("severity")) == "high" and not is_supported_false_positive(x) for x in factual_issues)
    high_responsibility = any(
        severity(x.get("risk", x.get("severity", "low"))) == "high"
        and not is_supported_false_positive(x)
        for x in responsibility_issues
    )
    high_seniority = any(
        severity(x.get("severity", x.get("risk", "medium")), "medium") == "high"
        if isinstance(x, dict) else False
        for x in seniority_issues
    )
    critical_failure = bool(failed or high_factual or high_responsibility or high_seniority)

    if critical_failure:
        status = "Needs correction"
    elif score >= 90:
        status = "Strong"
    elif score >= 75:
        status = "Review recommended"
    else:
        status = "Needs improvement"

    return {
        "score": score,
        "status": status,
        "critical_failure": critical_failure,
        "deductions": deductions,
        "note": (
            "Heuristic quality indicator based on rule-based and AI semantic findings. "
            "Duplicate claims are counted only once. This is not an ATS score or "
            "a guarantee of factual accuracy."
        )
    }





# ==========================================================
# RESUME AI — PREMIUM FUTURISTIC DASHBOARD
# ==========================================================

# ---------- DESIGN SYSTEM ----------

st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=DM+Sans:wght@400;500;600;700;800&family=Space+Grotesk:wght@400;500;600;700&display=swap');

:root {
    --lime: #E5FF00;
    --bg: #0B0D0E;
    --panel: #15191B;
    --panel2: #1C2224;
    --muted: #929B9D;
}

.stApp {
    background:
        radial-gradient(ellipse at 75% 0%, rgba(229,255,0,.09), transparent 32%),
        radial-gradient(ellipse at 5% 45%, rgba(72,100,90,.10), transparent 35%),
        #0B0D0E;
    color: #F4F5F2;
    font-family: 'DM Sans', sans-serif;
}

header[data-testid="stHeader"] {
    background: transparent;
}

.block-container {
    max-width: 1450px;
    padding-top: 2rem;
    padding-bottom: 4rem;
}

section[data-testid="stSidebar"] {
    background: #101415;
    border-right: 1px solid rgba(255,255,255,.07);
}

section[data-testid="stSidebar"] * {
    font-family: 'DM Sans', sans-serif;
}

h1, h2, h3 {
    font-family: 'Space Grotesk', sans-serif !important;
    letter-spacing: -1px;
}

div[data-testid="stFileUploader"],
div[data-testid="stTextArea"] {
    background: #151A1B;
    border: 1px solid rgba(255,255,255,.10);
    border-radius: 16px;
    padding: 14px;
}

div[data-testid="stFileUploader"]:hover,
div[data-testid="stTextArea"]:focus-within {
    border-color: rgba(229,255,0,.65);
    box-shadow: 0 0 25px rgba(229,255,0,.07);
}

textarea {
    background: #101415 !important;
    color: white !important;
    border: 1px solid #343B3D !important;
    border-radius: 12px !important;
}

.stTextArea label, .stFileUploader label {
    color: #E9ECE8 !important;
    font-weight: 600 !important;
}

.stButton > button {
    background: #E5FF00 !important;
    color: #101212 !important;
    border: none !important;
    border-radius: 12px !important;
    min-height: 54px;
    font-weight: 800 !important;
    font-size: 15px !important;
    letter-spacing: .5px;
    transition: all .2s ease;
    box-shadow: 0 0 25px rgba(229,255,0,.13);
}

.stButton > button:hover {
    background: #F0FF55 !important;
    transform: translateY(-2px);
    box-shadow: 0 0 35px rgba(229,255,0,.28);
}

div[data-testid="stAlert"] {
    border-radius: 12px;
}

hr {
    border-color: rgba(255,255,255,.09);
}

#MainMenu, footer {
    visibility: hidden;
}

div[data-testid="stMetric"] {
    background: #151A1B;
    border: 1px solid rgba(255,255,255,.08);
    padding: 18px;
    border-radius: 15px;
}
</style>
""", unsafe_allow_html=True)


# ---------- SIDEBAR BRAND ----------

with st.sidebar:
    st.markdown("""
    <div style="padding:12px 4px 28px;">
        <div style="display:flex;align-items:center;gap:12px;">
            <div style="
                width:43px;height:43px;border-radius:13px;
                background:#E5FF00;color:#101212;
                display:flex;align-items:center;justify-content:center;
                font-size:23px;font-weight:900;
                box-shadow:0 0 25px rgba(229,255,0,.2);">
                R
            </div>
            <div>
                <div style="font-size:19px;font-weight:800;color:white;">
                    RESUME<span style="color:#E5FF00;">.AI</span>
                </div>
                <div style="font-size:10px;letter-spacing:2px;color:#899293;">
                    INTELLIGENCE PLATFORM
                </div>
            </div>
        </div>
    </div>
    <div style="font-size:10px;letter-spacing:2px;color:#7F898A;
                margin-bottom:12px;">WORKSPACE</div>
    """, unsafe_allow_html=True)

    st.markdown("**✦  Resume Studio**")
    st.caption("AI-powered resume workspace")

    st.divider()

    st.markdown("""
    <div style="font-size:10px;letter-spacing:2px;color:#7F898A;
                margin-bottom:14px;">CAPABILITIES</div>
    <div style="line-height:2.8;color:#D6DCDA;font-size:13px;">
        ◈ &nbsp; Resume Intelligence<br>
        ◈ &nbsp; ATS Alignment<br>
        ◈ &nbsp; Evidence Validation<br>
        ◈ &nbsp; Deep Quality Audit<br>
        ◈ &nbsp; DOCX Export
    </div>
    """, unsafe_allow_html=True)

    st.divider()

    st.markdown("""
    <div style="background:#1A2020;border:1px solid #343B32;
                border-radius:13px;padding:15px;">
        <div style="color:#E5FF00;font-size:11px;
                    letter-spacing:1.5px;font-weight:700;">
            SYSTEM STATUS
        </div>
        <div style="margin-top:9px;color:#E9ECE8;font-size:13px;">
            <span style="color:#E5FF00;">●</span>
            Workspace ready
        </div>
        <div style="color:#899293;font-size:11px;margin-top:5px;">
            Evidence-first resume intelligence
        </div>
    </div>
    """, unsafe_allow_html=True)


# ---------- TOP NAVIGATION ----------

st.markdown("""
<div style="display:flex;justify-content:space-between;
            align-items:center;margin-bottom:28px;">
    <div style="color:#929B9D;font-size:12px;letter-spacing:1.5px;">
        WORKSPACE &nbsp; / &nbsp;
        <span style="color:#E5FF00;">RESUME STUDIO</span>
    </div>
    <div style="background:#171D1E;border:1px solid #343B3D;
                padding:8px 14px;border-radius:30px;
                font-size:11px;color:#C8D0CC;">
        <span style="color:#E5FF00;">●</span>
        &nbsp; AI ENGINE READY
    </div>
</div>
""", unsafe_allow_html=True)


# ---------- HERO ----------

hero_left, hero_right = st.columns([1.55, 0.75], gap="large")

with hero_left:
    st.markdown("""
    <div style="padding:35px 0 25px;">
        <div style="font-size:11px;letter-spacing:3px;
                    color:#E5FF00;font-weight:700;margin-bottom:18px;">
            THE NEXT GENERATION OF RESUME INTELLIGENCE
        </div>
        <div style="font-family:'Space Grotesk';font-size:clamp(38px,5vw,66px);
                    line-height:1.02;font-weight:700;color:#F5F6F2;
                    letter-spacing:-3px;">
            Your experience.<br>
            <span style="color:#E5FF00;">Reimagined.</span>
        </div>
        <div style="font-size:15px;color:#9CA5A4;line-height:1.8;
                    max-width:570px;margin-top:20px;">
            Transform your master resume into a targeted,
            evidence-backed professional profile.
            Built for accuracy. Designed for opportunity.
        </div>
    </div>
    """, unsafe_allow_html=True)

with hero_right:
    st.markdown("""
    <div style="height:255px;display:flex;align-items:center;
                justify-content:center;position:relative;
                overflow:hidden;border-radius:25px;
                background:radial-gradient(circle,
                rgba(229,255,0,.13),rgba(21,25,27,.3) 65%);
                border:1px solid rgba(229,255,0,.15);">
        <div style="position:absolute;width:205px;height:205px;
                    border:1px solid rgba(229,255,0,.24);
                    border-radius:50%;"></div>
        <div style="position:absolute;width:155px;height:155px;
                    border:1px dashed rgba(229,255,0,.35);
                    border-radius:50%;"></div>
        <div style="width:105px;height:105px;border-radius:28px;
                    background:linear-gradient(145deg,#E5FF00,#A8BB00);
                    display:flex;align-items:center;justify-content:center;
                    color:#111;font-size:42px;font-weight:900;
                    box-shadow:0 0 55px rgba(229,255,0,.3);
                    transform:rotate(-8deg);">
            AI
        </div>
        <div style="position:absolute;top:32px;right:40px;
                    color:#E5FF00;font-size:11px;">✦ INTELLIGENCE</div>
        <div style="position:absolute;bottom:28px;left:35px;
                    color:#9DA6A3;font-size:10px;letter-spacing:2px;">
            ANALYZE • OPTIMIZE • VALIDATE
        </div>
    </div>
    """, unsafe_allow_html=True)


# ---------- FEATURE STRIP ----------

st.markdown("""
<div style="display:grid;grid-template-columns:repeat(3,1fr);
            gap:12px;margin:18px 0 35px;">
    <div style="background:#151A1B;border:1px solid #292F30;
                border-radius:13px;padding:15px;">
        <div style="color:#E5FF00;font-size:19px;">◈</div>
        <div style="font-size:13px;font-weight:700;margin-top:7px;">
            Evidence-based
        </div>
        <div style="font-size:11px;color:#899293;margin-top:4px;">
            No fabricated achievements
        </div>
    </div>
    <div style="background:#151A1B;border:1px solid #292F30;
                border-radius:13px;padding:15px;">
        <div style="color:#E5FF00;font-size:19px;">⌘</div>
        <div style="font-size:13px;font-weight:700;margin-top:7px;">
            JD Intelligence
        </div>
        <div style="font-size:11px;color:#899293;margin-top:4px;">
            Targeted role alignment
        </div>
    </div>
    <div style="background:#151A1B;border:1px solid #292F30;
                border-radius:13px;padding:15px;">
        <div style="color:#E5FF00;font-size:19px;">✓</div>
        <div style="font-size:13px;font-weight:700;margin-top:7px;">
            Quality Validation
        </div>
        <div style="font-size:11px;color:#899293;margin-top:4px;">
            Multi-layer resume audit
        </div>
    </div>
</div>
""", unsafe_allow_html=True)


# ---------- INPUT WORKSPACE ----------

st.markdown("""
<div style="margin-bottom:20px;">
    <div style="font-size:11px;letter-spacing:2px;color:#E5FF00;
                font-weight:700;">01 / INPUT WORKSPACE</div>
    <div style="font-family:'Space Grotesk';font-size:29px;
                font-weight:700;margin-top:7px;">
        Let's build your next resume.
    </div>
    <div style="font-size:13px;color:#929B9D;margin-top:5px;">
        Add your master resume and the job description you want to target.
    </div>
</div>
""", unsafe_allow_html=True)

input_col1, input_col2 = st.columns([0.9, 1.35], gap="large")

with input_col1:
    st.markdown("""
    <div style="background:#151A1B;border:1px solid #303738;
                border-radius:17px;padding:20px 20px 8px;
                margin-bottom:12px;">
        <div style="font-size:11px;color:#E5FF00;
                    letter-spacing:1.5px;font-weight:700;">
            STEP 01
        </div>
        <div style="font-size:19px;font-weight:700;margin-top:7px;">
            Master Resume
        </div>
        <div style="font-size:12px;color:#929B9D;margin-top:5px;">
            Upload your original DOCX document.
        </div>
    </div>
    """, unsafe_allow_html=True)

    uploaded_file = st.file_uploader(
        "Upload Master Resume",
        type=["docx"],
        help="Upload your master resume in DOCX format."
    )

    if uploaded_file:
        st.success("Resume uploaded successfully")

with input_col2:
    st.markdown("""
    <div style="background:#151A1B;border:1px solid #303738;
                border-radius:17px;padding:20px 20px 8px;
                margin-bottom:12px;">
        <div style="font-size:11px;color:#E5FF00;
                    letter-spacing:1.5px;font-weight:700;">
            STEP 02
        </div>
        <div style="font-size:19px;font-weight:700;margin-top:7px;">
            Target Job Description
        </div>
        <div style="font-size:12px;color:#929B9D;margin-top:5px;">
            Paste the complete job description below.
        </div>
    </div>
    """, unsafe_allow_html=True)

    job_description = st.text_area(
        "Job Description",
        height=245,
        placeholder="Paste the complete job description here...\n\nInclude responsibilities, qualifications, required skills and experience.",
        label_visibility="collapsed"
    )


# ---------- ANALYSIS CTA ----------

st.markdown("""
<div style="margin-top:22px;margin-bottom:12px;
            padding:19px 22px;border:1px solid rgba(229,255,0,.2);
            border-radius:16px;background:linear-gradient(100deg,
            rgba(229,255,0,.08),rgba(21,25,27,.4));">
    <div style="font-size:14px;font-weight:700;">
        Ready to discover your resume potential?
    </div>
    <div style="font-size:12px;color:#A1AAA8;margin-top:5px;">
        Your resume will be evaluated against the target role.
    </div>
</div>
""", unsafe_allow_html=True)

analyze_clicked = st.button(
    "✦  ANALYZE MY RESUME",
    type="primary",
    width="stretch"
)


# ---------- EXISTING ANALYSIS LOGIC ----------

if analyze_clicked:
    if uploaded_file is None:
        st.warning("Please upload your master resume first.")

    elif not job_description.strip():
        st.warning("Please paste the target job description.")

    else:
        try:
            with st.spinner("Analyzing your resume with AI intelligence..."):
                original_bytes = uploaded_file.getvalue()
                document = Document(BytesIO(original_bytes))
                resume_blocks = extract_resume_blocks(document)

                analysis = analyze_resume(
                    resume_blocks,
                    job_description
                )

                st.session_state["resume_blocks"] = resume_blocks
                st.session_state["analysis"] = analysis
                st.session_state["original_file"] = original_bytes
                st.session_state["job_description"] = job_description
                st.session_state["analysis_complete"] = True

                st.session_state.pop("generated_file", None)
                st.session_state.pop("rule_audit", None)
                st.session_state.pop("ai_audit", None)
                st.session_state.pop("quality_score", None)

            st.success("Resume analysis completed successfully!")
            st.rerun()

        except Exception as error:
            st.error(f"Resume analysis failed: {error}")






# ==========================================================
# DISPLAY ANALYSIS — PREMIUM VISUAL DASHBOARD
# ==========================================================

if st.session_state.get("analysis_complete"):

    analysis = st.session_state["analysis"]
    jd_analysis = analysis.get("jd_analysis", {})

    requirements = analysis.get("requirements", [])
    strengths = analysis.get("strengths", [])
    gaps = analysis.get("gaps", [])
    edits = analysis.get("edits", [])
    headline_blocks = [b for b in st.session_state.get("resume_blocks", [])
                       if b.get("section") == "headline"]
    headline_update_pending = bool(
        headline_blocks
        and analysis.get("resume_headline")
        and normalize_for_comparison(analysis.get("resume_headline", ""))
            != normalize_for_comparison(headline_blocks[0].get("text", ""))
    )
    proposed_update_count = len(edits) + (1 if headline_update_pending else 0)
    validation = analysis.get("validation", {})
    unsupported = validation.get("unsupported_claims_found", [])

    # ---------- DASHBOARD DESIGN ----------

    st.markdown("""
    <style>
    .dashboard-hero {
        background:
            radial-gradient(circle at 90% 10%,
            rgba(229,255,0,.14), transparent 35%),
            linear-gradient(120deg,#1B2222,#111515);
        border:1px solid rgba(229,255,0,.20);
        border-radius:22px;
        padding:28px;
        margin:20px 0 22px 0;
        position:relative;
        overflow:hidden;
    }

    .dashboard-eyebrow {
        color:#E5FF00;
        font-size:11px;
        letter-spacing:2.5px;
        font-weight:800;
    }

    .dashboard-title {
        color:#F5F6F2;
        font-family:'Space Grotesk',sans-serif;
        font-size:32px;
        font-weight:700;
        margin-top:10px;
        line-height:1.2;
    }

    .dashboard-subtitle {
        color:#A0AAA7;
        font-size:13px;
        margin-top:9px;
        line-height:1.7;
    }

    .metric-card {
        background:linear-gradient(145deg,#1C2323,#141919);
        border:1px solid rgba(255,255,255,.09);
        border-radius:17px;
        padding:20px;
        min-height:120px;
        transition:all .2s ease;
    }

    .metric-label {
        color:#9AA4A1;
        font-size:10px;
        letter-spacing:1.5px;
        font-weight:700;
    }

    .metric-number {
        color:#E5FF00;
        font-family:'Space Grotesk',sans-serif;
        font-size:34px;
        font-weight:700;
        margin-top:12px;
        line-height:1;
    }

    .metric-description {
        color:#899391;
        font-size:11px;
        margin-top:9px;
    }

    .section-heading {
        color:#F3F5F0;
        font-family:'Space Grotesk',sans-serif;
        font-size:21px;
        font-weight:700;
        margin:30px 0 13px 0;
    }

    .insight-card {
        background:#171D1D;
        border:1px solid rgba(255,255,255,.08);
        border-radius:16px;
        padding:20px;
        min-height:130px;
    }

    .insight-label {
        color:#929D99;
        font-size:10px;
        letter-spacing:1.4px;
        font-weight:700;
    }

    .insight-value {
        color:#E5FF00;
        font-size:20px;
        font-weight:700;
        margin-top:12px;
    }

    .dashboard-divider {
        height:1px;
        background:linear-gradient(90deg,
        rgba(229,255,0,.35),rgba(255,255,255,.04));
        margin:28px 0;
    }
    </style>
    """, unsafe_allow_html=True)


    # ---------- DASHBOARD HEADER ----------

    st.markdown(f"""
    <div class="dashboard-hero">
        <div class="dashboard-eyebrow">
            02 / AI INTELLIGENCE CENTER
        </div>
        <div class="dashboard-title">
            Your Resume Intelligence<br>
            <span style="color:#E5FF00;">Dashboard.</span>
        </div>
        <div class="dashboard-subtitle">
            Your resume has been analyzed against the target job description.
            Explore the insights, evidence alignment and recommended improvements.
        </div>
        <div style="margin-top:20px;">
            <span style="background:rgba(229,255,0,.12);
                         border:1px solid rgba(229,255,0,.25);
                         color:#E5FF00;padding:7px 12px;
                         border-radius:20px;font-size:11px;">
                ● ANALYSIS COMPLETED
            </span>
        </div>
    </div>
    """, unsafe_allow_html=True)


    # ---------- KPI CARDS ----------

    st.markdown("### Intelligence Overview")

    kpi1, kpi2, kpi3, kpi4 = st.columns(4, gap="medium")

    metrics = [
        (kpi1, "JD REQUIREMENTS", len(requirements),
         "Requirements evaluated"),
        (kpi2, "RESUME STRENGTHS", len(strengths),
         "Evidence-backed strengths"),
        (kpi3, "EVIDENCE GAPS", len(gaps),
         "Areas requiring attention"),
        (kpi4, "PROPOSED UPDATES", proposed_update_count,
         "Paragraph edits + headline, if changed")
    ]

    for col, label, value, description in metrics:
        with col:
            st.markdown(f"""
            <div class="metric-card">
                <div class="metric-label">{label}</div>
                <div class="metric-number">{value}</div>
                <div class="metric-description">{description}</div>
            </div>
            """, unsafe_allow_html=True)


    # ---------- TARGET ROLE OVERVIEW ----------

    st.markdown('<div class="section-heading">Target Role Overview</div>',
                unsafe_allow_html=True)

    role_col1, role_col2 = st.columns([1.2, 1], gap="medium")

    with role_col1:
        with st.container(border=True):
            st.caption("IDENTIFIED JOB TITLE")
            st.markdown(
                f"<h3 style='color:#E5FF00;margin:4px 0;'>"
                f"{analysis.get('job_title', 'Not identified')}</h3>",
                unsafe_allow_html=True
            )

    with role_col2:
        with st.container(border=True):
            st.caption("TARGET ROLE SENIORITY (FROM JD)")
            st.markdown(
            f"<h3 style='color:#FFFFFF;margin:4px 0;'>"
            f"{analysis.get('seniority_level', 'Not identified')}</h3>",
            unsafe_allow_html=True
        )

    with st.container(border=True):
        st.caption("RECOMMENDED RESUME HEADLINE")
        st.markdown(
            f"<h4 style='color:#E5FF00;margin:5px 0;'>"
            f"{analysis.get('resume_headline', 'Not generated')}</h4>",
            unsafe_allow_html=True
        )


    # ---------- VISUAL STRENGTHS & GAPS ----------

    st.markdown(
        '<div class="section-heading">Strengths & Evidence Overview</div>',
        unsafe_allow_html=True
    )

    strength_col, gap_col = st.columns(2, gap="large")

    with strength_col:
        with st.container(border=True):
            st.markdown(
                "<h4 style='color:#E5FF00;margin-top:0;'>"
                "✓ Resume Strengths</h4>",
                unsafe_allow_html=True
            )
            st.markdown(
                f"<div style='font-size:32px;font-weight:800;"
                f"color:#E5FF00;'>{len(strengths)}</div>"
                f"<div style='color:#929B9D;font-size:12px;'>"
                f"Strengths identified by the analysis</div>",
                unsafe_allow_html=True
            )
            if strengths:
                for item in strengths:
                    st.markdown(f"- {item}")
            else:
                st.caption("No strengths returned.")

    with gap_col:
        with st.container(border=True):
            st.markdown(
                "<h4 style='color:#FFB84D;margin-top:0;'>"
                "⚠ Evidence Gaps</h4>",
                unsafe_allow_html=True
            )
            st.markdown(
                f"<div style='font-size:32px;font-weight:800;"
                f"color:#FFB84D;'>{len(gaps)}</div>"
                f"<div style='color:#929B9D;font-size:12px;'>"
                f"Evidence gaps identified by the analysis</div>",
                unsafe_allow_html=True
            )
            if gaps:
                for item in gaps:
                    st.markdown(f"- {item}")
            else:
                st.caption("No evidence gaps returned.")


    # ---------- JD KEYWORD INTELLIGENCE ----------

    st.markdown(
        '<div class="section-heading">JD Keyword Intelligence</div>',
        unsafe_allow_html=True
    )

    keywords = jd_analysis.get("important_keywords", [])

    with st.container(border=True):
        st.markdown("**Important ATS Keywords**")

        if keywords:
            st.markdown(
                "  ·  ".join([f"`{keyword}`" for keyword in keywords])
            )
        else:
            st.caption("No important keywords returned.")


    # ---------- DEEP ANALYSIS ----------

    st.markdown('<div class="dashboard-divider"></div>',
                unsafe_allow_html=True)

    st.markdown("""
    <div class="dashboard-eyebrow">03 / DEEP ANALYSIS</div>
    <div style="font-family:'Space Grotesk';font-size:28px;
                font-weight:700;color:#F5F6F2;margin-top:7px;">
        Detailed Resume Intelligence
    </div>
    <div style="color:#929B9D;font-size:13px;margin-top:6px;">
        Explore the complete analysis, requirement mapping and AI review.
    </div>
    """, unsafe_allow_html=True)


    # ---------- JOB DESCRIPTION INSIGHTS ----------

    st.markdown("### 📌 Job Description Insights")

    insight_tabs = st.tabs([
        "Mandatory Requirements",
        "Preferred Requirements",
        "Key Responsibilities"
    ])

    insight_keys = [
        "mandatory_requirements",
        "preferred_requirements",
        "key_responsibilities"
    ]

    for tab, key in zip(insight_tabs, insight_keys):
        with tab:
            items = jd_analysis.get(key, [])
            if items:
                for item in items:
                    st.markdown(f"- {item}")
            else:
                st.caption("No information available.")


    # ---------- REQUIREMENT MATCHING ----------

    st.markdown("### 🔍 Requirement & Evidence Matching")

    with st.container(border=True):
        if requirements:
            match_counts = {
                label: sum(1 for item in requirements
                           if str(item.get("match", "Missing")).title() == label)
                for label in ("Strong", "Partial", "Missing")
            }
            mc1, mc2, mc3 = st.columns(3)
            mc1.metric("Strong Matches", match_counts["Strong"])
            mc2.metric("Partial Matches", match_counts["Partial"])
            mc3.metric("Missing Requirements", match_counts["Missing"])

            st.dataframe(
                [{
                    "Requirement": item.get("requirement", ""),
                    "Priority": item.get("priority", "Not specified"),
                    "Match": item.get("match", "Missing"),
                    "Evidence Type": item.get("evidence_type", "None"),
                    "Source Paragraphs": ", ".join(item.get("paragraph_ids", [])),
                    "Reason": item.get("match_reason", ""),
                    "Evidence Gap": item.get("gap", "")
                } for item in requirements],
                width="stretch",
                hide_index=True
            )

            st.markdown("**Requirement-by-requirement evidence review**")
            for index, item in enumerate(requirements, start=1):
                match_label = item.get("match", "Missing")
                with st.expander(
                    f"{index}. [{match_label}] {item.get('requirement', 'Requirement')}",
                    expanded=False
                ):
                    st.write("**Priority:**", item.get("priority", "Not specified"))
                    st.write("**Evidence type:**", item.get("evidence_type", "None"))
                    st.write("**Match reasoning:**", item.get("match_reason", "Not provided"))
                    if item.get("paragraph_ids"):
                        st.write("**Master Resume paragraph IDs:**", ", ".join(item["paragraph_ids"]))
                    if item.get("evidence"):
                        st.write("**Source evidence:**", item["evidence"])
                    if item.get("gap"):
                        st.write("**Remaining gap:**", item["gap"])
        else:
            st.info("No requirement analysis available. Re-run analysis or check the AI response.")


    # ---------- PROPOSED CHANGES ----------

    st.markdown("### ✍️ Proposed Resume Changes")

    if edits:
        for index, edit in enumerate(edits, start=1):
            with st.expander(
                f"{index}. {edit.get('paragraph_id', 'Paragraph')} — Proposed Change"
            ):
                st.caption(
                    f"SECTION: {edit.get('section', 'Not specified')}"
                )

                st.markdown("**Original Content**")
                st.write(edit.get("original_text", ""))

                st.markdown("**Revised Content**")
                st.markdown(
                    f"<div style='background:#1C2423;padding:14px;"
                    f"border-left:3px solid #E5FF00;border-radius:8px;'>"
                    f"{edit.get('replacement_text', '')}</div>",
                    unsafe_allow_html=True
                )

                st.markdown("**Reason**")
                st.write(edit.get("reason", ""))

                st.markdown("**Supporting JD Requirement**")
                st.write(edit.get("supporting_requirement", ""))

                st.markdown("**Resume Evidence**")
                st.write(edit.get("evidence", ""))
    else:
        st.info("No paragraph changes were recommended.")


    # ---------- AI REVIEW NOTES ----------

    st.markdown("### 🧠 AI Analysis Review")

    with st.container(border=True):
        st.markdown("**AI Self-Assessment**")
        st.write(
            validation.get("factual_accuracy", "Not provided")
        )

        st.caption(
            "This is an AI self-assessment, not independent verification. "
            "Education and certification preservation are confirmed later "
            "by the separate DOCX rule-based audit."
        )

        if unsupported:
            st.warning("AI flagged potential unsupported claims:")
            for claim in unsupported:
                st.write(f"- {claim}")
        else:
            st.info(
                "The analysis model reported no unsupported claims. "
                "The separate deep audit is still required."
            )

        review_notes = analysis.get("review_notes", [])
        if review_notes:
            st.markdown("**Review Notes**")
            for note in review_notes:
                st.write(f"- {note}")


    # ---------- DOCUMENT GENERATION ----------

    st.markdown('<div class="dashboard-divider"></div>',
                unsafe_allow_html=True)

    st.markdown("""
    <div class="dashboard-eyebrow">04 / DOCUMENT GENERATION</div>
    <div style="font-family:'Space Grotesk';font-size:28px;
                font-weight:700;color:#F5F6F2;margin-top:7px;">
        Generate Your Tailored Resume
    </div>
    <div style="color:#929B9D;font-size:13px;margin-top:6px;">
        Generate the DOCX and run the multi-layer quality audit.
    </div>
    """, unsafe_allow_html=True)

    with st.container(border=True):
        st.markdown("**Ready for document generation?**")
        st.write(
            "The generated document will be audited against the Master Resume. "
            "Review the quality checks before using the file."
        )

        if st.button(
            "⚡ GENERATE & DEEP-AUDIT RESUME",
            type="primary",
            width="stretch"
        ):
            try:
                with st.spinner("Generating tailored DOCX..."):
                    generated_bytes, edit_count, diagnostics = generate_tailored_docx(
                        st.session_state["original_file"],
                        st.session_state["resume_blocks"],
                        analysis
                    )

                st.session_state["generated_file"] = generated_bytes
                st.session_state["generation_diagnostics"] = diagnostics
                st.session_state["edit_count"] = edit_count

                with st.spinner("Running rule-based deep audit..."):
                    rule_report = run_rule_based_resume_audit(
                        st.session_state["original_file"],
                        generated_bytes
                    )

                with st.spinner(
                    "Running independent Gemini semantic audit. "
                    "This may take a little longer..."
                ):
                    ai_report = run_ai_semantic_audit(
                        st.session_state["original_file"],
                        generated_bytes,
                        st.session_state["job_description"],
                        rule_report
                    )

                st.session_state["rule_audit"] = rule_report
                st.session_state["ai_audit"] = ai_report

                generated_blocks_for_score = extract_resume_blocks(
                    Document(BytesIO(generated_bytes))
                )
                generated_text_for_score = "\n".join(
                    block.get("text", "") for block in generated_blocks_for_score
                )
                st.session_state["quality_score"] = calculate_quality_score(
                    rule_report, ai_report, generated_text_for_score
                )

                st.success(
                    f"Tailored resume generated. {edit_count} "
                    "paragraph/headline update(s) applied."
                )

            except Exception as error:
                st.error(f"Generation or audit failed: {error}")



# ==================================================
# DISPLAY GENERATED DOCUMENT AND DEEP AUDIT
# ==================================================

if st.session_state.get("generated_file"):

    st.divider()

    st.markdown("""
    <div style="margin:12px 0 18px 0;">
        <span style="color:#E5FF00; font-size:12px; font-weight:700;
                     letter-spacing:2px;">04 / QUALITY CONTROL</span>
        <h2 style="color:#FFFFFF; margin:5px 0;">
            Resume Quality Center
        </h2>
        <p style="color:#A3A3A3; margin:0;">
            Review the audit results and download eligibility.
        </p>
    </div>
    """, unsafe_allow_html=True)

    score_report = st.session_state.get("quality_score", {})

    quality_score = score_report.get("score", 0)
    critical_failure = score_report.get("critical_failure", True)

    # ---------- QUALITY SCORE ----------
    if score_report:
        score_col1, score_col2 = st.columns([1, 1])

        with score_col1:
            with st.container(border=True):
                st.caption("RESUME QUALITY INDICATOR")
                st.markdown(
                    f"<h1 style='color:#E5FF00; font-size:48px; "
                    f"margin:0;'>{quality_score}<span "
                    f"style='font-size:20px; color:#A3A3A3;'>/100</span></h1>",
                    unsafe_allow_html=True
                )
                st.progress(max(0, min(100, quality_score)) / 100)

        with score_col2:
            with st.container(border=True):
                st.caption("AUDIT STATUS")
                st.markdown(
                    f"<h2 style='color:#FFFFFF; margin:8px 0;'>"
                    f"{score_report.get('status', 'Not available')}</h2>",
                    unsafe_allow_html=True
                )
                st.caption(score_report.get("note", ""))

    # ---------- DOWNLOAD GATE ----------
    st.markdown("### 📥 Tailored Resume Export")

    with st.container(border=True):

        if score_report and not critical_failure and quality_score >= 75:
            st.success("Quality Gate Passed — Resume is eligible for download.")

            st.download_button(
                label="⬇ DOWNLOAD TAILORED RESUME",
                data=st.session_state["generated_file"],
                file_name="AI_Tailored_Resume.docx",
                mime=(
                    "application/vnd.openxmlformats-officedocument."
                    "wordprocessingml.document"
                ),
                type="primary",
                width="stretch"
            )

        else:
            st.error(
                "Download blocked: Resume has not passed the required "
                "quality checks."
            )

            if not score_report:
                st.warning("Quality audit report is missing.")
            elif critical_failure:
                st.warning("Critical quality issues require correction.")
            else:
                st.warning(
                    f"Quality score is {quality_score}/100. "
                    "Minimum required score is 75."
                )

    diagnostics = st.session_state.get("generation_diagnostics", [])
    if diagnostics:
        with st.expander("DOCX Generation Diagnostics"):
            for item in diagnostics:
                st.write(f"- {item}")

    # ---------- RULE-BASED AUDIT ----------
    st.markdown("### 🛡️ Deep Resume Quality Audit")

    rule_report = st.session_state.get("rule_audit", {})
    ai_report = st.session_state.get("ai_audit", {})
    score_report = st.session_state.get("quality_score", {})

    st.markdown("#### A. Rule-Based Audit")

    metrics = rule_report.get("metrics", {})

    if metrics:
        m1, m2, m3, m4 = st.columns(4)

        m1.metric("Passed", metrics.get("passed_checks", 0))
        m2.metric("Warnings", metrics.get("warnings", 0))
        m3.metric("Failed", metrics.get("failed_checks", 0))
        m4.metric(
            "Paragraphs",
            f"{metrics.get('generated_paragraphs', 0)}/"
            f"{metrics.get('original_paragraphs', 0)}"
        )

    audit_passed = rule_report.get("passed", [])
    audit_warnings = rule_report.get("warnings", [])
    audit_failed = rule_report.get("failed", [])

    if audit_passed:
        with st.expander(
            f"✓ Passed Checks ({len(audit_passed)})",
            expanded=True
        ):
            for item in audit_passed:
                st.success(item)

    if audit_warnings:
        with st.expander(
            f"⚠ Warnings ({len(audit_warnings)})",
            expanded=True
        ):
            for item in audit_warnings:
                st.warning(item)

    if audit_failed:
        with st.expander(
            f"✕ Failed Checks ({len(audit_failed)})",
            expanded=True
        ):
            for item in audit_failed:
                st.error(item)

    details = rule_report.get("details", [])
    if details:
        with st.expander("Paragraph-Level Difference Details"):
            for item in details:
                st.write(f"- {item}")

    # ---------- AI SEMANTIC AUDIT ----------
    st.markdown("#### B. AI Semantic Audit")

    st.write(
        ai_report.get(
            "overall_assessment",
            "No overall assessment returned."
        )
    )

    factual_issues = ai_report.get("factual_issues", [])

    with st.expander(
        f"Potential Factual Issues ({len(factual_issues)})"
    ):
        if factual_issues:
            for issue in factual_issues:
                severity = issue.get("severity", "Low")

                message = (
                    f"**{severity}:** {issue.get('generated_claim', '')}\n\n"
                    f"Source evidence: {issue.get('source_evidence', '')}\n\n"
                    f"Explanation: {issue.get('explanation', '')}\n\n"
                    f"Recommendation: {issue.get('recommendation', '')}"
                )

                if safe_string(severity).strip().casefold() == "high":
                    st.error(message)
                elif safe_string(severity).strip().casefold() == "medium":
                    st.warning(message)
                else:
                    st.info(message)
        else:
            st.success(
                "The semantic audit did not identify a factual issue."
            )

    missing_content = ai_report.get("missing_important_content", [])

    with st.expander(
        f"Potentially Missing Original Content ({len(missing_content)})"
    ):
        if missing_content:
            for item in missing_content:
                st.warning(
                    f"{item.get('importance', 'Review')}: "
                    f"{item.get('missing_content', '')}\n\n"
                    f"Source: {item.get('source_evidence', '')}\n\n"
                    f"{item.get('explanation', '')}"
                )
        else:
            st.success("No missing important content was reported.")

    with st.expander("Employment and Timeline Checks"):
        for item in ai_report.get("employment_and_timeline_checks", []):
            st.write(
                f"**{item.get('status', 'Not verifiable')} — "
                f"{item.get('item', '')}**"
            )
            st.write("Source:", item.get("source_value", ""))
            st.write("Generated:", item.get("generated_value", ""))
            st.write(item.get("explanation", ""))

    with st.expander("Skills and ATS Keyword Audit"):
        skills_audit = ai_report.get("skills_and_keyword_audit", {})

        st.write(
            "**Supported keywords:**",
            ", ".join(skills_audit.get("supported_keywords", []))
        )
        st.write(
            "**Potentially unsupported keywords:**",
            ", ".join(
                skills_audit.get("potentially_unsupported_keywords", [])
            )
        )
        st.write(
            "**Missing relevant keywords:**",
            ", ".join(skills_audit.get("missing_relevant_keywords", []))
        )
        st.write(
            "**Keyword stuffing risk:**",
            skills_audit.get("keyword_stuffing_risk", "Not assessed")
        )

    with st.expander("Writing Quality Review"):
        writing = ai_report.get("writing_quality", {})

        for label, key in [
            ("Grammar Issues", "grammar_issues"),
            ("Clarity Issues", "clarity_issues"),
            ("Repetition Issues", "repetition_issues")
        ]:
            st.markdown(f"**{label}**")
            items = writing.get(key, [])

            if items:
                for issue in items:
                    st.write(f"- {issue}")
            else:
                st.caption("No issues reported.")

        st.write(
            "**Professional tone:**",
            writing.get("professional_tone", "Not assessed")
        )

    with st.expander("Job Description Alignment"):
        alignment = ai_report.get("jd_alignment", {})

        st.markdown("**Strengths**")
        for item in alignment.get("strengths", []):
            st.write(f"- {item}")

        st.markdown("**Gaps**")
        for item in alignment.get("gaps", []):
            st.write(f"- {item}")

        st.write(
            "**Honest fit assessment:**",
            alignment.get("honest_fit_assessment", "Not assessed")
        )

    with st.expander("Formatting and Layout Review"):
        formatting = ai_report.get("formatting_text_review", {})

        for item in formatting.get("readability_observations", []):
            st.write(f"- {item}")

        for item in formatting.get("possible_layout_issues", []):
            st.warning(item)

        st.info(
            "Visual rendering cannot be fully verified from DOCX text "
            "extraction. Open the downloaded file in Word or LibreOffice "
            "for a final visual check."
        )

    with st.expander("Audit Limitations and Recommended Actions"):
        for item in ai_report.get("limitations", []):
            st.write(f"- {item}")

        st.markdown("**Recommended Actions**")
        for item in ai_report.get("recommended_actions", []):
            st.write(f"- {item}")

    if score_report.get("deductions"):
        with st.expander("Quality Indicator Calculation"):
            for item in score_report["deductions"]:
                st.write(f"- {item}")

            st.caption(score_report["note"])


# ==================================================
# APPLICATION FOOTER
# ==================================================

st.markdown("""
<div style="
    margin-top:40px;
    padding:20px 10px;
    border-top:1px solid #383838;
    text-align:center;
">
    <div style="color:#E5FF00; font-weight:700; letter-spacing:2px;">
        UNIVERSAL AI RESUME AGENT
    </div>
    <div style="color:#888888; font-size:12px; margin-top:7px;">
        Evidence-Based Resume Tailoring · Multi-Layer Quality Audit
    </div>
</div>
""", unsafe_allow_html=True)


