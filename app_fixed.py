import re
from io import BytesIO

import streamlit as st
from docx import Document

# =========================================================
# UNIVERSAL AI RESUME AGENT - DOCX ONLY
# =========================================================

st.set_page_config(
    page_title="Universal AI Resume Agent",
    page_icon="📄",
    layout="wide"
)

st.title("Universal AI Resume Agent")
st.caption("Resume Analysis | JD Matching | Evidence-Based Resume Tailoring")
st.divider()


# =========================================================
# 1. RESUME SECTION HEADINGS
# =========================================================

SECTION_HEADINGS = {
    "summary": ["PROFESSIONAL SUMMARY", "SUMMARY"],
    "achievements": ["ACHIEVEMENTS"],
    "skills": ["SKILLS", "TECHNICAL SKILLS"],
    "experience": [
        "PROFESSIONAL EXPERIENCE",
        "WORK EXPERIENCE",
        "EXPERIENCE"
    ],
    "projects": ["KEY PROJECTS", "PROJECTS"],
    "education": ["EDUCATION"],
    "certifications": ["CERTIFICATIONS"]
}

ALL_HEADINGS = {
    heading
    for headings in SECTION_HEADINGS.values()
    for heading in headings
}


# =========================================================
# 2. SKILL DICTIONARY
# =========================================================

SKILL_PATTERNS = {
    "Content Writing": [r"\bcontent writing\b", r"\bcontent writer\b"],
    "Content Development": [r"\bcontent development\b"],
    "Content Editing": [r"\bcontent editing\b", r"\bediting\b"],
    "Proofreading": [r"\bproofreading\b", r"\bproofread\b"],
    "Technical Writing": [r"\btechnical writing\b"],
    "SEO": [r"\bseo\b", r"\bsearch engine optimization\b"],
    "Keyword Research": [r"\bkeyword research\b"],
    "On-Page SEO": [r"\bon.page seo\b", r"\bon-page seo\b"],
    "Technical SEO": [r"\btechnical seo\b"],
    "Content Optimization": [r"\bcontent optimization\b"],
    "Competitor Analysis": [r"\bcompetitor analysis\b"],
    "Google Search Console": [r"\bgoogle search console\b"],
    "Google Analytics 4": [r"\bgoogle analytics 4\b", r"\bga4\b"],
    "WordPress": [r"\bwordpress\b"],
    "Metadata Optimization": [r"\bmetadata optimization\b", r"\bmeta tags?\b"],
    "SEO Reporting": [r"\bseo reporting\b"],
    "SQL": [r"\bsql\b"],
    "Python": [r"\bpython\b"],
    "Microsoft Excel": [r"\bexcel\b"],
    "Power BI": [r"\bpower\s*bi\b"],
    "Data Cleaning": [r"\bdata cleaning\b", r"\bdata cleansing\b"],
    "Data Analysis": [r"\bdata analysis\b", r"\bdata analytics\b"],
    "Data Visualization": [r"\bdata visualization\b", r"\bdata visualisation\b"],
    "Dashboard Development": [r"\bdashboard development\b", r"\bdashboarding\b"],
    "Data Reporting": [r"\bdata reporting\b"],
    "Data Validation": [r"\bdata validation\b"],
    "Statistical Analysis": [r"\bstatistical analysis\b"],
    "Business Intelligence": [r"\bbusiness intelligence\b"],
    "Problem Solving": [r"\bproblem solving\b"],
    "Communication Skills": [r"\bcommunication skills\b", r"\bcommunication\b"],
    "Advanced Excel": [r"\badvanced excel\b"],
    "DAX": [r"\bdax\b"],
    "Power Query": [r"\bpower query\b"],
    "ETL": [r"\betl\b", r"\bextract transform load\b"],
    "Data Modeling": [r"\bdata modeling\b", r"\bdata modelling\b"],
    "Ahrefs": [r"\bahrefs\b"],
    "SEMrush": [r"\bsemrush\b"],
    "AI Search Optimization": [r"\bai search optimization\b", r"\bgeo\b", r"\baeo\b"],
    "Creative Writing": [r"\bcreative writing\b", r"\bcreative writer\b"],
    "Blog Writing": [r"\bblog writing\b", r"\blogs?\b"],
    "Article Writing": [r"\barticle writing\b", r"\barticles?\b"],
    "Content Creation": [r"\bcontent creation\b", r"\bcontent creator\b"],
    "Copywriting": [r"\bcopywriting\b", r"\bcompelling copy\b"],
    "Marketing Content": [r"\bmarketing content\b", r"\bmarketing collaterals?\b"],
    "Email Marketing Content": [r"\bemail marketing\b", r"\bemail campaigns?\b", r"\bemailers?\b"],
    "Social Media Content": [r"\bsocial media\b"],
    "Website Content": [r"\bwebsite content\b", r"\bwebsite pages?\b"],
    "Video Script Writing": [r"\bvideo scripts?\b", r"\bscript writing\b"],
    "Promotional Videos": [r"\bpromotional videos?\b", r"\bbrand films?\b"],
    "Digital Advertising": [r"\bdigital advertising\b", r"\bdigital ads?\b", r"\bmeta ads?\b"],
    "Campaign Content": [r"\bcampaign content\b", r"\bbrand campaigns?\b", r"\bcampaign planning\b"],
    "Brand Voice": [r"\bbrand voice\b", r"\bbrand-aligned\b"],
    "Content Research": [r"\bcontent research\b", r"\bresearch\b"],
    "Content Strategy": [r"\bcontent strategy\b"],
    "Audience Research": [r"\btarget audience\b", r"\baudience research\b"],
    "Collaboration": [r"\bcollaborate\b", r"\bcollaboration\b"],
    "Education Industry": [r"\beducation industry\b", r"\bschools?\b", r"\bacademic programmes?\b"]
}


# =========================================================
# 3. CORPORATE CONTENT KEYWORDS
# =========================================================

CORPORATE_CONTENT_KEYWORDS = {
    "Corporate Communications": ["corporate communications", "corporate communication"],
    "Brand Communication": ["brand communication", "brand messaging", "branding"],
    "Storytelling": ["storytelling", "business storytelling"],
    "Leadership Communication": ["leadership communication", "leadership messages"],
    "Employee Communication": ["employee communication", "internal communication"],
    "Newsletter Writing": ["newsletters", "newsletter writing"],
    "Thought Leadership": ["thought leadership", "thought-leadership articles"],
    "Case Studies": ["case studies", "case study"],
    "Stakeholder Communication": ["stakeholder communication", "stakeholder communications"],
    "Social Media Campaigns": ["social media campaigns", "campaign copy", "campaign narratives"],
    "Content Calendar": ["content calendar", "editorial calendar"],
    "Industry Research": ["industry research", "market trends", "competitor research"],
    "Editorial Standards": ["editorial standards", "brand compliance"],
    "Sustainability": ["sustainability", "sustainability storytelling"],
    "ESG": ["esg"],
    "Renewable Energy": ["renewable energy"],
    "Green Hydrogen": ["green hydrogen"],
    "Green Ammonia": ["green ammonia"],
    "Regulatory Advocacy": ["regulatory advocacy", "advocacy content"],
    "Microsoft Word": ["microsoft word", "ms word"],
    "Microsoft PowerPoint": ["microsoft powerpoint", "powerpoint", "ppt"],
    "AI-assisted Writing": ["ai-assisted writing", "ai writing tools"]
}


# =========================================================
# 4. DOCX TEXT EXTRACTION
# =========================================================

def extract_resume_text(uploaded_file):
    document = Document(BytesIO(uploaded_file.getvalue()))
    content = []

    for paragraph in document.paragraphs:
        if paragraph.text.strip():
            content.append(paragraph.text)

    for table in document.tables:
        for row in table.rows:
            for cell in row.cells:
                if cell.text.strip():
                    content.append(cell.text)

    return "\n".join(content).strip()


# =========================================================
# 5. RESUME SECTION EXTRACTION
# =========================================================

def normalize_heading(text):
    return re.sub(r"[^A-Z ]", "", text.upper()).strip()


def split_resume_sections(resume_text):
    lines = resume_text.splitlines()
    sections = {key: [] for key in SECTION_HEADINGS}
    current_section = None

    heading_lookup = {}
    for section, headings in SECTION_HEADINGS.items():
        for heading in headings:
            heading_lookup[heading] = section

    for line in lines:
        clean_line = normalize_heading(line)

        if clean_line in heading_lookup:
            current_section = heading_lookup[clean_line]
            continue

        if current_section:
            sections[current_section].append(line)

    sections = {
        key: "\n".join(value)
        for key, value in sections.items()
    }

    sections["professional_evidence"] = (
        sections["experience"] + "\n" + sections["achievements"]
    )

    return sections


# =========================================================
# 6. EVIDENCE CLASSIFICATION
# =========================================================

SKILL_ALIASES = {
    "content writing": [
        "content writing", "content writer", "content development",
        "product descriptions", "website content", "technical documentation",
        "product catalogs", "seo-friendly blogs", "articles"
    ],
    "communication skills": [
        "communication", "client communication", "author coordination",
        "stakeholder coordination"
    ],
    "blog writing": ["blog writing", "blogs", "blog articles"],
    "content creation": [
        "content creation", "content development", "developing blogs",
        "developing articles"
    ],
    "copywriting": [
        "copywriting", "advertising copywriting", "conversion copywriting",
        "email marketing copy"
    ],
    "marketing content": [
        "marketing content", "content marketing", "marketing copy",
        "marketing creative"
    ],
    "email marketing content": [
        "email campaigns", "email marketing", "email marketing copy", "email copy"
    ],
    "social media content": [
        "social media content", "social media management", "social media posts"
    ],
    "website content": [
        "website content", "website descriptions", "website pages", "landing pages"
    ],
    "promotional videos": ["promotional videos", "brand films"],
    "digital advertising": [
        "digital advertising", "digital ads", "meta ads", "google ads", "ad creative"
    ],
    "campaign content": [
        "campaign content", "campaign planning", "email marketing campaigns",
        "event marketing", "brand campaigns"
    ],
    "brand voice": ["brand voice", "brand-aligned content", "ai brand voice audit"],
    "content research": [
        "content research", "industry research", "product research",
        "competitor research", "keyword research"
    ],
    "editing": [
        "editing", "edited", "editorial review", "review, edit",
        "content reviews", "content standardization"
    ],
    "grammar": ["grammar", "grammatical accuracy"],
    "audience research": ["audience research", "target audience"],
    "collaboration": [
        "collaboration", "collaborate", "cross-functional", "coordinated with"
    ],
    "education industry": [
        "education industry", "educational content", "academic programmes"
    ],
    "microsoft excel": ["microsoft excel", "excel"],
    "power bi": ["power bi", "powerbi"],
    "data analysis": ["data analysis", "data analytics"],
    "data cleaning": ["data cleaning", "data cleansing"],
    "dashboard development": ["dashboard development", "dashboards"]
}


def classify_resume_evidence(skill, resume_text):
    sections = split_resume_sections(resume_text)
    aliases = SKILL_ALIASES.get(skill.lower(), [skill.lower()])

    def contains(text):
        text = text.lower()
        return any(alias in text for alias in aliases)

    evidence = []

    if contains(sections["professional_evidence"]):
        evidence.append("PROFESSIONAL EXPERIENCE / ACHIEVEMENTS")

    if contains(sections["projects"]):
        evidence.append("PROJECT-BASED EVIDENCE")

    if contains(sections["skills"]):
        evidence.append("SKILLS SECTION ONLY - VERIFY")

    if contains(sections["summary"]):
        evidence.append("SUMMARY ONLY - VERIFY")

    return " + ".join(evidence) if evidence else "NO EVIDENCE"


# =========================================================
# 7. JD SKILL EXTRACTION
# =========================================================

def extract_jd_skills(jd_text):
    detected = []

    for skill, patterns in SKILL_PATTERNS.items():
        if any(re.search(pattern, jd_text, re.IGNORECASE) for pattern in patterns):
            detected.append(skill)

    jd_lower = jd_text.lower()

    for keyword, aliases in CORPORATE_CONTENT_KEYWORDS.items():
        if any(alias in jd_lower for alias in aliases):
            if keyword not in detected:
                detected.append(keyword)

    return detected


# =========================================================
# 8. RESUME AND JD MATCHING
# =========================================================

def match_resume_with_jd(resume_text, jd_skills):
    results = []

    for skill in jd_skills:
        results.append({
            "JD Skill": skill,
            "Evidence Status": classify_resume_evidence(skill, resume_text)
        })

    return results


# =========================================================
# 9. JD GAP ANALYSIS
# =========================================================

def calculate_jd_gap_analysis(matching_results):
    categories = {
        "Professional Evidence": [],
        "Project Evidence": [],
        "Skills Only": [],
        "Summary Only": [],
        "Missing Evidence": []
    }

    supported_skills = set()

    for item in matching_results:
        skill = item["JD Skill"]
        status = item["Evidence Status"]

        if "PROFESSIONAL EXPERIENCE" in status:
            categories["Professional Evidence"].append(skill)
            supported_skills.add(skill)

        if "PROJECT-BASED EVIDENCE" in status:
            categories["Project Evidence"].append(skill)
            supported_skills.add(skill)

        if "SKILLS SECTION ONLY" in status:
            categories["Skills Only"].append(skill)

        if "SUMMARY ONLY" in status:
            categories["Summary Only"].append(skill)

        if status == "NO EVIDENCE":
            categories["Missing Evidence"].append(skill)

    total = len(matching_results)
    supported = len(supported_skills)
    coverage = round(supported / total * 100, 2) if total else 0

    return {
        "categories": categories,
        "total_skills": total,
        "supported_skills": supported,
        "coverage_percentage": coverage
    }


# =========================================================
# 10. REQUIRED VS PREFERRED CLASSIFICATION
# =========================================================

def classify_jd_priority(jd_text, jd_skills):
    text = jd_text.lower()

    preferred_markers = [
        "preferred skills", "preferred qualifications",
        "good to have", "nice to have", "desired skills", "key skills"
    ]

    preferred_positions = [
        text.find(marker)
        for marker in preferred_markers
        if text.find(marker) >= 0
    ]

    preferred_start = min(preferred_positions) if preferred_positions else -1
    preferred_text = text[preferred_start:] if preferred_start >= 0 else ""

    results = []

    for skill in jd_skills:
        normalized = skill.lower()

        if preferred_start >= 0 and normalized in preferred_text:
            priority = "PREFERRED"
            reason = "Mentioned in a preferred/key skills section"
        elif normalized in text:
            priority = "REQUIRED / ROLE MENTION"
            reason = "Mentioned in the job description"
        else:
            priority = "NOT CLASSIFIED"
            reason = "No direct phrase match"

        results.append({
            "JD Skill": skill,
            "Priority": priority,
            "Classification Basis": reason
        })

    return results


# =========================================================
# 11. RESUME IMPROVEMENT RECOMMENDATIONS
# =========================================================

def generate_resume_recommendations(matching_results):
    recommendations = []

    for item in matching_results:
        skill = item["JD Skill"]
        status = item["Evidence Status"]

        professional = "PROFESSIONAL EXPERIENCE" in status
        project = "PROJECT-BASED EVIDENCE" in status
        skills_only = "SKILLS SECTION ONLY" in status

        if professional and project:
            label = "PROFESSIONAL + PROJECT EVIDENCE"
            advice = "Retain both forms of evidence separately."
        elif professional:
            label = "PROFESSIONAL EVIDENCE"
            advice = "Retain the relevant professional experience."
        elif project:
            label = "PROJECT EVIDENCE"
            advice = "Retain this as clearly labelled project experience."
        elif skills_only:
            label = "VERIFY"
            advice = "Verify practical experience before making a claim."
        elif status == "NO EVIDENCE":
            label = "MISSING"
            advice = "Do not add without genuine supporting evidence."
        else:
            label = "REVIEW"
            advice = "Manually verify the resume evidence."

        recommendations.append({
            "JD Skill": skill,
            "Status": label,
            "Recommendation": advice
        })

    return recommendations


# =========================================================
# 12. EVIDENCE-BASED DOCX TAILORING
# =========================================================

def get_supported_skills(matching_results):
    supported = []

    for item in matching_results:
        status = item["Evidence Status"]

        has_professional = "PROFESSIONAL EXPERIENCE" in status
        has_project = "PROJECT-BASED EVIDENCE" in status

        if has_professional or has_project:
            supported.append(item["JD Skill"])

    return list(dict.fromkeys(supported))


def find_skills_heading(document):
    for index, paragraph in enumerate(document.paragraphs):
        heading = normalize_heading(paragraph.text)

        if heading in ["SKILLS", "TECHNICAL SKILLS"]:
            return index

    return None


# =========================================================
# 13. CREATE TAILORED DOCX
# =========================================================


def create_tailored_docx(uploaded_file, matching_results):
    document = Document(BytesIO(uploaded_file.getvalue()))

    # Fix a split bullet caused by an empty continuous section break.
    paragraphs = document.paragraphs

    for index in range(1, len(paragraphs) - 1):
        middle = paragraphs[index]
        previous = paragraphs[index - 1]
        following = paragraphs[index + 1]

        has_section_break = (
            not middle.text.strip()
            and middle._p.pPr is not None
            and middle._p.pPr.sectPr is not None
        )

        previous_is_bullet = (
            previous._p.pPr is not None
            and previous._p.pPr.numPr is not None
        )

        if (
            has_section_break
            and previous_is_bullet
            and following.text.strip()
        ):
            previous.add_run(" ")

            for run in list(following._p.r_lst):
                following._p.remove(run)
                previous._p.append(run)

            following._p.getparent().remove(following._p)
            middle._p.getparent().remove(middle._p)
            break

    supported_skills = get_supported_skills(matching_results)

    if not supported_skills:
        raise ValueError(
            "No JD skills have professional or project evidence."
        )

    skills_index = find_skills_heading(document)

    if skills_index is None:
        raise ValueError(
            "SKILLS or TECHNICAL SKILLS heading not found."
        )

    paragraphs = document.paragraphs
    next_heading = None

    for paragraph in paragraphs[skills_index + 1:]:
        if normalize_heading(paragraph.text) in ALL_HEADINGS:
            next_heading = paragraph
            break

    skills_paragraphs = []

    for paragraph in paragraphs[skills_index + 1:]:
        if paragraph is next_heading:
            break

        if paragraph.text.strip():
            skills_paragraphs.append(paragraph)

    existing_text = " ".join(
        paragraph.text.lower()
        for paragraph in skills_paragraphs
    )

    new_skills = [
        skill for skill in supported_skills
        if skill.lower() not in existing_text
    ]

    if new_skills:
        if skills_paragraphs:
            target_paragraph = skills_paragraphs[-1]
            target_paragraph.add_run(
                ", " + ", ".join(new_skills)
            )
        elif next_heading is not None:
            target_paragraph = next_heading.insert_paragraph_before()
            target_paragraph.add_run(", ".join(new_skills))
        else:
            document.add_paragraph(", ".join(new_skills))

    output = BytesIO()
    document.save(output)
    output.seek(0)

    return output.getvalue()



# =========================================================
# 14. APP INTERFACE - RESUME UPLOAD
# =========================================================

st.header("1. Upload Your Resume")

uploaded_resume = st.file_uploader(
    "Upload your resume in DOCX format",
    type=["docx"]
)

resume_text = ""

if uploaded_resume:
    st.success(f"Uploaded: {uploaded_resume.name}")

    try:
        resume_text = extract_resume_text(uploaded_resume)

        if resume_text:
            st.success("Resume text extracted successfully!")
            st.write("Extracted Characters:", len(resume_text))

            with st.expander("Preview Extracted Resume Text"):
                st.text(resume_text[:5000])
        else:
            st.warning("No readable text found in this document.")

    except Exception as error:
        st.error(f"Resume extraction failed: {error}")


st.divider()


# =========================================================
# 15. JOB DESCRIPTION INPUT
# =========================================================

st.header("2. Paste Job Description")

job_description = st.text_area(
    "Job Description",
    placeholder="Paste the complete job description here...",
    height=250
)


# =========================================================
# 16. ANALYSIS BUTTON
# =========================================================

if st.button("Analyze Resume", type="primary"):
    if not uploaded_resume:
        st.error("Please upload your DOCX resume.")

    elif not resume_text:
        st.error("Please upload a readable DOCX resume.")

    elif not job_description.strip():
        st.error("Please paste a job description.")

    else:
        with st.spinner("Analyzing resume and job description..."):
            detected_skills = extract_jd_skills(job_description)

            matching_results = match_resume_with_jd(
                resume_text,
                detected_skills
            )

            priority_results = classify_jd_priority(
                job_description,
                detected_skills
            )

            gap_report = calculate_jd_gap_analysis(matching_results)

            recommendations = generate_resume_recommendations(
                matching_results
            )

            st.session_state["analysis_done"] = True
            st.session_state["resume_text"] = resume_text
            st.session_state["job_description"] = job_description
            st.session_state["original_resume_bytes"] = uploaded_resume.getvalue()
            st.session_state["original_resume_name"] = uploaded_resume.name
            st.session_state["detected_skills"] = detected_skills
            st.session_state["matching_results"] = matching_results
            st.session_state["priority_results"] = priority_results
            st.session_state["gap_report"] = gap_report
            st.session_state["recommendations"] = recommendations

            st.success(
                "Resume and Job Description analysis completed!"
            )


# =========================================================
# 17. DISPLAY ANALYSIS RESULTS
# =========================================================

if st.session_state.get("analysis_done", False):
    detected_skills = st.session_state["detected_skills"]
    matching_results = st.session_state["matching_results"]
    priority_results = st.session_state["priority_results"]
    gap_report = st.session_state["gap_report"]
    recommendations = st.session_state["recommendations"]

    st.divider()
    st.header("3. Detected JD Skills")
    st.write("Total detected skills:", len(detected_skills))

    if detected_skills:
        st.dataframe(
            {"Detected Skills": detected_skills},
            use_container_width=True,
            hide_index=True
        )
    else:
        st.warning(
            "No skills from the current skill dictionary were detected."
        )

    st.divider()
    st.header("4. Resume vs Job Description Matching")

    if matching_results:
        st.dataframe(
            matching_results,
            use_container_width=True,
            hide_index=True
        )
    else:
        st.info("No matching skills are available.")

    st.divider()
    st.header("5. JD Skill Gap Analysis")

    col1, col2, col3 = st.columns(3)

    col1.metric("Total JD Skills", gap_report["total_skills"])
    col2.metric("Supported Skills", gap_report["supported_skills"])
    col3.metric(
        "Evidence Coverage",
        f'{gap_report["coverage_percentage"]}%'
    )

    for category, skills in gap_report["categories"].items():
        with st.expander(f"{category} ({len(skills)})"):
            if skills:
                st.write(", ".join(skills))
            else:
                st.write("No skills found.")

    st.divider()
    st.header("6. Required vs Preferred Skills")

    st.dataframe(
        priority_results,
        use_container_width=True,
        hide_index=True
    )

    st.divider()
    st.header("7. Resume Improvement Recommendations")

    st.dataframe(
        recommendations,
        use_container_width=True,
        hide_index=True
    )

    st.divider()

    # =====================================================
    # 18. TAILORED DOCX DOWNLOAD
    # =====================================================

    st.header("8. Generate Tailored Resume")

    st.write(
        "The application will create a copy of your original DOCX "
        "and add only JD skills supported by professional or "
        "project evidence found in your resume."
    )

    supported_skills = get_supported_skills(matching_results)

    st.write(
        "Evidence-supported skills available for tailoring:",
        len(supported_skills)
    )

    if supported_skills:
        st.write(", ".join(supported_skills))

        try:
            tailored_docx_bytes = create_tailored_docx(
                BytesIO(st.session_state["original_resume_bytes"]),
                matching_results
            )

            st.download_button(
                label="Download Tailored Resume (DOCX)",
                data=tailored_docx_bytes,
                file_name="Tailored_Resume.docx",
                mime=(
                    "application/vnd.openxmlformats-officedocument."
                    "wordprocessingml.document"
                ),
                key="download_tailored_docx"
            )

            st.success("Your tailored DOCX resume is ready.")

        except Exception as error:
            st.warning(
                f"Tailored DOCX could not be generated: {error}"
            )

    else:
        st.warning(
            "No professionally or project-supported JD skills "
            "were found. The application will not add unsupported "
            "skills to your resume."
        )


# =========================================================
# 19. FOOTER
# =========================================================

st.divider()

st.caption(
    "Universal AI Resume Agent | DOCX-only version | "
    "Evidence-based keyword matching"
)
