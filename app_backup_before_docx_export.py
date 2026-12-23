
import streamlit as st
from pypdf import PdfReader
from docx import Document
from io import BytesIO
import re


# RESUME_JD_MATCHING_ENGINE

def split_resume_sections(resume_text):
    headings = {
        "summary": ["PROFESSIONAL SUMMARY"],
        "achievements": ["ACHIEVEMENTS"],
        "skills": ["SKILLS"],
        "experience": ["PROFESSIONAL EXPERIENCE"],
        "projects": ["KEY PROJECTS", "PROJECTS"],
        "education": ["EDUCATION"],
        "certifications": ["CERTIFICATIONS"]
    }

    found = []

    for section, names in headings.items():
        for heading in names:
            pattern = r"(?im)^\s*" + re.escape(heading) + r"\s*:?\s*$"
            match = re.search(pattern, resume_text)
            if match:
                found.append((match.start(), match.end(), section))
                break

    found.sort(key=lambda x: x[0])

    sections = {name: "" for name in headings}

    for i, (start, end, section) in enumerate(found):
        next_start = found[i + 1][0] if i + 1 < len(found) else len(resume_text)
        sections[section] = resume_text[end:next_start].strip()

    sections["professional_evidence"] = (
        sections["experience"] + "\n" + sections["achievements"]
    )

    return sections




def classify_resume_evidence(skill, resume_text):
    sections = split_resume_sections(resume_text)

    aliases = {
        "content writing": [
            "content writing", "content writer", "content development",
            "product descriptions", "website content",
            "technical documentation", "product catalogs",
            "seo-friendly blogs", "articles"
        ],
        "communication skills": [
            "communication", "client communication",
            "author coordination", "stakeholder coordination"
        ],
        "blog writing": ["blog writing", "blogs", "blog articles"],
        "content creation": [
            "content creation", "content development",
            "developing blogs", "developing articles"
        ],
        "copywriting": [
            "copywriting", "advertising copywriting",
            "conversion copywriting", "email marketing copy"
        ],
        "marketing content": [
            "marketing content", "content marketing",
            "marketing copy", "marketing creative"
        ],
        "email marketing content": [
            "email campaigns", "email marketing",
            "email marketing copy", "email copy"
        ],
        "social media content": [
            "social media content", "social media management",
            "social media posts"
        ],
        "website content": [
            "website content", "website descriptions",
            "website pages", "landing pages"
        ],
        "promotional videos": [
            "promotional videos", "brand films"
        ],
        "digital advertising": [
            "digital advertising", "digital ads",
            "meta ads", "google ads", "ad creative"
        ],
        "campaign content": [
            "campaign content", "campaign planning",
            "email marketing campaigns", "event marketing",
            "brand campaigns"
        ],
        "brand voice": [
            "brand voice", "brand-aligned content",
            "ai brand voice audit"
        ],
        "content research": [
            "content research", "industry research",
            "product research", "competitor research",
            "keyword research"
        ],
        "editing": [
            "editing", "edited", "editorial review",
            "review, edit", "content reviews",
            "content standardization"
        ],
        "grammar": ["grammar", "grammatical accuracy"],
        "audience research": [
            "audience research", "target audience"
        ],
        "collaboration": [
            "collaboration", "collaborate",
            "cross-functional", "coordinated with"
        ],
        "education industry": [
            "education industry", "educational content",
            "academic programmes"
        ]
    }

    terms = aliases.get(skill.lower(), [skill.lower()])

    def contains(text):
        text = text.lower()
        return any(term in text for term in terms)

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


def match_resume_with_jd(resume_text, jd_skills):
    return [
        {
            "JD Skill": skill,
            "Evidence Status": classify_resume_evidence(skill, resume_text)
        }
        for skill in jd_skills
    ]



st.set_page_config(
    page_title="Universal AI Resume Agent",
    page_icon="📄",
    layout="wide"
)

# RESUME PARSER
def extract_resume_text(uploaded_file):
    file_name = uploaded_file.name.lower()
    file_bytes = uploaded_file.getvalue()

    if file_name.endswith(".pdf"):
        reader = PdfReader(BytesIO(file_bytes))
        text = "\n".join(
            page.extract_text() or ""
            for page in reader.pages
        )

    elif file_name.endswith(".docx"):
        document = Document(BytesIO(file_bytes))
        text = "\n".join(
            paragraph.text for paragraph in document.paragraphs
        )

    elif file_name.endswith(".txt"):
        text = file_bytes.decode("utf-8", errors="replace")

    else:
        raise ValueError("Unsupported file format.")

    return text.strip()


# JD SKILL DICTIONARY
SKILL_PATTERNS = {
    "Content Writing": [r"\bcontent writing\b", r"\bcopywriting\b"],
    "Content Development": [r"\bcontent development\b"],
    "Content Editing": [r"\bcontent editing\b", r"\bediting\b"],
    "Proofreading": [r"\bproofreading\b"],
    "Technical Writing": [r"\btechnical writing\b"],
    "SEO": [r"\bseo\b", r"\bsearch engine optimization\b"],
    "Keyword Research": [r"\bkeyword research\b"],
    "On-Page SEO": [r"\bon.page seo\b"],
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
    "AI Search Optimization": [r"\bai search optimization\b", r"\bgeo\b", r"\baeo\b"]
}



# CONTENT_WRITER_SKILLS_UPDATE
SKILL_PATTERNS.update({
    "Content Writing": [r"\bcontent writing\b", r"\bcontent writer\b"],
    "Creative Writing": [r"\bcreative writing\b", r"\bcreative writer\b"],
    "Blog Writing": [r"\bblog writing\b", r"\bblogs?\b", r"\bblogger\b"],
    "Article Writing": [r"\barticle writing\b", r"\barticles?\b"],
    "Content Creation": [r"\bcontent creation\b", r"\bcontent creator\b"],
    "Copywriting": [r"\bcopywriting\b", r"\bcompelling copy\b"],
    "Marketing Content": [r"\bmarketing collaterals?\b", r"\bmarketing content\b"],
    "Email Marketing Content": [r"\bemailers?\b", r"\bemail campaigns?\b"],
    "Social Media Content": [r"\bsocial media\b"],
    "Website Content": [r"\bwebsite pages?\b", r"\bwebsite content\b"],
    "Video Script Writing": [r"\bvideo scripts?\b", r"\bscript writing\b"],
    "Promotional Videos": [r"\bpromotional videos?\b", r"\bbrand films?\b"],
    "Digital Advertising": [r"\bdigital ads?\b", r"\bmeta ads?\b"],
    "Campaign Content": [r"\bbrand campaigns?\b", r"\bcampaigns?\b"],
    "Brand Voice": [r"\bbrand voice\b", r"\bbrand-aligned\b"],
    "Content Research": [r"\bcontent research\b", r"\bresearch\b"],
    "Proofreading": [r"\bproofreading\b", r"\bproofread\b"],
    "Editing": [r"\bediting\b", r"\beditorial\b"],
    "Grammar": [r"\bgrammar\b"],
    "Content Strategy": [r"\bcontent strategy\b"],
    "Audience Research": [r"\btarget audience\b", r"\bparents\b", r"\bstudents\b"],
    "Communication Skills": [r"\bcommunication\b", r"\bstakeholders\b"],
    "Collaboration": [r"\bcollaborate\b", r"\bcollaboration\b"],
    "Education Industry": [r"\beducation industry\b", r"\bschools?\b",
                           r"\bacademic programmes?\b"]
})


def extract_jd_skills(jd_text):
    detected = []

    for skill, patterns in SKILL_PATTERNS.items():
        if any(
            re.search(pattern, jd_text, re.IGNORECASE)
            for pattern in patterns
        ):
            detected.append(skill)

    return detected


# APP INTERFACE
st.title("Universal AI Resume Agent")
st.caption("Smart Resume Analysis & Job Description Matching")

st.divider()

st.header("1. Upload Your Resume")

uploaded_resume = st.file_uploader(
    "Upload your resume",
    type=["pdf", "docx", "txt"]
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
            st.warning("No readable text found in this file.")

    except Exception as error:
        st.error(f"Resume extraction failed: {error}")


st.divider()

st.header("2. Paste Job Description")

job_description = st.text_area(
    "Job Description",
    placeholder="Paste the complete job description here...",
    height=250
)

st.divider()

if st.button("Analyze Resume", type="primary"):

    if not uploaded_resume:
        st.error("Please upload your resume.")

    elif not resume_text:
        st.error("Please upload a readable resume.")

    elif not job_description.strip():
        st.error("Please paste a job description.")

    else:
        detected_skills = extract_jd_skills(job_description)

        st.success("Job Description analysis completed!")

        st.subheader("Detected JD Skills")
        st.write("Total detected skills:", len(detected_skills))

        if detected_skills:
            st.dataframe(
                {"Detected Skills": detected_skills},
                use_container_width=True
            )

            st.text_area(
                "Copy Detected Skills",
                value="\\n".join(detected_skills),
                height=300
            )
        else:
            st.warning(
                "No skills from the current skill dictionary were detected."
            )

        st.info(
            "This is an initial keyword-based extraction. "
            "Context and required/preferred classification will be improved "
            "in upcoming steps."
        )

        # RESUME_JD_MATCHING_UI
        st.divider()
        st.subheader("Resume vs Job Description Matching")

        if resume_text and detected_skills:
            matching_results = match_resume_with_jd(
                resume_text,
                detected_skills
            )

            st.dataframe(
                matching_results,
                use_container_width=True,
                hide_index=True
            )

            st.text_area(
                "Copy Matching Results",
                value="\\n".join(
                    f"{item['JD Skill']} - {item['Evidence Status']}"
                    for item in matching_results
                ),
                height=350
            )


# RESUME_JD_MATCHING_UI


# JD_GAP_ANALYSIS_ENGINE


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


# JD_GAP_ANALYSIS_UI

if "matching_results" in locals() and matching_results:
    gap_report = calculate_jd_gap_analysis(matching_results)

    st.subheader("JD Skill Gap Analysis")

    col1, col2, col3 = st.columns(3)
    col1.metric("Total JD Skills", gap_report["total_skills"])
    col2.metric("Supported Skills", gap_report["supported_skills"])
    col3.metric("Evidence Coverage", f'{gap_report["coverage_percentage"]}%')

    for category, skills in gap_report["categories"].items():
        with st.expander(f"{category} ({len(skills)})"):
            if skills:
                st.write(", ".join(skills))
            else:
                st.write("No skills found.")



# REQUIRED_PREFERRED_CLASSIFICATION

def classify_jd_priority(jd_text, jd_skills):
    text = jd_text.lower()
    key_pos = text.rfind("key skills")

    if key_pos >= 0:
        preferred_text = text[key_pos:]
        responsibility_text = text[:key_pos]
    else:
        preferred_text = ""
        responsibility_text = text

    results = []

    for skill in jd_skills:
        normalized = skill.lower()

        if normalized in preferred_text:
            priority = "PREFERRED"
            reason = "Listed under JD Key Skills section"

        elif normalized in responsibility_text:
            priority = "REQUIRED / ROLE RESPONSIBILITY"
            reason = "Mentioned in role description or responsibilities"

        else:
            priority = "NOT EXPLICITLY CLASSIFIED"
            reason = "No direct phrase match found"

        results.append({
            "JD Skill": skill,
            "Priority": priority,
            "Classification Basis": reason
        })

    return results


# REQUIRED_PREFERRED_CLASSIFICATION_UI

if "job_description" in locals() and "detected_skills" in locals():
    priority_results = classify_jd_priority(
        job_description, detected_skills
    )

    st.subheader("Required vs Preferred Skills")

    st.dataframe(priority_results, use_container_width=True, hide_index=True)

    st.text_area(
        "Copy Skill Priority Results",
        value="\n".join(
            f"{item['JD Skill']} - {item['Priority']}"
            for item in priority_results
        ),
        height=300
    )


# RESUME_IMPROVEMENT_RECOMMENDATIONS


def generate_resume_recommendations(matching_results):
    recommendations = []

    for item in matching_results:
        skill = item["JD Skill"]
        status = item["Evidence Status"]

        professional = "PROFESSIONAL EXPERIENCE" in status
        project = "PROJECT-BASED EVIDENCE" in status
        skills = "SKILLS SECTION ONLY" in status

        if professional and project:
            label = "PROFESSIONAL + PROJECT EVIDENCE"
            advice = "Retain professional experience and project evidence separately."

        elif professional:
            label = "PROFESSIONAL EVIDENCE"
            advice = "Retain the relevant professional experience with verified examples."

        elif project:
            label = "PROJECT EVIDENCE"
            advice = "Retain this project and clearly label it as project-based."

        elif skills:
            label = "VERIFY"
            advice = "Verify practical experience before adding an employment claim."

        elif status == "NO EVIDENCE":
            label = "MISSING"
            advice = "Do not add unless genuine experience or project evidence exists."

        else:
            label = "REVIEW"
            advice = "Manually verify the resume evidence."

        recommendations.append({
            "JD Skill": skill,
            "Status": label,
            "Recommendation": advice
        })

    return recommendations


# RESUME_IMPROVEMENT_RECOMMENDATIONS_UI
if 'matching_results' in locals() and matching_results:
    recommendations = generate_resume_recommendations(matching_results)
    st.subheader('Resume Improvement Recommendations')
    st.dataframe(recommendations, use_container_width=True, hide_index=True)
    recommendation_text = chr(10).join([str(r) for r in recommendations])
    st.text_area('Copy Resume Improvement Plan', value=recommendation_text, height=350)
