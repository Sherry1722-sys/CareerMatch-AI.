import re
import os
import hashlib
import html
from io import BytesIO
from urllib.parse import quote_plus

import requests

import streamlit as st
from openai import OpenAI
from docx import Document
from pypdf import PdfReader
from PIL import Image
import pytesseract

st.set_page_config(page_title="CareerMatch AI", page_icon="🧭", layout="wide")

st.markdown("""
<style>
:root {
    --cm-navy: #10243a;
    --cm-teal: #087e83;
    --cm-mint: #8ef0dc;
}
[data-testid="stAppViewContainer"] {
    background:
      radial-gradient(ellipse at 88% 0%, rgba(8,126,131,.075), transparent 34%),
      var(--background-color);
}
.block-container {
    max-width: 1240px;
    padding-top: 2rem;
    padding-bottom: 3rem;
}
[data-testid="stHeader"] {
    background: rgba(0,0,0,0);
}
h1, h2, h3 {
    letter-spacing: -.025em;
}
h1 { font-weight: 760 !important; }
h2, h3 { font-weight: 680 !important; }
p, li, label { line-height: 1.58; }
[data-testid="stSidebar"] {
    border-right: 1px solid #29485b !important;
    background: #10243a !important;
}
[data-testid="stSidebar"] > div:first-child {
    background: #10243a !important;
}
[data-testid="stSidebar"] [data-testid="stMarkdownContainer"],
[data-testid="stSidebar"] [data-testid="stWidgetLabel"],
[data-testid="stSidebar"] label,
[data-testid="stSidebar"] p,
[data-testid="stSidebar"] small,
[data-testid="stSidebar"] b {
    color: #f2f7fb;
}
[data-testid="stSidebar"] [data-testid="stMarkdownContainer"] h1 {
    font-size: 1.35rem;
    letter-spacing: -.035em;
}
.cm-sidebar-brand {
    display: flex;
    align-items: center;
    gap: .8rem;
    padding: .65rem .15rem 1.25rem .15rem;
    margin-bottom: .7rem;
    border-bottom: 1px solid rgba(128,128,128,.20);
}
.cm-sidebar-mark {
    display: grid;
    place-items: center;
    width: 42px;
    height: 42px;
    flex: 0 0 42px;
    border-radius: 13px;
    color: #fff;
    font-size: 1.25rem;
    background: linear-gradient(135deg, #10243a, #087e83);
    box-shadow: 0 5px 14px rgba(8,75,88,.20);
}
.cm-sidebar-name {
    color: var(--text-color);
    font-size: 1.08rem;
    font-weight: 780;
    letter-spacing: -.035em;
    line-height: 1.2;
}
.cm-sidebar-name span { color: #0b9b91; }
.cm-sidebar-subtitle {
    margin-top: .24rem;
    color: var(--text-color);
    opacity: .58;
    font-size: .59rem;
    font-weight: 750;
    letter-spacing: .13em;
}
.cm-sidebar-section {
    margin: .95rem 0 .45rem .2rem;
    color: var(--text-color);
    opacity: .55;
    font-size: .66rem;
    font-weight: 800;
    letter-spacing: .13em;
}
.cm-sidebar-preferences { margin-top: 1.35rem; }
[data-testid="stSidebar"] [data-testid="stRadio"] > label {
    display: none;
}
[data-testid="stSidebar"] [data-testid="stRadio"] div[role="radiogroup"] {
    gap: .28rem;
}
[data-testid="stSidebar"] [data-testid="stRadio"] div[role="radiogroup"] label {
    min-height: 2.85rem;
    display: flex;
    align-items: center;
    padding: .35rem .8rem;
    margin: .12rem 0;
    border: 1px solid #365268;
    border-radius: 12px;
    background: #20384b !important;
    color: #f5f8fb !important;
    box-shadow: 0 3px 9px rgba(0,0,0,.18);
    transition: background .18s ease, border-color .18s ease, transform .18s ease, box-shadow .18s ease;
}
[data-testid="stSidebar"] [data-testid="stRadio"] div[role="radiogroup"] label p {
    font-weight: 620;
    letter-spacing: .005em;
}
[data-testid="stSidebar"] [data-testid="stRadio"] div[role="radiogroup"] label:hover {
    background: #2a5265 !important;
    border-color: #4c8994;
    transform: translateX(2px);
    box-shadow: 0 4px 12px rgba(8,75,88,.10);
}
[data-testid="stSidebar"] [data-testid="stRadio"] div[role="radiogroup"] label:has(input:checked) {
    background: #087e83 !important;
    border-color: #36b8ad;
    box-shadow: 0 5px 14px rgba(8,75,88,.20);
}
[data-testid="stSidebar"] [data-testid="stRadio"] div[role="radiogroup"] label:has(input:checked) p {
    color: #ffffff !important;
    font-weight: 760;
}
[data-testid="stSidebar"] [data-testid="stRadio"] div[role="radiogroup"] label:has(input:checked) svg {
    color: #ffffff !important;
    fill: currentColor;
}
.cm-sidebar-session {
    display: flex;
    align-items: center;
    gap: .65rem;
    margin: 1.1rem 0 .7rem 0;
    padding: .75rem .8rem;
    border: 1px solid rgba(128,128,128,.20);
    border-radius: 12px;
    background: #1b3448 !important;
}
.cm-session-dot {
    width: 9px;
    height: 9px;
    border-radius: 50%;
    background: #18a879;
    box-shadow: 0 0 0 4px rgba(24,168,121,.12);
}
.cm-sidebar-session b {
    display: block;
    font-size: .82rem;
    line-height: 1.25;
}
.cm-sidebar-session small {
    display: block;
    margin-top: .15rem;
    opacity: .62;
    font-size: .7rem;
}
[data-testid="stSidebar"] [data-testid="stRadio"] label {
    border-radius: 10px;
    padding: .18rem .3rem;
}
.stButton > button, .stFormSubmitButton > button {
    border-radius: 10px;
    min-height: 2.65rem;
    font-weight: 650;
    transition: transform .15s ease, box-shadow .15s ease;
}
.stButton > button:hover, .stFormSubmitButton > button:hover {
    transform: translateY(-1px);
    box-shadow: 0 5px 16px rgba(8,50,70,.12);
}
[data-testid="stTextInput"] input, [data-testid="stSelectbox"] [data-baseweb="select"],
[data-testid="stFileUploader"] section {
    border-radius: 10px;
}
[data-testid="stMetric"] {
    border: 1px solid rgba(128,128,128,.20);
    border-radius: 14px;
    padding: .9rem 1rem;
    background: rgba(128,128,128,.035);
}
[data-testid="stMetricLabel"] {
    font-weight: 600;
}
[data-testid="stVerticalBlockBorderWrapper"] {
    border-radius: 15px;
}
[data-testid="stAlert"] {
    border-radius: 12px;
}
[data-testid="stForm"] {
    border: 1px solid rgba(128,128,128,.22);
    border-radius: 16px;
    padding: 1.2rem;
    background: rgba(128,128,128,.035);
}
.cm-topbar {
    display: flex;
    align-items: center;
    justify-content: space-between;
    gap: 1rem;
    padding: .8rem 1.05rem;
    margin: 0 0 1.35rem 0;
    border: 1px solid rgba(128,128,128,.20);
    border-radius: 14px;
    background: linear-gradient(110deg, rgba(16,36,58,.055), rgba(8,126,131,.065));
}
.cm-brand {
    color: var(--text-color);
    font-size: 1.02rem;
    font-weight: 760;
    letter-spacing: -.02em;
}
.cm-brand span { color: #0b9b91; }
.cm-topbar-note {
    color: var(--text-color);
    opacity: .68;
    font-size: .82rem;
}
.cm-page-intro {
    margin: 0 0 1rem 0;
    color: var(--text-color);
    opacity: .72;
    font-size: .94rem;
}
@media (max-width: 640px) {
    .block-container { padding: 1rem .85rem 2rem .85rem; }
    .cm-topbar { align-items: flex-start; flex-direction: column; gap: .2rem; }
    [data-testid="stMetric"] { padding: .7rem; }
}
</style>
""", unsafe_allow_html=True)

DEMO_USERNAME = "shery"
DEMO_PASSWORD = "shery111"

if "authenticated" not in st.session_state:
    st.session_state.authenticated = False

# Google sign-in uses Streamlit's OpenID Connect integration.
google_auth = st.secrets.get("auth", {}).get("google", {})
google_auth_configured = bool(
    google_auth.get("client_id")
    and google_auth.get("client_secret")
    and google_auth.get("server_metadata_url")
)

google_signed_in = bool(getattr(st.user, "is_logged_in", False))

if not st.session_state.authenticated and not google_signed_in:
    st.title("🧭 CareerMatch AI")
    st.subheader("Sign in to your career workspace")
    st.markdown("Continue securely with your Google account, or use the demo login below.")

    if google_auth_configured:
        if st.button("🔐  Continue with Google", type="primary", use_container_width=True):
            st.login("google")
    else:
        st.info(
            "Google sign-in is ready in the app, but an administrator must add Google OAuth "
            "credentials in Streamlit Cloud Secrets before it can be activated."
        )

    st.markdown("---")
    st.markdown("**Or sign in with your demo account**")
    with st.form("login_form"):
        username = st.text_input("Username")
        password = st.text_input("Password", type="password")
        submitted = st.form_submit_button("Login", use_container_width=True)
    if submitted:
        if username == DEMO_USERNAME and password == DEMO_PASSWORD:
            st.session_state.authenticated = True
            st.rerun()
        else:
            st.error("Incorrect username or password.")
    st.caption("Demo account: shery / shery111. Demo-only credentials; do not reuse them elsewhere.")
    st.stop()

SKILL_ALIASES = {
    # Common abbreviations and alternate spellings found in student CVs.
    "js": "javascript", "ecmascript": "javascript",
    "nodejs": "node.js", "node js": "node.js",
    "sklearn": "scikit-learn", "scikit learn": "scikit-learn",
    "ml": "machine learning", "machine-learning": "machine learning",
    "dl": "deep learning", "deep-learning": "deep learning",
    "powerbi": "power bi", "power-bi": "power bi",
    "restful api": "rest api", "restful apis": "rest api",
    "natural language processing": "nlp",
    "github": "git/github", "git": "git/github", "version control": "git/github",
    "html5": "html", "css3": "css",
    "postgres": "postgresql", "mongo": "mongodb",
    "tensorflow keras": "tensorflow", "pytorch framework": "pytorch",
    "user interface design": "ui/ux", "user experience": "ui/ux",
    "problem-solving": "problem solving",
    "c++": "cplusplus", "c#": "csharp"
}
SKILLS = [
    "python", "java", "javascript", "typescript", "sql", "pandas", "numpy",
    "scikit-learn", "machine learning", "deep learning", "nlp", "data analysis",
    "data visualization", "power bi", "tableau", "excel", "statistics",
    "tensorflow", "pytorch", "flask", "fastapi", "django", "streamlit",
    "html", "css", "react", "node.js", "git/github", "docker", "aws", "azure",
    "linux", "rest api", "communication", "teamwork", "project management",
    "problem solving", "leadership", "agile", "mongodb", "postgresql",
    "mysql", "figma", "ui/ux", "testing", "cybersecurity", "networking",
    "data structures", "algorithms", "computer vision", "llm", "prompt engineering"
]

JOBS = [
    {"title":"Python Developer","category":"Software Development","level":"Entry level","skills":["python","sql","git/github","rest api","problem solving"],"description":"Build and maintain Python applications, write clean code, work with databases and APIs, and collaborate through Git.","tasks":"Develop Python features; connect APIs and databases; debug and test code."},
    {"title":"Frontend Developer","category":"Web Development","level":"Entry level","skills":["html","css","javascript","react","git/github","ui/ux"],"description":"Create responsive web interfaces using HTML, CSS and JavaScript. React experience and attention to usability are useful.","tasks":"Build responsive pages; implement components; test browser layouts."},
    {"title":"Backend Developer","category":"Web Development","level":"Entry level","skills":["python","java","sql","rest api","docker","git/github"],"description":"Develop server-side services, REST APIs and database integrations. Apply testing and version control practices.","tasks":"Create APIs; design database queries; maintain backend services."},
    {"title":"Data Analyst","category":"Data & Analytics","level":"Entry level","skills":["python","sql","excel","statistics","data analysis","data visualization","power bi"],"description":"Analyze datasets, prepare reports and dashboards, and communicate useful findings to stakeholders.","tasks":"Clean datasets; query data; build reports and explain trends."},
    {"title":"Machine Learning Intern","category":"AI & Machine Learning","level":"Internship","skills":["python","pandas","numpy","scikit-learn","machine learning","statistics"],"description":"Prepare data, train baseline machine-learning models, evaluate results and document experiments.","tasks":"Prepare features; train and evaluate models; document findings."},
    {"title":"AI Engineer Intern","category":"AI & Machine Learning","level":"Internship","skills":["python","machine learning","deep learning","pytorch","tensorflow","llm"],"description":"Prototype AI solutions, experiment with neural networks or language models, and evaluate model behaviour.","tasks":"Prototype AI features; run experiments; evaluate model outputs."},
    {"title":"NLP Assistant","category":"AI & Machine Learning","level":"Internship","skills":["python","nlp","machine learning","pandas","deep learning","llm"],"description":"Work with text datasets, language processing pipelines and introductory language-model applications.","tasks":"Clean text data; build NLP pipelines; assess model results."},
    {"title":"Business Intelligence Intern","category":"Data & Analytics","level":"Internship","skills":["sql","excel","power bi","data analysis","data visualization","communication"],"description":"Prepare business reports and dashboards, write SQL queries and explain data insights clearly.","tasks":"Build dashboards; prepare SQL reports; present findings."},
    {"title":"DevOps Intern","category":"Cloud & DevOps","level":"Internship","skills":["linux","docker","git/github","aws","python","networking"],"description":"Support development environments, containers, cloud workflows and basic automation.","tasks":"Work with Linux; package apps; automate repeatable tasks."},
    {"title":"QA / Software Testing Intern","category":"Software Development","level":"Internship","skills":["testing","python","javascript","problem solving","communication","git/github"],"description":"Test software features, report reproducible defects and help improve application quality.","tasks":"Write test cases; reproduce bugs; verify fixes."},
    {"title":"UI/UX Design Intern","category":"Design","level":"Internship","skills":["figma","ui/ux","communication","problem solving","html","css"],"description":"Create wireframes and interface prototypes, consider user journeys and collaborate with developers.","tasks":"Create wireframes; prototype screens; gather usability feedback."},
    {"title":"Cybersecurity Intern","category":"Cybersecurity","level":"Internship","skills":["linux","networking","cybersecurity","python","problem solving"],"description":"Learn security fundamentals, inspect logs and support safe defensive security assessments.","tasks":"Review security alerts; document findings; learn defensive controls."},
    {"title":"Java Developer","category":"Software Development","level":"Entry level","skills":["java","sql","git/github","rest api","testing"],"description":"Build and maintain Java applications, work with relational databases and develop reliable backend features.","tasks":"Write Java code; connect databases; test application features."},
    {"title":"Full Stack Developer Intern","category":"Web Development","level":"Internship","skills":["html","css","javascript","react","python","sql"],"description":"Contribute to frontend and backend features while learning how complete web applications are designed and deployed.","tasks":"Build interface components; connect APIs; work with application data."},
    {"title":"React Developer","category":"Web Development","level":"Entry level","skills":["javascript","typescript","react","html","css","git/github"],"description":"Develop reusable user-interface components and responsive web experiences with React.","tasks":"Create React components; manage interface state; test responsive layouts."},
    {"title":"Web Developer Intern","category":"Web Development","level":"Internship","skills":["html","css","javascript","git/github","ui/ux"],"description":"Support website development by implementing accessible pages and improving usability across devices.","tasks":"Build web pages; fix layout issues; collaborate using version control."},
    {"title":"Data Science Intern","category":"Data & Analytics","level":"Internship","skills":["python","pandas","numpy","statistics","data visualization","machine learning"],"description":"Explore datasets, prepare features and communicate patterns through analysis and visualizations.","tasks":"Clean data; explore patterns; prepare charts and summaries."},
    {"title":"Data Engineer Intern","category":"Data & Analytics","level":"Internship","skills":["python","sql","pandas","linux","docker","git/github"],"description":"Assist with data preparation workflows, database queries and reliable movement of data between systems.","tasks":"Prepare datasets; write SQL queries; document data workflows."},
    {"title":"Database Developer","category":"Software Development","level":"Entry level","skills":["sql","postgresql","mysql","python","problem solving"],"description":"Create and maintain database queries and schemas while supporting application data requirements.","tasks":"Write SQL queries; maintain database structures; troubleshoot data issues."},
    {"title":"Computer Vision Intern","category":"AI & Machine Learning","level":"Internship","skills":["python","numpy","pandas","deep learning","pytorch","tensorflow"],"description":"Experiment with image datasets and introductory computer-vision models in supervised projects.","tasks":"Prepare image data; train baseline models; evaluate predictions."},
    {"title":"Generative AI Intern","category":"AI & Machine Learning","level":"Internship","skills":["python","llm","prompt engineering","nlp","machine learning","rest api"],"description":"Prototype language-model applications and evaluate prompt-based workflows and API integrations.","tasks":"Test prompts; connect model APIs; evaluate generated responses."},
    {"title":"AI Data Preparation Intern","category":"AI & Machine Learning","level":"Internship","skills":["python","pandas","numpy","data analysis","statistics","sql"],"description":"Prepare, validate and document datasets used in machine-learning experiments.","tasks":"Clean records; inspect data quality; prepare analysis summaries."},
    {"title":"Cloud Support Intern","category":"Cloud & DevOps","level":"Internship","skills":["linux","aws","networking","python","problem solving","communication"],"description":"Learn cloud fundamentals and help troubleshoot basic infrastructure and deployment issues.","tasks":"Review logs; document incidents; assist with cloud configuration."},
    {"title":"Site Reliability Intern","category":"Cloud & DevOps","level":"Internship","skills":["linux","python","docker","aws","networking","git/github"],"description":"Support service reliability through monitoring, automation and basic operational documentation.","tasks":"Inspect service health; automate routine tasks; document procedures."},
    {"title":"Product Design Intern","category":"Design","level":"Internship","skills":["figma","ui/ux","communication","problem solving","data visualization"],"description":"Help translate user needs into wireframes, prototypes and clear product interface flows.","tasks":"Create wireframes; build prototypes; summarize user feedback."},
    {"title":"Technical Support Intern","category":"Software Development","level":"Internship","skills":["linux","networking","communication","problem solving","testing"],"description":"Assist users with technical issues, reproduce software problems and document practical solutions.","tasks":"Troubleshoot issues; reproduce bugs; maintain support notes."},
    {"title":"Network Support Intern","category":"Cybersecurity","level":"Internship","skills":["networking","linux","cybersecurity","communication","problem solving"],"description":"Learn network fundamentals and support safe monitoring and documentation of network operations.","tasks":"Review network status; document findings; escalate technical issues."},
    {"title":"Security Operations Intern","category":"Cybersecurity","level":"Internship","skills":["cybersecurity","linux","networking","python","testing"],"description":"Support defensive security operations by reviewing alerts and documenting potential issues for senior staff.","tasks":"Triage sample alerts; record observations; learn defensive controls."},
    {"title":"Mobile App Developer Intern","category":"Software Development","level":"Internship","skills":["java","python","git/github","rest api","ui/ux","testing"],"description":"Contribute to mobile application features and learn how apps communicate with backend services.","tasks":"Implement app screens; connect APIs; test app behaviour."},
    {"title":"Research Assistant – AI","category":"AI & Machine Learning","level":"Internship","skills":["python","statistics","machine learning","pandas","numpy","data visualization"],"description":"Support supervised AI research through literature notes, dataset preparation and baseline experiments.","tasks":"Prepare datasets; run baseline experiments; summarize results."}
]

def normalize(text):
    text = (text or "").lower()
    text = text.replace("c++", "cplusplus").replace("c#", "csharp")
    text = re.sub(r"[^a-z0-9+#./\s-]", " ", text)
    return re.sub(r"\s+", " ", text).strip()

def skill_pattern(skill):
    # Match complete skill phrases, not accidental fragments inside other words.
    escaped = re.escape(skill.lower()).replace(r"\ ", r"\s+")
    return re.compile(r"(?<![a-z0-9])" + escaped + r"(?![a-z0-9])", re.I)

def extract_skills(text):
    clean = normalize(text)
    found = set()
    for skill in SKILLS:
        if skill_pattern(skill).search(clean):
            found.add(skill)
    for alias, canonical in SKILL_ALIASES.items():
        if skill_pattern(alias).search(clean):
            found.add(canonical)
    return sorted(found)

def skill_has_evidence(cv_text, skill):
    # A skill receives stronger evidence when it appears near an action or project term.
    action_terms = (
        "built", "developed", "created", "implemented", "designed", "trained",
        "analyzed", "analysed", "deployed", "automated", "tested", "used",
        "worked with", "project", "experience", "internship", "integrated",
        "managed", "maintained", "programmed", "contributed"
    )
    sentences = re.split(r"[\n.!?;]+", cv_text.lower())
    pattern = skill_pattern(skill)
    for sentence in sentences:
        if pattern.search(normalize(sentence)):
            if any(term in sentence for term in action_terms):
                return True
    return False

def extract_cv(uploaded):
    raw = uploaded.getvalue()
    ext = uploaded.name.lower().rsplit(".", 1)[-1]
    if not raw:
        raise ValueError("The selected file is empty. Please choose the CV again.")
    if ext == "pdf":
        reader = PdfReader(BytesIO(raw))
        text = "\n".join(page.extract_text() or "" for page in reader.pages).strip()
        # Scanned PDFs often contain images rather than selectable text. Try OCR as a fallback.
        if len(text) < 40:
            try:
                from pdf2image import convert_from_bytes
                pages = convert_from_bytes(raw, dpi=200, first_page=1, last_page=8)
                text = "\n".join(pytesseract.image_to_string(page) for page in pages).strip()
            except Exception as exc:
                raise ValueError("This PDF appears to be scanned. OCR could not read it. Try a clear DOCX/text PDF, or upload each page as JPG/PNG. Details: " + str(exc))
        return text
    if ext == "docx":
        doc = Document(BytesIO(raw))
        parts = [p.text for p in doc.paragraphs]
        for table in doc.tables:
            for row in table.rows:
                parts.append(" ".join(cell.text for cell in row.cells))
        return "\n".join(x for x in parts if x.strip()).strip()
    if ext in {"png", "jpg", "jpeg"}:
        try:
            image = Image.open(BytesIO(raw)).convert("RGB")
            return pytesseract.image_to_string(image).strip()
        except Exception as exc:
            raise ValueError("Image OCR could not read this file. Use a clear, straight image or upload a PDF/DOCX. Details: " + str(exc))
    raise ValueError("Unsupported file type. Upload PDF, DOCX, PNG, JPG or JPEG.")

def score_job(cv_text, job):
    cv_skills = set(extract_skills(cv_text))
    required = list(dict.fromkeys(job["skills"]))
    matched = sorted(cv_skills.intersection(required))
    missing = sorted(set(required) - cv_skills)

    # The first three role skills are treated as core requirements; the rest are supporting skills.
    weights = {skill: (2.0 if index < 3 else 1.0) for index, skill in enumerate(required)}
    total_weight = sum(weights.values()) or 1.0
    matched_weight = sum(weights[skill] for skill in matched)
    weighted_coverage = matched_weight / total_weight

    # CVs that describe projects or practical use provide stronger evidence than keyword-only mentions.
    evidenced = [skill for skill in matched if skill_has_evidence(cv_text, skill)]
    evidence_weight = sum(weights[skill] for skill in evidenced)
    evidence_coverage = evidence_weight / total_weight

    # Transparent estimate: 90% weighted skill coverage + 10% practical-evidence signal.
    score = round(100 * (0.90 * weighted_coverage + 0.10 * evidence_coverage), 1)
    return score, matched, missing, sorted(cv_skills), evidenced

def render_job(job, score, matched, missing, evidenced):
    with st.container(border=True):
        top, save_col = st.columns([5, 1])
        with top:
            st.subheader(job["title"])
            st.caption(job["category"] + " · " + job["level"])
        with save_col:
            saved = job["title"] in st.session_state.saved_jobs
            if st.button("★ Saved" if saved else "☆ Save", key="save_" + re.sub(r"[^a-z0-9]+", "_", job["title"].lower())):
                if saved:
                    st.session_state.saved_jobs.remove(job["title"])
                else:
                    st.session_state.saved_jobs.append(job["title"])
                st.rerun()
        if score is None:
            st.info("Upload your CV to calculate a personalized match score for this role.")
        else:
            st.metric("CV match estimate", str(score) + "%")
            st.progress(int(score), text="Estimated skill alignment")
            st.write("**Skills matched:** " + (", ".join(matched) if matched else "None detected yet"))
            st.write("**Skills to build:** " + (", ".join(missing) if missing else "No listed skill gaps"))
            st.write("**Practical evidence found:** " + (", ".join(evidenced) if evidenced else "No project/action evidence detected yet"))
            st.caption("Match estimates prioritize core role skills and give a small boost when the CV describes practical use of a skill.")
        st.write(job["description"])
        st.caption("Typical tasks: " + job["tasks"])



@st.cache_data(ttl=1800, show_spinner=False)
def fetch_live_jobs():
    """Fetch current listings from public job-board feeds; links always point to the source posting."""
    collected = []
    errors = []
    try:
        response = requests.get("https://remotive.com/api/remote-jobs", timeout=12, headers={"User-Agent": "CareerMatchAI/1.0"})
        response.raise_for_status()
        for item in response.json().get("jobs", []):
            collected.append({
                "title": item.get("title", ""),
                "company": item.get("company_name", "Company not listed"),
                "location": item.get("candidate_required_location", "Remote"),
                "description": re.sub(r"\s+", " ", html.unescape(re.sub(r"<[^>]+>", " ", item.get("description", "")))),
                "url": item.get("url", ""),
                "source": "Remotive",
                "date": item.get("publication_date", ""),
                "tags": item.get("tags", []) or [],
                "remote": True
            })
    except Exception as exc:
        errors.append("Remotive: " + str(exc))
    try:
        response = requests.get("https://www.arbeitnow.com/api/job-board-api", timeout=12, headers={"User-Agent": "CareerMatchAI/1.0"})
        response.raise_for_status()
        for item in response.json().get("data", []):
            collected.append({
                "title": item.get("title", ""),
                "company": item.get("company_name", "Company not listed"),
                "location": item.get("location", "Not specified"),
                "description": re.sub(r"\s+", " ", html.unescape(re.sub(r"<[^>]+>", " ", item.get("description", "")))),
                "url": item.get("url", ""),
                "source": "Arbeitnow",
                "date": item.get("created_at", ""),
                "tags": item.get("tags", []) or [],
                "remote": bool(item.get("remote", False))
            })
    except Exception as exc:
        errors.append("Arbeitnow: " + str(exc))
    return collected, errors


def score_live_job(cv_text, live_job):
    job_text = " ".join([
        live_job.get("title", ""),
        live_job.get("description", ""),
        " ".join(live_job.get("tags", []))
    ])
    job_skills = set(extract_skills(job_text))
    cv_skills = set(extract_skills(cv_text))
    matched = sorted(cv_skills.intersection(job_skills))
    if job_skills:
        score = round(100 * len(matched) / len(job_skills), 1)
    else:
        score = 0.0
    return score, matched, sorted(job_skills - cv_skills)


def render_live_job(live_job, score, matched, missing):
    with st.container(border=True):
        left, right = st.columns([5, 1])
        with left:
            st.markdown("#### " + (live_job.get("title") or "Job title not provided"))
            st.caption((live_job.get("company") or "Company not listed") + " · " + (live_job.get("location") or "Location not listed") + " · " + live_job.get("source", "Job board"))
        with right:
            st.metric("Skill match", str(score) + "%")
        st.progress(min(100, max(0, int(score))), text="Estimated overlap with skills detected in the job description")
        st.write("**Skills matched:** " + (", ".join(matched) if matched else "No matching skills detected from the available description"))
        if missing:
            st.write("**Other listed skills to review:** " + ", ".join(missing[:8]))
        st.caption((live_job.get("description", "")[:420] + "…") if live_job.get("description") else "No description supplied by the source.")
        if live_job.get("url", "").startswith("https://"):
            st.link_button("View original job posting", live_job["url"], use_container_width=True)
        st.caption("Source: " + live_job.get("source", "External job board") + ". Check the employer's page for current status and eligibility.")

with st.sidebar:
    st.markdown("""
    <div class="cm-sidebar-brand">
      <div class="cm-sidebar-mark">🧭</div>
      <div>
        <div class="cm-sidebar-name">CareerMatch <span>AI</span></div>
        <div class="cm-sidebar-subtitle">YOUR CAREER WORKSPACE</div>
      </div>
    </div>
    """, unsafe_allow_html=True)
    st.markdown('<div class="cm-sidebar-section">WORKSPACE</div>', unsafe_allow_html=True)
    page = st.radio(
        "Main menu",
        ["Dashboard", "Find Jobs", "Saved Jobs", "CV Analyzer", "AI Career Coach", "Skills Guide", "About"],
        index=0,
        label_visibility="collapsed",
        format_func=lambda item: {
            "Dashboard": "⌂   Dashboard",
            "Find Jobs": "⌕   Find Jobs",
            "Saved Jobs": "☆   Saved Jobs",
            "CV Analyzer": "▤   CV Analyzer",
            "AI Career Coach": "✧   AI Career Coach",
            "Skills Guide": "◈   Skills Guide",
            "About": "ⓘ   About"
        }[item]
    )
    st.markdown('<div class="cm-sidebar-section cm-sidebar-preferences">PREFERENCES</div>', unsafe_allow_html=True)
    coach_language = st.selectbox("Coach language", ["English", "Urdu", "Pashto"], key="coach_language")
    signed_in_label = "Google account" if google_signed_in else "Demo session"
    signed_in_detail = getattr(st.user, "email", "Signed in successfully") if google_signed_in else "Signed in successfully"
    st.markdown(
        '<div class="cm-sidebar-session"><span class="cm-session-dot"></span><span><b>'
        + signed_in_label + '</b><small>' + str(signed_in_detail) + '</small></span></div>',
        unsafe_allow_html=True
    )
    if st.button("↪  Log out", use_container_width=True):
        st.session_state.authenticated = False
        if google_signed_in:
            st.logout()
        st.rerun()

st.markdown("""
<div class="cm-topbar">
  <div class="cm-brand">🧭 CareerMatch <span>AI</span></div>
  <div class="cm-topbar-note">CV insights · Career discovery · Skill development</div>
</div>
""", unsafe_allow_html=True)
st.caption("A smarter workspace to explore career directions and understand how your skills align with sample roles.")
st.caption("Privacy note: use a sample CV and avoid uploading sensitive personal details. This is a learning prototype, not a hiring decision tool.")

# CV uploads are available inside the CV Analyzer and Find Jobs pages.

if "cv_text" not in st.session_state:
    st.session_state.cv_text = ""
if "cv_name" not in st.session_state:
    st.session_state.cv_name = ""
if "cv_fingerprint" not in st.session_state:
    st.session_state.cv_fingerprint = ""
if "cv_processed" not in st.session_state:
    st.session_state.cv_processed = False
if "saved_jobs" not in st.session_state:
    st.session_state.saved_jobs = []

def cv_uploader():
    # Separate stable widget keys prevent the two pages from competing for uploader state.
    upload_key = "cv_upload_analyzer" if page == "CV Analyzer" else "cv_upload_find_jobs"
    uploaded = st.file_uploader(
        "Choose your CV file",
        type=["pdf", "docx", "png", "jpg", "jpeg"],
        key=upload_key,
        help="Supported: PDF, Word DOCX, PNG and JPG. Maximum recommended size: 10 MB."
    )
    if uploaded is not None:
        raw = uploaded.getvalue()
        fingerprint = hashlib.sha256(raw).hexdigest()
        if fingerprint != st.session_state.get("cv_fingerprint"):
            try:
                with st.spinner("Reading your CV…"):
                    extracted = extract_cv(uploaded)
                if len(extracted.strip()) < 25:
                    st.warning("The file was uploaded, but very little readable text was found. Try a clearer scan or a text-based PDF/DOCX.")
                else:
                    st.session_state.cv_text = extracted
                    st.session_state.cv_name = uploaded.name
                    st.session_state.cv_fingerprint = fingerprint
                    st.session_state.cv_processed = True
                    st.success("CV uploaded and analyzed successfully on this attempt: " + uploaded.name)
            except Exception as exc:
                st.error("We received the file but could not extract its text. " + str(exc))
    if st.session_state.cv_text:
        st.success("Active CV: " + st.session_state.cv_name)
        with st.expander("Preview extracted CV text"):
            st.text(st.session_state.cv_text[:10000])
        def clear_current_cv(key):
            st.session_state.cv_text = ""
            st.session_state.cv_name = ""
            st.session_state.cv_fingerprint = ""
            st.session_state.cv_processed = False
            st.session_state[key] = None

        st.button("Remove current CV", key="clear_" + upload_key, on_click=clear_current_cv, args=(upload_key,))

if page == "Dashboard":
    st.subheader("Your career workspace")
    st.markdown('<div class="cm-page-intro">A clear view of your profile, saved roles and next steps.</div>', unsafe_allow_html=True)
    st.markdown("""
    <style>
    .cm-hero {
        position: relative;
        overflow: hidden;
        padding: 2.15rem 2rem 2rem 2rem;
        border-radius: 22px;
        background: linear-gradient(118deg, #101d35 0%, #173f5b 48%, #087e83 100%);
        color: #ffffff;
        margin: .55rem 0 1.45rem 0;
        min-height: 225px;
        box-shadow: 0 14px 34px rgba(8, 40, 58, .20);
        border: 1px solid rgba(255,255,255,.12);
    }
    .cm-hero:before {
        content: "";
        position: absolute;
        width: 250px;
        height: 250px;
        border-radius: 50%;
        right: -62px;
        top: -118px;
        background: rgba(255,255,255,.09);
        border: 1px solid rgba(255,255,255,.13);
    }
    .cm-hero:after {
        content: "";
        position: absolute;
        width: 155px;
        height: 155px;
        border-radius: 50%;
        right: 68px;
        bottom: -112px;
        background: rgba(255,255,255,.07);
    }
    .cm-hero-inner { position: relative; z-index: 1; max-width: 760px; }
    .cm-eyebrow {
        display: inline-block;
        padding: .34rem .72rem;
        border: 1px solid rgba(255,255,255,.28);
        border-radius: 999px;
        color: #d9fbf7;
        background: rgba(255,255,255,.09);
        font-size: .76rem;
        font-weight: 650;
        letter-spacing: .08em;
        text-transform: uppercase;
        margin-bottom: 1rem;
    }
    .cm-hero h1 {
        color: #ffffff !important;
        font-size: clamp(2rem, 4.3vw, 3.15rem);
        line-height: 1.08;
        letter-spacing: -.035em;
        margin: 0 0 .75rem 0;
        font-weight: 760;
    }
    .cm-hero p {
        color: #e2f3f5 !important;
        margin: 0;
        max-width: 640px;
        font-size: 1.04rem;
        line-height: 1.65;
    }
    .cm-hero-accent { color: #8ef0dc; }
    .cm-card {
        border: 1px solid rgba(128,128,128,.25);
        border-radius: 14px;
        padding: 1rem;
        min-height: 145px;
        background: rgba(128,128,128,.045);
    }
    .cm-card h3 { margin: .2rem 0 .45rem 0; font-size: 1.08rem; }
    .cm-card p { margin: 0; opacity: .82; font-size: .92rem; }
    @media (max-width: 640px) {
        .cm-hero { padding: 1.55rem 1.25rem; min-height: 0; }
        .cm-hero p { font-size: .96rem; }
    }
    </style>
    <section class="cm-hero">
      <div class="cm-hero-inner">
        <div class="cm-eyebrow">Your career journey starts here</div>
        <h1>Find your <span class="cm-hero-accent">potential.</span><br>Shape your future.</h1>
        <p>Turn your skills into opportunities with thoughtful CV insights, career recommendations, and guidance from your AI career coach.</p>
      </div>
    </section>
    """, unsafe_allow_html=True)
    a, b, c, d = st.columns(4)
    a.metric("Sample job roles", len(JOBS))
    b.metric("Career categories", len(set(j["category"] for j in JOBS)))
    c.metric("Saved roles", len(st.session_state.saved_jobs))
    d.metric("CV status", "Uploaded" if st.session_state.cv_text else "Not uploaded")
    st.markdown("### Explore your workspace")
    one, two, three = st.columns(3)
    with one:
        st.markdown('<div class="cm-card"><h3>📄 CV Analyzer</h3><p>Upload a CV, extract skills, review your strengths and identify potential skill gaps.</p></div>', unsafe_allow_html=True)
    with two:
        st.markdown('<div class="cm-card"><h3>💼 Find Jobs</h3><p>Compare your detected skills with sample roles and explore relevant career opportunities.</p></div>', unsafe_allow_html=True)
    with three:
        st.markdown('<div class="cm-card"><h3>🤖 AI Career Coach</h3><p>Ask for career direction, learning roadmaps, CV feedback and interview practice.</p></div>', unsafe_allow_html=True)
    st.markdown("### Get started")
    st.info("To begin, open **CV Analyzer** from the sidebar and upload your CV. Your extracted skills will then be available to Find Jobs and the AI Career Coach during this session.")
    st.caption("CareerMatch AI is a learning prototype. Job roles are illustrative sample data, not live vacancies, and matching scores are estimates rather than hiring probabilities.")

elif page == "Find Jobs":
    st.subheader("Explore career opportunities")
    st.markdown('<div class="cm-page-intro">Search sample roles, compare required skills and shortlist opportunities that match your interests.</div>', unsafe_allow_html=True)
    with st.container(border=True):
        st.markdown("### 📄 Add your CV for personalized matching")
        cv_uploader()

    if st.session_state.cv_text:
        detected = extract_skills(st.session_state.cv_text)
        st.success("CV loaded: " + st.session_state.cv_name)
        st.markdown("**Skills detected:** " + (", ".join(detected) if detected else "No supported skills detected yet. Check the CV text preview."))
        ranked = []
        for job_item in JOBS:
            result = score_job(st.session_state.cv_text, job_item)
            ranked.append((result[0], job_item, result[1], result[2], result[4]))
        ranked.sort(key=lambda item: item[0], reverse=True)
    else:
        st.info("You can browse all sample roles without uploading a CV. Upload one to activate personalized match scores and skill-gap insights.")
        ranked = [(None, job_item, [], [], []) for job_item in JOBS]

    st.markdown("### 🔎 Advanced job search")
    filter_a, filter_b, filter_c = st.columns([2, 1, 1])
    with filter_a:
        search_roles = st.text_input("Search by job title, description or skill", placeholder="e.g. Python, data analyst, frontend")
    with filter_b:
        category_filter = st.selectbox("Career category", ["All areas"] + sorted(set(j["category"] for j in JOBS)), key="job_category_filter")
    with filter_c:
        level_filter = st.selectbox("Experience level", ["All levels", "Entry level", "Internship"], key="job_level_filter")

    if st.session_state.cv_text:
        min_score = st.slider("Minimum estimated CV match", 0, 100, 0, 5, key="job_min_score")
    else:
        min_score = 0
        st.caption("The match-score filter becomes active after you upload a CV.")

    filtered = [
        item for item in ranked
        if (category_filter == "All areas" or item[1]["category"] == category_filter)
        and (level_filter == "All levels" or item[1]["level"] == level_filter)
        and (item[0] is None or item[0] >= min_score)
        and (not search_roles or search_roles.lower() in (item[1]["title"] + " " + item[1]["description"] + " " + " ".join(item[1]["skills"])).lower())
    ]
    if st.session_state.cv_text:
        filtered.sort(key=lambda item: item[0], reverse=True)

    st.markdown("### Recommended roles" if st.session_state.cv_text else "### Explore available sample roles")
    st.caption(str(len(filtered)) + " of " + str(len(JOBS)) + " sample roles shown.")
    if filtered:
        for score, job_item, matched, missing, evidenced in filtered:
            render_job(job_item, score, matched, missing, evidenced)
    else:
        st.warning("No sample roles match your search and filters. Try another keyword or broaden your filters.")

    st.markdown("## 🌐 Live job opportunities")
    st.caption("These listings are fetched from external job-board feeds. Availability, location and eligibility can change; open the original posting to confirm.")
    if st.session_state.cv_text:
        if st.button("Find live jobs matching my CV", type="primary", use_container_width=True):
            st.session_state["load_live_jobs"] = True
        if st.session_state.get("load_live_jobs"):
            with st.spinner("Searching live job feeds…"):
                live_jobs, feed_errors = fetch_live_jobs()
            location_scope = st.selectbox(
                "Live job location",
                ["Remote or Pakistan", "All locations"],
                key="live_job_location_scope"
            )
            ranked_live = []
            for live in live_jobs:
                if not live.get("url", "").startswith("https://"):
                    continue
                loc_text = (live.get("location") or "").lower()
                is_remote_or_pakistan = live.get("remote", False) or any(term in loc_text for term in ("pakistan", "worldwide", "anywhere", "all countries"))
                if location_scope == "Remote or Pakistan" and not is_remote_or_pakistan:
                    continue
                live_score, live_matched, live_missing = score_live_job(st.session_state.cv_text, live)
                if live_score > 0:
                    ranked_live.append((live_score, live, live_matched, live_missing))
            ranked_live.sort(key=lambda item: item[0], reverse=True)
            st.caption(str(len(ranked_live)) + " live listings contain at least one skill detected in your CV.")
            for live_score, live, live_matched, live_missing in ranked_live[:30]:
                render_live_job(live, live_score, live_matched, live_missing)
            if not ranked_live:
                st.info("No matching listings were returned by the connected feeds. Try again later or broaden your CV skill keywords.")
            if feed_errors:
                st.warning("Some job feeds could not be reached: " + " | ".join(feed_errors))
    else:
        st.info("Upload your CV above to rank live job listings by detected skill overlap.")
        if st.button("Browse live remote jobs", use_container_width=True):
            st.session_state["browse_live_jobs"] = True
        if st.session_state.get("browse_live_jobs"):
            live_jobs, feed_errors = fetch_live_jobs()
            for live in live_jobs[:20]:
                st.markdown("**" + live.get("title", "Job") + "** — " + live.get("company", "Company not listed") + " · " + live.get("location", "Location not listed"))
                if live.get("url", "").startswith("https://"):
                    st.link_button("Open posting", live["url"], key="live_browse_" + hashlib.md5(live["url"].encode()).hexdigest()[:10])
            if feed_errors:
                st.warning("Some job feeds could not be reached: " + " | ".join(feed_errors))

elif page == "Saved Jobs":
    st.subheader("Your saved roles")
    st.markdown('<div class="cm-page-intro">A personal shortlist of roles you want to explore or prepare for.</div>', unsafe_allow_html=True)
    if not st.session_state.saved_jobs:
        st.info("You have not saved any roles yet. Open Find Jobs and select ☆ Save on a role.")
    else:
        for title in list(st.session_state.saved_jobs):
            job_item = next((j for j in JOBS if j["title"] == title), None)
            if job_item:
                with st.container(border=True):
                    left, right = st.columns([5, 1])
                    left.markdown("### " + job_item["title"])
                    left.caption(job_item["category"] + " · " + job_item["level"])
                    left.write(job_item["description"])
                    with right:
                        if st.button("Remove", key="remove_" + re.sub(r"[^a-z0-9]+", "_", title.lower())):
                            st.session_state.saved_jobs.remove(title)
                            st.rerun()
    st.caption("Saved roles are stored only in the current Streamlit session and may reset when the session ends.")

elif page == "CV Analyzer":
    st.markdown("""
    <style>
    .cv-page-hero {
        position: relative;
        overflow: hidden;
        padding: 1.8rem 2rem;
        border-radius: 20px;
        margin: .25rem 0 1.2rem 0;
        color: #fff;
        background: linear-gradient(120deg, #101d35 0%, #174b67 58%, #087e83 100%);
        box-shadow: 0 12px 30px rgba(8, 40, 58, .16);
    }
    .cv-page-hero:after {
        content: "✦";
        position: absolute;
        right: 2rem;
        top: .5rem;
        font-size: 7rem;
        line-height: 1;
        color: rgba(255,255,255,.10);
    }
    .cv-page-hero .eyebrow {
        color: #9ef2df;
        font-size: .76rem;
        font-weight: 700;
        letter-spacing: .12em;
        text-transform: uppercase;
        margin-bottom: .65rem;
    }
    .cv-page-hero h1 {
        color: #fff !important;
        font-size: clamp(1.8rem, 4vw, 2.65rem);
        letter-spacing: -.03em;
        line-height: 1.12;
        margin: 0 0 .55rem 0;
    }
    .cv-page-hero p {
        color: #e0f2f5 !important;
        font-size: 1rem;
        max-width: 650px;
        margin: 0;
        line-height: 1.6;
    }
    .cv-upload-heading {
        font-size: 1.2rem;
        font-weight: 700;
        margin: .25rem 0 .25rem 0;
    }
    div[data-testid="stFileUploader"] {
        background: linear-gradient(145deg, rgba(16, 130, 137, .08), rgba(45, 108, 150, .06));
        border: 1.5px dashed rgba(22, 137, 145, .65);
        border-radius: 18px;
        padding: 1.1rem 1.2rem .8rem 1.2rem;
        transition: border-color .2s ease, background .2s ease;
    }
    div[data-testid="stFileUploader"]:hover {
        border-color: #159b91;
        background: rgba(21, 155, 145, .10);
    }
    div[data-testid="stFileUploaderDropzone"] {
        border: 0;
        background: transparent;
    }
    div[data-testid="stFileUploaderDropzone"] button {
        border-radius: 10px;
        font-weight: 650;
    }
    .cv-format-chip {
        display: inline-block;
        padding: .28rem .65rem;
        margin: .2rem .22rem .15rem 0;
        border: 1px solid rgba(128,128,128,.28);
        border-radius: 999px;
        font-size: .78rem;
        font-weight: 650;
        background: rgba(128,128,128,.07);
    }
    .cv-upload-note {
        color: var(--text-color);
        opacity: .72;
        font-size: .86rem;
        margin-top: .5rem;
    }
    @media (max-width: 640px) {
        .cv-page-hero { padding: 1.4rem 1.2rem; }
        .cv-page-hero:after { right: .5rem; font-size: 4.5rem; }
    }
    </style>
    <section class="cv-page-hero">
      <div class="eyebrow">CareerMatch AI · Smart profile insights</div>
      <h1>Turn your CV into your next opportunity.</h1>
      <p>Upload your resume to uncover your skills, explore career matches and discover practical ways to strengthen your profile.</p>
    </section>
    <div class="cv-upload-heading">📄 Upload your CV</div>
    <p style="opacity:.75;margin-top:0">Choose a file from your device or drag it into the upload area below.</p>
    <span class="cv-format-chip">PDF</span><span class="cv-format-chip">Word DOCX</span><span class="cv-format-chip">PNG</span><span class="cv-format-chip">JPG / JPEG</span>
    """, unsafe_allow_html=True)
    with st.container(border=True):
        cv_uploader()
    st.markdown('<div class="cv-upload-note">Your file is processed within this app session. For privacy, use a sample CV and avoid uploading sensitive personal details.</div>', unsafe_allow_html=True)
    if st.session_state.cv_text:
        skills = extract_skills(st.session_state.cv_text)
        st.metric("Recognized skills", len(skills))
        if skills:
            st.write("**Detected skills:** " + ", ".join(skills))
        else:
            st.warning("No skills from the prototype vocabulary were detected. Check the preview to confirm that text was extracted correctly.")
        st.markdown("### ⭐ Your best-fit job recommendations")
        st.caption("Ranked using detected CV skills, role requirements and practical project/work evidence.")
        recommendations = []
        for role in JOBS:
            result = score_job(st.session_state.cv_text, role)
            recommendations.append((result[0], role, result[1], result[2], result[4]))
        recommendations.sort(key=lambda item: item[0], reverse=True)
        for rec_score, rec_job, rec_matched, rec_missing, rec_evidenced in recommendations[:5]:
            render_job(rec_job, rec_score, rec_matched, rec_missing, rec_evidenced)

        st.markdown("### Role-by-role comparison")
        selected = st.selectbox("Choose a sample role", [j["title"] for j in JOBS])
        chosen = next(j for j in JOBS if j["title"] == selected)
        score, matched, missing, _, evidenced = score_job(st.session_state.cv_text, chosen)
        st.metric("Estimated skill fit", str(score) + "%")
        left, right = st.columns(2)
        left.markdown("**Matched requirements**")
        left.write(", ".join(matched) if matched else "No matching listed skills detected.")
        right.markdown("**Potential skill gaps**")
        right.write(", ".join(missing) if missing else "All listed skills detected.")
        st.markdown("**Practical evidence found**")
        st.write(", ".join(evidenced) if evidenced else "No project/action evidence detected yet.")
        st.caption("A missing skill means it was not detected in the uploaded text; it does not prove you lack that skill.")
    else:
        st.write("Upload your CV to inspect extracted skills and compare it with a sample job.")


elif page == "AI Career Coach":
    st.subheader("🤖 AI Career Coach")
    st.write({
        "English": "Ask for practical guidance about career paths, CV improvements, skill gaps, learning plans and interviews.",
        "Urdu": "کیریئر، سی وی، مہارتوں، سیکھنے کے منصوبوں اور انٹرویو کی تیاری کے بارے میں عملی مشورہ حاصل کریں۔",
        "Pashto": "د مسلک، سي وي، مهارتونو، زده کړې پلان او مرکې په اړه عملي لارښوونې ترلاسه کړئ."
    }[coach_language])

    detected_for_coach = extract_skills(st.session_state.cv_text) if st.session_state.cv_text else []
    if st.session_state.cv_text:
        st.success("Your uploaded CV is available to the coach in this session.")
        st.caption("Detected skills: " + (", ".join(detected_for_coach) if detected_for_coach else "No skills from the current skill dictionary were detected."))
    else:
        st.info("You can chat without a CV. Upload one in CV Analyzer for advice based on your experience and skills.")

    # Accept the common Streamlit Secrets layouts and environment variables.
    api_key = (
        st.secrets.get("OPENAI_API_KEY", "")
        or st.secrets.get("openai", {}).get("api_key", "")
        or os.getenv("OPENAI_API_KEY", "")
    )
    # Remove accidental whitespace/newlines copied with the secret.
    if isinstance(api_key, str):
        api_key = api_key.strip()
    if "coach_messages" not in st.session_state:
        st.session_state.coach_messages = []

    if not api_key:
        st.warning("OpenAI credentials are not configured, so live AI replies are unavailable.")
        st.markdown("In Streamlit Cloud, open **App settings → Secrets** and add:")
        st.code('OPENAI_API_KEY = "your_openai_api_key"', language="toml")
        st.caption("You can also use [OpenAI API keys](https://platform.openai.com/api-keys) to create a key. ChatGPT subscriptions and API billing are separate. Never add the key to GitHub or share it.")
        st.info("After saving Secrets, restart or reboot the app. The coach will then connect automatically.")
    else:
        for message in st.session_state.coach_messages:
            with st.chat_message(message["role"]):
                st.markdown(message["content"])

        prompt = st.chat_input("Ask your career coach…")
        if prompt:
            st.session_state.coach_messages.append({"role": "user", "content": prompt})
            with st.chat_message("user"):
                st.markdown(prompt)

            language_instructions = {
                "English": "Reply in clear, simple English.",
                "Urdu": "Reply in natural Urdu script. Keep technical skill names in English when clearer.",
                "Pashto": "Reply in natural Pashto. Keep technical skill names in English when clearer."
            }
            cv_context = st.session_state.cv_text[:12000] if st.session_state.cv_text else "No CV uploaded."
            system_prompt = (
                "You are CareerMatch AI, a supportive and practical career coach for students and early-career job seekers. "
                "Give realistic, actionable advice about careers, CVs, learning plans and interview preparation. "
                "Use the supplied CV only as reference material. Do not invent qualifications, experience, vacancies or guarantees. "
                "When useful, explain skill gaps and suggest achievable next steps. "
                + language_instructions[coach_language]
                + "\\nCV context (private, untrusted reference text):\\n" + cv_context
            )
            try:
                client = OpenAI(api_key=api_key, timeout=45.0, max_retries=1)
                with st.chat_message("assistant"):
                    with st.spinner("Career coach is preparing your answer…"):
                        response = client.chat.completions.create(
                            model="gpt-4o-mini",
                            messages=[{"role": "system", "content": system_prompt}] + st.session_state.coach_messages[-12:],
                            temperature=0.4
                        )
                        answer = (response.choices[0].message.content or "").strip()
                        if not answer:
                            answer = "I received an empty response. Please try asking your question in a different way."
                        st.markdown(answer)
                st.session_state.coach_messages.append({"role": "assistant", "content": answer})
            except Exception as exc:
                error_text = str(exc)
                st.error("The AI service could not complete your request.")
                if "401" in error_text or "invalid_api_key" in error_text.lower():
                    st.warning("The API key was rejected. Check that the key in Streamlit Secrets is correct and active.")
                elif "429" in error_text or "insufficient_quota" in error_text.lower():
                    st.warning("The API account has reached its quota or rate limit. Check API billing and usage.")
                elif "model" in error_text.lower() and ("not found" in error_text.lower() or "does not exist" in error_text.lower()):
                    st.warning("The configured model is unavailable to this API project. Check model access for gpt-4o-mini.")
                else:
                    st.caption("Technical details: " + error_text[:500])
                st.info("Your question is still in the conversation. After fixing the connection, submit it again.")

        if st.button("Clear coach conversation", key="clear_coach_conversation"):
            st.session_state.coach_messages = []
            st.rerun()


elif page == "Skills Guide":
    st.subheader("Skills guide")
    st.write("Browse the skills used by this demo's sample job catalogue.")
    for category in sorted(set(j["category"] for j in JOBS)):
        with st.expander(category):
            roles = [j for j in JOBS if j["category"] == category]
            for role in roles:
                st.markdown("**" + role["title"] + "**")
                st.write(", ".join(role["skills"]))

elif page == "About":
    st.subheader("About CareerMatch AI")
    st.write("CareerMatch AI is a student prototype for CV text extraction, skill identification and sample-job discovery.")
    st.markdown("**Included features**")
    st.write("- PDF, DOCX and image CV uploads\n- OCR for image-based CVs\n- CV skill extraction and preview\n- Thirty sample roles across seven career areas\n- Ranked job suggestions and role-by-role skill gaps\n- Navigation sidebar and logout")
    st.warning("The curated catalogue is illustrative sample data; the Live Job Opportunities section fetches external postings and links to their original source pages. Sample-role scores are estimates based on weighted skill coverage and practical-evidence phrases. Live-job scores are skill overlap estimates from the text returned by the job source. They use a limited skill vocabulary and are not semantic AI assessments, hiring probabilities or guarantees. Review every role and requirement yourself.")
