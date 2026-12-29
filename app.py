import re
from io import BytesIO

import streamlit as st
from docx import Document
from pypdf import PdfReader
from PIL import Image
import pytesseract
from sklearn.feature_extraction.text import TfidfVectorizer
from sklearn.metrics.pairwise import cosine_similarity

st.set_page_config(page_title="CareerMatch AI", page_icon="🧭", layout="wide")

# DEMO-ONLY LOGIN. Credentials in a public repository are visible to everyone.
# Use Streamlit secrets plus a secure authentication provider for production.
DEMO_USERNAME = "shery"
DEMO_PASSWORD = "shery111"

if "authenticated" not in st.session_state:
    st.session_state.authenticated = False

if not st.session_state.authenticated:
    st.title("🔐 CareerMatch AI Login")
    st.write("Sign in to access the CV–Job Matching Assistant.")
    with st.form("login_form"):
        username = st.text_input("Username")
        password = st.text_input("Password", type="password")
        submitted = st.form_submit_button("Login", type="primary", use_container_width=True)

    if submitted:
        if username == DEMO_USERNAME and password == DEMO_PASSWORD:
            st.session_state.authenticated = True
            st.rerun()
        else:
            st.error("Incorrect username or password. Please try again.")

    st.caption("Demo account: username shery · password shery111")
    st.stop()

with st.sidebar:
    st.success("Logged in as shery")
    if st.button("Log out", use_container_width=True):
        st.session_state.authenticated = False
        st.rerun()


SKILLS = [
    "python", "java", "javascript", "typescript", "sql", "pandas", "numpy",
    "scikit-learn", "machine learning", "deep learning",
    "natural language processing", "nlp", "data analysis",
    "data visualization", "power bi", "tableau", "excel", "statistics",
    "tensorflow", "pytorch", "flask", "fastapi", "django", "streamlit",
    "html", "css", "react", "node.js", "git", "github", "docker", "aws",
    "azure", "linux", "rest api", "communication", "teamwork",
    "project management", "problem solving", "leadership", "agile"
]

ALIASES = {
    "js": "javascript",
    "nodejs": "node.js",
    "sklearn": "scikit-learn",
    "ml": "machine learning",
    "powerbi": "power bi",
    "restful api": "rest api",
}


def extract_pdf_text(file_bytes):
    reader = PdfReader(BytesIO(file_bytes))
    pages = [page.extract_text() or "" for page in reader.pages]
    return "\n".join(pages).strip()


def extract_docx_text(file_bytes):
    document = Document(BytesIO(file_bytes))
    parts = [paragraph.text for paragraph in document.paragraphs]
    for table in document.tables:
        for row in table.rows:
            parts.append(" ".join(cell.text for cell in row.cells))
    return "\n".join(part for part in parts if part.strip()).strip()


def extract_image_text(file_bytes):
    image = Image.open(BytesIO(file_bytes)).convert("RGB")
    return pytesseract.image_to_string(image).strip()


def extract_cv_file(uploaded_file):
    data = uploaded_file.getvalue()
    extension = uploaded_file.name.lower().rsplit(".", 1)[-1]
    if extension == "pdf":
        return extract_pdf_text(data)
    if extension == "docx":
        return extract_docx_text(data)
    if extension in {"png", "jpg", "jpeg"}:
        return extract_image_text(data)
    raise ValueError("Please upload a PDF, Word document (.docx), or image (PNG/JPG/JPEG).")


def normalize_text(text):
    text = text.lower()
    text = text.replace("c++", "cplusplus").replace("c#", "csharp")
    text = re.sub(r"[^a-z0-9+#.\\s-]", " ", text)
    return re.sub(r"\\s+", " ", text).strip()


def extract_skills(text):
    normalized = normalize_text(text)
    found = set()

    for skill in SKILLS:
        pattern = r"(?<![a-z0-9])" + re.escape(skill) + r"(?![a-z0-9])"
        if re.search(pattern, normalized):
            found.add(skill)

    for alias, canonical in ALIASES.items():
        pattern = r"(?<![a-z0-9])" + re.escape(alias) + r"(?![a-z0-9])"
        if re.search(pattern, normalized):
            found.add(canonical)

    return sorted(found)


def analyze(cv, job):
    cv_clean = normalize_text(cv)
    job_clean = normalize_text(job)

    vectorizer = TfidfVectorizer(
        stop_words="english",
        ngram_range=(1, 2),
        sublinear_tf=True
    )
    matrix = vectorizer.fit_transform([cv_clean, job_clean])
    similarity = float(cosine_similarity(matrix[0:1], matrix[1:2])[0, 0])

    cv_skills = set(extract_skills(cv))
    job_skills = set(extract_skills(job))
    matched = sorted(cv_skills & job_skills)
    missing = sorted(job_skills - cv_skills)

    coverage = len(matched) / len(job_skills) if job_skills else similarity
    score = 100 * (0.55 * similarity + 0.45 * coverage)

    return (
        round(score, 1),
        matched,
        missing,
        sorted(cv_skills),
        sorted(job_skills),
        round(similarity * 100, 1),
        round(coverage * 100, 1),
    )


st.title("🧭 CareerMatch AI")
st.subheader("Explainable CV–Job Matching Assistant")
st.write(
    "Upload your CV as a PDF, Word document, or image, or paste its text. "
    "Then compare it with a job description to identify matching skills and skill gaps."
)
st.info("Demo version: use fictional/sample CV text. Avoid uploading sensitive personal information.")

left, right = st.columns(2)

with left:
    st.markdown("#### Your CV")
    uploaded_cv = st.file_uploader(
        "Upload CV (PDF, Word .docx, or image)",
        type=["pdf", "docx", "png", "jpg", "jpeg"],
        help="Supports PDF, Word (.docx), and PNG/JPG/JPEG images. Image text is read with OCR; clear, well-lit images work best."
    )
    pasted_cv = st.text_area(
        "Or paste CV text",
        height=190,
        placeholder="Example: Python, SQL, pandas, machine learning, data analysis..."
    )

with right:
    st.markdown("#### Job description")
    job = st.text_area(
        "Paste job description",
        height=260,
        placeholder="Example: We need Python, SQL, pandas and data visualization..."
    )

cv = pasted_cv.strip()
if uploaded_cv is not None:
    try:
        extracted_cv = extract_cv_file(uploaded_cv)
        if extracted_cv:
            cv = extracted_cv
            st.success(f"CV text extracted from {uploaded_cv.name}.")
            with st.expander("Preview extracted CV text"):
                st.text(extracted_cv[:12000])
        else:
            st.warning(
                "No readable text was found in this file. For images, try a clearer, "
                "straight, well-lit picture; for scanned PDFs, use a text-based PDF or paste the CV text manually."
            )
            cv = ""
    except Exception as error:
        st.error(f"Could not read the uploaded CV: {error}")
        cv = ""

if st.button(
    "Analyze match",
    type="primary",
    use_container_width=True,
    disabled=not (cv.strip() and job.strip())
):
    try:
        score, matched, missing, cv_skills, job_skills, similarity, coverage = analyze(cv, job)

        st.divider()
        st.header("Matching results")
        a, b, c = st.columns(3)
        a.metric("Overall match", f"{score}%")
        b.metric("Matched skills", len(matched))
        c.metric("Skill gaps", len(missing))
        st.progress(min(100, max(0, int(score))))

        x, y = st.columns(2)
        with x:
            st.markdown("#### Matched skills")
            st.write(", ".join(matched) if matched else "No shared skills from the built-in skill list were detected.")
        with y:
            st.markdown("#### Skills to consider developing")
            st.write(", ".join(missing) if missing else "No missing skills from the built-in skill list were detected.")

        with st.expander("See detected skills"):
            st.markdown("**Skills detected in CV**")
            st.write(", ".join(cv_skills) if cv_skills else "No recognized skills found in the CV text.")
            st.markdown("**Skills detected in job description**")
            st.write(", ".join(job_skills) if job_skills else "No recognized skills found in the job description.")

        st.markdown("#### Score breakdown")
        st.write(f"Text similarity: {similarity}%")
        st.write(f"Skill coverage: {coverage}%")
        st.caption("Combined score = 55% TF-IDF text similarity + 45% recognized-skill coverage.")
        if not job_skills:
            st.warning(
                "The job description contains no skills from the prototype's built-in skill list. "
                "The score therefore relies on text similarity for the skill-coverage component."
            )
        st.warning(
            "This score is an educational text-similarity indicator, not a hiring probability "
            "or an automated hiring recommendation. Human review is essential."
        )
    except ValueError as error:
        st.error(f"Please provide enough meaningful text in both boxes. Details: {error}")
    except Exception as error:
        st.error(f"Could not analyze the text: {error}")

with st.expander("About this project"):
    st.write(
        "CareerMatch AI uses TF-IDF cosine similarity and a transparent skill vocabulary "
        "to compare CV text with job requirements. It is a student demonstration prototype; "
        "it does not verify claims or evaluate candidates fairly in every context."
    )
