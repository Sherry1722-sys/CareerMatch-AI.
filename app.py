import re
import streamlit as st
from sklearn.feature_extraction.text import TfidfVectorizer
from sklearn.metrics.pairwise import cosine_similarity

st.set_page_config(page_title="CareerMatch AI", page_icon="🧭", layout="wide")
SKILLS = ["python","java","javascript","typescript","sql","pandas","numpy","scikit-learn","machine learning","deep learning","natural language processing","nlp","data analysis","data visualization","power bi","tableau","excel","statistics","tensorflow","pytorch","flask","fastapi","django","streamlit","html","css","react","node.js","git","github","docker","aws","azure","linux","rest api","communication","teamwork","project management","problem solving","leadership","agile"]
ALIASES = {"js":"javascript","nodejs":"node.js","sklearn":"scikit-learn","ml":"machine learning"}
def skills(text):
    t = re.sub(r"\\s+", " ", text.lower())
    found = {s for s in SKILLS if re.search(r"(?<![a-z0-9])"+re.escape(s)+r"(?![a-z0-9])",t)}
    for a,c in ALIASES.items():
        if re.search(r"(?<![a-z0-9])"+re.escape(a)+r"(?![a-z0-9])",t): found.add(c)
    return sorted(found)
def analyze(cv, job):
    vectorizer = TfidfVectorizer(stop_words="english",ngram_range=(1,2),sublinear_tf=True)
    matrix = vectorizer.fit_transform([cv,job])
    similarity = float(cosine_similarity(matrix[0:1],matrix[1:2])[0,0])
    cs, js = set(skills(cv)), set(skills(job))
    matched, missing = sorted(cs & js), sorted(js-cs)
    coverage = len(matched)/len(js) if js else similarity
    score = 100*(.55*similarity+.45*coverage)
    return round(score,1),matched,missing,round(similarity*100,1),round(coverage*100,1)

st.title("🧭 CareerMatch AI")
st.subheader("Explainable CV–Job Matching Assistant")
st.write("Compare a CV with a job description, identify matched skills, and discover skill gaps.")
st.info("Demo version: use fictional/sample CV text. Do not upload sensitive personal information.")
left,right = st.columns(2)
with left:
    cv = st.text_area("Paste CV text",height=260,placeholder="Example: Python, SQL, pandas, machine learning, data analysis...")
with right:
    job = st.text_area("Paste job description",height=260,placeholder="Example: We need Python, SQL, pandas and data visualization...")
if st.button("Analyze match",type="primary",use_container_width=True,disabled=not(cv.strip() and job.strip())):
    try:
        score,matched,missing,sim,cov = analyze(cv,job)
        st.divider()
        st.header("Matching results")
        a,b,c = st.columns(3)
        a.metric("Overall match",f"{score}%")
        b.metric("Matched skills",len(matched))
        c.metric("Skill gaps",len(missing))
        st.progress(int(score))
        x,y = st.columns(2)
        with x:
            st.markdown("#### Matched skills")
            st.write(", ".join(matched) if matched else "No matching listed skills found.")
        with y:
            st.markdown("#### Skills to consider developing")
            st.write(", ".join(missing) if missing else "No gaps found in this skill vocabulary.")
        st.markdown("#### Score breakdown")
        st.write(f"Text similarity: {sim}%")
        st.write(f"Skill coverage: {cov}%")
        st.caption("Combined score = 55% TF-IDF text similarity + 45% skill coverage.")
        st.warning("This score is an educational text-similarity indicator, not a hiring probability or an automated hiring recommendation. Human review is essential.")
    except Exception as e:
        st.error(f"Could not analyze the text: {e}")
with st.expander("About this project"):
    st.write("CareerMatch AI uses TF-IDF cosine similarity and a transparent skill vocabulary to compare CV text with job requirements. It is a student demonstration prototype; it does not verify claims or evaluate candidates fairly in every context.")
