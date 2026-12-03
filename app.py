import streamlit as st
import pandas as pd
import numpy as np
import joblib
import re
import os
import tempfile
import nltk
from nltk.corpus import stopwords
from docx import Document
from pypdf import PdfReader

# --- Page Configuration ---
st.set_page_config(
    page_title="HR Resume Classifier | Project 637",
    page_icon="📄",
    layout="wide"
)

# --- Load Resources ---
@st.cache_resource
def load_stopwords():
    nltk.download("stopwords", quiet=True)
    stop_words = set(stopwords.words("english"))
    stop_words |= {
        "company", "name", "city", "state", "month", "months", "year", "years",
        "till", "date", "good", "best", "knowledge", "technical", "skills",
        "experience", "hereby", "declare", "using"
    }
    return stop_words

@st.cache_resource
def load_artifacts():
    model = joblib.load("resume_model.pkl")
    vectorizer = joblib.load("tfidf_vectorizer.pkl")
    return model, vectorizer

stop_words = load_stopwords()
model, vectorizer = load_artifacts()

# --- Text Processing ---
def clean_text(t):
    t = t.lower()
    t = re.sub(r"\S+@\S+", " ", t)
    t = re.sub(r"http\S+|www\.\S+", " ", t)
    t = re.sub(r"\+?\d[\d\s\-()]{9,}\d", " ", t)
    t = re.sub(r"[^a-z0-9.\s]", " ", t)
    t = re.sub(r"\s+", " ", t).strip()
    return " ".join(w for w in t.split() if w not in stop_words and len(w) > 1)

def extract_binary_strings(file_bytes):
    """Pure-Python fallback for legacy .doc / RTF files when MS Word COM fails."""
    # Extract UTF-16LE strings (standard in MS Word .doc binary streams) and ASCII strings
    utf16_chunks = re.findall(b"(?:[\x20-\x7e]\x00){4,}", file_bytes)
    utf16_text = " ".join(c.decode("utf-16le", errors="ignore") for c in utf16_chunks)

    ascii_chunks = re.findall(b"[\x20-\x7e]{5,}", file_bytes)
    ascii_text = " ".join(c.decode("ascii", errors="ignore") for c in ascii_chunks)

    combined = utf16_text if len(utf16_text) > 200 else ascii_text
    # Filter out internal OLE/Word metadata tokens
    noise = {"microsoft", "word", "document", "normal", "heading", "default", "paragraph", "font", "times", "roman", "calibri", "arial"}
    words = [w for w in combined.split() if w.lower() not in noise]
    return " ".join(words)

def read_with_word_com(file_bytes, suffix):
    """Uses local MS Word COM on Windows with dialogs/alerts suppressed."""
    import pythoncom
    import win32com.client
    pythoncom.CoInitialize()
    with tempfile.NamedTemporaryFile(delete=False, suffix=suffix) as tmp:
        tmp.write(file_bytes)
        tmp_path = tmp.name
    word = None
    try:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0  # wdAlertsNone: prevents Protected View / repair popups from hanging
        doc = word.Documents.Open(
            os.path.abspath(tmp_path),
            ConfirmConversions=False,
            ReadOnly=True,
            AddToRecentFiles=False,
            NoEncodingDialog=True
        )
        text = doc.Content.Text
        doc.Close(False)
        return text
    finally:
        if word:
            try:
                word.Quit()
            except Exception:
                pass
        if os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except Exception:
                pass

def extract_text(uploaded_file):
    ext = uploaded_file.name.lower().rsplit(".", 1)[-1]
    file_bytes = uploaded_file.getvalue()

    if ext == "docx":
        try:
            doc = Document(uploaded_file)
            text = [p.text for p in doc.paragraphs]
            for table in doc.tables:
                for row in table.rows:
                    for cell in row.cells:
                        text.append(cell.text)
            extracted = " ".join(text)
            if extracted.strip():
                return extracted
        except Exception:
            pass
        # Fallback if .docx is actually a renamed .doc/RTF or corrupted XML
        try:
            return read_with_word_com(file_bytes, ".docx")
        except Exception:
            return extract_binary_strings(file_bytes)

    elif ext == "doc":
        try:
            text = read_with_word_com(file_bytes, ".doc")
            if text and text.strip():
                return text
        except Exception:
            pass
        return extract_binary_strings(file_bytes)

    elif ext == "pdf":
        try:
            reader = PdfReader(uploaded_file)
            return " ".join(page.extract_text() or "" for page in reader.pages)
        except Exception:
            return ""
    return ""

def get_class_probabilities(model, features, prediction):
    """Returns probabilities across all classes even for models without predict_proba."""
    classes = list(model.classes_)
    if hasattr(model, "predict_proba"):
        probs = model.predict_proba(features)[0]
        return dict(zip(classes, probs))
    elif hasattr(model, "decision_function"):
        scores = model.decision_function(features)[0]
        if np.ndim(scores) == 0:
            scores = np.array([-scores, scores])
        exp_scores = np.exp(scores - np.max(scores))
        probs = exp_scores / np.sum(exp_scores)
        return dict(zip(classes, probs))
    else:
        return {c: (1.0 if c == prediction else 0.0) for c in classes}

# --- Sidebar ---
with st.sidebar:
    st.header("📌 Project 637 Overview")
    st.markdown(
        "Automated document classification system built to streamline HRM resume screening."
    )
    st.subheader("Supported Role Categories")
    for role in model.classes_:
        st.markdown(f"- **{role}**")
    st.divider()
    st.caption("Supported Formats: `.docx`, `.doc`, `.pdf`")

# --- Main Header ---
st.title("📄 Automated Resume Classification System")
st.markdown("Upload one or multiple candidate resumes to automatically categorize roles, inspect confidence scores, and export screening reports.")

uploaded_files = st.file_uploader(
    "Drag and drop resumes here",
    type=["docx", "doc", "pdf"],
    accept_multiple_files=True
)

if uploaded_files:
    results = []
    detailed_records = []

    with st.spinner("Processing and classifying resumes..."):
        for file in uploaded_files:
            raw_text = extract_text(file)
            cleaned = clean_text(raw_text) if raw_text else ""

            if len(cleaned.split()) < 5:
                results.append({
                    "File Name": file.name,
                    "Predicted Role": "Error / Unreadable",
                    "Confidence": "0.0%",
                    "Word Count": 0
                })
                continue

            features = vectorizer.transform([cleaned])
            prediction = model.predict(features)[0]
            prob_dict = get_class_probabilities(model, features, prediction)
            confidence = prob_dict[prediction] * 100

            word_count = len(cleaned.split())
            results.append({
                "File Name": file.name,
                "Predicted Role": prediction,
                "Confidence": f"{confidence:.1f}%",
                "Word Count": word_count
            })
            detailed_records.append({
                "file_name": file.name,
                "prediction": prediction,
                "confidence": confidence,
                "probs": prob_dict,
                "cleaned_text": cleaned
            })

    # --- Top KPI Metrics ---
    st.divider()
    col1, col2, col3 = st.columns(3)
    col1.metric("Resumes Uploaded", len(uploaded_files))
    col2.metric("Successfully Classified", len(detailed_records))
    if detailed_records:
        avg_conf = sum(r["confidence"] for r in detailed_records) / len(detailed_records)
        col3.metric("Average Confidence", f"{avg_conf:.1f}%")
    else:
        col3.metric("Average Confidence", "N/A")

    # --- Summary Table & CSV Download ---
    st.subheader("📊 Screening Summary")
    results_df = pd.DataFrame(results)
    st.dataframe(results_df, use_container_width=True, hide_index=True)

    csv_data = results_df.to_csv(index=False).encode("utf-8")
    st.download_button(
        label="⬇️ Download HR Screening Report (CSV)",
        data=csv_data,
        file_name="resume_classification_report.csv",
        mime="text/csv"
    )

    # --- Individual Resume Breakdown ---
    if detailed_records:
        st.divider()
        st.subheader("🔍 Detailed Candidate Breakdown")
        selected_name = st.selectbox(
            "Select a resume to inspect confidence scores and extracted keywords:",
            [r["file_name"] for r in detailed_records]
        )
        record = next(r for r in detailed_records if r["file_name"] == selected_name)

        c1, c2 = st.columns([1, 1.5])
        with c1:
            st.success(f"**Predicted Role:** {record['prediction']}")
            st.info(f"**Model Confidence:** {record['confidence']:.2f}%")
            prob_df = pd.DataFrame({
                "Category": list(record["probs"].keys()),
                "Probability": [round(p * 100, 2) for p in record["probs"].values()]
            })
            st.bar_chart(prob_df.set_index("Category"), y="Probability")

        with c2:
            st.markdown("**Cleaned Resume Text Preview:**")
            st.text_area(
                "Extracted text",
                value=record["cleaned_text"][:1500] + ("..." if len(record["cleaned_text"]) > 1500 else ""),
                height=260,
                label_visibility="collapsed"
            )