# 📄 Automated Resume Classification System (Project 637)

An end-to-end Natural Language Processing (NLP) and Machine Learning web application that automates candidate resume screening for Human Resource Management (HRM). Built with **Python**, **Scikit-Learn (TF-IDF + LinearSVC)**, and **Streamlit**, the system parses multi-format resumes and categorizes candidates into technical roles with confidence breakdowns and exportable HR reports.

---

## 🎯 Business Objective
Manual resume screening is repetitive and time-consuming. This project automates candidate role categorization with minimal human intervention by extracting, cleaning, vectorizing, and classifying unstructured resume documents across four core technical roles:
* **PeopleSoft**
* **React Developer**
* **SQL Developer**
* **Workday**

---

## ✨ Key Features
* **Multi-Format Document Extraction:** Supports `.docx`, legacy `.doc`, and `.pdf` files, including table-formatted resumes and a 3-tier fallback parser (`python-docx` → Windows MS Word COM → binary UTF-16LE/ASCII extraction) to prevent crashes on corrupted or legacy files.
* **Automated NLP Preprocessing:** Normalizes text by removing email addresses, URLs, phone numbers, special characters, and resume-specific stop words.
* **Batch Screening Dashboard:** Drag and drop multiple resumes simultaneously to view total uploads, successfully classified counts, average model confidence, and a summary table.
* **4-Class Probability Breakdown:** Maps `LinearSVC` decision scores through a softmax layer to display interactive confidence bar charts across all four categories.
* **One-Click CSV Export:** Download batch classification results as a structured `.csv` HR screening report.

---

## 🛠️ Tech Stack
* **Language:** Python 3.14
* **Machine Learning & NLP:** Scikit-Learn (`TfidfVectorizer`, `LinearSVC`), NLTK, NumPy, Pandas, Joblib
* **Document Parsing:** `python-docx`, `pypdf`, `pywin32`
* **Frontend / Deployment:** Streamlit

---

## 📂 Repository Structure
```text
├── app.py                        # Streamlit HR Screening Dashboard application
├── Resume_Classification.ipynb   # Data extraction, EDA, NLP cleaning, model training & evaluation
├── resume_model.pkl              # Trained LinearSVC classification model
├── tfidf_vectorizer.pkl          # Fitted TF-IDF vectorizer
├── requirements.txt              # Python dependencies
└── README.md                     # Project documentation
