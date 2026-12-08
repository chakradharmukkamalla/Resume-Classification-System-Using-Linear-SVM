
import re
from io import BytesIO

import docx2txt
import joblib
import pandas as pd
import streamlit as st
from pypdf import PdfReader


# ============================================================
# 1. PAGE CONFIGURATION
# ============================================================

st.set_page_config(
    page_title="Resume Intelligence",
    page_icon="📄",
    layout="wide",
    initial_sidebar_state="collapsed",
)


# ============================================================
# 2. LOAD MODEL
# ============================================================

MODEL_PATH = "resume_classifier_linear_svm.pkl"

@st.cache_resource
def load_model():
    return joblib.load(MODEL_PATH)


try:
    model = load_model()
except Exception as e:
    st.error(f"Unable to load the classification model: {e}")
    st.stop()


# ============================================================
# 3. CUSTOM CSS - LIGHT PROFESSIONAL THEME
# ============================================================

st.html("""
<style>

/* Main application */
.stApp {
    background-color: #F4F7FB;
    color: #1E293B;
}

/* Hide Streamlit navigation and top bars */
[data-testid="stHeader"],
[data-testid="stToolbar"],
[data-testid="stSidebar"],
[data-testid="stSidebarCollapsedControl"],
#MainMenu,
footer {
    display: none !important;
    visibility: hidden !important;
}

/* Main content spacing */
.block-container {
    padding-top: 1.5rem !important;
    padding-bottom: 2rem !important;
    max-width: 1400px;
}

/* General text */
html, body, [class*="css"] {
    color: #1E293B;
}

/* Main headings */
h1, h2, h3, h4 {
    color: #17324D !important;
    font-weight: 700 !important;
}

/* Header card */
.header-card {
    background: #FFFFFF;
    border: 1px solid #E2E8F0;
    border-radius: 14px;
    padding: 25px 30px;
    margin-bottom: 22px;
    box-shadow: 0 2px 8px rgba(15, 23, 42, 0.04);
}

.header-label {
    color: #2563EB;
    font-size: 12px;
    font-weight: 700;
    letter-spacing: 1.5px;
    margin-bottom: 8px;
}

.header-title {
    color: #17324D;
    font-size: 29px;
    font-weight: 750;
    margin-bottom: 5px;
}

.header-description {
    color: #64748B;
    font-size: 14px;
}

/* General cards */
.metric-card {
    background: #FFFFFF;
    border: 1px solid #E2E8F0;
    border-radius: 12px;
    padding: 18px 20px;
    box-shadow: 0 2px 8px rgba(15, 23, 42, 0.03);
}

.metric-label {
    color: #64748B;
    font-size: 13px;
    font-weight: 600;
}

.metric-value {
    color: #17324D;
    font-size: 27px;
    font-weight: 750;
    margin-top: 5px;
}

/* Section headings */
.section-heading {
    color: #17324D;
    font-size: 19px;
    font-weight: 700;
    margin-top: 12px;
    margin-bottom: 12px;
}

/* Tabs */
/* Tabs */
.stTabs [data-baseweb="tab-list"] {
    gap: 10px;
    border-bottom: 1px solid #E2E8F0;
}

/* Default tab text */
.stTabs [data-baseweb="tab"] {
    color: #000000 !important;
    background: transparent !important;
    font-weight: 600 !important;
}

/* Remove hover effect */
.stTabs [data-baseweb="tab"]:hover {
    color: #000000 !important;
    background: transparent !important;
}

/* Selected tab */
.stTabs [aria-selected="true"] {
    color: #000000 !important;
    background: transparent !important;
    border-bottom: 3px solid #2563EB !important;
}

/* ============================================================
   FILE UPLOADER - LIGHT THEME
   ============================================================ */

[data-testid="stFileUploader"] {
    background: #FFFFFF !important;
    border: 1px solid #E2E8F0 !important;
    border-radius: 12px !important;
    padding: 14px !important;
    color: #111827 !important;
}

/* Upload dropzone */
[data-testid="stFileUploaderDropzone"] {
    background: #F8FAFC !important;
    border: 1px dashed #94A3B8 !important;
    border-radius: 9px !important;
    color: #111827 !important;
}

/* Dropzone text */
[data-testid="stFileUploaderDropzoneInstructions"],
[data-testid="stFileUploaderDropzoneInstructions"] *,
[data-testid="stFileUploader"] p,
[data-testid="stFileUploader"] span,
[data-testid="stFileUploader"] small,
[data-testid="stFileUploader"] label {
    color: #334155 !important;
}

/* Browse files button */
[data-testid="stFileUploader"] button {
    background: #F1F5F9 !important;
    color: #111827 !important;
    border: 1px solid #CBD5E1 !important;
    border-radius: 7px !important;
    box-shadow: none !important;
}

[data-testid="stFileUploader"] button:hover {
    background: #E2E8F0 !important;
    color: #111827 !important;
    border-color: #94A3B8 !important;
}

/* Uploaded file container */
[data-testid="stFileUploaderFile"] {
    background: #F8FAFC !important;
    border: 1px solid #E2E8F0 !important;
    border-radius: 8px !important;
    color: #111827 !important;
}

[data-testid="stFileUploaderFile"] *,
[data-testid="stFileUploaderFile"] span,
[data-testid="stFileUploaderFile"] p {
    background-color: transparent !important;
    color: #111827 !important;
}

/* Upload icons */
[data-testid="stFileUploader"] svg {
    color: #475569 !important;
}

/* ============================================================
   TEXT AREA
   ============================================================ */

[data-testid="stTextArea"] textarea {
    background: #FFFFFF !important;
    color: #111827 !important;
    border: 1px solid #CBD5E1 !important;
    border-radius: 9px !important;
    caret-color: #111827 !important;
}

[data-testid="stTextArea"] textarea::placeholder {
    color: #94A3B8 !important;
    opacity: 1 !important;
}

/* ============================================================
   BUTTONS
   ============================================================ */

/* Default buttons */
.stButton > button,
.stDownloadButton > button {
    background: #F1F5F9 !important;
    color: #1E293B !important;
    border: 1px solid #CBD5E1 !important;
    border-radius: 8px !important;
    font-weight: 600 !important;
    box-shadow: none !important;
    transition: 0.2s ease;
}

.stButton > button:hover,
.stDownloadButton > button:hover {
    background: #E2E8F0 !important;
    color: #0F172A !important;
    border-color: #94A3B8 !important;
}

/* Primary action buttons */
.stButton > button[kind="primary"] {
    background: #2563EB !important;
    color: #FFFFFF !important;
    border: 1px solid #2563EB !important;
}

.stButton > button[kind="primary"]:hover {
    background: #1D4ED8 !important;
    color: #FFFFFF !important;
}

/* ============================================================
   DATAFRAME
   ============================================================ */

[data-testid="stDataFrame"] {
    border: 1px solid #E2E8F0;
    border-radius: 10px;
    overflow: hidden;
}

/* Alerts */
[data-testid="stAlert"] {
    border-radius: 9px;
}

/* Dividers */
hr {
    border-color: #E2E8F0 !important;
}

/* Labels */
label, .stMarkdown p {
    color: #334155;
}

</style>
""")


# ============================================================
# 4. SESSION STATE
# ============================================================

if "history" not in st.session_state:
    st.session_state.history = []


# ============================================================
# 5. TEXT EXTRACTION
# ============================================================

def extract_text_from_pdf(file):
    text = ""

    try:
        pdf_reader = PdfReader(BytesIO(file.read()))

        for page in pdf_reader.pages:
            page_text = page.extract_text()

            if page_text:
                text += page_text + "\n"

    except Exception as e:
        raise ValueError(f"PDF extraction failed: {e}")

    return text


def extract_text_from_docx(file):
    try:
        return docx2txt.process(file)
    except Exception as e:
        raise ValueError(f"DOCX extraction failed: {e}")


def extract_text_from_txt(file):
    try:
        return file.read().decode("utf-8", errors="ignore")
    except Exception as e:
        raise ValueError(f"TXT extraction failed: {e}")


def extract_resume_text(file):

    filename = file.name.lower()

    if filename.endswith(".pdf"):
        return extract_text_from_pdf(file)

    elif filename.endswith(".docx"):
        return extract_text_from_docx(file)

    elif filename.endswith(".txt"):
        return extract_text_from_txt(file)

    else:
        raise ValueError("Unsupported file format")


# ============================================================
# 6. TEXT CLEANING
# ============================================================

def clean_text(text):

    text = text.lower()

    text = re.sub(r"[^a-zA-Z\s]", " ", text)

    text = re.sub(r"\s+", " ", text)

    return text.strip()


# ============================================================
# 7. SKILL EXTRACTION
# ============================================================

SKILL_BANK = [
    "Python",
    "Java",
    "JavaScript",
    "C++",
    "React",
    "Redux",
    "TypeScript",
    "HTML",
    "CSS",
    "Node.js",
    "Next.js",
    "REST API",
    "Git",
    "SQL",
    "PL/SQL",
    "T-SQL",
    "MySQL",
    "PostgreSQL",
    "Oracle",
    "SQL Server",
    "Stored Procedures",
    "SSIS",
    "SSRS",
    "ETL",
    "Workday HCM",
    "Workday",
    "EIB",
    "Core Connector",
    "Workday Studio",
    "Calculated Fields",
    "BIRT",
    "Payroll",
    "Absence",
    "PeopleSoft",
    "PeopleCode",
    "Application Engine",
    "Component Interface",
    "SQR",
    "PeopleTools",
    "PS Query",
    "Integration Broker",
    "AWS",
    "Linux",
    "Agile",
    "JIRA",
    "Pandas",
    "NumPy",
    "Scikit-learn",
    "Machine Learning",
    "Deep Learning",
    "TensorFlow",
    "PyTorch",
    "FastAPI",
    "Flask",
    "Django",
    "MongoDB",
    "Docker",
    "Power BI",
    "Tableau",
    "Excel",
]


def extract_skills(text):

    found_skills = []

    text_lower = text.lower()

    for skill in SKILL_BANK:

        if skill.lower() in text_lower:
            found_skills.append(skill)

    return list(dict.fromkeys(found_skills))


# ============================================================
# 8. CANDIDATE NAME EXTRACTION
# ============================================================

def extract_candidate_name(text):

    lines = [
        line.strip()
        for line in text.split("\n")
        if line.strip()
    ]

    for line in lines[:10]:

        cleaned_line = re.sub(
            r"[^a-zA-Z\s]",
            "",
            line
        ).strip()

        words = cleaned_line.split()

        if (
            2 <= len(words) <= 4
            and not any(
                keyword in cleaned_line.lower()
                for keyword in [
                    "resume",
                    "curriculum",
                    "vitae",
                    "email",
                    "phone",
                    "address",
                    "linkedin",
                    "github",
                ]
            )
        ):
            return cleaned_line.title()

    return "Not Mentioned"


# ============================================================
# 9. EXPERIENCE EXTRACTION
# ============================================================

def extract_experience(text):

    patterns = [
        r"(\d+(?:\.\d+)?)\+?\s*years?\s+of\s+experience",
        r"experience\s*[:\-]?\s*(\d+(?:\.\d+)?)\+?\s*years?",
        r"(\d+(?:\.\d+)?)\+?\s*years?\s+experience",
    ]

    for pattern in patterns:

        match = re.search(
            pattern,
            text,
            re.IGNORECASE
        )

        if match:
            return match.group(1) + " Years"

    return "Not Mentioned"


# ============================================================
# 10. RESUME PROCESSING
# ============================================================

def process_resume(filename, text):

    if not text or not text.strip():
        raise ValueError("No readable text found in the resume")

    cleaned_text = clean_text(text)

    if not cleaned_text:
        raise ValueError("Resume text is empty after cleaning")

    prediction = model.predict([cleaned_text])[0]

    candidate_name = extract_candidate_name(text)

    experience = extract_experience(text)

    skills = extract_skills(text)

    return {
        "File Name": filename,
        "Candidate Name": candidate_name,
        "Experience": experience,
        "Skills": ", ".join(skills) if skills else "Not Identified",
        "Target": str(prediction),
        "Status": "Successfully Classified",
    }


# ============================================================
# 11. PROCESSING FAILURE RECORD
# ============================================================

def create_failed_record(filename, error):

    return {
        "File Name": filename,
        "Candidate Name": "Not Mentioned",
        "Experience": "Not Mentioned",
        "Skills": "Not Identified",
        "Target": "Not Classified",
        "Status": f"Failed: {error}",
    }


# ============================================================
# 12. APPLICATION HEADER
# ============================================================

st.html("""
<div class="header-card">
    <div class="header-label">RESUME INTELLIGENCE PLATFORM</div>
    <div class="header-title">Resume Classification & Extraction</div>
    <div class="header-description">
        Upload resumes or paste resume text to automatically classify
        candidate profiles and extract important information.
    </div>
</div>
""")


# ============================================================
# 13. CLEAR HISTORY - TOP RIGHT
# ============================================================

left, right = st.columns([8, 2])

with right:

    if st.button(
        "Clear History",
        key="clear_history_top",
        use_container_width=True,
    ):
        st.session_state.history = []
        st.rerun()


# ============================================================
# 14. DASHBOARD METRICS
# ============================================================

history_df = pd.DataFrame(st.session_state.history)

total_resumes = len(history_df)

successful_resumes = 0
failed_resumes = 0

if not history_df.empty:

    successful_resumes = (
        history_df["Status"]
        .astype(str)
        .str.startswith("Successfully")
        .sum()
    )

    failed_resumes = total_resumes - successful_resumes


col1, col2, col3 = st.columns(3)

with col1:
    st.html(f"""
    <div class="metric-card">
        <div class="metric-label">Total Resumes</div>
        <div class="metric-value">{total_resumes}</div>
    </div>
    """)

with col2:
    st.html(f"""
    <div class="metric-card">
        <div class="metric-label">Successfully Classified</div>
        <div class="metric-value">{successful_resumes}</div>
    </div>
    """)

with col3:
    st.html(f"""
    <div class="metric-card">
        <div class="metric-label">Failed Records</div>
        <div class="metric-value">{failed_resumes}</div>
    </div>
    """)


st.write("")


# ============================================================
# 15. INPUT TABS
# ============================================================

upload_tab, paste_tab = st.tabs([
    "📁 Upload Resumes",
    "📝 Paste Resume Text",
])


# ============================================================
# 16. UPLOAD RESUMES
# ============================================================

with upload_tab:

    st.markdown(
        '<div class="section-heading">Upload Resume Documents</div>',
        unsafe_allow_html=True,
    )

    uploaded_files = st.file_uploader(
        "Select one or multiple resume documents",
        type=["pdf", "docx", "txt"],
        accept_multiple_files=True,
        help="Supported formats: PDF, DOCX and TXT",
        key="resume_file_uploader",
    )

    if uploaded_files:

        st.info(
            f"{len(uploaded_files)} document(s) selected."
        )

        if st.button(
            "Analyze Resumes",
            type="primary",
            key="analyze_uploads",
            use_container_width=True,
        ):

            new_records = []

            progress = st.progress(0)

            status_text = st.empty()

            total_files = len(uploaded_files)

            for index, file in enumerate(uploaded_files):

                status_text.write(
                    f"Processing {file.name}..."
                )

                try:

                    resume_text = extract_resume_text(file)

                    result = process_resume(
                        file.name,
                        resume_text
                    )

                    new_records.append(result)

                except Exception as e:

                    new_records.append(
                        create_failed_record(
                            file.name,
                            str(e)
                        )
                    )

                progress.progress(
                    (index + 1) / total_files
                )

            st.session_state.history.extend(new_records)

            status_text.success(
                "Resume processing completed."
            )

            st.rerun()


# ============================================================
# 17. PASTE RESUME TEXT
# ============================================================

with paste_tab:

    st.markdown(
        '<div class="section-heading">Paste Resume Content</div>',
        unsafe_allow_html=True,
    )

    pasted_text = st.text_area(
        "Paste the resume text below",
        height=280,
        placeholder="Paste the complete resume content here...",
        key="pasted_resume_text",
    )

    if st.button(
        "Analyze Pasted Resume",
        type="primary",
        key="analyze_pasted",
        use_container_width=True,
    ):

        if not pasted_text.strip():

            st.warning(
                "Please enter resume text before analyzing."
            )

        else:

            try:

                result = process_resume(
                    "Pasted Resume Text",
                    pasted_text
                )

                st.session_state.history.append(result)

                st.success(
                    "Resume classified successfully."
                )

                st.rerun()

            except Exception as e:

                failed_result = create_failed_record(
                    "Pasted Resume Text",
                    str(e)
                )

                st.session_state.history.append(
                    failed_result
                )

                st.error(
                    f"Resume processing failed: {e}"
                )


# ============================================================
# 18. CLASSIFICATION HISTORY
# ============================================================

st.divider()

st.markdown(
    '<div class="section-heading">Classification History</div>',
    unsafe_allow_html=True,
)

history_df = pd.DataFrame(st.session_state.history)

if not history_df.empty:

    st.dataframe(
        history_df,
        use_container_width=True,
        hide_index=True,
        column_config={
            "File Name": st.column_config.TextColumn(
                "File Name",
                width="medium",
            ),
            "Candidate Name": st.column_config.TextColumn(
                "Candidate Name",
                width="medium",
            ),
            "Experience": st.column_config.TextColumn(
                "Experience",
                width="small",
            ),
            "Skills": st.column_config.TextColumn(
                "Skills",
                width="large",
            ),
            "Target": st.column_config.TextColumn(
                "Predicted Category",
                width="medium",
            ),
            "Status": st.column_config.TextColumn(
                "Status",
                width="medium",
            ),
        },
    )

    # ========================================================
    # 19. CATEGORY DISTRIBUTION
    # ========================================================

    successful_df = history_df[
        history_df["Status"]
        .astype(str)
        .str.startswith("Successfully")
    ]

    if not successful_df.empty:

        st.write("")

        st.markdown(
            '<div class="section-heading">Resume Category Distribution</div>',
            unsafe_allow_html=True,
        )

        category_counts = (
            successful_df["Target"]
            .value_counts()
            .rename_axis("Category")
            .reset_index(name="Resume Count")
        )

        chart_col, table_col = st.columns(
            [1.5, 1]
        )

        with chart_col:

            st.bar_chart(
                category_counts.set_index("Category"),
                use_container_width=True,
            )

        with table_col:

            st.dataframe(
                category_counts,
                use_container_width=True,
                hide_index=True,
            )

    # ========================================================
    # 20. CSV EXPORT
    # ========================================================

    st.write("")

    csv_data = history_df.to_csv(
        index=False
    ).encode("utf-8")

    st.download_button(
        label="Download Classification Report (CSV)",
        data=csv_data,
        file_name="resume_classification_report.csv",
        mime="text/csv",
        use_container_width=True,
    )

else:

    st.info(
        "No resumes have been classified yet. "
        "Upload documents or paste resume text to get started."
    )


# ============================================================
# 21. FOOTER
# ============================================================

st.write("")

st.divider()

st.markdown(
    """
    <div style="
        text-align:center;
        color:#94A3B8;
        font-size:12px;
        padding:8px;
    ">
        Resume Intelligence Platform | Resume Classification & Extraction
    </div>
    """,
    unsafe_allow_html=True,
)
