import io
import os
import json
from datetime import datetime
import requests
import streamlit as st
from pypdf import PdfReader
from docx import Document
from pptx import Presentation

# Load Gemini API key securely from .streamlit/secrets.toml
API_KEY = st.secrets["GEMINI_API_KEY"]

HISTORY_DIR = "saved_sessions"
os.makedirs(HISTORY_DIR, exist_ok=True)

# 1. Multi-format document text extractor (PDF, DOCX, PPTX, TXT, MD)
def extract_text(uploaded_file) -> str:
    name = uploaded_file.name.lower()
    if name.endswith(".txt") or name.endswith(".md"):
        return uploaded_file.read().decode("utf-8", errors="ignore")
    elif name.endswith(".pdf"):
        reader = PdfReader(uploaded_file)
        return "\n".join(page.extract_text() or "" for page in reader.pages)
    elif name.endswith(".docx"):
        doc = Document(uploaded_file)
        text = [p.text for p in doc.paragraphs]
        for table in doc.tables:
            for row in table.rows:
                text.append(" | ".join(cell.text.strip() for cell in row.cells))
        return "\n".join(text)
    elif name.endswith(".pptx"):
        prs = Presentation(uploaded_file)
        text = []
        for i, slide in enumerate(prs.slides, 1):
            text.append(f"--- Slide {i} ---")
            for shape in slide.shapes:
                if hasattr(shape, "text"):
                    text.append(shape.text)
        return "\n".join(text)
    return ""

# 2. Export structured audit report to Word (.docx)
def create_docx_bytes(content: str) -> bytes:
    doc = Document()
    for line in content.split("\n"):
        line = line.strip()
        if line.startswith("# "):
            doc.add_heading(line[2:], level=1)
        elif line.startswith("## "):
            doc.add_heading(line[3:], level=2)
        elif line.startswith("### "):
            doc.add_heading(line[4:], level=3)
        elif line.startswith("- ") or line.startswith("* "):
            doc.add_paragraph(line[2:], style="List Bullet")
        elif line:
            doc.add_paragraph(line)
    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer.getvalue()

# 3. Auto-save audit report locally
def save_report_to_disk(doc_title: str, report_md: str) -> str:
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    safe_name = "".join(c if c.isalnum() or c in ("-", "_") else "_" for c in doc_title)[:30]
    base_name = f"{timestamp}_{safe_name}_VV_Report"

    md_path = os.path.join(HISTORY_DIR, f"{base_name}.md")
    docx_path = os.path.join(HISTORY_DIR, f"{base_name}.docx")

    with open(md_path, "w", encoding="utf-8") as f:
        f.write(report_md)
    with open(docx_path, "wb") as f:
        f.write(create_docx_bytes(report_md))
    return docx_path

# 4. Filter available standard text Gemini models
def get_available_models() -> list:
    preferred = [
        "gemini-2.5-flash",
        "gemini-2.5-flash-lite",
        "gemini-2.0-flash",
        "gemini-2.0-flash-lite",
        "gemini-1.5-flash",
    ]
    blocked = ("tts", "image", "embedding", "aqa", "imagen", "veo", "robotics", "computer-use", "deep-research")
    try:
        res = requests.get(
            "https://generativelanguage.googleapis.com/v1beta/models",
            headers={"x-goog-api-key": API_KEY},
            timeout=10,
        )
        data = res.json()
        available = [
            m["name"].replace("models/", "")
            for m in data.get("models", [])
            if "generateContent" in m.get("supportedGenerationMethods", [])
            and not any(b in m["name"].lower() for b in blocked)
        ]
        ordered = [m for m in preferred if m in available]
        others = [m for m in available if "flash" in m and m not in ordered]
        return ordered + others if (ordered or others) else preferred
    except Exception:
        return preferred

# 5. Direct REST API call with automatic fallback
def run_srs_audit(srs_text: str) -> str:
    models = get_available_models()
    headers = {"Content-Type": "application/json", "x-goog-api-key": API_KEY}
    payload = {
        "system_instruction": {"parts": [{"text": VV_SYSTEM_PROMPT}]},
        "contents": [
            {
                "role": "user",
                "parts": [
                    {
                        "text": f"Perform a complete IEEE 830 / IEEE 29148 Validation and Verification audit on the following SRS document:\n\n{srs_text}"
                    }
                ],
            }
        ],
        "generationConfig": {"temperature": 0.1},
    }

    errors = []
    for model in models:
        url = f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent"
        response = requests.post(url, headers=headers, json=payload, timeout=60)
        data = response.json()
        if "candidates" in data:
            return data["candidates"][0]["content"]["parts"][0]["text"]
        msg = data.get("error", {}).get("message", str(data))
        errors.append(f"- **{model}**: {msg}")
    return "All models failed:\n" + "\n".join(errors)

# 6. IEEE 830 / IEEE 29148 Validation & Verification System Prompt
VV_SYSTEM_PROMPT = """
You are a Senior Software Requirements Engineering Auditor specializing in IEEE 830 and IEEE 29148 standards.
Your task is to VALIDATE (verify alignment with stakeholder/user needs and domain intent) and VERIFY (check internal consistency, unambiguity, testability, completeness, and standards alignment) an SRS document.

Produce a comprehensive, well-structured Markdown report containing EXACTLY these six sections:

# SRS Validation & Verification Audit Report

## 1. Executive Summary & Readiness Score
- **Overall Quality Score:** [0–100]/100
- **Baseline Readiness Status:** [Approved / Needs Minor Revision / Needs Major Revision / Rejected]
- **Brief Assessment:** 3–4 sentences summarizing core strengths, major risks, and IEEE 830 / IEEE 29148 compliance.

## 2. Completeness Check (IEEE 830 / IEEE 29148)
- Identify missing functional requirements, missing non-functional categories (Performance, Security, Availability, Backup/Recovery, Usability), undefined edge cases, missing error/exception handling, and unaddressed user roles. Cite exact sections.

## 3. Consistency & Conflict Detection
- List all contradictory requirements, incompatible business rules, mismatched requirement/use-case/test IDs, and inconsistent terminology across sections with exact quotes and IDs.

## 4. Ambiguity & Testability Audit
- Flag every vague or subjective term (e.g., "fast", "user-friendly", "secure", "regularly", "as needed", "large number", "etc.").
- For EACH flagged item, provide:
  - **Location & Quote:** Exact section/ID and vague phrase.
  - **Measurable Rewrite (Acceptance Criterion):** Concrete, testable replacement without inventing unconfirmed domain scope (use `[TBD: specify metric]` if a stakeholder number is missing).

## 5. Traceability & Validation (Business & User Value)
- Evaluate whether requirements trace cleanly back to stated business objectives, elicitation findings, and user roles.
- Flag orphan requirements (no source/goal), uncovered goals (goals with no FRs), and any over-engineered or low-value features disconnected from stakeholder intent.

## 6. Prioritized Actionable Findings
Provide a prioritized Markdown table ordered from Critical to Low:
| Priority | Finding ID | Category | Exact Section / Req ID | Issue Summary | Recommended Fix |
| :--- | :--- | :--- | :--- | :--- | :--- |

STRICT RULES:
- Never fabricate requirements or pretend missing stakeholder metrics exist; mark missing metrics explicitly as `[TBD]` or recommend stakeholder confirmation.
- Ground every finding in exact IDs or quotes from the provided SRS.
"""

# 7. Streamlit Web UI
st.set_page_config(page_title="SRS Validation & Verification Agent", layout="wide")
st.title("IEEE 830 / 29148 SRS Validation & Verification Agent")
st.caption("Audits SRS documents for Completeness, Consistency, Ambiguity/Testability, and Stakeholder Traceability.")

if "report_md" not in st.session_state:
    st.session_state.report_md = ""
if "doc_title" not in st.session_state:
    st.session_state.doc_title = "SRS_Document"
if "uploader_key" not in st.session_state:
    st.session_state.uploader_key = 0

if st.sidebar.button("➕ New Audit Session", use_container_width=True):
    st.session_state.report_md = ""
    st.session_state.doc_title = "SRS_Document"
    st.session_state.uploader_key += 1
    st.rerun()

st.sidebar.divider()
uploaded_file = st.sidebar.file_uploader(
    "Upload SRS Document (PDF, DOCX, PPTX, TXT, MD)",
    type=["pdf", "docx", "pptx", "txt", "md"],
    key=f"up_{st.session_state.uploader_key}",
)
pasted_text = st.sidebar.text_area(
    "Or paste SRS text directly:",
    height=200,
    key=f"txt_{st.session_state.uploader_key}",
)

if st.sidebar.button("🔍 Run Validation & Verification Audit", type="primary", use_container_width=True):
    raw_srs = extract_text(uploaded_file) if uploaded_file else pasted_text
    if not raw_srs.strip():
        st.sidebar.error("Please upload an SRS file or paste SRS text first.")
    else:
        st.session_state.doc_title = uploaded_file.name.rsplit(".", 1)[0] if uploaded_file else "Pasted_SRS"
        with st.spinner("Auditing SRS against IEEE 830 / IEEE 29148 standards..."):
            report = run_srs_audit(raw_srs)
        st.session_state.report_md = report
        saved_path = save_report_to_disk(st.session_state.doc_title, report)
        st.success(f"Audit complete! Report auto-saved to `{saved_path}`.")

st.sidebar.divider()
st.sidebar.subheader("📁 Saved Audit Reports")
saved_files = sorted([f for f in os.listdir(HISTORY_DIR) if f.endswith(".md")], reverse=True)
if saved_files:
    for sf in saved_files[:10]:
        if st.sidebar.button(f"📄 {sf.replace('.md', '')}", key=f"load_{sf}", use_container_width=True):
            with open(os.path.join(HISTORY_DIR, sf), "r", encoding="utf-8") as f:
                st.session_state.report_md = f.read()
            st.session_state.doc_title = sf.replace("_VV_Report.md", "")
            st.rerun()
else:
    st.sidebar.caption("No saved audit reports yet.")

if st.session_state.report_md:
    st.markdown(st.session_state.report_md)
    st.divider()
    col1, col2 = st.columns(2)
    with col1:
        st.download_button(
            label="📥 Download Audit Report (.docx)",
            data=create_docx_bytes(st.session_state.report_md),
            file_name=f"{st.session_state.doc_title}_VV_Report.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True,
        )
    with col2:
        st.download_button(
            label="📥 Download Audit Report (.md)",
            data=st.session_state.report_md.encode("utf-8"),
            file_name=f"{st.session_state.doc_title}_VV_Report.md",
            mime="text/markdown",
            use_container_width=True,
        )