import io
import os
import json
from datetime import datetime
import requests
import streamlit as st
from pypdf import PdfReader
from docx import Document
from pptx import Presentation

# Automatically load API Key from .streamlit/secrets.toml
API_KEY = st.secrets["GEMINI_API_KEY"]

# Folder to save all completed chats & final documents locally
HISTORY_DIR = "saved_sessions"
os.makedirs(HISTORY_DIR, exist_ok=True)

# 1. Extract text from PDF, DOCX, PPTX, TXT, and MD files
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

# 2. Generate clean Word (.docx) bytes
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

# 3. Save completed session & final .docx automatically to disk
def save_session_to_disk(doc_title: str, messages: list, final_doc: str) -> str:
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    safe_name = "".join(c if c.isalnum() or c in ("-", "_") else "_" for c in doc_title)[:30]
    base_name = f"{timestamp}_{safe_name}"

    json_path = os.path.join(HISTORY_DIR, f"{base_name}.json")
    docx_path = os.path.join(HISTORY_DIR, f"{base_name}.docx")

    with open(json_path, "w", encoding="utf-8") as f:
        json.dump(
            {
                "title": doc_title,
                "saved_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "messages": messages,
                "final_doc": final_doc,
            },
            f,
            ensure_ascii=False,
            indent=2,
        )

    with open(docx_path, "wb") as f:
        f.write(create_docx_bytes(final_doc))

    return docx_path

# 4. Fetch ONLY standard text-generation Gemini models
def get_available_models() -> list:
    preferred = [
        "gemini-2.5-flash",
        "gemini-2.5-flash-lite",
        "gemini-2.0-flash",
        "gemini-2.0-flash-lite",
        "gemini-1.5-flash",
    ]
    blocked_keywords = ("tts", "image", "embedding", "aqa", "imagen", "veo", "robotics", "computer-use", "deep-research")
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
            and not any(bad in m["name"].lower() for bad in blocked_keywords)
        ]
        ordered = [m for m in preferred if m in available]
        others = [m for m in available if "flash" in m and m not in ordered]
        return ordered + others if (ordered or others) else preferred
    except Exception:
        return preferred

# 5. Direct REST API call with automatic fallback
def call_gemini_direct(messages: list, system_prompt: str, json_mode: bool = False) -> str:
    models = get_available_models()
    headers = {
        "Content-Type": "application/json",
        "x-goog-api-key": API_KEY,
    }
    contents = [
        {
            "role": "user" if m["role"] == "user" else "model",
            "parts": [{"text": m["content"]}],
        }
        for m in messages
    ]
    gen_config = {"temperature": 0.1}
    if json_mode:
        gen_config["responseMimeType"] = "application/json"

    payload = {
        "system_instruction": {"parts": [{"text": system_prompt}]},
        "contents": contents,
        "generationConfig": gen_config,
    }

    errors = []
    for model in models:
        url = f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent"
        response = requests.post(url, headers=headers, json=payload, timeout=45)
        data = response.json()
        if "candidates" in data:
            return data["candidates"][0]["content"]["parts"][0]["text"]
        msg = data.get("error", {}).get("message", str(data))
        errors.append(f"- **{model}**: {msg}")
    return "All text models failed:\n" + "\n".join(errors)

# 6. Prompts for Phase 1 (Structured JSON MCQs) & Phase 2 (Final Clean Document)
PHASE1_MCQ_PROMPT = """
You are a Senior Software Requirements Analyst AI Agent.
Inspect the entire PRD, SRS, or Vision & Scope document for contradictions, ambiguities, vague metrics, and items requiring confirmation.
Return ONLY a valid JSON object matching this exact schema:
{
  "questions": [
    {
      "id": 1,
      "title": "Short Requirement Ref & Topic (e.g., Table Assignment Format — FR-10)",
      "question": "Clear question explaining the ambiguity or contradiction",
      "options": [
        {"label": "A) Option 1 text", "requires_text": false, "text_prompt": ""},
        {"label": "B) Option 2 text", "requires_text": false, "text_prompt": ""},
        {"label": "C) Option 3 with custom value", "requires_text": true, "text_prompt": "Specify exact value/rule:"},
        {"label": "D) Custom rule", "requires_text": true, "text_prompt": "Enter your custom rule:"}
      ]
    }
  ]
}
RULES:
- Set "requires_text": true ONLY when the chosen option requires a specific number, duration, threshold, or custom specification.
- Cover all major contradictions and ambiguities concisely. Never invent requirements.
"""

PHASE2_DOC_PROMPT = """
You are a Senior Software Requirements Analyst AI Agent.
Rewrite the complete, clean, unambiguous requirements document (PRD, SRS, or Vision & Scope) matching the original document's structure and sections, incorporating ONLY the user's confirmed MCQ selections and custom text answers.
RULES:
- Do NOT ask any more questions.
- Do NOT invent new features or assumptions not confirmed by the user.
- Output clean Markdown using headings (#, ##, ###) and bullets (- ) with zero conversational filler before or after the document.
"""

# 7. Streamlit Web Interface
st.set_page_config(page_title="Requirements AI Agent", layout="wide")
st.title("PRD / SRS / Vision & Scope AI Agent")

# Initialize session state
if "raw_doc_text" not in st.session_state:
    st.session_state.raw_doc_text = ""
if "mcq_questions" not in st.session_state:
    st.session_state.mcq_questions = []
if "submitted_answers_summary" not in st.session_state:
    st.session_state.submitted_answers_summary = ""
if "final_doc" not in st.session_state:
    st.session_state.final_doc = ""
if "doc_title" not in st.session_state:
    st.session_state.doc_title = "Requirements_Doc"
if "uploader_key" not in st.session_state:
    st.session_state.uploader_key = 0

# --- SIDEBAR: New Chat Button ---
if st.sidebar.button("➕ New Chat (Start Next Document)", use_container_width=True):
    st.session_state.raw_doc_text = ""
    st.session_state.mcq_questions = []
    st.session_state.submitted_answers_summary = ""
    st.session_state.final_doc = ""
    st.session_state.doc_title = "Requirements_Doc"
    st.session_state.uploader_key += 1
    st.rerun()

st.sidebar.divider()

uploaded_file = st.sidebar.file_uploader(
    "Upload Document (PDF, DOCX, PPTX, TXT)",
    type=["pdf", "docx", "pptx", "txt", "md"],
    key=f"uploader_{st.session_state.uploader_key}",
)
pasted_text = st.sidebar.text_area(
    "Or paste raw requirements text here:",
    key=f"text_{st.session_state.uploader_key}",
)

if st.sidebar.button("1. Analyze Document", use_container_width=True):
    raw_text = extract_text(uploaded_file) if uploaded_file else pasted_text
    if not raw_text.strip():
        st.sidebar.error("Please upload a file or paste requirements text first.")
    else:
        st.session_state.raw_doc_text = raw_text
        st.session_state.doc_title = uploaded_file.name.rsplit(".", 1)[0] if uploaded_file else "Pasted_Requirements"
        st.session_state.final_doc = ""
        st.session_state.submitted_answers_summary = ""

        with st.spinner("Auditing document & building interactive MCQ checklist..."):
            raw_json = call_gemini_direct(
                [{"role": "user", "content": f"Audit this document:\n\n{raw_text}"}],
                PHASE1_MCQ_PROMPT,
                json_mode=True,
            )
        try:
            parsed = json.loads(raw_json)
            st.session_state.mcq_questions = parsed.get("questions", [])
        except Exception:
            st.error(f"Could not parse questions:\n{raw_json}")

# --- SIDEBAR: Saved Sessions History ---
st.sidebar.divider()
st.sidebar.subheader("📁 Saved Sessions")
saved_files = sorted(
    [f for f in os.listdir(HISTORY_DIR) if f.endswith(".json")],
    reverse=True,
)
if saved_files:
    for sf in saved_files[:10]:
        label = sf.replace(".json", "")
        if st.sidebar.button(f"📄 {label}", key=f"load_{sf}", use_container_width=True):
            with open(os.path.join(HISTORY_DIR, sf), "r", encoding="utf-8") as f:
                loaded = json.load(f)
            st.session_state.doc_title = loaded.get("title", "Loaded_Doc")
            st.session_state.mcq_questions = []
            st.session_state.submitted_answers_summary = loaded.get("messages", [{}])[-1].get("content", "")
            st.session_state.final_doc = loaded.get("final_doc", "")
            st.rerun()
else:
    st.sidebar.caption("No saved sessions yet.")

# --- PHASE 1 UI: Interactive Radio Bubble MCQs + Conditional Text Input ---
if st.session_state.mcq_questions and not st.session_state.final_doc:
    st.subheader("Phase 1: Select an Option for Each Clarification Question")
    st.caption("Click a radio bubble to select your answer. If an option requires specific text/numbers, an input box will appear right below it.")

    collected_answers = []
    missing_required_text = []

    for q in st.session_state.mcq_questions:
        qid = q["id"]
        st.markdown(f"**{qid}. {q['title']}**")
        st.write(q["question"])

        option_labels = [opt["label"] for opt in q["options"]]
        selected_label = st.radio(
            label=f"Select choice for Q{qid}",
            options=option_labels,
            key=f"radio_{st.session_state.uploader_key}_{qid}",
            label_visibility="collapsed",
        )

        # Check if selected option requires compulsory text
        selected_opt = next((opt for opt in q["options"] if opt["label"] == selected_label), None)
        custom_val = ""
        if selected_opt and selected_opt.get("requires_text"):
            prompt_txt = selected_opt.get("text_prompt") or "Required details:"
            custom_val = st.text_input(
                f"✏️ {prompt_txt} (Compulsory)",
                key=f"txt_{st.session_state.uploader_key}_{qid}",
            )
            if not custom_val.strip():
                missing_required_text.append(f"Q{qid} ({q['title']})")

        answer_line = f"Q{qid} ({q['title']}): {selected_label}"
        if custom_val.strip():
            answer_line += f" — Specified: {custom_val.strip()}"
        collected_answers.append(answer_line)
        st.divider()

    if st.button("✅ Submit Answers & Generate Clean Document", type="primary", use_container_width=True):
        if missing_required_text:
            st.error(f"Please fill in the compulsory text fields for: {', '.join(missing_required_text)}")
        else:
            answers_text = "\n".join(collected_answers)
            st.session_state.submitted_answers_summary = answers_text

            with st.spinner("Generating final clean document from your selections..."):
                final_doc = call_gemini_direct(
                    [
                        {
                            "role": "user",
                            "content": f"Original Document:\n{st.session_state.raw_doc_text}\n\nConfirmed User Clarifications:\n{answers_text}\n\nGenerate the complete, clean, unambiguous final document now.",
                        }
                    ],
                    PHASE2_DOC_PROMPT,
                    json_mode=False,
                )

            st.session_state.final_doc = final_doc
            saved_messages = [
                {"role": "user", "content": answers_text},
                {"role": "assistant", "content": final_doc},
            ]
            saved_path = save_session_to_disk(st.session_state.doc_title, saved_messages, final_doc)
            st.success(f"Saved automatically to `{saved_path}`!")
            st.rerun()

# --- PHASE 2 UI: Show Confirmed Answers + Final Clean Document + Download ---
if st.session_state.final_doc:
    if st.session_state.submitted_answers_summary:
        with st.expander("📋 View Your Selected MCQ Answers", expanded=False):
            st.text(st.session_state.submitted_answers_summary)

    st.subheader("Final Clean Requirements Document")
    st.markdown(st.session_state.final_doc)

    col1, col2 = st.columns(2)
    with col1:
        docx_data = create_docx_bytes(st.session_state.final_doc)
        st.download_button(
            label="📥 Download Final Clean Document (.docx)",
            data=docx_data,
            file_name=f"Final_{st.session_state.doc_title}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True,
        )
    with col2:
        if st.button("➡️ Start New Chat for Next Document", use_container_width=True):
            st.session_state.raw_doc_text = ""
            st.session_state.mcq_questions = []
            st.session_state.submitted_answers_summary = ""
            st.session_state.final_doc = ""
            st.session_state.doc_title = "Requirements_Doc"
            st.session_state.uploader_key += 1
            st.rerun()