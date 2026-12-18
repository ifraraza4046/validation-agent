import io
import json
import os
import re
from datetime import datetime
import requests
import streamlit as st
from pypdf import PdfReader
from docx import Document
from pptx import Presentation
from pptx.util import Pt

# Load Gemini API key securely
API_KEY = st.secrets["GEMINI_API_KEY"]

HISTORY_DIR = "saved_sessions"
os.makedirs(HISTORY_DIR, exist_ok=True)


# 1. Multi-format document text extractor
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


# 2. Detect requested output format (Default = DOCX)
def detect_output_format(instructions: str, current_fmt: str = "docx") -> str:
    text = (instructions or "").lower()
    if any(k in text for k in ("ppt", "pptx", "powerpoint", "slide", "slides", "presentation")):
        return "pptx"
    if "pdf" in text:
        return "pdf"
    if any(k in text for k in ("markdown", ".md", "md format")):
        return "md"
    if any(k in text for k in ("docx", "word file", "word document")):
        return "docx"
    return current_fmt


# Helper to preserve **bold** markdown inside Word paragraphs and table cells
def add_formatted_runs(paragraph, text: str):
    parts = re.split(r"(\*\*.*?\*\*)", text)
    for part in parts:
        if part.startswith("**") and part.endswith("**") and len(part) > 4:
            run = paragraph.add_run(part[2:-2])
            run.bold = True
        else:
            paragraph.add_run(part)


# 3. Export to Word (.docx) — preserves Bold, Headings, Lists, and real Word Tables
def create_docx_bytes(content: str) -> bytes:
    doc = Document()
    lines = content.split("\n")
    i = 0
    while i < len(lines):
        raw_line = lines[i].strip()
        if not raw_line:
            i += 1
            continue

        # Handle Markdown Tables properly as real Word Tables
        if raw_line.startswith("|") and raw_line.endswith("|"):
            table_lines = []
            while i < len(lines) and lines[i].strip().startswith("|") and lines[i].strip().endswith("|"):
                tl = lines[i].strip()
                if not re.match(r"^\|[\s\-:|]+\|$", tl):
                    table_lines.append(tl)
                i += 1
            if table_lines:
                rows_data = [[cell.strip() for cell in tl.strip("|").split("|")] for tl in table_lines]
                num_cols = max(len(r) for r in rows_data)
                table = doc.add_table(rows=len(rows_data), cols=num_cols)
                table.style = "Table Grid"
                for r_idx, row in enumerate(rows_data):
                    for c_idx, val in enumerate(row):
                        cell = table.cell(r_idx, c_idx)
                        p = cell.paragraphs[0]
                        add_formatted_runs(p, val)
                        if r_idx == 0:
                            for run in p.runs:
                                run.bold = True
            continue

        if raw_line.startswith("# "):
            p = doc.add_heading(level=1)
            add_formatted_runs(p, raw_line[2:].strip())
        elif raw_line.startswith("## "):
            p = doc.add_heading(level=2)
            add_formatted_runs(p, raw_line[3:].strip())
        elif raw_line.startswith("### "):
            p = doc.add_heading(level=3)
            add_formatted_runs(p, raw_line[4:].strip())
        elif raw_line.startswith("- ") or raw_line.startswith("* "):
            p = doc.add_paragraph(style="List Bullet")
            add_formatted_runs(p, raw_line[2:].strip())
        elif re.match(r"^\d+\.\s+", raw_line):
            cleaned = re.sub(r"^\d+\.\s+", "", raw_line)
            p = doc.add_paragraph(style="List Number")
            add_formatted_runs(p, cleaned)
        else:
            p = doc.add_paragraph()
            add_formatted_runs(p, raw_line)
        i += 1

    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer.getvalue()


# 4. Export to PowerPoint (.pptx)
def create_pptx_bytes(content: str, title: str) -> bytes:
    prs = Presentation()
    title_slide = prs.slides.add_slide(prs.slide_layouts[0])
    title_slide.shapes.title.text = "Validated & Revised SRS"
    title_slide.placeholders[1].text = f"Document: {title}\nStandard: IEEE 830 / IEEE 29148"

    sections = content.split("\n## ")
    for sec in sections[1:]:
        lines = [l.strip() for l in sec.split("\n") if l.strip()]
        if not lines:
            continue
        heading = lines[0].replace("#", "").strip()
        body_lines = [l.lstrip("-* ").replace("**", "") for l in lines[1:] if not l.startswith("| :---")]

        chunk_size = 7
        for i in range(0, max(1, len(body_lines)), chunk_size):
            chunk = body_lines[i : i + chunk_size]
            slide = prs.slides.add_slide(prs.slide_layouts[1])
            slide.shapes.title.text = heading if i == 0 else f"{heading} (Cont.)"
            tf = slide.placeholders[1].text_frame
            tf.clear()
            for idx, item in enumerate(chunk):
                p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
                p.text = item[:220]
                p.font.size = Pt(14)

    buffer = io.BytesIO()
    prs.save(buffer)
    buffer.seek(0)
    return buffer.getvalue()


# 5. Pure-Python PDF generator (preserves Headings, Bold sizes, and clean layout)
def create_pdf_bytes(content: str) -> bytes:
    clean = content.encode("latin-1", "replace").decode("latin-1")
    items = []  # tuples of (font_tag, font_size, line_text)
    for raw_line in clean.split("\n"):
        line = raw_line.strip()
        if not line:
            items.append(("/F1", 10, ""))
            continue
        if line.startswith("# "):
            items.append(("/F2", 16, line[2:].replace("**", "").strip()))
        elif line.startswith("## "):
            items.append(("/F2", 13, line[3:].replace("**", "").strip()))
        elif line.startswith("### "):
            items.append(("/F2", 11, line[4:].replace("**", "").strip()))
        else:
            text = line.replace("**", "")
            while len(text) > 85:
                split_at = text.rfind(" ", 0, 85)
                if split_at == -1:
                    split_at = 85
                items.append(("/F1", 10, text[:split_at]))
                text = text[split_at:].strip()
            items.append(("/F1", 10, text))

    pages = [items[i : i + 44] for i in range(0, max(1, len(items)), 44)]
    objects = [b"1 0 obj << /Type /Catalog /Pages 2 0 R >> endobj\n"]
    page_ids = [3 + i * 2 for i in range(len(pages))]
    kids_str = " ".join(f"{pid} 0 R" for pid in page_ids)
    f1_id = 3 + len(pages) * 2
    f2_id = f1_id + 1
    objects.append(f"2 0 obj << /Type /Pages /Kids [{kids_str}] /Count {len(pages)} >> endobj\n".encode("latin-1"))

    for idx, page_items in enumerate(pages):
        page_id = 3 + idx * 2
        content_id = page_id + 1
        stream_cmds = ["BT", "50 755 Td"]
        for font_tag, size, ln in page_items:
            escaped = ln.replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")
            leading = size + 6
            stream_cmds.append(f"{font_tag} {size} Tf {leading} TL ({escaped}) Tj T*")
        stream_cmds.append("ET")
        stream_bytes = "\n".join(stream_cmds).encode("latin-1")

        objects.append(
            f"{page_id} 0 obj << /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] "
            f"/Resources << /Font << /F1 {f1_id} 0 R /F2 {f2_id} 0 R >> >> /Contents {content_id} 0 R >> endobj\n".encode("latin-1")
        )
        objects.append(
            f"{content_id} 0 obj << /Length {len(stream_bytes)} >> stream\n".encode("latin-1")
            + stream_bytes
            + b"\nendstream endobj\n"
        )

    objects.append(f"{f1_id} 0 obj << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> endobj\n".encode("latin-1"))
    objects.append(f"{f2_id} 0 obj << /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold >> endobj\n".encode("latin-1"))

    pdf_out = bytearray(b"%PDF-1.4\n")
    offsets = [0]
    for obj in objects:
        offsets.append(len(pdf_out))
        pdf_out.extend(obj)

    xref_pos = len(pdf_out)
    pdf_out.extend(f"xref\n0 {len(offsets)}\n".encode("latin-1"))
    pdf_out.extend(b"0000000000 65535 f \n")
    for off in offsets[1:]:
        pdf_out.extend(f"{off:010d} 00000 n \n".encode("latin-1"))

    pdf_out.extend(f"trailer << /Size {len(offsets)} /Root 1 0 R >>\nstartxref\n{xref_pos}\n%%EOF".encode("latin-1"))
    return bytes(pdf_out)


# 6. Build single dynamic file based on detected format
def build_requested_file(content: str, title: str, fmt: str):
    if fmt == "pptx":
        return (
            create_pptx_bytes(content, title),
            f"{title}_Revised_SRS.pptx",
            "application/vnd.openxmlformats-officedocument.presentationml.presentation",
            "📊 Download Revised SRS (.pptx)",
        )
    elif fmt == "pdf":
        return (
            create_pdf_bytes(content),
            f"{title}_Revised_SRS.pdf",
            "application/pdf",
            "📕 Download Revised SRS (.pdf)",
        )
    elif fmt == "md":
        return (
            content.encode("utf-8"),
            f"{title}_Revised_SRS.md",
            "text/markdown",
            "📝 Download Revised SRS (.md)",
        )
    else:
        return (
            create_docx_bytes(content),
            f"{title}_Revised_SRS.docx",
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            "📥 Download Revised SRS (.docx)",
        )


# 7. Save & load full chat sessions
def save_chat_session(
    session_id: str,
    doc_title: str,
    raw_srs: str,
    audit_data: dict,
    final_srs_md: str,
    output_fmt: str,
    chat_notes: list,
):
    payload = {
        "session_id": session_id,
        "doc_title": doc_title,
        "raw_srs": raw_srs,
        "audit_data": audit_data,
        "final_srs_md": final_srs_md,
        "output_fmt": output_fmt,
        "chat_notes": chat_notes,
    }
    path = os.path.join(HISTORY_DIR, f"{session_id}.json")
    with open(path, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)


# 8. Filter available standard Gemini text models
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


def call_gemini(system_prompt: str, user_prompt: str) -> str:
    models = get_available_models()
    headers = {"Content-Type": "application/json", "x-goog-api-key": API_KEY}
    payload = {
        "system_instruction": {"parts": [{"text": system_prompt}]},
        "contents": [{"role": "user", "parts": [{"text": user_prompt}]}],
        "generationConfig": {"temperature": 0.15},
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
    raise RuntimeError("\n".join(errors))


# 9. Prompts
AUDIT_AND_QUESTIONS_PROMPT = """
You are a Senior Software Requirements Engineering Auditor specializing in IEEE 830 and IEEE 29148 standards.
Analyze the provided SRS document for:
1. Ambiguity & Untestable/Vague Terms
2. Inconsistency & Conflicting Requirements
3. Incompleteness (missing edge cases, error handling, NFRs, undefined user roles)

Return ONLY valid JSON (no markdown fences) with this exact structure:
{
  "readiness_score": "65/100",
  "audit_summary_md": "A concise Markdown summary listing the detected Ambiguities, Inconsistencies, and Incompleteness issues with exact quotes/section IDs.",
  "questions": [
    {
      "id": "Q1",
      "defect_type": "Ambiguity | Inconsistency | Incompleteness",
      "quote_or_section": "Exact quote or section reference from the SRS",
      "question": "Clear question asking the user how to resolve this specific defect",
      "options": [
        "Concrete measurable Option A",
        "Concrete measurable Option B",
        "Concrete measurable Option C"
      ]
    }
  ]
}
"""

REWRITE_SRS_PROMPT = """
You are a Senior Software Requirements Engineer specializing in IEEE 830 and IEEE 29148 standards.
Produce a COMPLETE, CLEAN, UNAMBIGUOUS, CONSISTENT, and FULLY REVISED SRS document by integrating the user's confirmed answers into the original SRS.
- Replace every vague/ambiguous statement with concrete, measurable requirements.
- Resolve every contradiction/inconsistency according to the user's decision.
- Fill in all missing functional, non-functional, error-handling, and edge-case gaps.
- Preserve all valid requirements, IDs, and domain details.
- STRICTLY preserve the EXACT original document structure, section numbers, heading hierarchy, and table formats of the uploaded SRS. Do not reorder, rename, or remove original sections unless fixing a confirmed defect.
- Output clean, well-structured Markdown (#, ##, ###, and Markdown tables where appropriate).
"""

REFINE_CHAT_PROMPT = """
You are a Senior Software Requirements Engineer specializing in IEEE 830 and IEEE 29148 standards.
The user wants to refine or update their existing Revised SRS document via chat.
Apply the user's requested changes accurately while keeping the rest of the SRS intact, consistent, unambiguous, and in the exact same structure and table formats.
Output the FULL updated SRS document in clean Markdown (#, ##, ###) without extra conversational filler.
"""


# 10. Streamlit Web UI
st.set_page_config(page_title="ReqRefine AI — SRS Auditor & Refiner", layout="wide")
st.title("ReqRefine AI — Smart SRS Auditor & Refiner")
st.caption("Detects Ambiguity, Inconsistency & Incompleteness • Asks Smart Questions • Refines via Chat")

for key, default in [
    ("session_id", ""),
    ("raw_srs", ""),
    ("doc_title", "SRS_Document"),
    ("output_fmt", "docx"),
    ("audit_data", None),
    ("final_srs_md", ""),
    ("chat_notes", []),
    ("uploader_key", 0),
]:
    if key not in st.session_state:
        st.session_state[key] = default

# Top New Chat button
if st.sidebar.button("➕ New Chat", use_container_width=True):
    st.session_state.session_id = ""
    st.session_state.raw_srs = ""
    st.session_state.doc_title = "SRS_Document"
    st.session_state.output_fmt = "docx"
    st.session_state.audit_data = None
    st.session_state.final_srs_md = ""
    st.session_state.chat_notes = []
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
    height=130,
    key=f"txt_{st.session_state.uploader_key}",
)
custom_instructions = st.sidebar.text_input(
    "Output Format / Instructions (e.g. 'ppt', 'pdf' — default Word .docx):",
    key=f"inst_{st.session_state.uploader_key}",
)

if st.sidebar.button("🔍 Audit & Ask Questions", type="primary", use_container_width=True):
    raw_srs = extract_text(uploaded_file) if uploaded_file else pasted_text
    if not raw_srs.strip():
        st.sidebar.error("Please upload an SRS file or paste SRS text first.")
    else:
        doc_title = uploaded_file.name.rsplit(".", 1)[0] if uploaded_file else "Pasted_SRS"
        safe_title = "".join(c if c.isalnum() or c in ("-", "_") else "_" for c in doc_title)[:25]
        session_id = f"{datetime.now().strftime('%Y%m%d_%H%M%S')}_{safe_title}"

        st.session_state.session_id = session_id
        st.session_state.raw_srs = raw_srs
        st.session_state.doc_title = doc_title
        st.session_state.output_fmt = detect_output_format(custom_instructions, "docx")
        st.session_state.final_srs_md = ""
        st.session_state.chat_notes = []

        with st.spinner("Auditing SRS for Ambiguity, Inconsistency & Incompleteness..."):
            try:
                raw_json = call_gemini(
                    AUDIT_AND_QUESTIONS_PROMPT,
                    f"Audit this SRS document and generate clarification questions:\n\n{raw_srs}",
                )
                match = re.search(r"\{.*\}", raw_json, re.DOTALL)
                parsed = json.loads(match.group(0) if match else raw_json)
                st.session_state.audit_data = parsed
                save_chat_session(
                    session_id,
                    doc_title,
                    raw_srs,
                    parsed,
                    "",
                    st.session_state.output_fmt,
                    [],
                )
            except Exception as e:
                st.error(f"Audit failed: {e}")

# Chat History Sidebar
st.sidebar.divider()
st.sidebar.subheader("🕒 Chat History")
history_files = sorted([f for f in os.listdir(HISTORY_DIR) if f.endswith(".json")], reverse=True)
if history_files:
    for hf in history_files[:12]:
        label = hf.replace(".json", "")
        if st.sidebar.button(f"💬 {label}", key=f"hist_{hf}", use_container_width=True):
            with open(os.path.join(HISTORY_DIR, hf), "r", encoding="utf-8") as f:
                saved = json.load(f)
            st.session_state.session_id = saved.get("session_id", label)
            st.session_state.doc_title = saved.get("doc_title", "SRS_Document")
            st.session_state.raw_srs = saved.get("raw_srs", "")
            st.session_state.audit_data = saved.get("audit_data")
            st.session_state.final_srs_md = saved.get("final_srs_md", "")
            st.session_state.output_fmt = saved.get("output_fmt", "docx")
            st.session_state.chat_notes = saved.get("chat_notes", [])
            st.rerun()
else:
    st.sidebar.caption("No previous chats yet.")

# Main Workspace: Step 1 Findings + Step 2 Questions
if st.session_state.audit_data:
    data = st.session_state.audit_data
    st.subheader(f"📋 Audit Findings (Readiness Score: {data.get('readiness_score', 'N/A')})")
    st.markdown(data.get("audit_summary_md", ""))

    st.divider()
    st.subheader("❓ Resolve Ambiguity, Inconsistency & Incompleteness")
    st.info("Choose an option (or type your own answer) for each issue, then click **Remove All Defects & Generate Revised SRS**.")

    user_resolutions = []
    for idx, q in enumerate(data.get("questions", []), 1):
        badge = q.get("defect_type", "Issue")
        st.markdown(f"**{idx}. [{badge}] {q.get('question', '')}**")
        if q.get("quote_or_section"):
            st.caption(f"Reference in SRS: {q['quote_or_section']}")

        options = q.get("options", []) + ["Other (Write custom decision below)"]
        choice = st.radio(
            label=f"Select resolution for Q{idx}",
            options=options,
            key=f"q_radio_{idx}_{st.session_state.session_id}",
            label_visibility="collapsed",
        )
        custom_ans = ""
        if choice == "Other (Write custom decision below)":
            custom_ans = st.text_input(
                f"Enter your custom decision for Q{idx}:",
                key=f"q_custom_{idx}_{st.session_state.session_id}",
            )
        final_choice = custom_ans.strip() if (choice == "Other (Write custom decision below)" and custom_ans.strip()) else choice
        user_resolutions.append(
            f"- [{badge}] Issue ({q.get('quote_or_section', '')}): {q.get('question', '')}\n  -> Confirmed Resolution: {final_choice}"
        )

    if st.button("✨ Remove All Defects & Generate Revised SRS", type="primary", use_container_width=True):
        st.session_state.output_fmt = detect_output_format(custom_instructions, st.session_state.output_fmt)
        resolutions_text = "\n".join(user_resolutions)
        extra_note = f"\nAdditional User Instructions: {custom_instructions}" if custom_instructions.strip() else ""
        with st.spinner("Removing ambiguities, resolving conflicts, filling gaps, and rewriting complete SRS..."):
            try:
                revised_md = call_gemini(
                    REWRITE_SRS_PROMPT,
                    f"ORIGINAL SRS DOCUMENT:\n{st.session_state.raw_srs}\n\n"
                    f"CONFIRMED USER RESOLUTIONS FOR ALL DEFECTS:\n{resolutions_text}{extra_note}\n\n"
                    f"Generate the complete, defect-free IEEE 830 / 29148 SRS document now.",
                )
                st.session_state.final_srs_md = revised_md
                save_chat_session(
                    st.session_state.session_id,
                    st.session_state.doc_title,
                    st.session_state.raw_srs,
                    st.session_state.audit_data,
                    revised_md,
                    st.session_state.output_fmt,
                    st.session_state.chat_notes,
                )
            except Exception as e:
                st.error(f"SRS generation failed: {e}")

# Final Revised SRS + Follow-up Chat Refinement + Single Dynamic Download Button
if st.session_state.final_srs_md:
    st.divider()
    st.subheader("✅ Complete Defect-Free SRS Document")
    st.markdown(st.session_state.final_srs_md)

    if st.session_state.chat_notes:
        st.divider()
        st.subheader("💬 Refinement Chat Log")
        for note in st.session_state.chat_notes:
            with st.chat_message("user"):
                st.write(note["user"])
            with st.chat_message("assistant"):
                st.write(note["assistant"])

    follow_up = st.chat_input("Ask to refine this SRS further (e.g., 'Add PKR currency in FR-04', 'Give in PPT format')...")
    if follow_up:
        new_fmt = detect_output_format(follow_up, st.session_state.output_fmt)
        st.session_state.output_fmt = new_fmt

        with st.spinner("Refining your SRS based on your message..."):
            try:
                updated_md = call_gemini(
                    REFINE_CHAT_PROMPT,
                    f"CURRENT REVISED SRS DOCUMENT:\n{st.session_state.final_srs_md}\n\n"
                    f"USER REFINEMENT REQUEST:\n{follow_up}\n\n"
                    f"Apply the requested refinement and return the complete updated SRS.",
                )
                st.session_state.final_srs_md = updated_md
                st.session_state.chat_notes.append(
                    {
                        "user": follow_up,
                        "assistant": f"Updated the SRS document according to your request (Download format: {new_fmt.upper()}).",
                    }
                )
                save_chat_session(
                    st.session_state.session_id,
                    st.session_state.doc_title,
                    st.session_state.raw_srs,
                    st.session_state.audit_data,
                    updated_md,
                    st.session_state.output_fmt,
                    st.session_state.chat_notes,
                )
                st.rerun()
            except Exception as e:
                st.error(f"Refinement failed: {e}")

    st.divider()
    file_bytes, file_name, mime_type, btn_label = build_requested_file(
        st.session_state.final_srs_md,
        st.session_state.doc_title,
        st.session_state.output_fmt,
    )
    st.download_button(
        label=btn_label,
        data=file_bytes,
        file_name=file_name,
        mime=mime_type,
        type="primary",
        use_container_width=True,
    )