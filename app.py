import streamlit as st
from docx import Document
from docx.shared import Cm, Pt
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
from datetime import datetime
import io

# Helper function to extract text while keeping line breaks
def get_text_from_cell(cell):
    return "\n".join([p.text.strip() for p in cell.paragraphs if p.text.strip()])

def parse_docx(file):
    doc = Document(file)
    patients = []
    if doc.tables and len(doc.tables) > 0:
        table = doc.tables[0]
        for row in table.rows:
            if len(row.cells) < 4:
                continue
            pinfo = get_text_from_cell(row.cells[0])
            issues = get_text_from_cell(row.cells[1])
            labs = get_text_from_cell(row.cells[2])
            plan = get_text_from_cell(row.cells[3])
            if pinfo.strip():
                patients.append({
                    "patient_info": pinfo.strip(),
                    "issues": issues.strip(),
                    "labs": labs.strip(),
                    "plan": plan.strip()
                })
    return patients

def create_progress_notes(patients):
    doc = Document()
    # Set margins
    section = doc.sections[0]
    section.top_margin = Cm(1)
    section.bottom_margin = Cm(2)
    section.left_margin = Cm(5)
    section.right_margin = Cm(2)

    today = datetime.now().strftime("%d %B %Y")

    for idx, p in enumerate(patients):
        # Patient info top-right
        para = doc.add_paragraph()
        para.alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
        run = para.add_run(p["patient_info"])
        run.font.size = Pt(12)
        run.bold = True

        # 2 blank lines
        for _ in range(2):
            doc.add_paragraph()

        # Ward Round Notes + date
        para = doc.add_paragraph()
        run = para.add_run("Ward Round Notes")
        run.bold = True
        run.font.size = Pt(12)
        para.add_run("  " + today).font.size = Pt(11)

        # Issues (no blank line above)
        para = doc.add_paragraph()
        para.add_run("Issues").bold = True
        doc.add_paragraph(p["issues"] if p["issues"] else "")

        # On review (no blank line between)
        para = doc.add_paragraph()
        para.add_run("On review").bold = True
        doc.add_paragraph(p["labs"] if p["labs"] else "")

        # 4 blank lines
        for _ in range(4):
            doc.add_paragraph()

        # On examination
        para = doc.add_paragraph()
        para.add_run("On examination").bold = True

        # 4 blank lines
        for _ in range(4):
            doc.add_paragraph()

        # Plan
        para = doc.add_paragraph()
        para.add_run("Plan").bold = True
        doc.add_paragraph(p["plan"] if p["plan"] else "")

        if idx != len(patients) - 1:
            doc.add_page_break()

    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer

def format_preview_html(p):
    """Return HTML-styled preview of progress notes for one patient."""
    today = datetime.now().strftime("%d %B %Y")
    html = f"""
    <div style="text-align:right; font-size:16px; font-weight:bold;">
        {p['patient_info']}
    </div>
    <br><br>
    <div style="font-size:16px; font-weight:bold;">
        Ward Round Notes <span style="font-size:14px; font-style:italic; font-weight:normal;">{today}</span>
    </div>
    <div style="font-weight:bold;">Issues</div>
    <div>{p['issues'].replace('\n','<br>') if p['issues'] else ''}</div>
    <div style="font-weight:bold;">On review</div>
    <div>{p['labs'].replace('\n','<br>') if p['labs'] else ''}</div>
    <br><br><br><br>
    <div style="font-weight:bold;">On examination</div>
    <br><br><br><br>
    <div style="font-weight:bold;">Plan</div>
    <div>{p['plan'].replace('\n','<br>') if p['plan'] else ''}</div>
    """
    return html

# Streamlit UI
st.title("📋 Patient Progress Notes Generator")

uploaded_file = st.file_uploader("Upload patient list (.docx)", type=["docx"])

if uploaded_file is not None:
    patients = parse_docx(uploaded_file)
    if not patients:
        st.error("No valid patient rows found in the document.")
    else:
        st.success(f"✅ Found {len(patients)} patients in the file.")

        # Live preview with styling and page separators
        st.subheader("🔎 Live Preview")
        for idx, p in enumerate(patients):
            st.markdown(format_preview_html(p), unsafe_allow_html=True)

            if idx != len(patients) - 1:
                st.markdown(
                    "<hr style='border: 2px dashed #bbb; margin: 40px 0;'>",
                    unsafe_allow_html=True
                )

        if st.button("Generate Progress Notes"):
            output = create_progress_notes(patients)
            st.download_button(
                label="📥 Download Progress Notes",
                data=output,
                file_name="progress_notes.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            )
