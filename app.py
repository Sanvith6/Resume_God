import streamlit as st
import docx
from docx.shared import RGBColor
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.opc.constants import RELATIONSHIP_TYPE
import io
from pathlib import Path
from copy import deepcopy

BASE_DIR = Path(__file__).resolve().parent
TEMPLATE_PATH = BASE_DIR / "template_resume.docx"
OUTPUT_PATH = BASE_DIR / "updated_resume.docx"

def add_hyperlink(paragraph, url, text):
    if not url:
        paragraph.add_run(text)
        return None

    url = normalize_hyperlink_target(url)

    part = paragraph.part
    r_id = part.relate_to(url, RELATIONSHIP_TYPE.HYPERLINK, is_external=True)

    hyperlink = OxmlElement('w:hyperlink')
    hyperlink.set(qn('r:id'), r_id)

    new_run = OxmlElement('w:r')
    rPr = OxmlElement('w:rPr')

    c = OxmlElement('w:color')
    c.set(qn('w:val'), '0000EE')
    rPr.append(c)

    u = OxmlElement('w:u')
    u.set(qn('w:val'), 'single')
    rPr.append(u)

    text_element = OxmlElement('w:t')
    text_element.text = text
    new_run.append(rPr)
    new_run.append(text_element)
    hyperlink.append(new_run)

    paragraph._p.append(hyperlink)
    return hyperlink


def add_field_hyperlink(paragraph, url, text):
    if not url:
        paragraph.add_run(text)
        return

    url = normalize_hyperlink_target(url)

    field_begin = OxmlElement("w:fldChar")
    field_begin.set(qn("w:fldCharType"), "begin")

    instruction = OxmlElement("w:instrText")
    instruction.set(qn("xml:space"), "preserve")
    instruction.text = f' HYPERLINK "{url}" '

    field_separate = OxmlElement("w:fldChar")
    field_separate.set(qn("w:fldCharType"), "separate")

    field_end = OxmlElement("w:fldChar")
    field_end.set(qn("w:fldCharType"), "end")

    for element in (field_begin, instruction, field_separate):
        run = OxmlElement("w:r")
        run.append(element)
        paragraph._p.append(run)

    display_run = paragraph.add_run(text)
    display_run.font.color.rgb = RGBColor(0, 0, 238)
    display_run.font.underline = True

    end_run = OxmlElement("w:r")
    end_run.append(field_end)
    paragraph._p.append(end_run)


def normalize_hyperlink_target(url):
    url = url.strip()
    if not url:
        return url

    lower_url = url.lower()
    known_schemes = (
        "http://",
        "https://",
        "mailto:",
        "tel:",
        "ftp://",
        "file://",
    )
    if lower_url.startswith(known_schemes):
        return url

    if "." in url and " " not in url:
        return f"https://{url}"

    return url


def split_nonempty_lines(text, max_items):
    lines = [line.strip() for line in text.splitlines() if line.strip()]
    return (lines + [""] * max_items)[:max_items]


def copy_paragraph_format(source, target):
    if source is target:
        return

    target.style = source.style
    if source._p.pPr is None:
        return
    source_ppr = deepcopy(source._p.pPr)
    if target._p.pPr is not None:
        target._p.remove(target._p.pPr)
    target._p.insert(0, source_ppr)


def set_paragraph_text(paragraph, text, bold=False):
    paragraph.clear()
    if text:
        run = paragraph.add_run(text)
        run.bold = bold


def set_labeled_line(paragraph, text):
    paragraph.clear()
    if not text:
        return

    label, separator, value = text.partition(":")
    if not separator:
        paragraph.add_run(text)
        return

    label_run = paragraph.add_run(f"{label}:")
    label_run.bold = True
    paragraph.add_run(value)


def set_project_line(paragraph, name, url, tech):
    paragraph.clear()
    name_run = paragraph.add_run(name)
    name_run.bold = True
    paragraph.add_run(" (")
    add_hyperlink(paragraph, url, "Repository")
    paragraph.add_run(") ")
    separator = paragraph.add_run("| Tech: ")
    separator.bold = True
    paragraph.add_run(tech)


def set_certification_line(paragraph, name, url):
    paragraph.clear()
    if not name:
        return
    add_hyperlink(paragraph, url, name)


def normalize_certification_heading(paragraph):
    for underline in paragraph._p.xpath(".//w:u"):
        underline.set(qn("w:val"), "single")


def fill_template_by_positions(doc, data_dict):
    paragraphs = doc.paragraphs
    if len(paragraphs) < 49:
        raise ValueError("The template structure is different than expected.")

    set_paragraph_text(paragraphs[3], data_dict["{{PROFILE}}"])
    set_paragraph_text(paragraphs[5], data_dict["{{EDUCATION}}"])
    set_paragraph_text(paragraphs[8], data_dict["{{INTERNSHIP_ROLE}}"], bold=True)

    for i, paragraph_index in enumerate(range(9, 14), start=1):
        set_paragraph_text(paragraphs[paragraph_index], data_dict[f"{{{{INTERNSHIP_B{i}}}}}"])

    project_slots = {
        1: (16, [17, 18, 19, 20]),
        2: (21, [22, 23, 24, 25]),
        3: (26, [27, 28, 29, 30]),
        4: (31, [32, 33, 34, 35]),
    }
    bullet_format_source = paragraphs[17]

    for project_number, (line_index, bullet_indices) in project_slots.items():
        set_project_line(
            paragraphs[line_index],
            data_dict.get(f"PROJECT{project_number}_NAME", ""),
            data_dict.get(f"PROJECT{project_number}_URL", ""),
            data_dict.get(f"PROJECT{project_number}_TECH", ""),
        )
        for bullet_number, paragraph_index in enumerate(bullet_indices, start=1):
            copy_paragraph_format(bullet_format_source, paragraphs[paragraph_index])
            set_paragraph_text(
                paragraphs[paragraph_index],
                data_dict[f"{{{{PROJECT{project_number}_B{bullet_number}}}}}"],
            )

    for paragraph_index, line in zip(range(38, 43), split_nonempty_lines(data_dict["{{TECH_STACK}}"], 5)):
        set_labeled_line(paragraphs[paragraph_index], line)

    for certificate_number, paragraph_index in enumerate(range(45, 49), start=1):
        set_certification_line(
            paragraphs[paragraph_index],
            data_dict.get(f"CERTIFICATION{certificate_number}_NAME", ""),
            data_dict.get(f"CERTIFICATION{certificate_number}_URL", ""),
        )

    normalize_certification_heading(paragraphs[44])


def document_has_placeholders(doc):
    for paragraph in doc.paragraphs:
        if "{{" in paragraph.text and "}}" in paragraph.text:
            return True
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    if "{{" in paragraph.text and "}}" in paragraph.text:
                        return True
    return False


def replace_placeholders_in_paragraph(paragraph, data_dict):
    for p in range(1, 5):
        placeholder = f'{{{{PROJECT{p}_LINE}}}}'
        if placeholder in paragraph.text:
            paragraph.clear()
            run = paragraph.add_run(f"{data_dict.get(f'PROJECT{p}_NAME', '')} (")
            run.bold = True
            add_hyperlink(paragraph, data_dict.get(f'PROJECT{p}_URL', ''), "Repository")
            run2 = paragraph.add_run(f") | Tech: {data_dict.get(f'PROJECT{p}_TECH', '')}")
            run2.italic = True

    for key, value in data_dict.items():
        if key.startswith('PROJECT'):
            continue
        replacement = value
        if len(replacement) > 130 and 'B' in key:
            replacement = replacement[:127] + "..."
        for run in paragraph.runs:
            if key in run.text:
                run.text = run.text.replace(key, replacement)


def replace_placeholders_in_runs(doc, data_dict):
    for paragraph in doc.paragraphs:
        replace_placeholders_in_paragraph(paragraph, data_dict)

    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    replace_placeholders_in_paragraph(paragraph, data_dict)


def populate_resume_document(doc, data_dict):
    if document_has_placeholders(doc):
        replace_placeholders_in_runs(doc, data_dict)
    else:
        fill_template_by_positions(doc, data_dict)

def main():
    st.set_page_config(page_title="Resume Builder", layout="wide")
    st.title("Resume Builder")
    st.session_state.setdefault("generated_resume", None)
    
    with st.form("resume_form"):
        st.header("Profile")
        profile = st.text_area("Profile Summary (2-3 lines)", key="PROFILE")
        
        st.header("Education")
        education = st.text_input("Education (e.g., Degree, University, Year)", key="EDUCATION")
        
        st.header("Internship")
        internship_role = st.text_input("Internship Role & Company", key="INTERNSHIP_ROLE")
        internship_bullets_text = st.text_area("Internship Bullets (Paste all 5 bullets here, each on a new line)", key="INTERNSHIP_BULLETS", height=150)
            
        st.header("Projects")
        projects = {}
        for p in range(1, 5):
            st.subheader(f"Project {p}")
            projects[f"PROJECT{p}_NAME"] = st.text_input(f"Project {p} Name", key=f"P{p}_NAME")
            projects[f"PROJECT{p}_URL"] = st.text_input(f"Project {p} Repository URL", key=f"P{p}_URL")
            projects[f"PROJECT{p}_TECH"] = st.text_input(f"Project {p} Tech Stack", key=f"P{p}_TECH")
            projects[f"PROJECT{p}_BULLETS_TEXT"] = st.text_area(f"Project {p} Bullets (Paste all 4 bullets here, each on a new line)", key=f"P{p}_BULLETS", height=150)
                
        st.header("Skills & Certifications")
        tech_stack = st.text_area("Technologies", key="TECH_STACK")
        certifications = {}
        for c in range(1, 5):
            st.subheader(f"Certification {c}")
            certifications[f"CERTIFICATION{c}_NAME"] = st.text_input(
                f"Certification {c} Name",
                key=f"CERT{c}_NAME",
            )
            certifications[f"CERTIFICATION{c}_URL"] = st.text_input(
                f"Certification {c} Link",
                key=f"CERT{c}_URL",
            )
        
        submitted = st.form_submit_button("Generate Resume")
        
        if submitted:
            data = {
                '{{PROFILE}}': profile,
                '{{EDUCATION}}': education,
                '{{INTERNSHIP_ROLE}}': internship_role,
                '{{TECH_STACK}}': tech_stack,
                '{{CERTIFICATIONS}}': ""
            }
            
            # Process Internship bullets
            intern_lines = [line.strip() for line in internship_bullets_text.split('\n') if line.strip()]
            for i in range(1, 6):
                data[f'{{{{INTERNSHIP_B{i}}}}}'] = intern_lines[i-1] if i <= len(intern_lines) else ""
                
            # Process Project bullets
            for p in range(1, 5):
                data[f'PROJECT{p}_NAME'] = projects.get(f'PROJECT{p}_NAME', '')
                data[f'PROJECT{p}_URL'] = projects.get(f'PROJECT{p}_URL', '')
                data[f'PROJECT{p}_TECH'] = projects.get(f'PROJECT{p}_TECH', '')
                
                proj_lines = [line.strip() for line in projects.get(f'PROJECT{p}_BULLETS_TEXT', '').split('\n') if line.strip()]
                for b in range(1, 5):
                    data[f'{{{{PROJECT{p}_B{b}}}}}'] = proj_lines[b-1] if b <= len(proj_lines) else ""

            for c in range(1, 5):
                data[f"CERTIFICATION{c}_NAME"] = certifications.get(f"CERTIFICATION{c}_NAME", "")
                data[f"CERTIFICATION{c}_URL"] = certifications.get(f"CERTIFICATION{c}_URL", "")
            
            try:
                if not TEMPLATE_PATH.exists():
                    raise FileNotFoundError(f"Template not found at {TEMPLATE_PATH}")

                doc = docx.Document(TEMPLATE_PATH)
                populate_resume_document(doc, data)
                
                doc_io = io.BytesIO()
                doc.save(doc_io)
                doc.save(OUTPUT_PATH)
                doc_io.seek(0)
                st.session_state.generated_resume = doc_io.getvalue()
                
                st.success("Resume generation successful!")
            except Exception as e:
                st.session_state.generated_resume = None
                st.error(f"Error generating document: {e}")

    if st.session_state.generated_resume:
        st.download_button(
            label="Download updated_resume.docx",
            data=st.session_state.generated_resume,
            file_name="updated_resume.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        )

if __name__ == "__main__":
    main()
