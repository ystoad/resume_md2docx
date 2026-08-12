import pypandoc
import os
import sys
from pathlib import Path
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH

INPUT_MD = "resume.md"
OUTPUT_DOCX = "resume.docx"
OUTPUT_PDF = "resume.pdf"

import re
import datetime

from angelaconstants import (
    CONTACT_FONT_NAME,
    CONTACT_FONT_SIZE,
    CONTACT_TEXT,
    FIRST_NAME,
    LAST_NAME,
    NAME_BOLD,
    NAME_FONT_NAME,
    NAME_FONT_SIZE,
    NAME_TEXT,
    TAGLINE_FONT_NAME,
    TAGLINE_FONT_SIZE,
    TAGLINE_POSITION_ADJUST,
    TAGLINE_TEXT,
)

def _slug_for_filename(s: str, maxlen: int = 40) -> str:
    """Create a filesystem-safe slug from a string."""
    s = s.strip()
    # remove characters that are not alphanumeric, space, dot, underscore or hyphen
    s = re.sub(r"[^\w\s-]", "", s)
    # replace whitespace with single hyphen
    s = re.sub(r"\s+", "-", s)
    # collapse multiple hyphens
    s = re.sub(r"-+", "-", s)
    if len(s) > maxlen:
        s = s[:maxlen].rstrip("-")
    return s

def clean_output_files():
    """Delete existing output files before conversion"""
    docx_path = Path(OUTPUT_DOCX)
    if docx_path.exists():
        docx_path.unlink()
        print(f"✔ Deleted existing {OUTPUT_DOCX}")

def md_to_docx():
    # Look for the specific .dotx template in the current directory
    template_name = "Bob-McBobface-Resume-Aug-2026-testcompany-testrole.dotx"
    template_path = Path(".") / template_name
    if not template_path.exists():
        raise FileNotFoundError(f"Template file not found in current directory: {template_name}")

    template_file = template_path.name
    
    pypandoc.convert_file(
        source_file=INPUT_MD,
        to="docx",
        outputfile=OUTPUT_DOCX,
        extra_args=[
            f"--reference-doc={template_file}",
            "--standalone",
            "--wrap=preserve"
        ]
    )
    
    # Add formatted header to the top of the docx
    doc = Document(OUTPUT_DOCX)
    
    # Insert new paragraph at the beginning with formatted header
    header_para = doc.paragraphs[0]._element
    new_para_element = doc.add_paragraph()._element
    doc.element.body.insert(0, new_para_element)
    
    # Get the newly inserted paragraph
    header_para = doc.paragraphs[0]
    
    # Add "NAME," in size 16 and bold
    run1 = header_para.add_run(NAME_TEXT)
    run1.bold = NAME_BOLD
    run1.font.size = Pt(NAME_FONT_SIZE)
    run1.font.name = NAME_FONT_NAME
    # center the header paragraph
    header_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    # Add tagline on same line
    run2 = header_para.add_run(TAGLINE_TEXT)
    run2.font.size = Pt(TAGLINE_FONT_SIZE)
    run2.font.name = TAGLINE_FONT_NAME
    # lower this text by 6 points vertically (insert w:position manually)
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    rpr = run2._element.get_or_add_rPr()
    pos = OxmlElement('w:position')
    pos.set(qn('w:val'), str(TAGLINE_POSITION_ADJUST))
    rpr.append(pos)
    
    # Insert contact paragraph immediately after header
    contact_para_element = doc.add_paragraph()._element
    doc.element.body.insert(1, contact_para_element)
    contact_para = doc.paragraphs[1]
    contact_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    # use regular hyphen rather than unicode non-breaking hyphen
    contact_run = contact_para.add_run(CONTACT_TEXT)
    contact_run.font.size = Pt(CONTACT_FONT_SIZE)
    contact_run.font.name = CONTACT_FONT_NAME
    
    # Add a blank line after header block
    doc.add_paragraph()
    
    doc.save(OUTPUT_DOCX)       

def md_to_pdf():
    pypandoc.convert_file(
        source_file=INPUT_MD,
        to="pdf",
        outputfile=OUTPUT_PDF,
        extra_args=[
            "--standalone",
            "--pdf-engine=wkhtmltopdf"
        ]
    )

def open_docx():
    """Open the generated DOCX file"""
    os.startfile(OUTPUT_DOCX)

if __name__ == "__main__":
    # Read company and brief from command-line arguments
    if len(sys.argv) < 3:
        print("Usage: python resume_tweaker.py <company_name> <brief_summary>")
        print("Example: python resume_tweaker.py GrantSparrow ProjectManager")
        sys.exit(1)

    company = sys.argv[1].strip()
    brief = sys.argv[2].strip()

    now = datetime.datetime.now()
    month = now.strftime("%b")
    year = now.strftime("%Y")

    company_slug = _slug_for_filename(company, maxlen=40) or "Company"
    brief_slug = _slug_for_filename(brief, maxlen=50) or "Summary"

    OUTPUT_DOCX = f"{FIRST_NAME}-{LAST_NAME}-Resume-{month}-{year}-{company_slug}-{brief_slug}.docx"

    # ensure globals updated for functions that use OUTPUT_DOCX
    globals()["OUTPUT_DOCX"] = OUTPUT_DOCX

    clean_output_files()
    md_to_docx()
    open_docx()
    # md_to_pdf()  # Requires wkhtmltopdf installation
    print(f"✔ Resume converted to {OUTPUT_DOCX}")