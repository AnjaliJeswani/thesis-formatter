"""
Thesis Formatter Web App
------------------------
A Streamlit web application that checks a Microsoft Word document (.docx) 
against user-configurable thesis/report formatting rules, lists all issues found, 
and provides an automated one-click fix to generate a compliant document.

Configurable Formatting Rules:
1. Body text font (Times New Roman, Arial, Calibri, Cambria, or custom) & size
2. Line spacing (1.0, 1.15, 1.5, 2.0, or custom)
3. Page margins (0.5 to 2.0 inches on all 4 sides)
4. Heading 1 style (custom size, bold toggle)
5. Page numbers in footer (toggle requirement)

Run locally with:
    streamlit run thesis_formatter.py
"""

import io
import re
from typing import List, Dict, Tuple, Any, Optional
import streamlit as st
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn


# ==============================================================================
# Presets & Default Rules
# ==============================================================================

DEFAULT_RULES: Dict[str, Any] = {
    "font_name": "Times New Roman",
    "font_size": 12.0,
    "line_spacing": 1.5,
    "margin_inches": 1.0,
    "h1_size": 16.0,
    "h1_bold": True,
    "require_page_numbers": True,
}

PRESET_CONFIGS: Dict[str, Dict[str, Any]] = {
    "Generic Thesis (1in, TNR 12, 1.5 spacing)": {
        "font_name_choice": "Times New Roman",
        "custom_font": "",
        "font_size": 12.0,
        "spacing_choice": 1.5,
        "custom_spacing": 1.5,
        "margin_inches": 1.0,
        "h1_size": 16.0,
        "h1_bold": True,
        "require_page_numbers": True,
    },
    "APA Format": {
        "font_name_choice": "Times New Roman",
        "custom_font": "",
        "font_size": 12.0,
        "spacing_choice": 2.0,
        "custom_spacing": 2.0,
        "margin_inches": 1.0,
        "h1_size": 14.0,
        "h1_bold": True,
        "require_page_numbers": True,
    },
    "IEEE Format": {
        "font_name_choice": "Times New Roman",
        "custom_font": "",
        "font_size": 10.0,
        "spacing_choice": 1.0,
        "custom_spacing": 1.0,
        "margin_inches": 0.75,
        "h1_size": 12.0,
        "h1_bold": True,
        "require_page_numbers": False,
    },
}


# ==============================================================================
# Helper Functions & Low-Level Word XML Utilities
# ==============================================================================

def set_run_font_xml(run, font_name: str = "Times New Roman"):
    """
    Ensure the run's low-level XML contains w:rFonts for ascii, hAnsi, and cs
    so that Word renders the font consistently across all platforms and locales.
    """
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:ascii"), font_name)
    rFonts.set(qn("w:hAnsi"), font_name)
    rFonts.set(qn("w:cs"), font_name)


def set_style_font_xml(style, font_name: str = "Times New Roman"):
    """
    Ensure a Style's low-level XML contains w:rFonts definition.
    """
    try:
        rPr = style.element.get_or_add_rPr()
        rFonts = rPr.find(qn("w:rFonts"))
        if rFonts is None:
            rFonts = OxmlElement("w:rFonts")
            rPr.append(rFonts)
        rFonts.set(qn("w:ascii"), font_name)
        rFonts.set(qn("w:hAnsi"), font_name)
        rFonts.set(qn("w:cs"), font_name)
    except Exception:
        pass


def check_footer_has_page_number(footer) -> bool:
    """
    Checks whether a footer contains a dynamic Word PAGE field code or page number.
    Inspects raw XML for w:fldSimple or w:fldChar containing PAGE instruction.
    """
    if not footer:
        return False
    
    xml_str = footer._element.xml
    # Check for simple field: <w:fldSimple w:instr="PAGE" ... />
    if re.search(r'w:instr\s*=\s*"[^"]*\bPAGE\b[^"]*"', xml_str, re.IGNORECASE):
        return True
    
    # Check for complex field: <w:instrText> PAGE </w:instrText>
    if re.search(r'<w:instrText[^>]*>\s*PAGE\s*</w:instrText>', xml_str, re.IGNORECASE):
        return True
        
    # Check if text explicitly denotes page numbers
    for p in footer.paragraphs:
        if re.search(r'\bpage\s*\d+|\b\d+\s*of\s*\d+', p.text, re.IGNORECASE):
            return True

    return False


def add_page_number_to_footer(footer, font_name: str = "Times New Roman"):
    """
    Injects a centered dynamic PAGE number field (w:fldSimple) into the given footer.
    """
    # Use existing empty paragraph if available, or create a new one
    if footer.paragraphs and len(footer.paragraphs[0].text.strip()) == 0:
        p = footer.paragraphs[0]
    else:
        p = footer.add_paragraph()

    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.0

    # Add page number run
    run = p.add_run()
    run.font.name = font_name
    run.font.size = Pt(10)
    set_run_font_xml(run, font_name)

    # Append Word dynamic field for PAGE
    fldSimple = OxmlElement("w:fldSimple")
    fldSimple.set(qn("w:instr"), "PAGE")
    run._r.append(fldSimple)


def get_paragraph_snippet(text: str, max_len: int = 45) -> str:
    """Helper to return a trimmed snippet of paragraph text for reports."""
    clean = " ".join(text.split())
    if not clean:
        return "[Empty Line]"
    return clean if len(clean) <= max_len else clean[:max_len] + "..."


# ==============================================================================
# Rule Audit Engine (Configurable)
# ==============================================================================

def audit_document(doc: Document, rules: Optional[Dict[str, Any]] = None) -> Dict[str, Any]:
    """
    Audits a Word Document (.docx) against configurable thesis formatting rules.
    
    Parameters:
      doc: python-docx Document object
      rules: Dict containing:
        - font_name (str): Expected body font, e.g. "Times New Roman"
        - font_size (float): Expected body font size in pt, e.g. 12.0
        - line_spacing (float): Expected line spacing, e.g. 1.5
        - margin_inches (float): Expected margin in inches, e.g. 1.0
        - h1_size (float): Expected Heading 1 font size in pt, e.g. 16.0
        - h1_bold (bool): Whether Heading 1 must be bold, e.g. True
        - require_page_numbers (bool): Whether footer must have page numbers
    
    Returns a dictionary with:
      - issues: List of human-readable numbered issue strings
      - category_counts: Dict mapping rule categories to count of issues found
      - total_issues: Total number of issues found
      - passed_rules: List of rules that are completely compliant
      - stats: General document statistics (paragraphs, sections, headings)
    """
    if rules is None:
        rules = DEFAULT_RULES.copy()

    target_font_name = rules.get("font_name", "Times New Roman").strip()
    target_font_size = float(rules.get("font_size", 12.0))
    target_line_spacing = float(rules.get("line_spacing", 1.5))
    target_margin = float(rules.get("margin_inches", 1.0))
    target_h1_size = float(rules.get("h1_size", 16.0))
    target_h1_bold = bool(rules.get("h1_bold", True))
    require_page_numbers = bool(rules.get("require_page_numbers", True))

    issues: List[str] = []
    cat_counts = {
        "margins": 0,
        "body_font": 0,
        "line_spacing": 0,
        "heading_1": 0,
        "footer_pages": 0,
    }
    
    # --------------------------------------------------------------------------
    # Rule 1: Page margins
    # --------------------------------------------------------------------------
    margin_issues = []
    for sec_idx, section in enumerate(doc.sections):
        sec_prefix = f"Section {sec_idx + 1}" if len(doc.sections) > 1 else "Document"
        
        sides = [
            ("Top margin", section.top_margin),
            ("Bottom margin", section.bottom_margin),
            ("Left margin", section.left_margin),
            ("Right margin", section.right_margin),
        ]
        
        for side_name, val in sides:
            if val is None:
                margin_issues.append(f"{sec_prefix}: {side_name} is not set to {target_margin:.2f}\".")
            else:
                inches = val.inches
                if abs(inches - target_margin) > 0.05:
                    margin_issues.append(
                        f"{sec_prefix}: {side_name} is {inches:.2f}\" (required: exactly {target_margin:.2f}\")."
                    )

    cat_counts["margins"] = len(margin_issues)
    issues.extend(margin_issues)

    # --------------------------------------------------------------------------
    # Inspect Styles Defaults
    # --------------------------------------------------------------------------
    normal_font_name = None
    normal_font_size = None
    try:
        normal_style = doc.styles["Normal"]
        if normal_style.font.name:
            normal_font_name = normal_style.font.name
        if normal_style.font.size:
            normal_font_size = normal_style.font.size.pt
    except Exception:
        pass

    h1_style_bold = None
    h1_style_size = None
    try:
        h1_style = doc.styles["Heading 1"]
        h1_style_bold = h1_style.font.bold
        if h1_style.font.size:
            h1_style_size = h1_style.font.size.pt
    except Exception:
        pass

    # --------------------------------------------------------------------------
    # Rules 2, 3, 4: Body Text, Line Spacing, Heading 1
    # --------------------------------------------------------------------------
    body_font_issues = []
    spacing_issues = []
    h1_issues = []
    
    body_para_count = 0
    h1_para_count = 0

    for p_idx, p in enumerate(doc.paragraphs):
        p_num = p_idx + 1
        text = p.text.strip()
        snippet = get_paragraph_snippet(p.text)
        style_name = p.style.name if p.style else "Normal"
        
        is_heading_1 = "heading 1" in style_name.lower()

        if is_heading_1:
            h1_para_count += 1
            # Check Heading 1: bold & size
            is_bold = False
            has_correct_size = False
            
            if p.runs:
                runs_bold = [r.font.bold if r.font.bold is not None else (h1_style_bold or False) for r in p.runs]
                is_bold = all(runs_bold) if runs_bold else False
                
                run_sizes = []
                for r in p.runs:
                    if r.font.size is not None:
                        run_sizes.append(r.font.size.pt)
                    elif h1_style_size is not None:
                        run_sizes.append(h1_style_size)
                    else:
                        run_sizes.append(None)
                
                if run_sizes and all(s is not None and abs(s - target_h1_size) <= 0.2 for s in run_sizes):
                    has_correct_size = True
            else:
                is_bold = bool(h1_style_bold)
                has_correct_size = bool(h1_style_size and abs(h1_style_size - target_h1_size) <= 0.2)

            if target_h1_bold and not is_bold:
                h1_issues.append(
                    f"Heading 1 at Paragraph {p_num} (\"{snippet}\"): Style is not Bold (required: Bold)."
                )
            elif not target_h1_bold and is_bold:
                h1_issues.append(
                    f"Heading 1 at Paragraph {p_num} (\"{snippet}\"): Style is Bold (required: Normal weight)."
                )

            if not has_correct_size:
                actual_size_str = (
                    f"{run_sizes[0]:.1f}pt" if (p.runs and run_sizes and run_sizes[0]) 
                    else (f"{h1_style_size}pt" if h1_style_size else "default size")
                )
                h1_issues.append(
                    f"Heading 1 at Paragraph {p_num} (\"{snippet}\"): Size is {actual_size_str} (required: {target_h1_size:g}pt)."
                )

        else:
            # Body paragraph
            if not text:
                continue
                
            body_para_count += 1

            # Font name & size
            para_fonts = set()
            para_sizes = set()

            if p.runs:
                for r in p.runs:
                    f_name = r.font.name or normal_font_name or "Calibri (Default)"
                    f_size = r.font.size.pt if r.font.size is not None else (normal_font_size or 11.0)
                    para_fonts.add(f_name)
                    para_sizes.add(round(f_size, 1))
            else:
                para_fonts.add(normal_font_name or "Calibri (Default)")
                para_sizes.add(round(normal_font_size or 11.0, 1))

            # Validate font name
            non_matching_fonts = [f for f in para_fonts if target_font_name.lower() not in f.lower()]
            if non_matching_fonts:
                body_font_issues.append(
                    f"Paragraph {p_num} (\"{snippet}\"): Font is '{', '.join(non_matching_fonts)}' (required: '{target_font_name}')."
                )

            # Validate font size
            non_matching_sizes = [s for s in para_sizes if abs(s - target_font_size) > 0.2]
            if non_matching_sizes:
                sizes_str = ", ".join(f"{s}pt" for s in non_matching_sizes)
                body_font_issues.append(
                    f"Paragraph {p_num} (\"{snippet}\"): Font size is {sizes_str} (required: {target_font_size:g}pt)."
                )

            # Line spacing
            line_spacing = p.paragraph_format.line_spacing
            if line_spacing is None:
                spacing_issues.append(
                    f"Paragraph {p_num} (\"{snippet}\"): Line spacing is not set to {target_line_spacing} (default/unspecified spacing)."
                )
            elif abs(line_spacing - target_line_spacing) > 0.05:
                spacing_issues.append(
                    f"Paragraph {p_num} (\"{snippet}\"): Line spacing is {line_spacing:.2f} (required: {target_line_spacing})."
                )

    cat_counts["body_font"] = len(body_font_issues)
    cat_counts["line_spacing"] = len(spacing_issues)
    cat_counts["heading_1"] = len(h1_issues)

    issues.extend(body_font_issues)
    issues.extend(spacing_issues)
    issues.extend(h1_issues)

    # --------------------------------------------------------------------------
    # Rule 5: Page Numbers in Footer (if required)
    # --------------------------------------------------------------------------
    footer_issues = []
    if require_page_numbers:
        for sec_idx, section in enumerate(doc.sections):
            sec_prefix = f"Section {sec_idx + 1}" if len(doc.sections) > 1 else "Document"
            if not check_footer_has_page_number(section.footer):
                footer_issues.append(
                    f"{sec_prefix}: Footer is missing dynamic page numbers."
                )

    cat_counts["footer_pages"] = len(footer_issues)
    issues.extend(footer_issues)

    # Calculate passed rules
    passed_rules = []
    if cat_counts["margins"] == 0:
        passed_rules.append(f"Page Margins ({target_margin:.2f}\")")
    if cat_counts["body_font"] == 0:
        passed_rules.append(f"Body Font ({target_font_name}, {target_font_size:g}pt)")
    if cat_counts["line_spacing"] == 0:
        passed_rules.append(f"Line Spacing ({target_line_spacing})")
    if cat_counts["heading_1"] == 0:
        passed_rules.append(f"Heading 1 ({target_h1_size:g}pt{', Bold' if target_h1_bold else ''})")
    if not require_page_numbers or cat_counts["footer_pages"] == 0:
        passed_rules.append("Footer Page Numbers")

    return {
        "issues": issues,
        "category_counts": cat_counts,
        "total_issues": len(issues),
        "passed_rules": passed_rules,
        "stats": {
            "total_paragraphs": len(doc.paragraphs),
            "body_paragraphs": body_para_count,
            "heading_1_paragraphs": h1_para_count,
            "total_sections": len(doc.sections),
        },
    }


# ==============================================================================
# Auto-Fix Engine (Configurable)
# ==============================================================================

def auto_fix_document(doc: Document, rules: Optional[Dict[str, Any]] = None) -> Tuple[Document, Dict[str, int]]:
    """
    Applies auto-formatting fixes to ensure 100% compliance with active rules:
    - Sets all section margins to rules['margin_inches'].
    - Sets 'Normal' style and body paragraphs to rules['font_name'] and rules['font_size'].
    - Sets all body paragraph line spacing to rules['line_spacing'].
    - Sets 'Heading 1' style and paragraphs to rules['h1_size'] and rules['h1_bold'].
    - Injects centered dynamic page numbers into footers if rules['require_page_numbers'] is True.

    Returns the modified doc and a dictionary of fix metrics.
    """
    if rules is None:
        rules = DEFAULT_RULES.copy()

    target_font_name = rules.get("font_name", "Times New Roman").strip()
    target_font_size = float(rules.get("font_size", 12.0))
    target_line_spacing = float(rules.get("line_spacing", 1.5))
    target_margin = float(rules.get("margin_inches", 1.0))
    target_h1_size = float(rules.get("h1_size", 16.0))
    target_h1_bold = bool(rules.get("h1_bold", True))
    require_page_numbers = bool(rules.get("require_page_numbers", True))

    fixes_applied = {
        "margins_fixed": 0,
        "body_paragraphs_fixed": 0,
        "line_spacing_fixed": 0,
        "heading_1_fixed": 0,
        "footers_fixed": 0,
    }

    # 1. Fix Margins
    for section in doc.sections:
        section.top_margin = Inches(target_margin)
        section.bottom_margin = Inches(target_margin)
        section.left_margin = Inches(target_margin)
        section.right_margin = Inches(target_margin)
        fixes_applied["margins_fixed"] += 1

    # 2. Fix 'Normal' and 'Heading 1' Document Styles
    try:
        normal_style = doc.styles["Normal"]
        normal_style.font.name = target_font_name
        normal_style.font.size = Pt(target_font_size)
        normal_style.paragraph_format.line_spacing = target_line_spacing
        set_style_font_xml(normal_style, target_font_name)
    except Exception:
        pass

    try:
        h1_style = doc.styles["Heading 1"]
        h1_style.font.name = target_font_name
        h1_style.font.size = Pt(target_h1_size)
        h1_style.font.bold = target_h1_bold
        set_style_font_xml(h1_style, target_font_name)
    except Exception:
        pass

    # 3. Fix Paragraphs and Runs
    for p in doc.paragraphs:
        style_name = p.style.name if p.style else "Normal"
        is_heading_1 = "heading 1" in style_name.lower()

        if is_heading_1:
            # Fix Heading 1
            p.paragraph_format.space_before = Pt(12)
            p.paragraph_format.space_after = Pt(6)
            
            if not p.runs and p.text:
                text = p.text
                p.text = ""
                r = p.add_run(text)
                r.font.name = target_font_name
                r.font.size = Pt(target_h1_size)
                r.font.bold = target_h1_bold
                set_run_font_xml(r, target_font_name)
            else:
                for run in p.runs:
                    run.font.name = target_font_name
                    run.font.size = Pt(target_h1_size)
                    run.font.bold = target_h1_bold
                    set_run_font_xml(run, target_font_name)
            
            fixes_applied["heading_1_fixed"] += 1

        else:
            # Fix Body Paragraph
            p.paragraph_format.line_spacing = target_line_spacing
            fixes_applied["line_spacing_fixed"] += 1

            if not p.runs and p.text:
                text = p.text
                p.text = ""
                r = p.add_run(text)
                r.font.name = target_font_name
                r.font.size = Pt(target_font_size)
                set_run_font_xml(r, target_font_name)
            else:
                for run in p.runs:
                    run.font.name = target_font_name
                    run.font.size = Pt(target_font_size)
                    set_run_font_xml(run, target_font_name)
            
            if p.text.strip():
                fixes_applied["body_paragraphs_fixed"] += 1

    # 4. Fix Footers with Dynamic Page Numbers (if required)
    if require_page_numbers:
        for section in doc.sections:
            if not check_footer_has_page_number(section.footer):
                add_page_number_to_footer(section.footer, font_name=target_font_name)
                fixes_applied["footers_fixed"] += 1

    return doc, fixes_applied


def save_doc_to_bytes(doc: Document) -> bytes:
    """Saves a Document instance to an in-memory BytesIO buffer."""
    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer.getvalue()


def create_sample_thesis_document() -> bytes:
    """
    Generates a sample non-compliant thesis document in-memory for testing purposes.
    Contains deliberate formatting violations across standard rules.
    """
    doc = Document()

    # Intentionally bad margins (0.5 inch top/bottom, 1.5 inch left/right)
    for section in doc.sections:
        section.top_margin = Inches(0.5)
        section.bottom_margin = Inches(0.5)
        section.left_margin = Inches(1.5)
        section.right_margin = Inches(1.5)

    # Heading 1 (Wrong font size 14pt, not bold, Arial)
    h1 = doc.add_paragraph("Chapter 1: Introduction and Literature Review", style="Heading 1")
    for r in h1.runs:
        r.font.name = "Arial"
        r.font.size = Pt(14)
        r.font.bold = False

    # Body Paragraph 1 (Calibri 11pt, single line spacing 1.0)
    p1 = doc.add_paragraph(
        "Academic research writing demands rigorous formatting to maintain readability, consistency, "
        "and standard archival quality across university departments. This sample paragraph is intentionally "
        "formatted in Calibri 11pt with single line spacing to demonstrate automated compliance auditing."
    )
    p1.paragraph_format.line_spacing = 1.0
    for r in p1.runs:
        r.font.name = "Calibri"
        r.font.size = Pt(11)

    # Heading 1 #2 (Wrong size 18pt, bold, Courier)
    h2 = doc.add_paragraph("Chapter 2: Research Methodology", style="Heading 1")
    for r in h2.runs:
        r.font.name = "Courier New"
        r.font.size = Pt(18)
        r.font.bold = False

    # Body Paragraph 2 (Georgia 10.5pt, 1.15 line spacing)
    p2 = doc.add_paragraph(
        "The quantitative methodology employs stratified random sampling across heterogeneous test groups. "
        "Data was gathered over four sequential quarters and normalized against international baselines. "
        "Notice that this section lacks standard Times New Roman 12pt styling and has non-standard 1.15 spacing."
    )
    p2.paragraph_format.line_spacing = 1.15
    for r in p2.runs:
        r.font.name = "Georgia"
        r.font.size = Pt(10.5)

    # No footer page numbers added intentionally
    return save_doc_to_bytes(doc)


# ==============================================================================
# Streamlit User Interface
# ==============================================================================

def main():
    st.set_page_config(
        page_title="Thesis Formatting Auditor & Auto-Fixer",
        page_icon="🎓",
        layout="wide",
        initial_sidebar_state="expanded",
    )

    # Custom CSS for polished academic UI
    st.markdown(
        """
        <style>
        .main-header {
            font-family: 'Segoe UI', system-ui, sans-serif;
            background: linear-gradient(135deg, #1e3a8a 0%, #3b82f6 100%);
            color: white;
            padding: 24px 30px;
            border-radius: 12px;
            margin-bottom: 24px;
            box-shadow: 0 4px 14px rgba(0,0,0,0.08);
        }
        .main-header h1 {
            color: #ffffff !important;
            margin: 0;
            font-size: 2.1rem;
            font-weight: 700;
        }
        .main-header p {
            color: #e0e7ff;
            margin-top: 6px;
            margin-bottom: 0;
            font-size: 1.05rem;
        }
        .summary-card {
            background-color: #f0fdf4;
            border: 1px solid #bbf7d0;
            border-left: 5px solid #16a34a;
            border-radius: 8px;
            padding: 14px 18px;
            margin-bottom: 20px;
            color: #166534;
            font-size: 0.98rem;
        }
        .rule-card {
            background-color: #f8fafc;
            border: 1px solid #e2e8f0;
            border-radius: 8px;
            padding: 14px 18px;
            margin-bottom: 10px;
        }
        .issue-box {
            background-color: #fff1f2;
            border-left: 4px solid #e11d48;
            padding: 12px 16px;
            border-radius: 4px;
            margin-bottom: 8px;
            font-size: 0.95rem;
            color: #881337;
        }
        .success-box {
            background-color: #f0fdf4;
            border-left: 4px solid #16a34a;
            padding: 16px 20px;
            border-radius: 6px;
            margin-bottom: 16px;
            color: #14532d;
            font-weight: 500;
        }
        .fix-box {
            background-color: #eff6ff;
            border-left: 4px solid #2563eb;
            padding: 14px 18px;
            border-radius: 6px;
            margin-bottom: 16px;
            color: #1e3a8a;
        }
        .badge-fail {
            background-color: #fee2e2;
            color: #991b1b;
            padding: 3px 8px;
            border-radius: 12px;
            font-weight: 600;
            font-size: 0.82rem;
        }
        .badge-pass {
            background-color: #dcfce7;
            color: #166534;
            padding: 3px 8px;
            border-radius: 12px;
            font-weight: 600;
            font-size: 0.82rem;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )

    # Top Header
    st.markdown(
        """
        <div class="main-header">
            <h1>🎓 Thesis & Report Formatting Auditor</h1>
            <p>Automated formatting compliance checker & one-click auto-fixer for academic thesis documents (.docx)</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    # ==========================================================================
    # SIDEBAR: Configurable Formatting Preferences & UI
    # ==========================================================================
    
    # Initialize preference session states if not present
    default_preset = "Generic Thesis (1in, TNR 12, 1.5 spacing)"
    if "pref_preset" not in st.session_state:
        st.session_state["pref_preset"] = default_preset
        preset_vals = PRESET_CONFIGS[default_preset]
        st.session_state["pref_font_choice"] = preset_vals["font_name_choice"]
        st.session_state["pref_custom_font"] = preset_vals["custom_font"]
        st.session_state["pref_font_size"] = preset_vals["font_size"]
        st.session_state["pref_spacing_choice"] = preset_vals["spacing_choice"]
        st.session_state["pref_custom_spacing"] = preset_vals["custom_spacing"]
        st.session_state["pref_margin"] = preset_vals["margin_inches"]
        st.session_state["pref_h1_size"] = preset_vals["h1_size"]
        st.session_state["pref_h1_bold"] = preset_vals["h1_bold"]
        st.session_state["pref_require_pages"] = preset_vals["require_page_numbers"]

    # Callback when preset dropdown changes
    def handle_preset_change():
        chosen = st.session_state["pref_preset"]
        if chosen in PRESET_CONFIGS:
            vals = PRESET_CONFIGS[chosen]
            st.session_state["pref_font_choice"] = vals["font_name_choice"]
            st.session_state["pref_custom_font"] = vals["custom_font"]
            st.session_state["pref_font_size"] = vals["font_size"]
            st.session_state["pref_spacing_choice"] = vals["spacing_choice"]
            st.session_state["pref_custom_spacing"] = vals["custom_spacing"]
            st.session_state["pref_margin"] = vals["margin_inches"]
            st.session_state["pref_h1_size"] = vals["h1_size"]
            st.session_state["pref_h1_bold"] = vals["h1_bold"]
            st.session_state["pref_require_pages"] = vals["require_page_numbers"]

    # Callback to reset to defaults
    def handle_reset_defaults():
        st.session_state["pref_preset"] = "Generic Thesis (1in, TNR 12, 1.5 spacing)"
        vals = PRESET_CONFIGS["Generic Thesis (1in, TNR 12, 1.5 spacing)"]
        st.session_state["pref_font_choice"] = vals["font_name_choice"]
        st.session_state["pref_custom_font"] = vals["custom_font"]
        st.session_state["pref_font_size"] = vals["font_size"]
        st.session_state["pref_spacing_choice"] = vals["spacing_choice"]
        st.session_state["pref_custom_spacing"] = vals["custom_spacing"]
        st.session_state["pref_margin"] = vals["margin_inches"]
        st.session_state["pref_h1_size"] = vals["h1_size"]
        st.session_state["pref_h1_bold"] = vals["h1_bold"]
        st.session_state["pref_require_pages"] = vals["require_page_numbers"]

    with st.sidebar:
        # Sidebar Title & Description
        st.sidebar.markdown("## ⚙️ Formatting Preferences")
        st.sidebar.markdown(
            "Customize the thesis formatting guidelines or choose an academic preset below."
        )

        # Preset Selectbox
        preset_options = ["Custom", "IEEE Format", "APA Format", "Generic Thesis (1in, TNR 12, 1.5 spacing)"]
        st.sidebar.selectbox(
            "📋 Preset Format",
            options=preset_options,
            key="pref_preset",
            on_change=handle_preset_change,
            help="Select a standard academic preset to auto-populate the fields, or choose Custom to fine-tune.",
        )

        st.sidebar.divider()

        # Section 1: Text Style
        st.sidebar.subheader("🔤 Text Style")
        
        font_options = ["Times New Roman", "Arial", "Calibri", "Cambria", "Other"]
        selected_font_choice = st.sidebar.selectbox(
            "Body Font Family",
            options=font_options,
            key="pref_font_choice",
            help="Primary font required for standard body paragraphs.",
        )

        if selected_font_choice == "Other":
            custom_font_input = st.sidebar.text_input(
                "Enter Custom Font Name",
                key="pref_custom_font",
                placeholder="e.g. Garamond, Palatino",
            )
            active_font_name = custom_font_input.strip() if custom_font_input.strip() else "Times New Roman"
        else:
            active_font_name = selected_font_choice

        active_font_size = st.sidebar.number_input(
            "Body Font Size (pt)",
            min_value=8,
            max_value=24,
            value=int(st.session_state.get("pref_font_size", 12)),
            step=1,
            key="pref_font_size",
            help="Required font size in points (range: 8-24).",
        )

        spacing_options = [1.0, 1.15, 1.5, 2.0, "Custom"]
        selected_spacing_choice = st.sidebar.selectbox(
            "Line Spacing",
            options=spacing_options,
            key="pref_spacing_choice",
            help="Required paragraph line spacing.",
        )

        if selected_spacing_choice == "Custom":
            active_line_spacing = st.sidebar.number_input(
                "Custom Line Spacing Value",
                min_value=0.5,
                max_value=4.0,
                value=float(st.session_state.get("pref_custom_spacing", 1.5)),
                step=0.05,
                key="pref_custom_spacing",
                help="Custom line spacing multiple (e.g. 1.25, 1.75).",
            )
        else:
            active_line_spacing = float(selected_spacing_choice)

        st.sidebar.divider()

        # Section 2: Layout
        st.sidebar.subheader("📐 Layout")
        active_margin = st.sidebar.number_input(
            "Page Margins (inches)",
            min_value=0.5,
            max_value=2.0,
            value=float(st.session_state.get("pref_margin", 1.0)),
            step=0.1,
            key="pref_margin",
            help="Uniform page margin applied to top, bottom, left, and right sides (range: 0.5 - 2.0 inches).",
        )

        st.sidebar.divider()

        # Section 3: Headings
        st.sidebar.subheader("📑 Headings")
        active_h1_size = st.sidebar.number_input(
            "Heading 1 Font Size (pt)",
            min_value=10,
            max_value=32,
            value=int(st.session_state.get("pref_h1_size", 16)),
            step=1,
            key="pref_h1_size",
            help="Required font size for Heading 1 style paragraphs (range: 10-32).",
        )

        active_h1_bold = st.sidebar.checkbox(
            "Heading 1 Must Be Bold",
            value=bool(st.session_state.get("pref_h1_bold", True)),
            key="pref_h1_bold",
            help="When checked, requires Heading 1 styles to be bold.",
        )

        st.sidebar.divider()

        # Section 4: Checks
        st.sidebar.subheader("✅ Checks")
        active_require_pages = st.sidebar.checkbox(
            "Require Page Numbers in Footer",
            value=bool(st.session_state.get("pref_require_pages", True)),
            key="pref_require_pages",
            help="When checked, flags documents missing dynamic PAGE numbers in section footers.",
        )

        st.sidebar.divider()

        # Reset Button
        st.sidebar.button(
            "🔄 Reset to Defaults",
            on_click=handle_reset_defaults,
            use_container_width=True,
            help="Resets all preferences to Generic Thesis default values.",
        )

        # Test Sample Section
        st.sidebar.subheader("🧪 Test Sample File")
        st.write("Generate a sample `.docx` containing deliberate formatting violations:")
        sample_bytes = create_sample_thesis_document()
        st.download_button(
            label="📥 Download Sample Non-Compliant .docx",
            data=sample_bytes,
            file_name="sample_thesis_unformatted.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True,
        )
        
        st.caption("🔒 **100% Offline & Private**: All document inspection and fixing runs locally in memory. No files are saved to disk or sent to external APIs.")

    # Build dynamic RULES dictionary from active sidebar preferences
    RULES: Dict[str, Any] = {
        "font_name": active_font_name,
        "font_size": float(active_font_size),
        "line_spacing": float(active_line_spacing),
        "margin_inches": float(active_margin),
        "h1_size": float(active_h1_size),
        "h1_bold": bool(active_h1_bold),
        "require_page_numbers": bool(active_require_pages),
    }

    # Summary Card above File Uploader
    summary_parts = [
        f"**{RULES['font_name']}**",
        f"**{RULES['font_size']:g}pt**",
        f"**{RULES['line_spacing']}** spacing",
        f"**{RULES['margin_inches']:.2f}in** margins",
        f"Heading 1: **{RULES['h1_size']:g}pt**{' (Bold)' if RULES['h1_bold'] else ' (Normal)'}",
        f"Footer Pages: **{'Required' if RULES['require_page_numbers'] else 'Optional'}**",
    ]
    summary_text = ", ".join(summary_parts)
    
    st.markdown(
        f"""
        <div class="summary-card">
            <strong>📋 Active Rules:</strong> Checking against {summary_text}
        </div>
        """,
        unsafe_allow_html=True,
    )

    # Main Area: File Upload
    st.subheader("1. Upload Thesis Document")
    uploaded_file = st.file_uploader(
        "Choose a Word document (.docx) to check",
        type=["docx"],
        help="Upload a standard Microsoft Word .docx document to audit.",
    )

    if not uploaded_file:
        st.info("👆 Please upload a `.docx` file above (or download the sample file from the sidebar) to start the formatting audit.")
        return

    # Read uploaded document into memory
    original_filename = uploaded_file.name
    try:
        file_bytes = uploaded_file.read()
        doc = Document(io.BytesIO(file_bytes))
    except Exception as e:
        st.error(f"❌ Error loading Word document: {str(e)}. Please ensure the file is a valid, uncorrupted .docx document.")
        return

    # Perform Rule Audit using dynamic RULES
    audit_results = audit_document(doc, rules=RULES)
    total_issues = audit_results["total_issues"]
    cat_counts = audit_results["category_counts"]
    stats = audit_results["stats"]

    # Metrics Summary
    st.subheader("2. Compliance Audit Summary")
    
    col1, col2, col3, col4 = st.columns(4)
    with col1:
        if total_issues == 0:
            st.metric("Audit Status", "Passed (100%)", delta="Compliant")
        else:
            st.metric("Issues Found", f"{total_issues}", delta=f"-{total_issues} violations", delta_color="inverse")
    with col2:
        st.metric("Paragraphs Analyzed", f"{stats['total_paragraphs']}")
    with col3:
        st.metric("Heading 1 Count", f"{stats['heading_1_paragraphs']}")
    with col4:
        st.metric("Sections", f"{stats['total_sections']}")

    # Rule-by-rule status badges
    st.write("**Rule Compliance Status:**")
    rc1, rc2, rc3, rc4, rc5 = st.columns(5)
    
    with rc1:
        lbl = f"Margins ({RULES['margin_inches']:.1f}\")"
        if cat_counts["margins"] == 0:
            st.markdown(f"✅ **{lbl}**: <span class='badge-pass'>Pass</span>", unsafe_allow_html=True)
        else:
            st.markdown(f"❌ **{lbl}**: <span class='badge-fail'>{cat_counts['margins']} Issue(s)</span>", unsafe_allow_html=True)
            
    with rc2:
        lbl = f"Font ({RULES['font_name']}, {RULES['font_size']:g}pt)"
        if cat_counts["body_font"] == 0:
            st.markdown(f"✅ **{lbl}**: <span class='badge-pass'>Pass</span>", unsafe_allow_html=True)
        else:
            st.markdown(f"❌ **{lbl}**: <span class='badge-fail'>{cat_counts['body_font']} Issue(s)</span>", unsafe_allow_html=True)
            
    with rc3:
        lbl = f"Spacing ({RULES['line_spacing']})"
        if cat_counts["line_spacing"] == 0:
            st.markdown(f"✅ **{lbl}**: <span class='badge-pass'>Pass</span>", unsafe_allow_html=True)
        else:
            st.markdown(f"❌ **{lbl}**: <span class='badge-fail'>{cat_counts['line_spacing']} Issue(s)</span>", unsafe_allow_html=True)
            
    with rc4:
        lbl = f"Heading 1 ({RULES['h1_size']:g}pt{' Bold' if RULES['h1_bold'] else ''})"
        if cat_counts["heading_1"] == 0:
            st.markdown(f"✅ **{lbl}**: <span class='badge-pass'>Pass</span>", unsafe_allow_html=True)
        else:
            st.markdown(f"❌ **{lbl}**: <span class='badge-fail'>{cat_counts['heading_1']} Issue(s)</span>", unsafe_allow_html=True)
            
    with rc5:
        lbl = f"Footer Pages ({'Req' if RULES['require_page_numbers'] else 'Opt'})"
        if not RULES["require_page_numbers"] or cat_counts["footer_pages"] == 0:
            st.markdown(f"✅ **{lbl}**: <span class='badge-pass'>Pass</span>", unsafe_allow_html=True)
        else:
            st.markdown(f"❌ **{lbl}**: <span class='badge-fail'>{cat_counts['footer_pages']} Issue(s)</span>", unsafe_allow_html=True)

    st.markdown("<br>", unsafe_allow_html=True)

    # Detailed Issue Report
    st.subheader("3. Audit Report")

    if total_issues == 0:
        st.markdown(
            f"""
            <div class="success-box">
                <h3>🎉 Excellent! No formatting issues found.</h3>
                <p>Your document completely satisfies all active formatting rules:</p>
                <ul>
                    <li>{RULES['margin_inches']:.2f} inch margins on all four sides</li>
                    <li>{RULES['font_name']} {RULES['font_size']:g}pt body font</li>
                    <li>{RULES['line_spacing']} line spacing</li>
                    <li>Heading 1 styles ({RULES['h1_size']:g}pt{', Bold' if RULES['h1_bold'] else ''})</li>
                    <li>Footer page numbers: {'Verified present' if RULES['require_page_numbers'] else 'Optional / Skipped'}</li>
                </ul>
            </div>
            """,
            unsafe_allow_html=True,
        )
    else:
        st.warning(f"Found **{total_issues} formatting issue(s)** in `{original_filename}`. Review the numbered breakdown below:")
        
        # Display numbered list of issues
        for idx, issue_text in enumerate(audit_results["issues"], start=1):
            st.markdown(
                f"<div class='issue-box'><strong>Issue #{idx}:</strong> {issue_text}</div>",
                unsafe_allow_html=True,
            )

    # Auto-Fix Section
    st.divider()
    st.subheader("4. Auto-Fix Formatting")
    st.write(
        "Click the button below to automatically correct all margins, fonts, line spacings, "
        "heading styles, and footer page numbers to match your active preferences."
    )

    col_btn, col_info = st.columns([1, 2])
    with col_btn:
        fix_button_clicked = st.button("✨ Auto-Fix Formatting", type="primary", use_container_width=True)

    # State management for fixed document
    state_key_doc = f"fixed_doc_{original_filename}"
    state_key_fixes = f"fixes_metric_{original_filename}"

    if fix_button_clicked:
        with st.spinner("Applying formatting rules in memory..."):
            # Fresh copy of document for fixing
            fix_doc = Document(io.BytesIO(file_bytes))
            corrected_doc, fixes = auto_fix_document(fix_doc, rules=RULES)
            
            # Save to in-memory bytes
            corrected_bytes = save_doc_to_bytes(corrected_doc)
            
            # Verify compliance after fix against active RULES
            verification_doc = Document(io.BytesIO(corrected_bytes))
            post_audit = audit_document(verification_doc, rules=RULES)

            # Store in session state
            st.session_state[state_key_doc] = corrected_bytes
            st.session_state[state_key_fixes] = fixes
            st.session_state[f"post_audit_{original_filename}"] = post_audit

    # If document has been fixed, display results & download button
    if state_key_doc in st.session_state:
        fixed_bytes = st.session_state[state_key_doc]
        fixes = st.session_state[state_key_fixes]
        post_audit = st.session_state.get(f"post_audit_{original_filename}", {})
        remaining_issues = post_audit.get("total_issues", 0)

        st.markdown(
            f"""
            <div class="fix-box">
                <h3>✅ Auto-Fix Completed Successfully!</h3>
                <p>The following adjustments were applied directly in memory to match your settings:</p>
                <ul>
                    <li><strong>Page Margins:</strong> Standardized {fixes['margins_fixed']} section(s) to exactly {RULES['margin_inches']:.2f} inches.</li>
                    <li><strong>Body Text Typography:</strong> Re-formatted {fixes['body_paragraphs_fixed']} body paragraph(s) to <em>{RULES['font_name']} {RULES['font_size']:g}pt</em>.</li>
                    <li><strong>Line Spacing:</strong> Adjusted {fixes['line_spacing_fixed']} paragraph(s) to <em>{RULES['line_spacing']} line spacing</em>.</li>
                    <li><strong>Heading 1:</strong> Formatted {fixes['heading_1_fixed']} heading(s) to <em>{RULES['h1_size']:g}pt{' Bold' if RULES['h1_bold'] else ''} {RULES['font_name']}</em>.</li>
                    <li><strong>Footer Page Numbers:</strong> {'Injected dynamic page numbers into ' + str(fixes['footers_fixed']) + ' footer(s).' if RULES['require_page_numbers'] else 'Page numbers check skipped per user settings.'}</li>
                </ul>
            </div>
            """,
            unsafe_allow_html=True,
        )

        if remaining_issues == 0:
            st.success("🎯 Post-fix verification verified: 0 issues remaining. Document is 100% compliant!")
        else:
            st.warning(f"Note: {remaining_issues} residual item(s) detected after auto-fix.")

        # Download button with prefixed filename: "formatted_" + original_filename
        formatted_filename = f"formatted_{original_filename}"
        
        st.download_button(
            label=f"⬇️ Download Corrected Document ({formatted_filename})",
            data=fixed_bytes,
            file_name=formatted_filename,
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            type="primary",
            use_container_width=True,
        )


if __name__ == "__main__":
    main()
