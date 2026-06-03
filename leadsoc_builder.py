"""
LeadSoc Template Builder
========================
Every page: LeadSoc logo (top-left) + candidate name (centered bold) in header
            LeadSoc Technologies footer (centered) in footer
Body sections:
  Summary:   -> grey-shaded heading + single large bullet (full text)
  Skills:    -> grey-shaded heading + bullets: bold category + plain items inline
  Projects:  -> grey-shaded heading + per-experience/project:
                  Company: bold  /  Designation: bold  /  #Project N: bold (navy)
                  italic description line  /  Responsibilities: bold  /  bullet list
  Education: -> grey-shaded heading + bullets
"""
import os
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

BASE_DIR    = os.path.dirname(os.path.abspath(__file__))
LOGO_PATH   = os.path.join(BASE_DIR, 'static', 'images', 'leadsoc_logo.png')
FOOTER_PATH = os.path.join(BASE_DIR, 'static', 'images', 'leadsoc_footer.png')

NAVY  = "1B365D"
DARK  = "323232"
MID   = "505050"
BLACK = "000000"


def hex_to_rgb(h):
    h = h.lstrip('#')
    return tuple(int(h[i:i+2], 16) for i in (0, 2, 4))


def _heading(doc, text):
    """Grey-shaded bold section heading — exactly as in LeadSoc template."""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(6)
    pPr = p._p.get_or_add_pPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), 'D9D9D9')
    pPr.append(shd)
    r = p.add_run(text)
    r.bold = True
    r.font.size = Pt(11)
    r.font.name = "Calibri"
    r.font.color.rgb = RGBColor(0, 0, 0)
    return p


def _bullet(doc, text="", bold_part="", normal_part="", size=11):
    """Large filled circle bullet."""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.left_indent = Inches(0.4)
    p.paragraph_format.first_line_indent = Inches(-0.2)
    r0 = p.add_run("\u25cf  ")
    r0.font.size = Pt(size); r0.font.name = "Calibri"
    r0.font.color.rgb = RGBColor(0, 0, 0)
    if bold_part:
        rb = p.add_run(bold_part)
        rb.bold = True; rb.font.size = Pt(size); rb.font.name = "Calibri"
        rb.font.color.rgb = RGBColor(*hex_to_rgb(NAVY))
    if normal_part:
        rn = p.add_run(normal_part)
        rn.font.size = Pt(size); rn.font.name = "Calibri"
        rn.font.color.rgb = RGBColor(0, 0, 0)
    if text and not bold_part:
        rt = p.add_run(text)
        rt.font.size = Pt(size); rt.font.name = "Calibri"
        rt.font.color.rgb = RGBColor(0, 0, 0)
    return p


def _resp_bullet(doc, text, size=11):
    """Smaller indent bullet for Responsibilities."""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.left_indent = Inches(0.5)
    p.paragraph_format.first_line_indent = Inches(-0.2)
    r0 = p.add_run("\u25cf  ")
    r0.font.size = Pt(size); r0.font.name = "Calibri"
    r0.font.color.rgb = RGBColor(0, 0, 0)
    r = p.add_run(text)
    r.font.size = Pt(size); r.font.name = "Calibri"
    r.font.color.rgb = RGBColor(0, 0, 0)
    return p


def _inline(doc, bold_text, normal_text, bold_size=10.5, norm_size=10):
    """Company/Designation line: bold label + normal value on same line."""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(2)
    rb = p.add_run(bold_text)
    rb.bold = True; rb.font.size = Pt(bold_size); rb.font.name = "Calibri"
    rb.font.color.rgb = RGBColor(0, 0, 0)
    rn = p.add_run(normal_text)
    rn.font.size = Pt(norm_size); rn.font.name = "Calibri"
    rn.font.color.rgb = RGBColor(*hex_to_rgb(DARK))
    return p


def _proj_label(doc, text, size=10):
    """#Project N: bold navy."""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(2)
    r = p.add_run(text)
    r.bold = True; r.font.size = Pt(size); r.font.name = "Calibri"
    r.font.color.rgb = RGBColor(*hex_to_rgb(NAVY))
    return p


def _italic_line(doc, text, size=10):
    """Italic description line below #Project N."""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(2)
    r = p.add_run(text)
    r.italic = True; r.font.size = Pt(size); r.font.name = "Calibri"
    r.font.color.rgb = RGBColor(*hex_to_rgb(MID))
    return p


def _resp_label(doc, size=10):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(2)
    r = p.add_run("Responsibilities:")
    r.bold = True; r.font.size = Pt(size); r.font.name = "Calibri"
    r.font.color.rgb = RGBColor(0, 0, 0)
    return p


def _spacer(doc):
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(4)
    sp.paragraph_format.space_after = Pt(0)


def _setup_header_footer(doc, candidate_name):
    """Add logo + name in header and footer image on every page."""
    for section in doc.sections:
        section.different_first_page_header_footer = False

        # ── HEADER ──
        header = section.header
        # Clear default paragraphs
        for p in list(header.paragraphs):
            p._element.getparent().remove(p._element)

        # Logo paragraph
        p_logo = header.add_paragraph()
        p_logo.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p_logo.paragraph_format.space_before = Pt(0)
        p_logo.paragraph_format.space_after = Pt(0)
        if os.path.exists(LOGO_PATH):
            p_logo.add_run().add_picture(LOGO_PATH, width=Inches(1.3))

        # Name paragraph
        p_name = header.add_paragraph()
        p_name.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_name.paragraph_format.space_before = Pt(0)
        p_name.paragraph_format.space_after = Pt(4)
        r = p_name.add_run(candidate_name.upper())
        r.bold = True; r.font.size = Pt(13); r.font.name = "Calibri"
        r.font.color.rgb = RGBColor(0, 0, 0)

        # Separator spacer
        p_sep = header.add_paragraph()
        p_sep.paragraph_format.space_before = Pt(0)
        p_sep.paragraph_format.space_after = Pt(4)

        # ── FOOTER ──
        footer = section.footer
        for p in list(footer.paragraphs):
            p._element.getparent().remove(p._element)

        p_foot = footer.add_paragraph()
        p_foot.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_foot.paragraph_format.space_before = Pt(4)
        p_foot.paragraph_format.space_after = Pt(0)
        if os.path.exists(FOOTER_PATH):
            p_foot.add_run().add_picture(FOOTER_PATH, width=Inches(3.5))


def build_leadsoc_docx(data, output_path):
    doc = Document()

    for section in doc.sections:
        section.top_margin    = Inches(0.5)
        section.bottom_margin = Inches(0.5)
        section.left_margin   = Inches(0.5)
        section.right_margin  = Inches(0.5)

    doc.styles['Normal'].font.name = 'Calibri'
    doc.styles['Normal'].font.size = Pt(11)

    candidate_name = data.get('full_name', '')
    _setup_header_footer(doc, candidate_name)

    # 1. Summary
    summary = data.get('profile_summary', '')
    if summary:
        _heading(doc, "Summary:")
        _spacer(doc)
        _bullet(doc, text=summary, size=10)

    # 2. Skills — bold category: items inline (as in LeadSoc template)
    skills = data.get('skills', [])
    if skills:
        _heading(doc, "Skills:")
        _spacer(doc)
        for skill in skills:
            cat      = (skill.get('category', '') or '').strip()
            items_raw = (skill.get('items', '') or '').strip()
            if cat and items_raw:
                _bullet(doc, bold_part=cat + ": ", normal_part=items_raw, size=11)
            elif items_raw:
                _bullet(doc, text=items_raw, size=11)
            elif cat:
                _bullet(doc, text=cat, size=11)

    # 3. Projects / Experience
    experience = data.get('experience', [])
    projects   = data.get('projects', [])
    if experience or projects:
        _heading(doc, "Projects:")
        proj_num = 1

        for exp in experience:
            company  = exp.get('company', '')
            role     = exp.get('role', '')
            duration = exp.get('duration', '')
            bullets  = exp.get('bullets', [])

            _inline(doc, "Company: ",     company, bold_size=10.5, norm_size=10.5)
            _inline(doc, "Designation: ", role,    bold_size=10,   norm_size=10)
            _proj_label(doc, f"#Project {proj_num}:")
            proj_num += 1
            if duration:
                _italic_line(doc, duration)
            if bullets:
                _resp_label(doc)
                for b in bullets:
                    _resp_bullet(doc, b, size=11)

        for proj in projects:
            title   = proj.get('title', '')
            tech    = proj.get('tech_stack', '')
            date    = proj.get('date', '')
            desc    = proj.get('description', '')
            bullets = proj.get('bullets', [])

            _proj_label(doc, f"#Project {proj_num}:")
            proj_num += 1
            title_line = title + (f" ({tech})" if tech else "") + (f" – {date}" if date else "")
            if title_line:
                _italic_line(doc, title_line)
            if desc and desc != title_line:
                _italic_line(doc, desc)
            if bullets:
                _resp_label(doc)
                for b in bullets:
                    _resp_bullet(doc, b, size=11)

    # 4. Education
    edu = data.get('education', [])
    if edu:
        _heading(doc, "Education:")
        _spacer(doc)
        for e in edu:
            parts = []
            if e.get('degree'):      parts.append(e['degree'])
            if e.get('institution'): parts.append(e['institution'])
            if e.get('year'):        parts.append(e['year'])
            if e.get('score'):       parts.append(e['score'])
            _bullet(doc, " \u2013 ".join(parts), size=11)

    # 5. Certifications
    certs = data.get('certifications', [])
    if certs:
        _heading(doc, "Certifications:")
        for c in certs:
            line = c.get('name', '')
            if c.get('issuer'): line += f" \u2013 {c['issuer']}"
            _bullet(doc, line)

    doc.save(output_path)
    return output_path
