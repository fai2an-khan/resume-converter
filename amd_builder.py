"""
AMD Template Builder
===================
Page 1 : Candidate name (centered bold) + 4-column info table (no color)
Page 2+: Name repeated centered bold
         Grey-shaded section headings: Summary: | Skills: | Projects: | Education:
         Summary  -> bullet list (plain)
         Skills   -> bullet list (bold items, one per line)
         Projects -> bullet list: Company / Designation / #Project N / Responsibilities + sub-bullets
         Education-> bullet list
"""
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

BLACK = "000000"


def hex_to_rgb(h):
    h = h.lstrip('#')
    return tuple(int(h[i:i+2], 16) for i in (0, 2, 4))


def _cell_borders(cell, color="999999", sz="4"):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcB = OxmlElement('w:tcBorders')
    for side in ['top', 'left', 'bottom', 'right']:
        b = OxmlElement(f'w:{side}')
        b.set(qn('w:val'), 'single')
        b.set(qn('w:sz'), sz)
        b.set(qn('w:space'), '0')
        b.set(qn('w:color'), color)
        tcB.append(b)
    tcPr.append(tcB)


def _page_break(doc):
    p = doc.add_paragraph()
    run = p.add_run()
    br = OxmlElement('w:br')
    br.set(qn('w:type'), 'page')
    run._r.append(br)


def _heading(doc, text):
    """Grey-shaded bold section heading — exactly like AMD template."""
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


def _name_line(doc, name):
    """Centered bold name as on every page of AMD template."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(10)
    r = p.add_run(name)
    r.bold = True
    r.font.size = Pt(14)
    r.font.name = "Calibri"
    r.font.color.rgb = RGBColor(0, 0, 0)


def _big_bullet(doc, text="", bold=False, size=11):
    """Large filled circle bullet - used in Summary and Skills sections."""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.left_indent = Inches(0.5)
    p.paragraph_format.first_line_indent = Inches(-0.22)
    r0 = p.add_run("\u25cf  ")
    r0.font.size = Pt(size)
    r0.font.name = "Calibri"
    r0.font.color.rgb = RGBColor(0, 0, 0)
    if text:
        r = p.add_run(text)
        r.bold = bold
        r.font.size = Pt(size)
        r.font.name = "Calibri"
        r.font.color.rgb = RGBColor(0, 0, 0)
    return p


def _small_bullet(doc, text, size=11):
    """Small bullet - used inside Projects responsibilities."""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.left_indent = Inches(0.75)
    p.paragraph_format.first_line_indent = Inches(-0.22)
    r0 = p.add_run("\u2022  ")
    r0.font.size = Pt(size)
    r0.font.name = "Calibri"
    r0.font.color.rgb = RGBColor(0, 0, 0)
    r = p.add_run(text)
    r.font.size = Pt(size)
    r.font.name = "Calibri"
    r.font.color.rgb = RGBColor(0, 0, 0)
    return p


def _spacer(doc):
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(4)
    sp.paragraph_format.space_after = Pt(0)


def _build_info_table(doc, data):
    edu = data.get('education', [])

    def find_edu(keywords):
        for e in edu:
            deg = (e.get('degree', '') or '').lower()
            if any(k in deg for k in keywords):
                return e
        return edu[0] if edu else None

    bachelors = find_edu(['b.tech', 'be ', 'b.e', 'bachelor', 'b.sc', 'bsc', 'b.com'])
    masters   = find_edu(['m.tech', 'me ', 'm.e', 'master', 'mba', 'msc', 'm.sc'])

    def edu_str(e):
        if not e: return "-"
        parts = []
        if e.get('degree'):      parts.append(e['degree'])
        if e.get('institution'): parts.append(e['institution'])
        return " – ".join(parts) if parts else "-"

    def edu_year(e):
        return (e.get('year', '') or '-') if e else "-"

    exp_str = (data.get('total_experience', '') or 'FRESHER').strip()

    training = data.get('training', [])
    train_str = "-"
    if training:
        t = training[0]
        train_str = t if isinstance(t, str) else t.get('name', '-')

    intern_co = "-"
    for ex in data.get('experience', []):
        if 'intern' in (ex.get('role', '') or '').lower():
            intern_co = f"{ex.get('company','')} – {ex.get('role','')}"
            break

    rows_data = [
        ("Candidate Name",                                                    data.get('full_name',''), "",      ""),
        ("Bachelor's degree details",                                         edu_str(bachelors),       "",      edu_year(bachelors)),
        ("Master's degree details",                                           edu_str(masters),         "-",     edu_year(masters) if masters else "-"),
        ("Internship experience",                                             intern_co,                "- -",   ""),
        ("Any relevant training",                                             train_str,                "-",     "-"),
        ("Total\nRelevant industry experiences\nexcluding internship",        exp_str,                  exp_str, exp_str),
        ("Billing band",                                                      "Nil",                    "Nil",   "Nil"),
        ("Currently working for AMD project as\ncontractor/ODC?",            "NA",                     "NA",    "NA"),
        ("Prior AMD work experience",                                         "NA",                     "-",     "-"),
    ]

    table = doc.add_table(rows=len(rows_data), cols=4)
    for ri, (label, v1, v2, v3) in enumerate(rows_data):
        row = table.rows[ri]
        c0 = row.cells[0]
        _cell_borders(c0)
        p0 = c0.paragraphs[0]
        p0.paragraph_format.space_before = Pt(4)
        p0.paragraph_format.space_after = Pt(4)
        r = p0.add_run(label)
        r.bold = True; r.font.size = Pt(10); r.font.name = "Calibri"

        for ci, val in enumerate([v1, v2, v3], 1):
            c = row.cells[ci]
            _cell_borders(c)
            p = c.paragraphs[0]
            p.paragraph_format.space_before = Pt(4)
            p.paragraph_format.space_after = Pt(4)
            rv = p.add_run(val)
            rv.bold = (ri == 0)
            rv.font.size = Pt(10); rv.font.name = "Calibri"


def build_amd_docx(data, output_path):
    doc = Document()
    for section in doc.sections:
        section.top_margin    = Inches(1.0)
        section.bottom_margin = Inches(1.0)
        section.left_margin   = Inches(1.0)
        section.right_margin  = Inches(1.0)
    doc.styles['Normal'].font.name = 'Calibri'
    doc.styles['Normal'].font.size = Pt(11)

    name = data.get('full_name', '')

    # PAGE 1: name + info table
    _name_line(doc, name)
    _build_info_table(doc, data)
    _page_break(doc)

    # PAGE 2+
    _name_line(doc, name)

    # 1. Summary
    summary = data.get('profile_summary', '')
    if summary:
        _heading(doc, "Summary:")
        sentences = [s.strip() for s in summary.split('.') if s.strip()]
        for s in sentences:
            _big_bullet(doc, s + ".", bold=False)

    # 2. Skills - each skill item as its own bold bullet line
    skills = data.get('skills', [])
    if skills:
        _heading(doc, "Skills:")
        _spacer(doc)
        for skill in skills:
            items_raw = (skill.get('items', '') or '').strip()
            cat       = (skill.get('category', '') or '').strip()
            if items_raw:
                for item in [i.strip() for i in items_raw.split(',') if i.strip()]:
                    _big_bullet(doc, item, bold=True)
            elif cat:
                _big_bullet(doc, cat, bold=True)

    # 3. Projects / Experience
    experience = data.get('experience', [])
    projects   = data.get('projects', [])
    if experience or projects:
        _heading(doc, "Projects:")
        _spacer(doc)
        proj_num = 1

        for exp in experience:
            company  = exp.get('company', '')
            role     = exp.get('role', '')
            duration = exp.get('duration', '')
            location = exp.get('location', '')
            bullets  = exp.get('bullets', [])
            _big_bullet(doc, f"Company: {company}", bold=True)
            _big_bullet(doc, f"Designation: {role}", bold=True)
            _big_bullet(doc, f"#Project {proj_num}:", bold=True)
            proj_num += 1
            if location:
                _big_bullet(doc, f"Client: {location}", bold=True)
            if duration:
                _big_bullet(doc, duration, bold=True)
            if bullets:
                p_resp = doc.add_paragraph()
                p_resp.paragraph_format.space_before = Pt(2)
                p_resp.paragraph_format.space_after = Pt(2)
                p_resp.paragraph_format.left_indent = Inches(0.5)
                r_resp = p_resp.add_run("Responsibilities:")
                r_resp.bold = True; r_resp.font.size = Pt(11); r_resp.font.name = "Calibri"
                for b in bullets:
                    _small_bullet(doc, b)

        for proj in projects:
            title   = proj.get('title', '')
            tech    = proj.get('tech_stack', '')
            desc    = proj.get('description', '')
            bullets = proj.get('bullets', [])
            _big_bullet(doc, f"#Project {proj_num}:", bold=True)
            proj_num += 1
            if title:
                t = title + (f" ({tech})" if tech else "")
                _big_bullet(doc, t, bold=True)
            if desc:
                _big_bullet(doc, desc, bold=False)
            if bullets:
                p_resp = doc.add_paragraph()
                p_resp.paragraph_format.space_before = Pt(2)
                p_resp.paragraph_format.space_after = Pt(2)
                p_resp.paragraph_format.left_indent = Inches(0.5)
                r_resp = p_resp.add_run("Responsibilities:")
                r_resp.bold = True; r_resp.font.size = Pt(11); r_resp.font.name = "Calibri"
                for b in bullets:
                    _small_bullet(doc, b)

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
            _big_bullet(doc, " \u2013 ".join(parts), bold=False)

    # 5. Certifications
    certs = data.get('certifications', [])
    if certs:
        _heading(doc, "Certifications:")
        for c in certs:
            line = c.get('name', '')
            if c.get('issuer'): line += f" \u2013 {c['issuer']}"
            _big_bullet(doc, line)

    doc.save(output_path)
    return output_path
