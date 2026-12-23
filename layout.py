"""A single-column A4 layout with a plain text equivalent for every line."""
from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.shared import Mm, Pt, RGBColor

INK, TEAL, TEXT, SUB = '152E44', '006761', '243641', '40586B'


def node(name, **attrs):
    el = OxmlElement('w:' + name)
    for k, v in attrs.items():
        el.set(qn('w:' + k), str(v))
    return el


def bullet_style(doc):
    numbering = doc.part.numbering_part.element
    index = max([int(n.get(qn('w:abstractNumId'))) for n in numbering.findall(qn('w:abstractNum'))] + [0]) + 1
    abstract = node('abstractNum', abstractNumId=index)
    abstract.append(node('multiLevelType', val='singleLevel'))
    level = node('lvl', ilvl=0)
    for element, value in [('start', 1), ('numFmt', 'bullet'), ('lvlText', '•'), ('lvlJc', 'left')]:
        level.append(node(element, val=value))
    props = node('pPr')
    props.append(node('ind', left=255, hanging=255))
    level.append(props)
    run = node('rPr')
    run.append(node('rFonts', ascii='Arial', hAnsi='Arial'))
    run.append(node('color', val=TEAL))
    run.append(node('sz', val=17))
    level.append(run)
    abstract.append(level)
    numbering.insert_element_before(abstract, 'w:num')
    return numbering.add_num(index).numId


def link(p, label, url):
    rel = p.part.relate_to(url, RT.HYPERLINK, is_external=True)
    element = node('hyperlink')
    element.set(qn('r:id'), rel)
    r = node('r')
    props = node('rPr')
    props.append(node('color', val=TEAL))
    r.append(props)
    t = node('t')
    t.text = label
    r.append(t)
    element.append(r)
    p._p.append(element)


def make_doc(profile, destination):
    doc = Document()
    page = doc.sections[0]
    page.page_width, page.page_height = Mm(210), Mm(297)
    page.left_margin = page.right_margin = Mm(16)
    page.top_margin = Mm(13)
    page.bottom_margin = Mm(13)
    width = page.page_width - page.left_margin - page.right_margin
    doc.core_properties.author = profile['name']
    doc.core_properties.title = profile['name'] + ' - ' + profile['headline']
    doc.core_properties.comments = ''
    doc.core_properties.keywords = ''
    bullet_id = bullet_style(doc)

    def style(name, size, color=TEXT, bold=False, before=0, after=0, keep=False):
        s = doc.styles[name] if name in doc.styles else doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        if name != 'Normal':
            s.base_style = doc.styles['Normal']
        props = s.element.get_or_add_pPr()
        for child in list(props):
            if child.tag in [qn('w:pBdr'), qn('w:spacing'), qn('w:tabs')]:
                props.remove(child)
        rp = s.element.get_or_add_rPr()
        for child in list(rp):
            rp.remove(child)
        s.font.name = 'Calibri'
        s.font.size, s.font.bold = Pt(size), bold
        s.font.color.rgb = RGBColor.from_string(color)
        f = s.paragraph_format
        f.space_before, f.space_after = Pt(before), Pt(after)
        f.line_spacing = 1.02
        f.keep_with_next = keep
        f.widow_control = True
        f.keep_together = True
        return s

    style('Normal', 10.5, after=1.4)
    style('Title', 26, INK, True, keep=True)
    style('Specialty', 13, TEAL, True, after=2, keep=True)
    style('Contact', 10, SUB, after=0)
    style('Heading 1', 11, TEAL, True, before=6, after=2, keep=True)
    style('Heading 2', 11.5, INK, True, before=3, after=0, keep=True)
    style('Employer', 10.5, SUB, after=1)
    style('Entry', 10.5, after=1.5)
    style('Education line', 10.5, after=0.5)
    plain = []
    md = []

    def line(content, kind='Normal', right='', first='', prefix=''):
        para = doc.add_paragraph(style=kind)
        if first:
            para.add_run(first).bold = True
        para.add_run(content)
        text = first + content
        if right:
            para.paragraph_format.tab_stops.add_tab_stop(width - Pt(1), WD_TAB_ALIGNMENT.RIGHT)
            r = para.add_run('\t' + right)
            r.bold = False
            r.font.size = Pt(10)
            r.font.color.rgb = RGBColor.from_string(SUB)
            text += '    ' + right
        if kind == 'Entry':
            num = para._p.get_or_add_pPr().get_or_add_numPr()
            num.get_or_add_ilvl().val = 0
            num.get_or_add_numId().val = bullet_id
            para.paragraph_format.tab_stops.add_tab_stop(Pt(12.75))
            prefix = '- '
        plain.append(('- ' if kind == 'Entry' else '') + text)
        md.append(prefix + text)
        return para

    def section(name):
        plain.append('')
        md.append('')
        line(name.upper(), 'Heading 1', prefix='## ')

    line(profile['name'], 'Title', prefix='# ')
    line(profile['headline'], 'Specialty')
    p = doc.add_paragraph(style='Contact')
    p.add_run(profile['city'])
    contact = [profile['city']]
    for field in ('phone', 'email', 'linkedin'):
        v = profile.get(field, '').strip()
        if v:
            contact.append(v)
            p.add_run('     ')
            if field == 'phone':
                p.add_run(v)
            else:
                link(p, v, 'mailto:' + v if field == 'email' else
                     (v if v.startswith('https://') else 'https://' + v))
    plain.append('    '.join(contact))
    md.append('    '.join(contact))
    section('Professional Summary')
    line(profile['summary'])
    section('Professional Experience')
    for i, job in enumerate(profile['experience']):
        md.append('')
        p = line(job['title'], 'Heading 2', job['dates'], prefix='### ')
        if not i:
            p.paragraph_format.space_before = Pt(0)
        employer = line(job['employer'] + ', ' + job['location'], 'Employer')
        employer.paragraph_format.keep_with_next = bool(job['bullets'])
        for text in job['bullets']:
            line(text, 'Entry')
    project = profile.get('project')
    if project:
        section('Additional Experience')
        p = line(project['title'], 'Heading 2', project.get('location', ''), prefix='### ')
        p.paragraph_format.space_before = Pt(0)
        line(project['summary'])
    if profile.get('skills'):
        section('Skills')
        line(', '.join(profile['skills']))
    if profile.get('education'):
        section('Education & Training')
        for item in profile['education']:
            line(', ' + item['institution'], 'Education line', item['dates'], item['title'])
    if profile.get('languages'):
        line(profile['languages'], first='Languages    ')
    doc.save(destination.with_suffix('.docx'))
    destination.with_suffix('.txt').write_text('\n'.join(plain) + '\n', encoding='utf-8')
    destination.with_suffix('.md').write_text('\n'.join(md) + '\n', encoding='utf-8')
    return '\n'.join(plain)
