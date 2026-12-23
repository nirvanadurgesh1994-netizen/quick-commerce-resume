"""Local resume editor, builder and keyword review. No external services."""
import argparse
import json
from pathlib import Path
import re
import shutil
import subprocess
import sys
from datetime import datetime
from docx import Document
from pypdf import PdfReader
from layout import make_doc

ROOT = Path(__file__).resolve().parent
PRIVATE = ROOT / 'private'
PROFILE = PRIVATE / 'profile.json'
DEST = ROOT / 'build' / 'resume'

# Phrase families, not a ranking model. Show only concepts mentioned in the posting.
TERMS = {
    'quick commerce': ('quick commerce', 'q commerce', 'qcommerce'),
    'dark store operations': ('dark store', 'dark stores'),
    'order fulfillment': ('fulfillment', 'fulfilment'),
    'inbound receiving': ('inbound', 'receiving', 'goods receipt', 'goods receiving'),
    'direct store delivery': ('dsd', 'direct store delivery'),
    'putaway': ('putaway', 'put away'),
    'outbound': ('outbound', 'dispatch', 'despatch'),
    'picking': ('pick', 'picking', 'picker', 'pickers'),
    'packing': ('pack', 'packing', 'packer', 'packers'),
    'replenishment': ('replenishment', 'replenish'),
    'inventory control': ('inventory management', 'inventory control', 'stock control'),
    'stock accuracy': ('stock accuracy', 'inventory accuracy', 'accurate inventory', 'accurate stock'),
    'cycle counting': ('cycle count', 'cycle counts', 'cycle counting'),
    'inventory discrepancies': ('stock discrepancy', 'stock discrepancies', 'inventory discrepancies', 'inventory discrepancy'),
    'reverse transfers': ('reverse transfers', 'reverse transfer'),
    'expiry checks': ('expiry', 'expiration', 'expires', 'shelf life'),
    'FEFO': ('fefo', 'first expiry first out', 'first expired first out'),
    'FIFO': ('fifo', 'first in first out'),
    'quality checks': ('quality checks', 'quality control', 'quality inspections', 'quality inspection'),
    'shift handover': ('handover', 'handovers', 'hand over', 'handoff'),
    'shift scheduling': ('shift scheduling', 'staff scheduling', 'rostering', 'scheduling shifts'),
    'service levels': ('sla', 'slas', 'service level', 'service levels'),
    'standard procedures': ('sop', 'sops', 'standard operating procedures'),
    'productivity': ('productivity',),
    'KPIs': ('kpi', 'kpis', 'key performance indicators'),
    'Excel': ('excel',),
    'Google Sheets': ('google sheets',),
    'WMS': ('wms', 'warehouse management system'),
    'Lean Six Sigma': ('lean six sigma',),
    'SAP': ('sap',),
    'Power BI': ('power bi',),
    'food safety': ('food safety', 'haccp'),
    'last mile': ('last mile',),
}


def canon(text):
    return ' ' + ' '.join(re.findall(r'[^\W_]+', text.casefold())) + ' '


def concepts(text):
    words = canon(text)
    return {key for key, values in TERMS.items() if any(' ' + v + ' ' in words for v in values)}


def compare(source, posting):
    present, requested = concepts(source), concepts(posting)
    return sorted(requested & present), sorted(requested - present)


def check(profile):
    if not isinstance(profile, dict):
        raise ValueError('Profile must be a JSON object.')
    for key in ('name', 'headline', 'summary', 'city'):
        if not isinstance(profile.get(key), str) or not profile[key].strip():
            raise ValueError('Required text field: ' + key)
    for key in ('phone', 'email', 'linkedin', 'languages'):
        if key in profile and not isinstance(profile[key], str):
            raise ValueError('Expected text for ' + key)
    if profile.get('email') and not re.fullmatch(r'[^@\s]+@[^@\s]+\.[^@\s]+', profile['email']):
        raise ValueError('Check the email address.')
    if profile.get('linkedin') and not re.fullmatch(r'(?:https://)?(?:www\.)?linkedin\.com/in/[\w%.-]+/?',profile['linkedin']):
        raise ValueError('Enter a LinkedIn profile URL, for example linkedin.com/in/example.')
    if not profile.get('experience') or not isinstance(profile['experience'], list):
        raise ValueError('Include at least one role.')
    def text_list(value):
        return isinstance(value, list) and all(isinstance(t, str) and t.strip() for t in value)
    if not text_list(profile.get('skills', [])):
        raise ValueError('Skills must be an array of text entries.')
    for role in profile['experience']:
        for field in ('title','employer','location','dates'):
            if not isinstance(role.get(field), str) or not role[field].strip():
                raise ValueError('Missing role field: ' + field)
        if not text_list(role.get('bullets')):
            raise ValueError('Each role needs a list of bullet points.')
    for entry in profile.get('education', []):
        for field in ('title','institution','dates'):
            if not isinstance(entry.get(field), str) or not entry[field].strip():
                raise ValueError('Missing education field: ' + field)
    if profile.get('project') and not all(profile['project'].get(x) for x in ('title','summary')):
        raise ValueError('A project needs a title and summary.')


def load():
    if not PROFILE.exists():
        raise ValueError('Run python resume.py init, then edit private/profile.json.')
    data = json.loads(PROFILE.read_text(encoding='utf-8-sig'))
    check(data)
    return data


def update(profile):
    """Guide the user through manual edits. Save only on an explicit yes."""
    def ask(text, current=''):
        value = input(f'{text} [{current}]\n> ').strip()
        return current if not value else ('' if value == '-' else value)

    print('Press Enter to keep an answer. A single dash clears an optional item.')
    for field, label in [('name','Name'), ('city','Location'), ('phone','Phone'), ('email','Email'),
                         ('linkedin','LinkedIn'), ('headline','Which type of work are you targeting?'),
                         ('summary','How would you describe your work to a recruiter in two or three sentences?')]:
        profile[field] = ask(label, profile.get(field,''))
    for idx, role in enumerate(profile['experience'], 1):
        print(idx, role['title'], role['employer'])
    choice = input('Which role needs an update? Number, new or Enter to skip: ').strip().lower()
    if choice:
        if choice == 'new':
            job = {'bullets': []}
            profile['experience'].insert(0, job)
        elif choice.isdigit() and 0 < int(choice) <= len(profile['experience']):
            job = profile['experience'][int(choice)-1]
        else:
            raise ValueError('Invalid selection. No changes saved.')
        for field in ('title','employer','location','dates'):
            job[field] = ask('Confirmed ' + field, job.get(field,''))
        print('Use your actual title. Describe the task, how you do it and the effect you can verify.')
        bullets = [ask('Keep or revise this line', b) for b in job['bullets']]
        while True:
            line = ask('Add one more responsibility or outcome, or Enter to finish')
            if not line:
                break
            bullets.append(line)
        job['bullets'] = [b for b in bullets if b]
    profile['skills'] = [v.strip() for v in ask('Skills, separated by commas',
                          ', '.join(profile.get('skills',[]))).split(',') if v.strip()]
    check(profile)
    print(json.dumps(profile, ensure_ascii=False, indent=2))
    if input('Save this revision? [y/N] ').strip().lower() in ('y','yes'):
        history = PRIVATE / 'history'
        history.mkdir(exist_ok=True)
        shutil.copy2(PROFILE, history / datetime.now().strftime('%Y%m%d-%H%M%S-%f.json'))
        temp = PROFILE.with_suffix('.tmp')
        temp.write_text(json.dumps(profile, indent=2, ensure_ascii=False)+'\n', encoding='utf-8')
        temp.replace(PROFILE)
        print('Saved. Run python resume.py build to refresh your files.')
    else:
        print('No changes saved.')


def pdf_export(dest):
    source = dest.with_suffix('.docx')
    target = dest.with_suffix('.pdf')
    if sys.platform == 'win32' and not shutil.which('soffice'):
        subprocess.run([shutil.which('pwsh') or 'powershell.exe','-NoProfile','-NonInteractive','-File',
                        str(ROOT/'export-word.ps1'), '-Source',str(source),'-Destination',str(target)],
                       check=True, timeout=100)
    elif shutil.which('soffice'):
        import tempfile
        with tempfile.TemporaryDirectory() as folder:
            subprocess.run(['soffice','-env:UserInstallation='+Path(folder).as_uri(),
                            '--headless','--convert-to','pdf','--outdir',str(dest.parent),str(source)],
                           check=True,timeout=100)
    else:
        raise ValueError('DOCX is ready. Export it to PDF in Word or install LibreOffice, then run verify.')
    if not target.is_file() or target.stat().st_mtime < source.stat().st_mtime:
        raise ValueError('A current PDF could not be confirmed.')


def verify(dest):
    from zipfile import ZipFile
    expected = dest.with_suffix('.txt').read_text(encoding='utf-8')
    doc = Document(dest.with_suffix('.docx'))
    if doc.tables or len(doc.inline_shapes):
        raise ValueError('Unexpected tables or pictures in the resume.')
    with ZipFile(dest.with_suffix('.docx')) as z:
        if b'txbxContent' in z.read('word/document.xml'):
            raise ValueError('Unexpected text box.')
    sources = {'Word': '\n'.join(p.text for p in doc.paragraphs)}
    pdf = dest.with_suffix('.pdf')
    if pdf.exists():
        reader = PdfReader(pdf)
        print(f'PDF pages: {len(reader.pages)}. Inspect all pages before sending.')
        sources['PDF'] = '\n'.join(p.extract_text() or '' for p in reader.pages)
    for kind, text in sources.items():
        if not canon(expected).strip() or canon(expected) != canon(text):
            raise ValueError(kind + ' reading order or words differ from the plain-text version.')
        print(kind + ' words and reading order match the text export.')


def review(profile, posting=None):
    check(profile)
    if profile.get('email') and profile.get('phone'):
        print('Email and phone present. Confirm both before applying.')
    else:
        print('Check contact preferences. Email or phone is missing.')
    if profile.get('email','').endswith('@example.com'):
        print('Replace the fictional example before sending.')
    for role in profile['experience']:
        for i, line in enumerate(role['bullets'], 1):
            if len(line.split()) > 32:
                print(f"Consider shortening {role['employer']}, bullet {i}.")
            if re.search(r'\d+[\d,.]*\s*%|\bAED\b',line,re.I):
                print(f"Verify the figure in {role['employer']}, bullet {i}.")
    if posting:
        text = '\n'.join(str(v) for k,v in profile.items() if k in
                         ('headline','summary','experience','project','skills','education'))
        overlap, gaps = compare(text, Path(posting).read_text(encoding='utf-8-sig'))
        print('Shared terminology: ' + (', '.join(overlap) or 'none from the dictionary'))
        print('Review against your experience: ' + (', '.join(gaps) or 'none from the dictionary'))
        print('Only add supported experience. Phrase matches cannot predict an ATS decision.')


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest='command', required=True)
    for name in ('init','update','verify'):
        sub.add_parser(name)
    sub.add_parser('review').add_argument('job',nargs='?',help='optional UTF-8 text job description')
    build = sub.add_parser('build')
    build.add_argument('--pdf',action='store_true',help='also export with Word or LibreOffice')
    a = parser.parse_args()
    if a.command == 'init':
        PRIVATE.mkdir(exist_ok=True)
        if PROFILE.exists():
            raise ValueError('Private profile already exists. Use update instead.')
        shutil.copyfile(ROOT/'example.json',PROFILE)
        print('Replace the fictional data in private/profile.json before applying.')
    elif a.command == 'update':
        update(load())
    elif a.command == 'review':
        review(load(),a.job)
    elif a.command == 'verify':
        verify(DEST)
    else:
        profile = load()
        DEST.parent.mkdir(exist_ok=True)
        old = DEST.with_suffix('.pdf')
        if old.exists():
            folder = PRIVATE/'history'
            folder.mkdir(exist_ok=True)
            old.replace(folder / datetime.now().strftime('resume-%Y%m%d-%H%M%S-%f.pdf'))
        make_doc(profile,DEST)
        print('Built build/resume.docx, build/resume.txt and build/resume.md')
        if a.pdf:
            pdf_export(DEST)
        verify(DEST)


if __name__ == '__main__':
    try:
        main()
    except (ValueError, TypeError, OSError, subprocess.SubprocessError, EOFError) as e:
        sys.exit(str(e))
