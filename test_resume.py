"""Run with python -m unittest -v. Tests use only the public example."""
import contextlib
import io
import json
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch
from zipfile import ZipFile
import resume


class ResumeTests(unittest.TestCase):
    def setUp(self):
        self.p = json.loads((resume.ROOT/'example.json').read_text(encoding='utf-8'))
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.base = Path(tmp.name)
        self.source = self.base/'profile.json'
        self.source.write_text(json.dumps(self.p),encoding='utf-8')

    def test_compare_phrases(self):
        have, missing = resume.compare('Order fulfillment. Accurate inventory and cycle counts.',
                                       'Order fulfilment, stock accuracy, cycle counting, Power BI.')
        self.assertEqual(have, ['cycle counting', 'order fulfillment', 'stock accuracy'])
        self.assertEqual(missing, ['Power BI'])

    def test_word_boundaries(self):
        self.assertNotIn('Excel',resume.concepts('Excellent with paperwork'))
        self.assertNotIn('packing',resume.concepts('backpacking'))
        self.assertIn('FEFO',resume.concepts('first-expiry, first-out'))

    def test_private_details(self):
        self.p['linkedin'] = 'https://example.org/not-a-profile'
        with self.assertRaises(ValueError):
            resume.check(self.p)

    def test_missing_title(self):
        self.p['experience'][0]['title'] = ''
        with self.assertRaises(ValueError):
            resume.check(self.p)

    def test_example_docx(self):
        out = self.base/'sample'
        resume.check(self.p)
        resume.make_doc(self.p, out)
        with contextlib.redirect_stdout(io.StringIO()):
            resume.verify(out)
        with ZipFile(out.with_suffix('.docx')) as z:
            self.assertIn(b'mailto:applicant@example.com',z.read('word/_rels/document.xml.rels'))
            self.assertNotIn(b'w:tbl>',z.read('word/document.xml'))
        self.assertIn('## PROFESSIONAL EXPERIENCE',out.with_suffix('.md').read_text(encoding='utf-8'))

    def test_update_saves_backup_only_on_yes(self):
        original = self.source.read_bytes()
        for confirm in ('n','y'):
            self.p = json.loads(original)
            answers = ['Example Person'] + [''] * 8 + [confirm]
            with patch.object(resume, 'PRIVATE', self.base), patch.object(resume, 'PROFILE', self.source), \
                 patch('builtins.input', side_effect=answers), contextlib.redirect_stdout(io.StringIO()):
                resume.update(self.p)
            if confirm == 'n':
                self.assertEqual(self.source.read_bytes(),original)
            else:
                self.assertEqual(json.loads(self.source.read_bytes())['name'],'Example Person')
                self.assertEqual(next((self.base/'history').glob('*.json')).read_bytes(),original)

    def test_confirmed_role_edit(self):
        answers = ['']*7 + ['1'] + ['']*4 + ['Receive deliveries.','','-','Close out pending returns.','','','yes']
        with patch.object(resume,'PRIVATE',self.base), patch.object(resume,'PROFILE',self.source), \
             patch('builtins.input', side_effect=answers), contextlib.redirect_stdout(io.StringIO()):
            resume.update(self.p)
        changed = json.loads(self.source.read_bytes())
        self.assertEqual(changed['experience'][0]['bullets'][-1], 'Close out pending returns.')
        self.assertEqual(changed['experience'][0]['bullets'][0], 'Receive deliveries.')


if __name__ == '__main__':
    unittest.main()
