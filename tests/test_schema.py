# -*- coding: utf-8 -*-
"""Dependency-free schema checks for the original fictional mini example."""
import json
import re
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
EXPECTED = {'terms': 6, 'single': 5, 'multi': 2, 'fill': 3, 'short': 2, 'essay': 1, 'calc': 2, 'synth': 1, 'tf': 3, 'draw': 1}


class DemoExampleSchema(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.cfg = json.loads((ROOT / 'project.json').read_text(encoding='utf-8'))
        cls.bank = {k: json.loads((ROOT / 'content' / ('q_' + k + '.json')).read_text(encoding='utf-8')) for k in EXPECTED}

    def test_project_and_content_are_wired(self):
        cfg = self.cfg
        self.assertEqual(cfg['schema_version'], 1)
        self.assertEqual(cfg['output_stem'], 'minimal-course-review')
        self.assertEqual(set(cfg['parts']), {'terms', 'choice', 'fill', 'short', 'essay', 'calc', 'synth', 'tf', 'draw'})
        for name in cfg['front_matter'] + cfg['appendix']:
            self.assertTrue((ROOT / 'content' / name).is_file(), name)
        for name in cfg['chapters']:
            self.assertTrue((ROOT / 'content' / (name + '.md')).is_file(), name)
        self.assertIn('topics', cfg)
        self.assertEqual(cfg['topics'], [])
        self.assertEqual(len(cfg['overview_rows']), 12)
        widths = {len(row) for row in cfg['overview_rows']}
        self.assertEqual(widths, {3})

    def test_question_counts(self):
        self.assertEqual({k: len(v) for k, v in self.bank.items()}, EXPECTED)
        self.assertEqual(sum(len(v) for v in self.bank.values()), 26)

    def test_terms(self):
        for x in self.bank['terms']:
            self.assertEqual(set(x), {'term', 'a', 'tip'})
            self.assertTrue(all(isinstance(x[k], str) and x[k].strip() for k in x))

    def test_choice_questions(self):
        for kind in ('single', 'multi'):
            for x in self.bank[kind]:
                self.assertEqual(set(x), {'q', 'opts', 'ans', 'exp'})
                self.assertEqual(len(x['opts']), 4)
                self.assertEqual(len(set(x['opts'])), 4, x['q'])
                self.assertRegex(x['ans'], r'^[A-D]+$')
                self.assertEqual(list(x['ans']), sorted(set(x['ans'])))
                if kind == 'single':
                    self.assertEqual(len(x['ans']), 1)
                else:
                    self.assertGreaterEqual(len(x['ans']), 2)
                self.assertTrue(all(x[k].strip() for k in ('q', 'exp')))

    def test_fill_questions(self):
        for x in self.bank['fill']:
            self.assertEqual(set(x), {'q', 'ans', 'exp'})
            self.assertIn('____', x['q'])
            self.assertTrue(x['ans'].strip() and x['exp'].strip())

    def test_written_answers(self):
        for kind, keys in {'short': {'q', 'a', 'tip'}, 'essay': {'q', 'a', 'tip'}}.items():
            for x in self.bank[kind]:
                self.assertEqual(set(x), keys)
                self.assertIsInstance(x['a'], list)
                self.assertGreaterEqual(len(x['a']), 2)
                self.assertTrue(all(isinstance(s, str) and s.strip() for s in x['a']))
                self.assertTrue(x['q'].strip() and x['tip'].strip())

    def test_calculation_structure(self):
        for x in self.bank['calc']:
            self.assertEqual(set(x), {'q', 'formula', 'steps', 'answer', 'tip'})
            for key in ('formula', 'steps'):
                self.assertIsInstance(x[key], list)
                self.assertGreaterEqual(len(x[key]), 2)
                self.assertTrue(all(isinstance(s, str) and s.strip() for s in x[key]))
            self.assertTrue(all(x[k].strip() for k in ('q', 'answer', 'tip')))

    def test_synthesis_structure(self):
        for x in self.bank['synth']:
            self.assertEqual(set(x), {'q', 'template', 'answer', 'tip'})
            for key in ('template', 'answer'):
                self.assertIsInstance(x[key], list)
                self.assertGreaterEqual(len(x[key]), 2)
                self.assertTrue(all(isinstance(s, str) and s.strip() for s in x[key]))

    def test_true_false_and_drawing(self):
        for stmt, ok, why in self.bank['tf']:
            self.assertIsInstance(stmt, str)
            self.assertIsInstance(ok, bool)
            self.assertIsInstance(why, str)
            self.assertTrue(stmt.strip() and why.strip())
        for x in self.bank['draw']:
            self.assertEqual(set(x), {'q', 'draw', 'conclusion', 'tip'})
            self.assertIsInstance(x['draw'], list)
            self.assertGreaterEqual(len(x['draw']), 2)
            self.assertTrue(x['q'].strip() and x['conclusion'].strip() and x['tip'].strip())

    def test_no_absolute_paths_in_shipped_sources(self):
        # A drive-letter absolute path would make the template machine-specific.
        targets = [ROOT / 'project.json'] + list((ROOT / 'content').glob('*')) + list((ROOT / 'tools').glob('*.py'))
        pattern = re.compile(r'(?<![A-Za-z])[A-Za-z]:[\\/]')
        for path in targets:
            text = path.read_text(encoding='utf-8')
            self.assertIsNone(pattern.search(text), path.name)


if __name__ == '__main__':
    unittest.main()