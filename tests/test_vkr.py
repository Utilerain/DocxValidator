import hashlib
import json
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

from docx import Document
from docx.enum.text import WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm

from docx_fixed import create_fixed_docx
from docx_rules.classification import classify_paragraphs
from docx_rules.page_margins import PageMarginsRule
from docx_rules.table_of_contents import TableOfContentsRule
from layout_map import LayoutMap, Line, Page
from main import run
from profiles import get_rules
from vkr import VkrSettings
from vkr_layout import RULES, check_layout


def element(tag, **attrs):
    node = OxmlElement('w:' + tag)
    for key, value in attrs.items():
        node.set(qn('w:' + key), str(value))
    return node


def toc_entry(doc, title, page, target):
    p = doc.add_paragraph()
    link = element('hyperlink', anchor=target)
    run = element('r')
    text = element('t')
    text.text = title
    run.append(text)
    link.append(run)
    p._p.append(link)
    p.add_run(f'\t{page}')
    p.paragraph_format.tab_stops.add_tab_stop(Cm(15), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
    return p


class VkrTests(unittest.TestCase):
    def test_title_right_margin_is_set_by_section_role(self):
        doc = Document()
        doc.add_paragraph('Титульный лист')
        doc.add_section()
        doc.add_paragraph('Содержание')
        doc.add_paragraph('Введение', style='Heading 1')
        title, body = doc.sections
        title.right_margin = Cm(1.5)
        body.right_margin = Cm(1)
        for s in doc.sections:
            s.left_margin = Cm(3)
            s.top_margin = s.bottom_margin = Cm(2)
        self.assertEqual([], PageMarginsRule(right=1, vkr=VkrSettings()).check(doc))
        with TemporaryDirectory() as tmp:
            source, fixed = Path(tmp) / 'source.docx', Path(tmp) / 'fixed.docx'
            doc.save(source)
            create_fixed_docx(str(source), str(fixed), vkr=VkrSettings())
            self.assertAlmostEqual(1.5, Document(fixed).sections[0].right_margin.cm, places=2)
        self.assertEqual(1.5, get_rules('standard')[0].right)
        self.assertEqual(1.5, get_rules('gost-19-201')[0].right)
        self.assertEqual(1, get_rules('standard', vkr=VkrSettings())[0].right)

    def test_linked_toc_does_not_start_appendix(self):
        doc = Document()
        doc.add_paragraph('Содержание')
        toc_entry(doc, 'Глава 2. Сокращение', 3, 'chapter-two')
        toc_entry(doc, 'Приложение', 4, 'missing')
        doc.add_paragraph('Введение', style='Heading 1')
        p = doc.add_paragraph('Глава 2. Полное название раздела', style='Heading 1')
        p._p.append(element('bookmarkStart', id=3, name='chapter-two'))
        self.assertEqual([True, True, True, False, False],
                         [p.is_toc for p in classify_paragraphs(doc)])
        self.assertFalse(any(p.is_appendix for p in classify_paragraphs(doc)))
        rule = TableOfContentsRule(linked_vkr=True)
        targets = [finding for finding in rule.check(doc) if 'закладке' in finding.message]
        self.assertEqual(1, len(targets))

    def test_unfinished_appendix_entry_does_not_convert_body_to_appendix(self):
        doc = Document()
        doc.add_paragraph('Содержание')
        toc_entry(doc, 'Введение', 3, 'intro')
        doc.add_paragraph('Приложение')
        heading = doc.add_paragraph('Введение', style='Heading 1')
        heading._p.append(element('bookmarkStart', id=3, name='intro'))
        doc.add_paragraph('Основной текст.')
        paragraphs = classify_paragraphs(doc)
        self.assertTrue(paragraphs[2].is_toc)
        self.assertFalse(any(p.is_appendix for p in paragraphs))

    def test_map_hash_and_unavailable_status(self):
        doc = Document()
        doc.add_paragraph('Глава 1. Теория')
        with TemporaryDirectory() as tmp:
            source = Path(tmp) / 'a.docx'
            report = Path(tmp) / 'report.json'
            doc.save(source)
            data = {'version': 1, 'source_sha256': hashlib.sha256(source.read_bytes()).hexdigest(),
                    'engine': 'fixture', 'pages': [{'physical': 1, 'displayed': 1,
                      'width': 595, 'height': 842, 'top': 57, 'bottom': 785}], 'lines': []}
            LayoutMap.parse(data, source, ['1'])
            self.assertIn(run([str(source), '--vkr', '--report-json', str(report)]), (0, 1))
            self.assertEqual(set(RULES), set(json.loads(report.read_text(encoding='utf-8'))['not_checked']))
            layout_file = Path(tmp) / 'layout.json'
            layout_file.write_text(json.dumps(data), encoding='utf-8')
            self.assertIn(run([str(source), '--layout-map', str(layout_file), '--report-json', str(report)]), (0, 1))
            self.assertEqual('fixture', json.loads(report.read_text(encoding='utf-8'))['layout_engine'])
            source.write_bytes(b'changed')
            with self.assertRaisesRegex(ValueError, 'SHA-256'):
                LayoutMap.parse(data, source, ['1'])

    def test_actual_list_split_and_source_grouping(self):
        doc = Document()
        doc.add_paragraph('Глава 1. Теория')
        doc.add_paragraph('Поддерживаются следующие варианты:')
        doc.add_paragraph('первый;', style='List Bullet')
        doc.add_paragraph('второй.', style='List Bullet')
        doc.add_paragraph('Материал первого и второго источников [1] [2].')
        doc.add_paragraph('Подробности первого источника [1, с. 15].')
        doc.add_paragraph('Другая страница для того же источника [1].')
        pages = {n: Page(n, n + 4, 600, 800, 50, 750) for n in (1, 2)}
        lines = {}
        for i, p in enumerate(doc.paragraphs, 1):
            page = 1 if i <= 3 else 2
            lines[str(i)] = [Line(str(i), page, p.text, i * 18 + 50, i * 18 + 64, 500)]
        lines['7'] = [Line('7', 1, doc.paragraphs[6].text, 200, 214, 500)]
        result = check_layout(doc, VkrSettings(), LayoutMap('fixture', 'unused', pages, lines))
        split = next(f for f in result.findings if f['rule_id'] == 'VkrListPages')
        self.assertEqual([1, 2], split['measured'])
        duplicates = [f for f in result.findings if f['rule_id'] == 'VkrCitationPages']
        self.assertEqual(1, len(duplicates))
        self.assertEqual(6, duplicates[0]['displayed_page'])


if __name__ == '__main__':
    unittest.main()
