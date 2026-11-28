# -*- coding: utf-8 -*-
"""Маркеры автосписков Word в стандартном профиле.

Маркер должен быть средним тире (U+2013); символ из окна «Символ»
(\uf02d, шрифт Symbol) и «‒» (U+2012) не допускаются, непечатный символ
в сообщении показывается как U+XXXX. Заголовки с автонумерацией (numId)
не проверяются как пункты списка.
"""
import unittest

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm

from docx_rules import ListsFormatRule


def add_numbering(doc, num_id, abstract_id, lvl_text, fmt='bullet'):
    """Добавляет abstractNum + num в numbering-часть документа."""
    numbering = doc.part.numbering_part.element
    abstract = OxmlElement('w:abstractNum')
    abstract.set(qn('w:abstractNumId'), str(abstract_id))
    lvl = OxmlElement('w:lvl')
    lvl.set(qn('w:ilvl'), '0')
    fmt_el = OxmlElement('w:numFmt')
    fmt_el.set(qn('w:val'), fmt)
    text_el = OxmlElement('w:lvlText')
    text_el.set(qn('w:val'), lvl_text)
    lvl.append(fmt_el)
    lvl.append(text_el)
    ppr = OxmlElement('w:pPr')
    ind = OxmlElement('w:ind')
    ind.set(qn('w:left'), '709')
    ind.set(qn('w:hanging'), '360')
    ppr.append(ind)
    lvl.append(ppr)
    abstract.append(lvl)
    numbering.append(abstract)
    num = OxmlElement('w:num')
    num.set(qn('w:numId'), str(num_id))
    ref = OxmlElement('w:abstractNumId')
    ref.set(qn('w:val'), str(abstract_id))
    num.append(ref)
    numbering.append(num)


def set_num_pr(paragraph, num_id, ilvl=0):
    ppr = paragraph._p.get_or_add_pPr()
    numpr = OxmlElement('w:numPr')
    ilvl_el = OxmlElement('w:ilvl')
    ilvl_el.set(qn('w:val'), str(ilvl))
    numid_el = OxmlElement('w:numId')
    numid_el.set(qn('w:val'), str(num_id))
    numpr.append(ilvl_el)
    numpr.append(numid_el)
    ppr.append(numpr)


def bullet_document(marker='–', items=('первый пункт;', 'второй пункт.'),
                    lead='Система предназначена для:'):
    doc = Document()
    doc.add_paragraph('СОДЕРЖАНИЕ')
    doc.add_paragraph('ВВЕДЕНИЕ')  # граница содержания
    doc.add_paragraph(lead)
    add_numbering(doc, 100, 100, marker)
    for item in items:
        paragraph = doc.add_paragraph(item)
        set_num_pr(paragraph, 100)
        paragraph.paragraph_format.first_line_indent = Cm(1.75)
        paragraph.paragraph_format.left_indent = Cm(0)
    return doc


class ListMarkerFixTests(unittest.TestCase):
    def messages(self, doc):
        return [v.message for v in ListsFormatRule().check(doc)]

    def test_wrong_bullet_character_is_reported(self):
        for marker in ('‒', '\uf02d', '•'):
            with self.subTest(marker=marker):
                messages = ' '.join(self.messages(bullet_document(marker=marker)))
                self.assertIn('Маркер списка должен быть тире', messages)

    def test_unprintable_marker_shown_as_code(self):
        messages = ' '.join(self.messages(bullet_document(marker='\uf02d')))
        self.assertIn('U+F02D', messages)

    def test_correct_dash_list_passes(self):
        self.assertEqual([], self.messages(bullet_document()))

    def test_semicolon_and_final_point_are_required(self):
        messages = ' '.join(self.messages(bullet_document(
            items=('первый пункт.', 'второй пункт,'))))
        self.assertIn('точкой с запятой', messages)
        self.assertIn('В последнем пункте списка ставится точка', messages)

    def test_each_warning_is_reported_once(self):
        # Регрессия: дублированный блок пунктуации в bullet-ветке выдавал
        # каждое нарушение дважды (артефакт merge, пойман негативным тестом).
        messages = self.messages(bullet_document(
            items=('первый пункт.', 'второй пункт,')))
        for message in messages:
            self.assertEqual(1, messages.count(message),
                             f'дублируется: {message}')

    def test_colon_before_list_is_required(self):
        messages = ' '.join(self.messages(bullet_document(lead='Система решает задачи')))
        self.assertIn('двоеточие', messages)

    def test_numbered_heading_is_not_checked_as_list(self):
        # Заголовок раздела с автоматической нумерацией (numId) — не пункт списка
        doc = Document()
        doc.add_paragraph('СОДЕРЖАНИЕ')
        doc.add_paragraph('ВВЕДЕНИЕ')
        heading = doc.add_paragraph('Общие сведения', style='Heading 2')
        add_numbering(doc, 100, 100, '%1.', fmt='decimal')
        set_num_pr(heading, 100)
        self.assertEqual([], self.messages(doc))


if __name__ == '__main__':
    unittest.main()
