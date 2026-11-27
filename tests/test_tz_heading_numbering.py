# -*- coding: utf-8 -*-
"""Неразрывный пробел после номера заголовка раздела ТЗ.

В образце номер и название связаны неразрывным пробелом («1.\u00a0Общие
сведения»): при переносе строки номер не отрывается от названия. Обычный
пробел в этом месте — отступление от образца.
"""
import unittest

from docx import Document

from docx_rules import Tz34HeadingNumberingRule

NBSP = '\u00a0'


def make_doc():
    doc = Document()
    doc.add_paragraph('СОДЕРЖАНИЕ')
    doc.add_paragraph('ВВЕДЕНИЕ')
    return doc


def add_heading(doc, text, level=2):
    heading = doc.add_paragraph(text, style=f'Heading {level}')
    return heading


class Tz34HeadingNumberingTests(unittest.TestCase):
    def rule(self):
        return Tz34HeadingNumberingRule()

    def messages(self, doc):
        return [v.message for v in self.rule().check(doc)]

    def test_nbsp_after_number_passes(self):
        doc = make_doc()
        add_heading(doc, f'1.{NBSP}Общие сведения')
        add_heading(doc, f'4.1.1.{NBSP}Требования к структуре системы', level=4)
        self.assertEqual(self.messages(doc), [])

    def test_regular_space_after_number_is_reported(self):
        doc = make_doc()
        add_heading(doc, '3. Характеристика объекта автоматизации')
        joined = ' '.join(self.messages(doc))
        self.assertIn('неразрывный пробел', joined)

    def test_missing_separator_is_reported(self):
        doc = make_doc()
        add_heading(doc, '2.Назначение и цели создания системы')
        joined = ' '.join(self.messages(doc))
        self.assertIn('неразрывный пробел', joined)

    def test_heading_without_number_passes(self):
        doc = make_doc()
        add_heading(doc, 'Введение')
        self.assertEqual(self.messages(doc), [])

    def test_body_paragraph_with_number_is_skipped(self):
        doc = make_doc()
        doc.add_paragraph('2019 год стал началом работ.')
        self.assertEqual(self.messages(doc), [])

    def test_double_numbering_is_reported(self):
        doc = make_doc()
        heading = add_heading(doc, f'1.{NBSP}Общие сведения')
        num_pr = heading._p.get_or_add_pPr().makeelement(
            '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}numPr', {})
        heading._p.get_or_add_pPr().append(num_pr)
        joined = ' '.join(self.messages(doc))
        self.assertIn('номер удвоится', joined)

    def test_auto_numbered_heading_without_text_number_passes(self):
        doc = make_doc()
        heading = add_heading(doc, 'Общие сведения')
        num_pr = heading._p.get_or_add_pPr().makeelement(
            '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}numPr', {})
        heading._p.get_or_add_pPr().append(num_pr)
        self.assertEqual(self.messages(doc), [])


if __name__ == '__main__':
    unittest.main()
