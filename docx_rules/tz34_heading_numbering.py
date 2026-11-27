"""Нумерация заголовков технического задания (ГОСТ 34.602).

Между номером и названием заголовка («1. Общие сведения», «4.1.1 Название»)
ставится неразрывный пробел: номер не должен отрываться от названия при
переносе строки. Обычный пробел в этом месте — отступление от образца.

Автоматическая нумерация стиля обычный пробел не контролирует, поэтому
проверяются только номера, набранные в тексте. Заголовок не должен
нумероваться одновременно и автоматически, и номером в тексте: в Word
номер удвоится.
"""

import re
from typing import List

from docx import Document
from docx.oxml.ns import qn

from docx_rules.base import BaseRule, Severity, Violation
from docx_rules.classification import classify_paragraphs
from docx_rules.helpers import style_chain

NBSP = '\u00a0'
# «1. Название», «1.1 Название», «4.1.1. Название»: номер с точкой (или без —
# в образце встречаются оба варианта), затем разделитель и название.
_HEADING_NUMBER = re.compile(r'^(\d+(?:\.\d+)*\.?)(.*)$', re.S)
# Разделитель: неразрывные/обычные пробелы вперемешку, затем название.
_SEPARATOR = re.compile(rf'^([{NBSP}\s]*)(.*)$', re.S)


class Tz34HeadingNumberingRule(BaseRule):
    """Проверяет неразрывный пробел после номера в заголовках разделов."""

    def check(self, doc: Document) -> List[Violation]:
        violations: List[Violation] = []
        rule_name = self.__class__.__name__

        for idx, paragraph in enumerate(classify_paragraphs(doc), start=1):
            if paragraph.is_title_page or paragraph.is_toc or paragraph.is_appendix:
                continue
            text = paragraph.text
            if not text.strip():
                continue
            if not self._is_heading(paragraph):
                continue
            match = _HEADING_NUMBER.match(text)
            if not match:
                continue
            number, rest = match.group(1), match.group(2)
            separator, _title = _SEPARATOR.match(rest).groups()
            loc = f"Абзац {idx} ('{text.strip()[:40]}')"

            if self._is_auto_numbered(paragraph):
                violations.append(Violation(
                    rule_name, Severity.WARNING, loc,
                    "Заголовок нумеруется автоматически и одновременно содержит номер "
                    "в тексте: в Word номер удвоится. Оставьте один способ нумерации."))
                continue

            # Разделитель: ровно один неразрывный пробел, без обычных пробелов.
            if separator != NBSP:
                shown = separator.replace(NBSP, '⍽').replace(' ', '␠') or 'нет'
                violations.append(Violation(
                    rule_name, Severity.WARNING, loc,
                    f"После номера «{number}» ставится один неразрывный пробел "
                    f"(сейчас: '{shown}')."))

        return violations

    @staticmethod
    def _is_heading(paragraph) -> bool:
        """Заголовок по стилю (Heading N / Заголовок N) или по outlineLvl."""
        for style in style_chain(paragraph.style):
            if re.match(r'^(?:Heading|Заголовок)\s*\d', style.name or '', re.I):
                return True
        return bool(paragraph._p.xpath('./w:pPr/w:outlineLvl'))

    @staticmethod
    def _is_auto_numbered(paragraph) -> bool:
        """Номер генерируется Word (numPr в абзаце или в стиле), а не набран в тексте."""
        if paragraph._p.xpath('./w:pPr/w:numPr'):
            return True
        for style in style_chain(paragraph.style):
            props = style.element.find(qn('w:pPr'))
            if props is not None and props.find(qn('w:numPr')) is not None:
                return True
        return False