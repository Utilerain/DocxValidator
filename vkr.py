"""Настройки варианта standard для ВКР и общие функции определения структуры."""

from dataclasses import dataclass
import re

from docx.text.paragraph import Paragraph
from docx.oxml.ns import qn

from docx_rules.base import BaseRule, Severity, Violation
from docx_rules.classification import classify_paragraphs
from docx_rules.helpers import effective, full_text, paragraph_section_indices


@dataclass(frozen=True)
class VkrSettings:
    min_fill: float = 0.80
    after_chapter: int = 2
    title_right_cm: float | None = None
    min_sources: int | None = None
    min_source_year: int | None = None
    exempt_source_numbers: frozenset[int] = frozenset()
    forbid_tables_in_first_chapter: bool = False


def section_roles(doc):
    """Секция считается титульной только при отсутствии содержательных абзацев других ролей."""
    roles = [set() for _ in doc.sections]
    for paragraph, index in zip(classify_paragraphs(doc), paragraph_section_indices(doc)):
        if not full_text(paragraph).strip() and not paragraph._p.xpath('.//w:drawing | .//w:pict'):
            continue
        role = 'титул' if paragraph.is_title_page else 'содержание' if paragraph.is_toc else 'текст'
        roles[index].add(role)
    return roles


class VkrContentRule(BaseRule):
    def __init__(self, settings):
        self.settings = settings

    def check(self, doc):
        violations = []
        paragraphs = classify_paragraphs(doc)
        first_chapter = False
        by_element = {p._p: (i, p) for i, p in enumerate(paragraphs, 1)}
        for element in doc.element.body.iterchildren():
            if element.tag == qn('w:tbl') and first_chapter and self.settings.forbid_tables_in_first_chapter:
                violations.append(Violation('VkrContentRule', Severity.ERROR, 'Глава 1',
                    'Условие задания ВКР запрещает таблицы в первой главе.'))
            if element not in by_element:
                continue
            i, p = by_element[element]
            if p.is_toc or p.is_title_page:
                continue
            text = p.text.strip()
            if re.match(r'^ГЛАВА\s+1\b', text, re.I):
                first_chapter = True
            elif re.match(r'^(?:ГЛАВА\s+\d+|ЗАКЛЮЧЕНИЕ|СПИСОК\s+|ПРИЛОЖЕНИЕ)', text, re.I):
                first_chapter = False
            if not element.xpath('.//w:drawing | .//w:pict'):
                continue
            following = next((q.text for q in paragraphs[i:] if q.text.strip()), '')
            if not re.search(r'блок[\s\-–]?схем', text or following, re.I):
                continue
            sizes = []
            for xml in element.xpath('.//w:txbxContent/w:p'):
                paragraph = Paragraph(xml, doc._body)
                for run in paragraph.runs:
                    if run.text.strip():
                        size = effective(paragraph, 'size', run)
                        sizes.append(size.pt if size is not None else None)
            for run in element.xpath('.//*[local-name()="r" and namespace-uri()="http://schemas.openxmlformats.org/drawingml/2006/main"]'):
                nodes = run.xpath('./*[local-name()="rPr"]/@sz')
                if not nodes:
                    nodes = run.xpath('../*[local-name()="pPr"]/*[local-name()="defRPr"]/@sz')
                if run.xpath('./*[local-name()="t"]/text()'):
                    sizes.append(int(nodes[0]) / 100 if nodes and nodes[0].isdigit() else None)
            wrong = sorted({round(size, 2) for size in sizes if size is not None and abs(size - 10) > .1})
            if wrong:
                violations.append(Violation('VkrDiagramFont', Severity.WARNING, f'Абзац {i}',
                    f'Шрифт блок-схемы должен быть 10 пт. Найдено: {wrong}.'))
            if not sizes or any(size is None for size in sizes) or element.xpath(
                    './/*[local-name()="blip" or local-name()="imagedata"]'):
                violations.append(Violation('VkrDiagramFont', Severity.WARNING, f'Абзац {i}',
                    'Размер части текста блок-схемы не проверен. Нужна визуальная проверка.'))
        return violations
