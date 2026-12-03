"""Проверка оформления списков."""

import re

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from typing import List

from docx_rules.base import BaseRule, Severity, Violation
from docx_rules.helpers import (effective, is_heading, is_word_heading, style_chain,
                                full_text, has_field)
from docx_rules.classification import classify_paragraphs


def _display_char(text: str) -> str:
    """Читаемое отображение маркера: служебные/непечатные символы как U+XXXX."""
    if text and (ord(text[0]) < 32 or 0xE000 <= ord(text[0]) <= 0xF8FF):
        return f'U+{ord(text[0]):04X}'
    return text


class ListsFormatRule(BaseRule):
    DASH_ITEM_REGEX = re.compile(r'^(–|-|—)\s*(.+)$')
    BRACKET_ITEM_REGEX = re.compile(r'^(\d+)\)\s*(.+)$')
    DOT_ITEM_REGEX = re.compile(r'^(\d+)\.\s+(.+)$')

    INDENT_TOLERANCE_CM = 0.15
    # Для маркированного списка допустимо только среднее тире (U+2013).
    NUMBERING_DASHES = ('–',)

    def __init__(self, auto_dash_indent_cm: float = 1.75, manual_indent_cm: float = 1.75,
                 check_manual_items: bool = True, vkr=False):
        # Отступ пунктов авто-списка: левый 0 см и «красная строка» на позиции
        # маркера (в образце ТЗ тире стоит на красной строке 1,25 см, в МДК — 1,75).
        self.auto_dash_indent_cm = auto_dash_indent_cm
        self.manual_indent_cm = manual_indent_cm
        # Ручные пункты («1. …», «– …», «1) …» набраны в тексте) проверяются не
        # во всех профилях: в ТЗ по ГОСТ 34.602 одноуровневые «N. …» — это
        # заголовки разделов, а не списки.
        self.check_manual_items = check_manual_items
        self.vkr = vkr

    @staticmethod
    def _item_kind(text: str):
        """Тип пункта списка: 'dot', 'bracket', 'dash' или None."""
        if ListsFormatRule.DOT_ITEM_REGEX.match(text):
            return 'dot'
        if ListsFormatRule.BRACKET_ITEM_REGEX.match(text):
            return 'bracket'
        if ListsFormatRule.DASH_ITEM_REGEX.match(text):
            return 'dash'
        return None

    def _get_effective_left_indent(self, paragraph):
        indent = paragraph.paragraph_format.left_indent
        if indent is None and paragraph.style and paragraph.style.paragraph_format:
            indent = paragraph.style.paragraph_format.left_indent
        return indent

    def _get_effective_first_indent(self, paragraph):
        indent = paragraph.paragraph_format.first_line_indent
        if indent is None and paragraph.style and paragraph.style.paragraph_format:
            indent = paragraph.style.paragraph_format.first_line_indent
        return indent

    # Случайные символы после двоеточия («задачи: `») не отменяют двоеточие
    TRAILING_JUNK_REGEX = re.compile(r'[\s`*_…]+$')

    @staticmethod
    def _is_heading_paragraph(paragraph) -> bool:
        """Заголовки (стили «Заголовок N»/outlineLvl) — не пункты списков.

        Заголовки разделов часто получают автоматическую нумерацию через numId:
        без этого фильтра такие «1.», «1.1.» проверялись бы как нумерованный список.
        """
        if any(re.match(r'^(?:Heading|Заголовок)\s*\d', st.name or '', re.I)
               for st in style_chain(paragraph.style)):
            return True
        return bool(paragraph._p.xpath('./w:pPr/w:outlineLvl'))

    @staticmethod
    def _num_pr(paragraph):
        """(numId, ilvl) с учётом прямых свойств и всей цепочки стилей."""
        candidates = paragraph._p.xpath('./w:pPr/w:numPr')
        for style in style_chain(paragraph.style):
            p_pr = style.element.find(qn('w:pPr'))
            if p_pr is not None:
                num_pr = p_pr.find(qn('w:numPr'))
                if num_pr is not None:
                    candidates.append(num_pr)

        num_id = None
        ilvl = None
        for num_pr in candidates:
            if num_id is None:
                node = num_pr.find(qn('w:numId'))
                if node is not None:
                    num_id = node.get(qn('w:val'))
            if ilvl is None:
                node = num_pr.find(qn('w:ilvl'))
                if node is not None:
                    ilvl = node.get(qn('w:val'))
            if num_id is not None and ilvl is not None:
                break
        if num_id is None or num_id == '0':
            return None
        try:
            return int(num_id), int(ilvl) if ilvl is not None else 0
        except (TypeError, ValueError):
            return None

    @staticmethod
    def _numbering_level(doc, num_id: int, ilvl: int):
        """w:lvl уровня списка из numbering.xml (numId -> abstractNumId -> lvl) или None."""
        try:
            numbering = doc.part.numbering_part.element
        except Exception:
            return None
        for num in numbering.iter(qn('w:num')):
            if num.get(qn('w:numId')) == str(num_id):
                for override in num.findall(qn('w:lvlOverride')):
                    if override.get(qn('w:ilvl')) == str(ilvl):
                        level = override.find(qn('w:lvl'))
                        if level is not None:
                            return level
                abstract = num.find(qn('w:abstractNumId'))
                if abstract is None:
                    return None
                abstract_id = abstract.get(qn('w:val'))
                for candidate in numbering.iter(qn('w:abstractNum')):
                    if candidate.get(qn('w:abstractNumId')) == abstract_id:
                        for lvl in candidate.iter(qn('w:lvl')):
                            if lvl.get(qn('w:ilvl')) == str(ilvl):
                                return lvl
                return None
        return None

    def _check_auto_item(self, doc, paragraphs, idx, num_id, ilvl, is_last, violations):
        """Проверка пункта авто-списка Word (номер/маркер генерируются автоматически)."""
        rule_name = "ListsFormatRule"
        paragraph = paragraphs[idx]
        text = paragraph.text.strip()
        loc = f"Абзац {idx + 1} ('{text[:30]}...')"

        lvl = self._numbering_level(doc, num_id, ilvl)
        if lvl is None:
            return  # numbering.xml или уровень недоступны — проверять нечего

        fmt_node = lvl.find(qn('w:numFmt'))
        text_node = lvl.find(qn('w:lvlText'))
        num_fmt = fmt_node.get(qn('w:val')) if fmt_node is not None else None
        lvl_text = text_node.get(qn('w:val')) if text_node is not None else None

        if num_fmt in (None, 'none'):
            return  # numFmt other/none — пропуск

        if num_fmt == 'bullet':
            if lvl_text not in self.NUMBERING_DASHES:
                violations.append(
                    Violation(
                        rule_name=rule_name,
                        severity=Severity.ERROR,
                        location=loc,
                        message=f"Маркер списка должен быть тире (–), а не '{_display_char(lvl_text)}'."
                    )
                )
            # Знак в конце пункта — как у ручных маркированных списков.
            last_char = text[-1:]
            if is_last:
                if last_char not in ('.', ':'):
                    violations.append(
                        Violation(
                            rule_name=rule_name,
                            severity=Severity.WARNING,
                            location=loc,
                            message="В последнем пункте списка ставится точка."
                        )
                    )
            elif last_char not in (';',):
                violations.append(
                    Violation(
                        rule_name=rule_name,
                        severity=Severity.WARNING,
                        location=loc,
                        message="Пункты маркированного списка заканчиваются точкой "
                                "с запятой (кроме последнего)."
                    )
                )
        elif num_fmt == 'decimal':
            last_char = text[-1:]
            if lvl_text == '%1)':
                expected = '.' if is_last else ';'
                if last_char != expected:
                    violations.append(
                        Violation(
                            rule_name=rule_name,
                            severity=Severity.WARNING,
                            location=loc,
                            message=f"В списке с нумерацией 'N)' пункт должен заканчиваться "
                                    f"{'точкой (последний)' if is_last else 'точкой с запятой'}."
                        )
                    )
            elif lvl_text == '%1.':
                # Двоеточие допустимо: пункт может вводить вложенный список
                if last_char not in ('.', ':'):
                    violations.append(
                        Violation(
                            rule_name=rule_name,
                            severity=Severity.WARNING,
                            location=loc,
                            message="В списке с нумерацией 'N.' пункт должен заканчиваться точкой."
                        )
                    )

        # Отступ: left = 0/отсутствует и красная строка 1.75 см
        left = effective(paragraph, 'left_indent')
        first = effective(paragraph, 'first_line_indent')
        level_ppr = lvl.find(qn('w:pPr'))
        if (left is None and first is None) or self.vkr:
            ind = level_ppr.find(qn('w:ind')) if level_ppr is not None else None
            if ind is not None:
                from docx.shared import Twips
                left_val = ind.get(qn('w:left')) or ind.get(qn('w:start'))
                hang_val = ind.get(qn('w:hanging'))
                first_val = ind.get(qn('w:firstLine'))
                if left is None and left_val is not None:
                    left = Twips(int(left_val))
                if first is None and hang_val is not None:
                    first = Twips(-int(hang_val))
                elif first is None and first_val is not None:
                    first = Twips(int(first_val))
        left_cm = left.cm if left is not None else 0.0
        first_cm = first.cm if first is not None else 0.0
        if self.vkr and num_fmt == 'bullet':
            marker_cm = left_cm + first_cm
            text_cm = self._list_tab(paragraph, level_ppr, marker_cm, left_cm)
            if (abs(marker_cm - 1.25) > self.INDENT_TOLERANCE_CM
                    or abs(text_cm - 1.75) > self.INDENT_TOLERANCE_CM):
                violations.append(Violation(rule_name, Severity.WARNING, loc,
                    f'Ожидаются позиции маркера 1,25 см и текста 1,75 см '
                    f'(расчёт по XML: {marker_cm:.2f} см и {text_cm:.2f} см).'))
            return
        if (abs(left_cm) > self.INDENT_TOLERANCE_CM
                or abs(first_cm - self.auto_dash_indent_cm) > self.INDENT_TOLERANCE_CM):
            violations.append(
                Violation(
                    rule_name=rule_name,
                    severity=Severity.WARNING,
                    location=loc,
                    message=f"Отступ авто-списка: левый 0 см и красная строка "
                            f"{self.auto_dash_indent_cm:g} см "
                            f"(фактически: левый {round(left_cm, 2)} см, красная строка {round(first_cm, 2)} см)."
                )
            )

    @staticmethod
    def _list_tab(paragraph, level_ppr, marker_cm, left_cm):
        stops = {}
        sources = [level_ppr, *(s.element.find(qn('w:pPr'))
                   for s in reversed(list(style_chain(paragraph.style)))),
                   paragraph._p.find(qn('w:pPr'))]
        for props in filter(lambda node: node is not None, sources):
            for tab in props.findall('./' + qn('w:tabs') + '/' + qn('w:tab')):
                stops[int(tab.get(qn('w:pos')))] = tab.get(qn('w:val'))
        candidates = [pos * 2.54 / 1440 for pos, kind in stops.items()
                      if kind in ('num', 'left', 'start') and pos * 2.54 / 1440 > marker_cm]
        if left_cm > marker_cm:
            candidates.append(left_cm)
        return min(candidates) if candidates else marker_cm

    @classmethod
    def auto_groups(cls, paragraphs, auto_map=None):
        """Индексы вводного абзаца и пунктов одной смежной группы."""
        if auto_map is None:
            auto_map = {}
            for i, p in enumerate(paragraphs):
                if (p.is_appendix or re.match(r'^СПИСОК\s+(ИСТОЧНИКОВ|ЛИТЕРАТУРЫ)', p.text.strip(), re.I)
                        and not p.is_toc):
                    break
                if not p.is_toc and not p.is_title_page and p.text.strip() and not cls._is_heading_paragraph(p):
                    number = cls._num_pr(p)
                    if number is not None:
                        auto_map[i] = number
        group = []
        for idx, number in sorted(auto_map.items()):
            if group and (idx != group[-1] + 1 or number != auto_map[group[-1]]
                          or paragraphs[group[-1]]._p.getnext() is not paragraphs[idx]._p):
                yield cls._group_intro(paragraphs, auto_map, group[0]), group
                group = []
            group.append(idx)
        if group:
            yield cls._group_intro(paragraphs, auto_map, group[0]), group

    @classmethod
    def _group_intro(cls, paragraphs, auto_map, first):
        if first == 0:
            return None
        idx = first - 1
        p = paragraphs[idx]
        if (idx not in auto_map and p._p.getnext() is paragraphs[first]._p
                and not (p.is_title_page or p.is_toc or cls._is_heading_paragraph(p)
                         or is_heading(p.text.strip()) or cls._item_kind(p.text.strip()))
                and cls.TRAILING_JUNK_REGEX.sub('', p.text.strip()).endswith(':')):
            return idx
        return None

    def _check_item(self, paragraphs, idx, kind, is_last, violations):
        rule_name = "ListsFormatRule"
        paragraph = paragraphs[idx]
        text = paragraph.text.strip()
        loc = f"Абзац {idx + 1} ('{text[:30]}...')"

        if kind == 'dot':
            match = self.DOT_ITEM_REGEX.match(text)
            number = int(match.group(1))
            body = match.group(2)
            expected_indent = self.manual_indent_cm + (0.25 if number >= 10 else 0)
        elif kind == 'bracket':
            match = self.BRACKET_ITEM_REGEX.match(text)
            body = match.group(2)
            expected_indent = self.manual_indent_cm
        else:
            body = self.DASH_ITEM_REGEX.match(text).group(2)
            expected_indent = self.manual_indent_cm

        # 1. Регистр первой буквы после маркера
        first_char = body[:1]
        if first_char.isalpha():
            if kind in ('dash', 'bracket') and first_char.isupper():
                violations.append(
                    Violation(
                        rule_name=rule_name,
                        severity=Severity.WARNING,
                        location=loc,
                        message=f"После {'тире' if kind == 'dash' else 'скобки'} список пишется с маленькой буквы."
                    )
                )
            if kind == 'dot' and first_char.islower():
                violations.append(
                    Violation(
                        rule_name=rule_name,
                        severity=Severity.WARNING,
                        location=loc,
                        message="После точки список пишется с большой буквы."
                    )
                )

        # 2. Знак в конце пункта
        last_char = text[-1:]
        if kind == 'dot':
            if last_char not in ('.',):
                violations.append(
                    Violation(
                        rule_name=rule_name,
                        severity=Severity.WARNING,
                        location=loc,
                        message="В нумерованном списке с точкой в конце пункта всегда ставится точка."
                    )
                )
        elif is_last:
            if last_char not in ('.', ':'):
                violations.append(
                    Violation(
                        rule_name=rule_name,
                        severity=Severity.WARNING,
                        location=loc,
                        message="В последнем пункте списка ставится точка."
                    )
                )
        else:
            if last_char not in (';',):
                violations.append(
                    Violation(
                        rule_name=rule_name,
                        severity=Severity.WARNING,
                        location=loc,
                        message=f"Пункты {'маркированного' if kind == 'dash' else 'нумерованного'} списка "
                                f"заканчиваются точкой с запятой (кроме последнего)."
                    )
                )

        # 3. Отступ текста списка
        left = self._get_effective_left_indent(paragraph)
        first = self._get_effective_first_indent(paragraph)
        left_cm = left.cm if left is not None else None
        first_cm = first.cm if first is not None else None

        indent_values = [v for v in (left_cm, first_cm) if v is not None]
        if left_cm is not None and first_cm is not None:
            indent_values.append(left_cm + first_cm)
        if not any(abs(v - expected_indent) <= self.INDENT_TOLERANCE_CM for v in indent_values):
            violations.append(
                Violation(
                    rule_name=rule_name,
                    severity=Severity.WARNING,
                    location=loc,
                    message=f"Отступ текста списка должен составлять {expected_indent} см "
                            f"(фактически: левый {round(left_cm, 2) if left_cm is not None else '—'} см, "
                            f"красная строка {round(first_cm, 2) if first_cm is not None else '—'} см)."
                )
            )

    def check(self, doc: Document) -> List[Violation]:
        violations: List[Violation] = []
        rule_name = "ListsFormatRule"

        paragraphs = classify_paragraphs(doc)

        def is_centered(p):
            align = p.alignment
            if align is None and p.style and p.style.paragraph_format:
                align = p.style.paragraph_format.alignment
            return align == WD_ALIGN_PARAGRAPH.CENTER

        item_indices = set()
        auto_map = {}
        for idx, p in enumerate(paragraphs):
            if getattr(p, 'is_title_page', False) or getattr(p, 'is_toc', False):
                continue
            text = p.text.strip()
            if not text:
                continue
            # Список литературы и приложения не проверяются как списки
            if re.match(r'^СПИСОК\s+(ИСТОЧНИКОВ|ЛИТЕРАТУРЫ|ИСПОЛЬЗОВАННЫХ\s+ИСТОЧНИКОВ)', text.upper()):
                break
            if getattr(p, 'is_appendix', False) and re.match(r'^ПРИЛОЖЕНИЕ', text.upper()):
                break
            if self._is_heading_paragraph(p):
                continue
            if is_centered(p):
                continue
            num_pr = self._num_pr(p)
            if num_pr is not None:
                auto_map[idx] = num_pr
            elif self._item_kind(text):
                item_indices.add(idx)

        if self.vkr:
            for intro, group in self.auto_groups(paragraphs, auto_map):
                for idx in group:
                    self._check_auto_item(doc, paragraphs, idx, *auto_map[idx], idx == group[-1], violations)
                chain = ([intro] if intro is not None else []) + group
                missing_next = any(effective(paragraphs[i], 'keep_with_next') is not True for i in chain[:-1])
                missing_lines = any('\n' in paragraphs[i].text
                                    and effective(paragraphs[i], 'keep_together') is not True for i in group)
                next_idx = group[-1] + 1
                links_to_body = (next_idx < len(paragraphs) and next_idx not in auto_map
                                 and paragraphs[next_idx].text.strip()
                                 and not paragraphs[next_idx].is_special
                                 and effective(paragraphs[group[-1]], 'keep_with_next') is True)
                if missing_next or missing_lines or links_to_body:
                    violations.append(Violation(rule_name, Severity.WARNING, f'Абзац {group[0] + 1}',
                        'Проверьте связность списка: keepNext нужен до предпоследнего пункта, '
                        'keepLines — для многострочных пунктов. Последний пункт не связывайте с основным текстом.'))

        # Авто-списки Word (номер генерируется через numPr/numbering.xml)
        for idx in sorted(auto_map):
            paragraph = paragraphs[idx]
            num_id, ilvl = auto_map[idx]
            if ilvl != 0:
                continue  # вложенные уровни не проверяются

            next_item_idx = idx + 1
            while next_item_idx < len(paragraphs) and not paragraphs[next_item_idx].text.strip():
                next_item_idx += 1
            has_next_same = (next_item_idx in auto_map and auto_map[next_item_idx][0] == num_id
                             and auto_map[next_item_idx][1] == ilvl)
            is_last = not has_next_same

            if not self.vkr:
                self._check_auto_item(doc, paragraphs, idx, num_id, ilvl, is_last, violations)

            prev_item_idx = idx - 1
            while prev_item_idx >= 0 and not paragraphs[prev_item_idx].text.strip():
                prev_item_idx -= 1
            has_prev_same = (prev_item_idx in auto_map and auto_map[prev_item_idx][0] == num_id
                             and auto_map[prev_item_idx][1] == ilvl)
            if (not has_prev_same and has_next_same and prev_item_idx >= 0
                    and prev_item_idx not in auto_map
                    and not self._item_kind(paragraphs[prev_item_idx].text.strip())):
                prev_paragraph = paragraphs[prev_item_idx]
                prev_text = prev_paragraph.text.strip()
                # Заголовок раздела перед списком двоеточия не требует
                if (self._is_heading_paragraph(prev_paragraph) or is_heading(prev_text)
                        or is_word_heading(prev_text)):
                    continue
                if not self.TRAILING_JUNK_REGEX.sub('', prev_text).endswith(':'):
                    violations.append(Violation(
                        rule_name, Severity.WARNING,
                        f"Абзац {idx + 1} ('{paragraph.text.strip()[:30]}...')",
                        "В абзаце перед автоматическим списком ставится двоеточие."))

        for idx in sorted(item_indices):
            if not self.check_manual_items:
                break
            paragraph = paragraphs[idx]
            text = paragraph.text.strip()
            kind = self._item_kind(text)
            loc = f"Абзац {idx + 1} ('{text[:30]}...')"

            # Соседний предыдущий/следующий пункт того же списка (пустые строки не считаются)
            prev_item_idx = idx - 1
            while prev_item_idx >= 0 and not paragraphs[prev_item_idx].text.strip():
                prev_item_idx -= 1
            next_item_idx = idx + 1
            while next_item_idx < len(paragraphs) and not paragraphs[next_item_idx].text.strip():
                next_item_idx += 1

            has_prev_same = prev_item_idx in item_indices and self._item_kind(paragraphs[prev_item_idx].text.strip()) == kind
            has_next_same = next_item_idx in item_indices and self._item_kind(paragraphs[next_item_idx].text.strip()) == kind
            is_last = not has_next_same

            self._check_item(paragraphs, idx, kind, is_last, violations)

            # 4. Двоеточие в абзаце перед первым пунктом списка (из двух и более пунктов)
            if not has_prev_same and has_next_same and prev_item_idx >= 0:
                prev_paragraph = paragraphs[prev_item_idx]
                prev_text = prev_paragraph.text.strip()
                if (self._is_heading_paragraph(prev_paragraph) or is_heading(prev_text)
                        or is_word_heading(prev_text)):
                    continue
                if not self.TRAILING_JUNK_REGEX.sub('', prev_text).endswith(':'):
                    violations.append(
                        Violation(
                            rule_name=rule_name,
                            severity=Severity.WARNING,
                            location=loc,
                            message="В абзаце перед списком ставится двоеточие."
                        )
                    )

        return violations
