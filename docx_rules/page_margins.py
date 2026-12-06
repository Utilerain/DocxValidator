"""Проверка полей страницы."""

import re

from docx import Document
from typing import List, Optional

from docx_rules.base import BaseRule, Severity, Violation


class PageMarginsRule(BaseRule):
    def __init__(self, top=2.0, bottom=2.0, left=3.0, right=1.5,
                 tolerance_cm: float = 0.01, bottom_tolerance_cm: Optional[float] = None,
                 vkr=None):
        self.top = top
        self.bottom = bottom
        self.left = left
        self.right = right
        self.tolerance_cm = tolerance_cm
        # Нижнее поле иногда уменьшают, чтобы полоса текста вмещала целое
        # число строк (заполнение страницы по высоте), поэтому для него
        # допустим отдельный, более широкий допуск.
        self.bottom_tolerance_cm = bottom_tolerance_cm
        self.vkr = vkr

    def targets(self, doc):
        if self.vkr is not None:
            from vkr import section_roles
            roles = section_roles(doc)
        else:
            roles = [set() for _ in doc.sections]
        for section_roles_set in roles:
            if section_roles_set == {'титул'}:
                right = self.vkr.title_right_cm
            else:
                right = self.right
            yield (self.left, right, self.top, self.bottom)

    def _allowed(self, name: str) -> float:
        if name == 'нижнее' and self.bottom_tolerance_cm is not None:
            return self.bottom_tolerance_cm
        return self.tolerance_cm

    @staticmethod
    def _twips(length) -> Optional[int]:
        return round(length.twips) if length is not None else None

    @staticmethod
    def _cm(length) -> Optional[float]:
        return round(length.cm, 3) if length is not None else None

    def check(self, doc: Document) -> List[Violation]:
        violations = []
        names = ('левое', 'правое', 'верхнее', 'нижнее')
        for i, (section, targets) in enumerate(zip(doc.sections, self.targets(doc)), 1):
            expected = dict(zip(names, targets))
            actual_lengths = {
                'левое': section.left_margin,
                'правое': section.right_margin,
                'верхнее': section.top_margin,
                'нижнее': section.bottom_margin,
            }
            wrong = []
            for name, length in actual_lengths.items():
                if expected[name] is None:
                    continue
                actual = length.cm if length is not None else None
                if actual is None or abs(actual - expected[name]) > self._allowed(name):
                    wrong.append(f'{name}: {self._cm(length)} см')
            if wrong:
                allowance = (f'допуск {self.tolerance_cm} см'
                             if self.bottom_tolerance_cm is None else
                             f'допуск {self.tolerance_cm} см '
                             f'(нижнее — {self.bottom_tolerance_cm} см)')
                norms = ', '.join(f'{name} {value:g} см' for name, value in expected.items()
                                  if value is not None)
                violations.append(Violation(
                    rule_name='PageMarginsRule',
                    severity=Severity.ERROR,
                    location=f'Секция {i}',
                    message=(f'Поля секции заданы неверно ({"; ".join(wrong)}). Ожидается: '
                             f'{norms}; {allowance}.')
                ))
        return violations
