"""Проверки ВКР по сопоставленным строкам фактических страниц."""

from collections import defaultdict
from dataclasses import dataclass, field
import re

from docx_rules.base import Severity, Violation
from docx_rules.classification import classify_paragraphs
from docx_rules.helpers import effective, full_text
from docx_rules.lists_format import ListsFormatRule
from docx_rules.section_format import SectionFormatRule
from docx_rules.table_of_contents import PAGE_SUFFIX, toc_entries, toc_targets


RULES = {
    'VkrListPages': 'Цельность списков',
    'VkrHeadingPages': 'Положение заголовков',
    'VkrTocPages': 'Строки, координаты и номера страниц оглавления',
    'VkrPageFill': 'Заполнение страниц',
    'VkrShortLines': 'Короткие строки',
    'VkrCitationPages': 'Ссылки на страницах первой главы',
}
MAJOR = re.compile(r'^\s*(ВВЕДЕНИЕ|ГЛАВА\s+\d+|ЗАКЛЮЧЕНИЕ|СПИСОК\s+|БИБЛИОГРАФИЯ|ПРИЛОЖЕНИЕ\b)', re.I)
SUBHEADING = re.compile(SectionFormatRule.SUBHEADING_REGEX)
CITATION = re.compile(r'\[(\d+)(?:,\s*с\.\s*\d+)?\]')


def paragraph_items(doc):
    paragraphs = classify_paragraphs(doc)
    items = [(str(i), p) for i, p in enumerate(paragraphs, 1)]
    items.extend((key, p) for key, p in toc_entries(doc, paragraphs) if key.startswith('toc-'))
    by_element = {paragraph._p: (key, paragraph) for key, paragraph in items}
    return [by_element[xml] for xml in doc.element.body.iter() if xml in by_element]


@dataclass
class LayoutResult:
    findings: list[dict] = field(default_factory=list)
    not_checked: dict[str, set[str]] = field(default_factory=lambda: defaultdict(set))

    def issue(self, rule, layout, line, expected, actual, message, paragraph=None):
        page = layout.pages[line.page] if line else None
        self.findings.append({'rule_id': rule, 'severity': 'WARN',
            'physical_page': page.physical if page else None,
            'displayed_page': page.displayed if page else None,
            'paragraph_id': paragraph or (line.paragraph if line else None),
            'fragment': line.text[:80] if line else None,
            'expected': expected, 'measured': actual, 'basis': layout.engine, 'message': message})

    def violations(self):
        for item in self.findings:
            paragraph = item['paragraph_id']
            location = f'Абзац {paragraph}' if paragraph else 'Документ'
            if item['physical_page'] is not None:
                location += f", страница {item['physical_page']} (номер {item['displayed_page']})"
            yield Violation(item['rule_id'], Severity.WARNING, location, item['message'])


def check_layout(doc, settings, layout, unavailable=None):
    result = LayoutResult()
    if layout is None:
        for rule in RULES:
            result.not_checked[rule].add(unavailable or 'Карта страниц не предоставлена.')
        return result
    paragraphs = classify_paragraphs(doc)
    if 'table-or-floating-shape' in layout.limitations:
        result.not_checked['VkrPageFill'].add('В карте Word нет надёжных границ таблиц или плавающих рисунков.')
    if 'word-line-timeout' in layout.limitations:
        for rule in ('VkrPageFill', 'VkrShortLines', 'VkrCitationPages'):
            result.not_checked[rule].add('Word вернул частичную карту по лимиту времени.')

    def rows(index):
        return layout.lines.get(str(index + 1), [])

    def issue(rule, line, expected, actual, message):
        result.issue(rule, layout, line, expected, actual, message)

    for intro, group in ListsFormatRule.auto_groups(paragraphs):
        members = ([intro] if intro is not None else []) + group
        if any(not rows(i) for i in members):
            result.not_checked['VkrListPages'].add(f'Нет строк списка в абзаце {group[0] + 1}.')
            continue
        lines = [line for i in members for line in rows(i)]
        pages = sorted({line.page for line in lines})
        if len(pages) > 1:
            issue('VkrListPages', lines[0], 'одна страница', pages,
                  f'Вводная фраза и пункты одного списка разнесены по страницам {pages}.')
        if any(sum(line.kind == 'text' for line in rows(i)) > 1
               and effective(paragraphs[i], 'keep_together') is not True
               and '\n' not in paragraphs[i].text for i in group):
            issue('VkrListPages', lines[0], 'keepLines', False,
                  'У многострочного пункта отсутствует keepLines. Есть риск разрыва при переразметке.')

    entries = toc_entries(doc, paragraphs)
    digit_lines = []
    for key, p, _, targets in toc_targets(doc, paragraphs, entries):
        lines = [line for line in layout.lines.get(key, []) if line.kind == 'text']
        if not lines:
            result.not_checked['VkrTocPages'].add(f'Нет строк для пункта {key}.')
            continue
        if len(lines) != 1:
            issue('VkrTocPages', lines[0], 1, len(lines), 'Запись оглавления занимает более одной строки.')
        match = PAGE_SUFFIX.search(full_text(p).strip())
        if not match:
            continue
        final = lines[-1]
        if not re.search(r'(?<!\d)' + re.escape(match[1]) + r'\s*$', final.text):
            result.not_checked['VkrTocPages'].add(f'Номер пункта {key} не сопоставлен со строкой.')
            continue
        digit_lines.append(final)
        if len(targets) == 1 and rows(targets[0] - 1):
            expected = layout.pages[rows(targets[0] - 1)[0].page].displayed
            actual = int(match[1])
            if expected != actual:
                issue('VkrTocPages', final, expected, actual,
                      f'Фактический номер страницы раздела {expected}, в оглавлении указан {actual}.')
        elif len(targets) == 1:
            result.not_checked['VkrTocPages'].add(f'Нет строки заголовка для пункта {key}.')
    if len(digit_lines) > 1:
        spread = max(line.right for line in digit_lines) - min(line.right for line in digit_lines)
        if spread > 1:
            issue('VkrTocPages', max(digit_lines, key=lambda line: line.right), '≤ 1 пт', round(spread, 2),
                  f'Правые края номеров в оглавлении расходятся на {spread:.2f} пт.')

    check_body(paragraphs, rows, settings, layout, result, issue)
    return result


def check_body(paragraphs, rows, settings, layout, result, issue):
    chapter_pages = {}
    source_lines = defaultdict(list)
    section_rows = defaultdict(list)
    missing_sections = set()
    content_seen = set()
    section = None
    theory = False
    subheading_geometry = []
    for i, p in enumerate(paragraphs):
        if p.is_title_page or (p.is_toc and not p.is_toc_heading):
            continue
        text = p.text.strip()
        major = MAJOR.match(text)
        if major:
            section = i if re.match(r'^(ВВЕДЕНИЕ|ГЛАВА\s+\d+|ЗАКЛЮЧЕНИЕ)', text, re.I) else None
            theory = bool(re.match(r'^ГЛАВА\s+1\b', text, re.I))
        lines = [line for line in rows(i) if line.text.strip() or line.kind != 'text']
        # Empty layout rows only describe the section geometry.
        has_visual = bool(p._p.xpath('.//w:drawing | .//w:pict'))
        if (text or has_visual) and not lines:
            if major or SUBHEADING.match(text) or p.is_toc_heading:
                result.not_checked['VkrHeadingPages'].add(f'Нет строк заголовка {i + 1}.')
            if section is not None:
                missing_sections.add(section)
                result.not_checked['VkrPageFill'].add(f'Нет строк или размеров рисунка для абзаца {i + 1}.')
                for rule in ('VkrCitationPages', 'VkrShortLines') if text else ():
                    result.not_checked[rule].add(f'Нет строк абзаца {i + 1}.')
        if not lines:
            continue
        sub = SUBHEADING.match(text)
        if major or sub or p.is_toc_heading:
            following = next((j for j in range(i + 1, len(paragraphs))
                              if full_text(paragraphs[j]).strip()
                              or any(line.kind != 'text' for line in rows(j))), None)
            next_lines = rows(following) if following is not None else []
            if next_lines and lines[-1].page != next_lines[0].page:
                issue('VkrHeadingPages', lines[-1], lines[-1].page, next_lines[0].page,
                      'Заголовок и начало следующего содержательного абзаца находятся на разных страницах.')
            elif following is not None and not next_lines:
                result.not_checked['VkrHeadingPages'].add(f'Нет строк после заголовка {i + 1}.')
            if sub and i > 0 and paragraphs[i - 1].text.strip():
                subheading_geometry.append((i, lines[0], lines[0].page not in content_seen))
        content_seen.update(line.page for line in lines)
        if section is not None:
            section_rows[section].extend(lines)
        if theory:
            for line in lines:
                chapter_pages.setdefault(line.page, line)
            # Lines retain their visible text in reading order. Joining with spaces
            # preserves typical citations split at a space between two lines.
            parts = [line for line in lines if line.kind == 'text']
            buffer = ''
            ends = []
            for line in parts:
                buffer += line.text + ' '
                ends.append(len(buffer))
            for match in CITATION.finditer(buffer):
                row = next(line for line, end in zip(parts, ends) if match.start() < end)
                source_lines[(row.page, int(match[1]))].append(row)
        if (not text or major or sub or section is None or p.is_special
                or ListsFormatRule._num_pr(p) is not None or p.is_toc):
            continue
        body_lines = [line for line in lines if line.kind == 'text']
        for n, line in enumerate(body_lines):
            visible = CITATION.sub('', line.text).strip()
            if re.search(r'https?://|www\.|^[\d\W]+$', visible, re.I):
                continue
            words = re.findall(r'[^\W\d_]+(?:[-–][^\W\d_]+)*', visible)
            if len(words) == 1 and (n == 0 or not body_lines[n-1].text.rstrip().endswith(('-', '‑', '\u00ad'))):
                issue('VkrShortLines', line, 'более одного слова', 1, 'Однословная строка в основном тексте.')
            if (len(words) == 2 and n == len(body_lines) - 1 and n > 0
                    and line.page != body_lines[n - 1].page):
                issue('VkrShortLines', line, 'хвост на странице абзаца', 2,
                      'Двухсловный хвост абзаца перенесён на следующую страницу.')

    for i, line, at_top in subheading_geometry:
        if not at_top:
            expected = settings.after_chapter if MAJOR.match(paragraphs[i - 1].text.strip()) else 2
            if expected:
                issue('VkrHeadingPages', line, expected, 0,
                      'Перед заголовком параграфа в середине страницы отсутствует требуемый зазор.')
    for page, line in chapter_pages.items():
        if (not any(numbered_page == page for numbered_page, _ in source_lines)
                and 'VkrCitationPages' not in result.not_checked):
            issue('VkrCitationPages', line, 'хотя бы одна ссылка', 0,
                  'На странице теоретической главы не найдено ссылок на источники.')
    for (_, number), lines in source_lines.items():
        if len(lines) > 1:
            issue('VkrCitationPages', lines[1], 'одна ссылка на источник за страницу', len(lines),
                  f'Ссылка на источник [{number}] повторяется на этой странице.')

    if any(flag in layout.limitations for flag in ('table-or-floating-shape', 'word-line-timeout')):
        return
    for section, lines in section_rows.items():
        if section in missing_sections:
            continue
        per_page = defaultdict(list)
        for line in lines:
            per_page[line.page].append(line)
        last_page = max(per_page)
        for page_no, page_lines in per_page.items():
            page = layout.pages[page_no]
            last = max(page_lines, key=lambda line: line.bottom)
            if page_no == last_page:
                filled = (last.bottom - page.top) / (page.bottom - page.top)
                if filled < settings.min_fill:
                    issue('VkrPageFill', last, settings.min_fill, round(filled, 3),
                          f'Заполнение последней страницы раздела {filled:.1%}, требуется {settings.min_fill:.0%}.')
            else:
                tolerance = max(1.0, (last.bottom - last.y) / 2)
                gap = page.bottom - last.bottom
                if gap > tolerance:
                    issue('VkrPageFill', last, round(tolerance, 2), round(gap, 2),
                          f'На промежуточной странице до нижней границы полосы осталось {gap:.1f} пт.')
