from argparse import ArgumentParser
from dataclasses import asdict
from hashlib import sha256
import json
from pathlib import Path
from subprocess import TimeoutExpired
import sys
from typing import List, Optional, Sequence

from colorama import Fore
from docx import Document
from tqdm import tqdm

from colors import print_color
from docx_fixed import create_fixed_docx
from docx_notes import make_notes_docx
from docx_rules import BaseRule, Violation
import profiles
from layout_map import LayoutMap
from vkr import VkrSettings
from vkr_layout import RULES, check_layout, paragraph_items


class DocxValidator:
    def __init__(self, rules: List[BaseRule]) -> None:
        self.rules = rules

    def validate(self, file_path: str) -> List[Violation]:
        doc = Document(file_path)
        violations = []
        for rule in tqdm(self.rules, desc="Проверка документа на соответствия правилам..."):
            violations.extend(rule.check(doc))
        return violations


def default_rules() -> List[BaseRule]:
    """Обратная совместимость: стандартный профиль правил."""
    return profiles.get_rules("standard")


def build_parser() -> ArgumentParser:
    parser = ArgumentParser(
        description="Проверяет Word документ на правила оформления документации"
    )
    parser.add_argument("input_file", help="Путь до Word документа")
    parser.add_argument(
        "--profile",
        choices=profiles.PROFILE_NAMES,
        default=profiles.PROFILE_STANDARD,
        help="Профиль проверки (по умолчанию: standard)",
    )
    parser.add_argument(
        "--make-notes",
        action="store_true",
        help="Создать рядом копию с замечаниями Word (оригинал не изменяется)",
    )
    parser.add_argument(
        "--create-fixed",
        action="store_true",
        help="Создать рядом исправленную копию (оригинал не изменяется)",
    )
    parser.add_argument("--vkr", action="store_true", help="Нормы ВКР для профиля standard")
    parser.add_argument("--vkr-title-right-cm", type=float, help="Согласованное правое поле отдельного титула")
    parser.add_argument("--vkr-after-chapter", type=int, choices=(1, 2), help="Число пустых абзацев после названия главы")
    parser.add_argument("--vkr-min-fill", type=float, help="Доля заполнения последней страницы раздела (0–1)")
    parser.add_argument("--vkr-min-sources", type=int, help="Минимум записей библиографии")
    parser.add_argument("--vkr-min-source-year", type=int, help="Минимальный год источников")
    parser.add_argument("--vkr-exempt-source", type=int, action="append", default=[], help="Номер источника, исключённого из проверки года")
    parser.add_argument("--vkr-no-tables-chapter-one", action="store_true", help="Проверять запрет таблиц в первой главе")
    layout = parser.add_mutually_exclusive_group()
    layout.add_argument("--layout", choices=("word",), help="Получить раскладку из настольного Word")
    layout.add_argument("--layout-map", type=Path, help="Использовать проверенную внешнюю JSON-карту страниц")
    parser.add_argument("--write-layout-map", type=Path, help="Сохранить карту из Word в JSON")
    parser.add_argument("--report-json", type=Path, help="Сохранить отчёт в JSON")
    return parser


def _print_report(report: List[Violation]) -> None:
    print_color(f"Найдено нарушений: {len(report)}\n", Fore.RED)
    for item in report:
        color = Fore.RED if item.severity.value == "ERR" else Fore.YELLOW
        print_color(
            f"[{item.severity.value}] {item.rule_name} | {item.location}", color
        )
        print(f"    -> {item.message}")


def _settings(parser, args):
    numbers = (args.vkr_title_right_cm, args.vkr_after_chapter, args.vkr_min_fill,
               args.vkr_min_sources, args.vkr_min_source_year)
    if not (args.vkr or args.layout or args.layout_map):
        if (any(value is not None for value in numbers) or args.vkr_exempt_source
                or args.vkr_no_tables_chapter_one or args.write_layout_map):
            parser.error('Настройки ВКР и карты страниц требуют --vkr.')
        return None
    if args.profile != profiles.PROFILE_STANDARD:
        parser.error('--vkr доступен только для профиля standard.')
    if args.write_layout_map and args.layout != 'word':
        parser.error('--write-layout-map требует --layout word.')
    if args.vkr_min_fill is not None and not 0 < args.vkr_min_fill <= 1:
        parser.error('--vkr-min-fill должен быть больше 0 и не больше 1.')
    if args.vkr_title_right_cm is not None and not 0 <= args.vkr_title_right_cm <= 10:
        parser.error('--vkr-title-right-cm должен быть между 0 и 10.')
    if any(value is not None and value < 1 for value in
           (args.vkr_min_sources, args.vkr_min_source_year, *args.vkr_exempt_source)):
        parser.error('Количество, год и номера источников должны быть положительными.')
    return VkrSettings(
        min_fill=args.vkr_min_fill if args.vkr_min_fill is not None else .80,
        after_chapter=args.vkr_after_chapter or 2, title_right_cm=args.vkr_title_right_cm,
        min_sources=args.vkr_min_sources, min_source_year=args.vkr_min_source_year,
        exempt_source_numbers=frozenset(args.vkr_exempt_source),
        forbid_tables_in_first_chapter=args.vkr_no_tables_chapter_one,
    )


def _measure(args, source, doc, *, fixed=False):
    if args.layout != 'word' and (not args.layout_map or fixed):
        reason = 'Карта исходника не применяется к изменённой копии.' if fixed and args.layout_map else None
        return None, reason
    if args.layout_map:
        return LayoutMap.load(args.layout_map, source, (key for key, _ in paragraph_items(doc))), None
    from word_layout import word_layout
    try:
        return word_layout(source, doc), None
    except TimeoutExpired:
        return None, 'Word не завершил извлечение строк за 5 минут.'
    except (OSError, ValueError) as error:
        return None, str(error)


def _json_text(path, data):
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2) + '\n', encoding='utf-8')


def _write_report(path, source, args, settings, report, result, layout):
    structural = [
        {'rule_id': finding.rule_name, 'severity': finding.severity.value, 'location': finding.location,
         'physical_page': None, 'displayed_page': None, 'paragraph_id': None, 'fragment': None,
         'expected': None, 'measured': None, 'basis': 'OOXML', 'message': finding.message}
        for finding in report
    ]
    config = asdict(settings) if settings else None
    if config:
        config['exempt_source_numbers'] = sorted(config['exempt_source_numbers'])
    if not settings and args.profile == profiles.PROFILE_STANDARD:
        for finding in structural:
            if (finding['rule_id'] == 'SectionPageFillRule'
                    or (finding['rule_id'] == 'SourceReferencesRule' and '~страница' in finding['location'])):
                finding['basis'] = 'эвристика'
    _json_text(path, {'version': 1, 'source_sha256': sha256(source.read_bytes()).hexdigest(),
        'profile': args.profile, 'vkr': config, 'layout_engine': layout.engine if layout else None,
        'layout_limitations': list(layout.limitations) if layout else [],
        'findings': structural + (result.findings if result else []),
        'not_checked': {rule: sorted(reasons) for rule, reasons in result.not_checked.items()} if result else {}})


def run(argv: Optional[Sequence[str]] = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    settings = _settings(parser, args)
    docx_path = Path(args.input_file)
    extra_outputs = [path for path in (args.report_json, args.write_layout_map) if path]
    reserved = [docx_path, args.layout_map, docx_path.with_name(docx_path.stem + '_замечания.docx'),
                docx_path.with_name(docx_path.stem + '_исправленный.docx')]
    output_paths = [path.resolve() for path in extra_outputs]
    if len(set(output_paths)) != len(output_paths) or any(
            path.resolve() in output_paths for path in reserved if path):
        parser.error('Для JSON используйте отдельные пути, отличные от входных файлов и копий DOCX.')

    print("".rjust(70, "-"))
    print()
    print("DocxValidator".rjust(40, " "))
    print()
    print("".rjust(70, "-"))

    if not docx_path.is_file():
        print_color(f"Файл не найден: {docx_path.absolute()}", Fore.RED)
        return 2

    result = layout = None
    try:
        if settings:
            doc = Document(docx_path)
            layout, unavailable = _measure(args, docx_path, doc)
            result = check_layout(doc, settings, layout, unavailable)
            validator = DocxValidator(profiles.get_rules(args.profile, vkr=settings, has_layout=layout is not None))
        else:
            validator = DocxValidator(profiles.get_rules(args.profile))
        report = validator.validate(str(docx_path.absolute()))
    except Exception as error:
        if args.layout_map and isinstance(error, (ValueError, KeyError, TypeError, OSError)):
            print_color(f'Не удалось проверить карту страниц: {error}', Fore.RED)
            return 2
        print_color(
            f"Не удалось открыть или разобрать документ '{docx_path}': "
            f"{type(error).__name__}: {error}",
            Fore.RED,
        )
        print_color(
            "Убедитесь, что это корректный файл Word (.docx), и он не поврежден.",
            Fore.RED,
        )
        return 2

    try:
        if args.report_json:
            _write_report(args.report_json, docx_path, args, settings, report, result, layout)
        if args.write_layout_map and layout:
            _json_text(args.write_layout_map, layout.to_json())
    except OSError as error:
        print_color(f'Не удалось сохранить JSON: {error}', Fore.RED)
        return 2

    if result:
        report.extend(result.violations())
        print(f'Нормы ВКР: поле текста и содержания 1 см, минимум заполнения {settings.min_fill:.0%}, '
              f'пустых абзацев после названия главы: {settings.after_chapter}.')
        for rule, reasons in result.not_checked.items():
            print(f'{RULES[rule]} — не проверено полностью: {sorted(reasons)[0]}'
                  + (f' (причин: {len(reasons)})' if len(reasons) > 1 else ''))

    if report:
        _print_report(report)
    else:
        print_color("Все в норме!", Fore.GREEN)

    if args.make_notes:
        if report:
            notes_path = docx_path.with_name(docx_path.stem + "_замечания.docx")
            placed, unresolved = make_notes_docx(
                str(docx_path.absolute()), report, str(notes_path)
            )
            suffix = (
                f", не привязано к абзацам: {unresolved}" if unresolved else ""
            )
            print_color(
                f"\nСоздана копия с замечаниями: {notes_path} "
                f"(комментариев: {placed}{suffix})",
                Fore.GREEN,
            )
        else:
            print_color(
                "Замечаний нет — копия с комментариями не требуется.", Fore.CYAN
            )

    fixed_report = []
    if args.create_fixed:
        fixed_path = docx_path.with_name(docx_path.stem + "_исправленный.docx")
        stats = create_fixed_docx(str(docx_path.absolute()), str(fixed_path),
                                  **({'vkr': settings} if settings else {}))
        print_color(f"\nСоздана исправленная версия: {fixed_path}", Fore.GREEN)
        for name, count in stats.items():
            print(f"    исправлено «{name}»: {count}")
        try:
            if settings:
                fixed_doc = Document(fixed_path)
                fixed_layout, reason = _measure(args, fixed_path, fixed_doc, fixed=True)
                fixed_result = check_layout(fixed_doc, settings, fixed_layout, reason)
                validator = DocxValidator(profiles.get_rules(
                    args.profile, vkr=settings, has_layout=fixed_layout is not None))
            fixed_report = validator.validate(str(fixed_path))
            if settings:
                fixed_report.extend(fixed_result.violations())
                if fixed_result.not_checked:
                    print('Раскладка исправленной копии проверена частично или недоступна.')
        except Exception as error:
            print_color(
                f"Не удалось повторно проверить '{fixed_path}': "
                f"{type(error).__name__}: {error}",
                Fore.RED,
            )
            return 2
        print_color(
            f"Нарушений было: {len(report)}, в исправленной версии осталось: "
            f"{len(fixed_report)}",
            Fore.CYAN,
        )

    if report or (settings and fixed_report):
        print_color(
            "Внимание! Программа может ошибаться в поиске ошибок в формате "
            "документа. Ошибочно найденные нарушения можно игнорировать.",
            Fore.CYAN,
        )
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(run())
