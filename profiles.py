"""Наборы правил валидатора для стандартного и ГОСТ-профилей."""
from typing import Callable, Dict, List

from docx_rules import (
    AppendixFormatRule,
    BaseRule,
    BreaksAndPaginationRule,
    DashesRule,
    FiguresRule,
    FormulasRule,
    IntroductionContentRule,
    ListsFormatRule,
    MainTextFormatRule,
    PageMarginsRule,
    PageNumberingRule,
    ParagraphConclusionRule,
    ReferencesListRule,
    SectionFormatRule,
    SectionPageFillRule,
    SourceReferencesRule,
    TableOfContentsRule,
    TablesFormatRule,
    Tz34HeadingNumberingRule,
    Tz34StructureRule,
    Tz34TextFormatRule,
    Tz34TitlePageRule,
    TextGridRule,
    TitlePageRule,
    WhiteFillRule,
)
from gost import (
    AnnotationRule,
    Gost19201PageNumberingRule,
    Gost19201StructureRule,
    TechnicalSpecificationRequisitesRule,
    TechnicalSpecificationTablesRule,
)


PROFILE_STANDARD = "standard"
PROFILE_GOST_19_201 = "gost-19-201"
PROFILE_TZ_34_602 = "tz-34-602"
PROFILE_NAMES = (PROFILE_STANDARD, PROFILE_GOST_19_201, PROFILE_TZ_34_602)


def standard_rules(vkr=None, *, has_layout=False) -> List[BaseRule]:
    """Возвращает новый набор общих правил при каждом вызове."""
    rules = [
        PageMarginsRule(right=1.0, vkr=vkr) if vkr else PageMarginsRule(),
        TextGridRule(),
        TableOfContentsRule(linked_vkr=vkr is not None),
        MainTextFormatRule(check_widow_control=False),
        PageNumberingRule(),
        TitlePageRule(),
        SectionFormatRule(after_chapter=vkr.after_chapter, use_layout=True) if vkr else SectionFormatRule(),
        BreaksAndPaginationRule(report_widow_risk=not has_layout),
        ReferencesListRule(vkr=vkr),
        IntroductionContentRule(),
        ParagraphConclusionRule(),
        SourceReferencesRule(actual_pages=vkr is not None, strict_bibliography=vkr is not None),
        AppendixFormatRule(),
        FiguresRule(),
        TablesFormatRule(),
        FormulasRule(),
        # В образце ТЗ тире авто-списка стоит на красной строке 1,25 см
        # (как красная строка основного текста), поэтому в стандартном
        # профиле отступ пункта сверяется с 1,25 см, а не с 1,75 см.
        ListsFormatRule(auto_dash_indent_cm=1.25, vkr=vkr is not None),
        DashesRule(),
        WhiteFillRule(),
    ]
    if vkr is None:
        rules.insert(8, SectionPageFillRule())
    else:
        from vkr import VkrContentRule
        rules.append(VkrContentRule(vkr))
    return rules


def gost_19_201_rules() -> List[BaseRule]:
    """Стандартный набор с профильными правилами ГОСТ 19.201-78.

    Правила курсовой работы, не предусмотренные структурой ТЗ
    (введение с объектом/предметом, список источников, ссылки [N],
    выводы «Таким образом» в конце параграфов), в этом профиле не
    запускаются: по ГОСТ 19.201-78 они обязательными разделами не являются.
    """
    coursework_only = (
        IntroductionContentRule,
        ReferencesListRule,
        SourceReferencesRule,
        ParagraphConclusionRule,
    )
    return [rule for rule in standard_rules()
            if type(rule) not in coursework_only] + [
        AnnotationRule(),
        Gost19201StructureRule(),
        TechnicalSpecificationRequisitesRule(),
        TechnicalSpecificationTablesRule(),
        Gost19201PageNumberingRule(),
    ]


def tz_34_602_rules() -> List[BaseRule]:
    """Оформление ТЗ на автоматизированную систему по образцу ПР2.

    Титул по ГОСТ 19.104 («УТВЕРЖДЕНО», «Листов N», «Литера») без учебной шапки;
    структура и порядок разделов по ГОСТ 34.602; текст Times New Roman 14 пт,
    интервал 1,5, по ширине, красная строка 1,25 см; поля правое 1 см; без
    обязательной сетки текста и нумерации страниц (в образце их нет).
    Нижнее поле допускается уменьшать на 0,15 см: полосу текста подгоняют
    под целое число строк (множитель интервала 1,52).
    """
    return [
        PageMarginsRule(left=3.0, right=1.0, top=2.0, bottom=2.0,
                        bottom_tolerance_cm=0.15),
        Tz34TitlePageRule(),
        Tz34StructureRule(),
        Tz34HeadingNumberingRule(),
        Tz34TextFormatRule(),
        BreaksAndPaginationRule(),
        # Списки в образце — автоматические, тире «–» на красной строке 1,25 см;
        # ручные «N. …» не проверяются: одноуровневые «N. …» в ТЗ — заголовки разделов.
        ListsFormatRule(auto_dash_indent_cm=1.25, manual_indent_cm=1.25, check_manual_items=False),
        DashesRule(),
        FiguresRule(),
        TablesFormatRule(require_header_repeat=False),
        WhiteFillRule(),
        AppendixFormatRule(),
    ]


_PROFILE_FACTORIES: Dict[str, Callable[[], List[BaseRule]]] = {
    PROFILE_STANDARD: standard_rules,
    PROFILE_GOST_19_201: gost_19_201_rules,
    PROFILE_TZ_34_602: tz_34_602_rules,
}


def get_rules(profile: str = PROFILE_STANDARD, *, vkr=None, has_layout=False) -> List[BaseRule]:
    """Возвращает правила профиля или сообщает о неизвестном имени."""
    try:
        factory = _PROFILE_FACTORIES[profile]
    except KeyError as error:
        choices = ", ".join(PROFILE_NAMES)
        raise ValueError(f"Неизвестный профиль '{profile}'. Доступны: {choices}.") from error
    if vkr is not None:
        if profile != PROFILE_STANDARD:
            raise ValueError('Вариант ВКР доступен только для профиля standard.')
        return standard_rules(vkr, has_layout=has_layout)
    return factory()


def rules_for_profile(profile: str = PROFILE_STANDARD) -> List[BaseRule]:
    """Обратимо читаемый псевдоним для интеграции CLI."""
    return get_rules(profile)
