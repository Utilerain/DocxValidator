"""Карта фактических страниц. Координаты в пунктах от верхнего левого угла."""

from dataclasses import dataclass
from hashlib import sha256
import json
import math
from pathlib import Path


@dataclass(frozen=True)
class Page:
    physical: int
    displayed: int
    width: float
    height: float
    top: float
    bottom: float


@dataclass(frozen=True)
class Line:
    paragraph: str
    page: int
    text: str
    y: float
    bottom: float
    right: float
    kind: str = 'text'


@dataclass
class LayoutMap:
    engine: str
    source_sha256: str
    pages: dict[int, Page]
    lines: dict[str, list[Line]]
    limitations: tuple[str, ...] = ()

    @classmethod
    def load(cls, map_path, source, paragraph_ids):
        data = json.loads(Path(map_path).read_text(encoding='utf-8-sig'))
        return cls.parse(data, source, paragraph_ids)

    @classmethod
    def parse(cls, data, source, paragraph_ids):
        digest = sha256(Path(source).read_bytes()).hexdigest()
        if data['version'] != 1 or data['source_sha256'] != digest:
            raise ValueError('Карта устарела или относится к другой версии DOCX (проверьте SHA-256 и версию схемы).')
        pages = {}
        for raw in data['pages']:
            page = Page(**raw)
            if (page.physical in pages or type(page.physical) is not int or page.physical < 1
                    or type(page.displayed) is not int or not math.isfinite(page.width)
                    or page.width <= 0 or not 0 <= page.top < page.bottom <= page.height < math.inf):
                raise ValueError('Некорректная запись страницы в карте.')
            pages[page.physical] = page
        if not pages or sorted(pages) != list(range(1, len(pages) + 1)):
            raise ValueError('Карта должна содержать непрерывную последовательность физических страниц.')
        lines = {}
        known_ids = set(paragraph_ids)
        for raw in data['lines']:
            line = Line(**raw)
            page = pages.get(line.page)
            if (line.paragraph not in known_ids or page is None or not isinstance(line.text, str)
                    or line.kind not in ('text', 'figure', 'table')
                    or not 0 <= line.y <= line.bottom <= page.height
                    or not 0 <= line.right <= page.width):
                raise ValueError(f'Некорректная строка карты для абзаца {line.paragraph}.')
            lines.setdefault(line.paragraph, []).append(line)
        engine = data['engine']
        if not isinstance(engine, str) or not engine.strip():
            raise ValueError('В карте отсутствует название движка раскладки.')
        return cls(engine, digest, pages, lines, tuple(data.get('limitations', ())))

    def to_json(self):
        from dataclasses import asdict
        return {'version': 1, 'source_sha256': self.source_sha256, 'engine': self.engine,
                'pages': [asdict(page) for page in self.pages.values()],
                'lines': [asdict(line) for rows in self.lines.values() for line in rows],
                'limitations': list(self.limitations)}
