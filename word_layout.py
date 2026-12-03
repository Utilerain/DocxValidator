"""Адаптер настольного Word. Открывает проверяемый документ только для чтения."""

from hashlib import sha256
from base64 import b64encode
import json
import os
from pathlib import Path
import re
import subprocess
from tempfile import TemporaryDirectory
from xml.etree import ElementTree

from docx_rules.helpers import full_text
from docx_rules.classification import classify_paragraphs
from docx_rules.lists_format import ListsFormatRule
from docx_rules.table_of_contents import toc_entries, toc_targets
from layout_map import LayoutMap
from vkr_layout import paragraph_items


def _signature(text):
    return re.sub(r'[\s\x00-\x1f\u00ad\ufffc]+', '', text).casefold()


def _powershell_error(stderr):
    text = stderr.decode(errors='replace').strip()
    if text.startswith('#< CLIXML') and '<Objs' in text:
        try:
            xml = ElementTree.fromstring(text[text.index('<Objs'):])
            text = ''.join(node.text or '' for node in xml if node.get('S') == 'Error')
            text = text.replace('_x000D__x000A_', '\n')
        except ElementTree.ParseError:
            pass
    return text.splitlines()[0] if text else ''


def word_layout(source, doc):
    if os.name != 'nt':
        raise ValueError('Адаптер настольного Word доступен только на Windows.')
    script = Path(__file__).with_suffix('.ps1')
    original_digest = sha256(source.read_bytes()).hexdigest()
    items = paragraph_items(doc)
    paragraphs = classify_paragraphs(doc)
    priority = set()
    for key, _, _, targets in toc_targets(doc, paragraphs, toc_entries(doc, paragraphs)):
        priority.add(key)
        priority.update(str(target) for target in targets)
    for intro, group in ListsFormatRule.auto_groups(paragraphs):
        priority.update(str(index + 1) for index in group)
        if intro is not None:
            priority.add(str(intro + 1))
    ordinals = ','.join(str(i) for i, (key, _) in enumerate(items) if key in priority)
    with TemporaryDirectory(prefix='docxvalidator-word-') as tmp:
        output = Path(tmp) / 'layout.json'
        # Pass paths in the environment so file names are never parsed as PowerShell code.
        command = ('& {\n' + script.read_text(encoding='utf-8')
                   + '\n} -Source $env:DOCXVALIDATOR_WORD_SOURCE -Output $env:DOCXVALIDATOR_WORD_OUTPUT')
        proc = subprocess.run(
            ['powershell.exe', '-NoProfile', '-NonInteractive', '-EncodedCommand',
             b64encode(command.encode('utf-16-le')).decode('ascii')],
            env=dict(os.environ, DOCXVALIDATOR_WORD_SOURCE=str(source.resolve()),
                     DOCXVALIDATOR_WORD_OUTPUT=str(output), DOCXVALIDATOR_WORD_PRIORITY=ordinals),
            capture_output=True, timeout=300, check=False,
        )
        if proc.returncode or not output.is_file():
            error = _powershell_error(proc.stderr)
            raise ValueError('Word не вернул карту раскладки.' + (f' {error}' if error else ''))
        data = json.loads(output.read_text(encoding='utf-8'))
    expected = [_signature(full_text(p)) for _, p in items]
    actual = [_signature(row['text']) for row in data['paragraphs']]
    same_order = expected == actual
    matched = {}
    cursor = 0
    missing = 0
    for idx, signature in enumerate(expected):
        if same_order:
            found = idx
        elif not signature:
            continue
        else:
            matches = [j for j in range(cursor, min(cursor + 20, len(actual)))
                       if actual[j] == signature]
            if not matches or (len(matches) > 1 and matches[0] != cursor):
                missing += 1
                continue
            found = matches[0]
            cursor = found + 1
        matched[idx] = found
    bounds = [(-1, -1), *matched.items(), (len(expected), len(actual))]
    for (xml_prev, word_prev), (xml_next, word_next) in zip(bounds, bounds[1:]):
        if xml_next - xml_prev != word_next - word_prev:
            continue
        # A drawing can have no text. Align it by position only in a gap
        # bounded by verified text matches with equal paragraph counts.
        for idx in range(xml_prev + 1, xml_next):
            found = word_prev + idx - xml_prev
            word_rows = data['paragraphs'][found]['lines']
            only_image = (actual[found] == '/' and any(row['kind'] == 'figure' for row in word_rows))
            if not expected[idx] and (not actual[found] or only_image):
                matched[idx] = found
    lines = [dict(row, paragraph=items[idx][0])
             for idx, found in sorted(matched.items())
             for row in data['paragraphs'][found]['lines']]
    if not lines:
        raise ValueError('Не удалось сопоставить строки Word с абзацами DOCX.')
    if missing:
        data['limitations'].append(f'Не сопоставлено текстовых абзацев: {missing}.')
    return LayoutMap.parse({'version': 1, 'source_sha256': original_digest, 'engine': data['engine'],
                            'pages': data['pages'], 'lines': lines, 'limitations': data['limitations']},
                           source, (key for key, _ in items))
