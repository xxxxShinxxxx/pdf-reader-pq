"""Generate the English module without changing the Japanese implementation.

Translations are keyed by exact VBA string/comment tokens, not line numbers.
Provider error recognizers retain their original Unicode
values through ASCII ChrW$ expressions. Unknown or obsolete keys fail the build.
"""
from __future__ import annotations
import hashlib
import json
from pathlib import Path
import re

ROOT = Path(__file__).resolve().parents[1]
TOKEN = re.compile(r'"(?:[^"\r\n]|"")*"|\'[^\r\n]*')
UNICODE = re.compile(r'ChrW\$\(&H([0-9A-F]{4})&\)')


def read_catalog(*paths):
    if not paths:
        paths = (ROOT / "src/common/en.json", ROOT / "src/pq/en.json")
    catalog = {"literal": {}, "comment": {}}
    for path in paths:
        entries = json.loads(path.read_text(encoding="utf-8"))
        if entries.keys() != catalog.keys():
            raise ValueError(f"Invalid localization categories in {path}")
        for kind, translations in entries.items():
            if catalog[kind].keys() & translations.keys():
                raise ValueError(f"Duplicate {kind} translation in {path}")
            catalog[kind].update(translations)
    return catalog


def unicode_expression(token):
    value = token[1:-1].replace('""', '"')
    if any(ord(c) > 0xffff for c in value):
        raise ValueError('Non-BMP preserved literal requires explicit UTF-16 review')
    return '(' + ' & '.join(f'ChrW$(&H{ord(c):04X}&)' for c in value) + ')'


def localize(source, catalog=None):
    catalog = read_catalog() if catalog is None else catalog
    seen = {'literal': set(), 'comment': set()}
    counts = {'translated_literal_occurrences': 0, 'translated_comment_occurrences': 0,
              'preserved_unicode_occurrences': 0}
    if set(catalog) != set(seen):
        raise ValueError('Invalid localization catalog categories')
    def replacement(m):
        token = m.group()
        if token.isascii():
            return token
        category = 'literal' if token.startswith('"') else 'comment'
        entry = catalog[category].get(token)
        if entry is None:
            raise ValueError('Missing English localization: ' + token)
        seen[category].add(token)
        if entry['kind'] == 'preserve_unicode' and category == 'literal':
            counts['preserved_unicode_occurrences'] += 1
            return unicode_expression(token)
        if entry['kind'] != 'translate':
            raise ValueError('Invalid localization kind: ' + token)
        text = entry['value']
        if not text.isascii() or '\n' in text or '\r' in text:
            raise ValueError('Localization must be single-line ASCII: ' + token)
        counts['translated_' + category + '_occurrences'] += 1
        if category == 'comment':
            if not text.startswith("'"):
                raise ValueError('Invalid comment translation')
            return text
        return '"' + text.replace('"', '""') + '"'
    result = TOKEN.sub(replacement, source)
    for category, keys in seen.items():
        unused = set(catalog[category]) - keys
        if unused:
            raise ValueError('Unused localization keys: ' + repr(sorted(unused)))
    if not result.isascii() or len(source.splitlines()) != len(result.splitlines()):
        raise ValueError('Non-ASCII output or physical line count changed')
    if max(map(len, result.splitlines())) >= 1024:
        raise ValueError('English module exceeds VBA physical line length')
    counts['literal_catalog_entries'] = len(seen['literal'])
    counts['comment_catalog_entries'] = len(seen['comment'])
    counts['logic_projection_sha256'] = verify_projection(source, result, catalog)
    return result, counts


def verify_projection(japanese, english, catalog=None):
    """Check every original nonlocalized span and decode retained Unicode.

    This comparison consumes the two actual modules line by line rather than
    just comparing procedure names. It does not establish VBA runtime behavior.
    """
    catalog = read_catalog() if catalog is None else catalog
    jlines, elines = japanese.splitlines(keepends=True), english.splitlines(keepends=True)
    if len(jlines) != len(elines):
        raise ValueError('Projection: line count mismatch')
    projection = []
    for no, (jline, eline) in enumerate(zip(jlines, elines), 1):
        jp, en = 0, 0
        for match in TOKEN.finditer(jline):
            token = match.group()
            if token.isascii():
                continue
            prefix = jline[jp:match.start()]
            if not eline.startswith(prefix, en):
                raise ValueError(f'Projection: nonlocalized code changed at line {no}')
            projection.append(prefix)
            en += len(prefix)
            category = 'literal' if token.startswith('"') else 'comment'
            entry = catalog[category][token]
            if entry['kind'] == 'preserve_unicode':
                # Validate syntax and independently reconstruct the original value.
                m = re.match(r'\(ChrW\$\(&H[0-9A-F]{4}&\)(?: & ChrW\$\(&H[0-9A-F]{4}&\))*\)', eline[en:])
                if not m or ''.join(chr(int(h,16)) for h in UNICODE.findall(m.group())) != token[1:-1].replace('""','"'):
                    raise ValueError(f'Projection: Unicode recognition changed at line {no}')
                translated = m.group()
            else:
                translated = entry['value'] if category == 'comment' else '"'+entry['value'].replace('"','""')+'"'
                if not eline.startswith(translated, en):
                    raise ValueError(f'Projection: localization mismatch at line {no}')
            en += len(translated)
            jp = match.end()
            projection.append(token)
        if jline[jp:] != eline[en:]:
            raise ValueError(f'Projection: nonlocalized suffix changed at line {no}')
        projection.append(jline[jp:])
    restored = ''.join(projection)
    if restored != japanese:
        raise ValueError('Projection did not reproduce Japanese source')
    return hashlib.sha256(restored.encode('utf-8')).hexdigest()
