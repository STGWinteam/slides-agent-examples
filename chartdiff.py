"""Сравнение кэшей обычных диаграмм PowerPoint (OOXML Transitional).

Идентичность задают тип диаграммы, имена рядов и наборы категорий.
Смена порядка не важна. При повторах не угадываем соответствие по числам.
Поддерживаются c:cat и c:val с одноуровневыми подписями, не XY, ChartEx
или смешанные диаграммы. Сравниваются исходные числа без форматирования.
Дополнительно сверяем c:val с простыми диапазонами встроенных XLSX.
Формулы не вычисляем. Изображения, таблицы и текст на слайдах не проверяем.
"""
import argparse
import io
import json
import posixpath
import re
import sys
import zipfile
import zlib
from dataclasses import dataclass
from collections import defaultdict
from contextlib import contextmanager
from decimal import Decimal
from pathlib import Path
from xml.etree import ElementTree as ET

P = '{http://schemas.openxmlformats.org/presentationml/2006/main}'
C = '{http://schemas.openxmlformats.org/drawingml/2006/chart}'
X = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
RID = '{' + R + '}id'
REL = '{http://schemas.openxmlformats.org/package/2006/relationships}Relationship'
CX = '{http://schemas.microsoft.com/office/drawing/2014/chartex}chart'
MIB = 1024 * 1024
MAX_POINTS = 10000


class Unsupported(Exception):
    """Один объект не допускает надёжного сравнения."""


@dataclass
class Budget:
    """Общий предел для всей презентации, включая повторные ссылки на одну часть."""
    remaining: int = 64 * MIB
    points: int = 100000
    charts: int = 500


class Package:
    """Читаем части только из ZIP. Вложенные книги делят бюджет с PPTX."""

    def __init__(self, archive, budget):
        self.zip = archive
        self.budget = budget
        parts = archive.infolist()
        self.names = set(archive.namelist())
        if (len(parts) > 5000 or len(self.names) != len(parts)
                or sum(p.file_size for p in parts) > 512 * MIB):
            raise ValueError('Превышены лимиты ZIP или повторяются имена частей.')

    def read(self, name):
        if not name or name not in self.names:
            raise ValueError('Отсутствует обязательная часть документа.')
        part = self.zip.getinfo(name)
        self.budget.remaining -= part.file_size + 1024
        if (part.file_size > 8 * MIB or self.budget.remaining < 0
                or part.compress_type not in (zipfile.ZIP_STORED, zipfile.ZIP_DEFLATED)
                or part.flag_bits & 1):
            raise ValueError('Превышен лимит чтения или неподдерживаемое сжатие ZIP.')
        return self.zip.read(part)

    def xml(self, name):
        # Парсер получает текст UTF-8, чтобы иное кодирование не обходило запрет DTD.
        text = self.read(name).decode('utf-8-sig')
        if '\0' in text or '<!DOCTYPE' in text or '<!ENTITY' in text:
            raise ValueError('Запрещены DTD, сущности и нулевые байты в XML.')
        if text.count('<') > 250000:
            raise ValueError('Слишком много элементов в XML.')
        return ET.fromstring(text)

    def links(self, part, kind):
        folder, filename = posixpath.split(part)
        path = posixpath.join(folder, '_rels', filename + '.rels')
        result = {}
        if path not in self.names:
            return result
        for rel in self.xml(path).findall(REL):
            if rel.get('Type') != R + '/' + kind or rel.get('TargetMode', 'Internal') != 'Internal':
                continue
            target = rel.get('Target', '')
            if not target or any(c in target for c in (':', '\\', '?', '#')) or target.startswith('//'):
                continue
            name = posixpath.normpath(posixpath.join(folder, target)).lstrip('/')
            rid = rel.get('Id')
            if not rid or rid in result or name.startswith('../'):
                raise ValueError('Некорректная внутренняя связь.')
            result[rid] = name
        return result

    def root(self):
        paths = list(self.links('', 'officeDocument').values())
        if len(paths) != 1:
            raise ValueError('Не удалось определить основную часть документа.')
        return paths[0]


@contextmanager
def package(source, budget):
    with zipfile.ZipFile(source) as archive:
        yield Package(archive, budget)


def number(raw):
    if raw is None or not raw.strip():
        return None
    raw = raw.strip()
    if len(raw) > 80 or not re.fullmatch(r'[+-]?(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:[Ee][+-]?[0-9]{1,3})?', raw):
        raise Unsupported('Некорректное число.')
    value = Decimal(raw)
    if not value:
        return '0'
    text = format(value, 'f')
    return text.rstrip('0').rstrip('.') if '.' in text else text


def index(raw):
    if not re.fullmatch('[0-9]{1,5}', raw or '') or int(raw) > MAX_POINTS:
        raise Unsupported('Недопустимый размер ряда или индекс точки.')
    return int(raw)


def points(node, numeric):
    """Пропущенный индекс в кэше не равен нулю."""
    kinds = ['num'] if numeric else ['str', 'num']
    paths = [path for k in kinds for path in (C + k + 'Lit', C + k + 'Ref/' + C + k + 'Cache')]
    if not numeric:
        paths.append(C + 'multiLvlStrRef/' + C + 'multiLvlStrCache')
    caches = [cache for path in paths for cache in node.findall(path)]
    if len(caches) != 1:
        raise Unsupported('Нужен один кэш с простыми категориями и значениями.')
    cache = caches[0]
    count = cache.find(C + 'ptCount')
    if count is None:
        raise Unsupported('Не указано число точек.')
    size = index(count.get('val'))
    values = {}
    levels = cache.findall(C + 'lvl')
    if len(levels) > 1:
        raise Unsupported('Многоуровневые категории не поддерживаются.')
    source = levels[0] if levels else cache
    for point in source.findall(C + 'pt'):
        i = index(point.get('idx'))
        if i >= size or i in values:
            raise Unsupported('Повторяющийся или лишний индекс точки.')
        text = point.findtext(C + 'v')
        values[i] = number(text) if numeric else text
    return [values.get(i) for i in range(size)]


def series(plot, budget):
    rows, ranges = {}, []
    for row in plot.findall(C + 'ser'):
        cat, val = row.find(C + 'cat'), row.find(C + 'val')
        if cat is None or val is None:
            raise Unsupported('Отсутствует c:cat или c:val.')
        name = row.findtext(C + 'tx/' + C + 'v') or row.findtext(
            C + 'tx/' + C + 'strRef/' + C + 'strCache/' + C + 'pt/' + C + 'v', '')
        if name in rows:
            raise Unsupported('Повторяются имена рядов.')
        labels, values = points(cat, False), points(val, True)
        budget.points -= len(labels)
        if budget.points < 0 or any(len(label or '') > 2048 for label in labels) or len(name) > 2048:
            raise ValueError('Слишком много точек или слишком длинные подписи.')
        if (not labels or len(labels) != len(values) or not all(labels)
                or len(set(labels)) != len(labels)):
            raise Unsupported('Категории повторяются, отсутствуют или отличаются по длине от ряда.')
        rows[name] = dict(zip(labels, values))
        ranges.append((val.findtext(C + 'numRef/' + C + 'f'), values))
    if not rows or (len(rows) > 1 and '' in rows):
        raise Unsupported('Не удалось определить ряды по именам.')
    return rows, ranges


# Простая ссылка A1 или A1:B1, включая экранированные имена листов.
CELL = r'\$?([A-Z]{1,3})\$?([1-9][0-9]{0,6})'
RANGE = re.compile(r"(?:'((?:[^']|'')+)'|([^'!\[\]]+))!" + CELL + '(?::' + CELL + ')?')


def column(label):
    result = 0
    for letter in label:
        result = result * 26 + ord(letter) - 64
    return result


def worksheet(book, path):
    cells = {}
    for cell in book.xml(path).iter(X + 'c'):
        match = re.fullmatch(CELL, cell.get('r', ''))
        if not match:
            raise Unsupported()
        key = (column(match[1]), int(match[2]))
        if key in cells:
            raise Unsupported()
        cells[key] = cell
    return cells


def verify(book, ranges):
    root = book.root()
    links = book.links(root, 'worksheet')
    sheets = {s.get('name'): links.get(s.get(RID)) for s in book.xml(root).iter(X + 'sheet')}
    loaded = {}
    for formula, values in ranges:
        match = RANGE.fullmatch(formula or '')
        if not match:
            raise Unsupported()
        quoted, plain, a, i, b, j = match.groups()
        path = sheets.get(plain or quoted.replace("''", "'"))
        x, y = column(a), int(i)
        dx, dy = column(b or a) - x, int(j or i) - y
        if not path or dx < 0 or dy < 0 or (dx and dy) or dx + dy + 1 != len(values):
            raise Unsupported()
        if path not in loaded:
            loaded[path] = worksheet(book, path)
        for n, expected in enumerate(values):
            cell = loaded[path].get((x + (n if dx else 0), y + (n if dy else 0)))
            actual = None
            if cell is not None:
                if cell.get('t', 'n') != 'n' or cell.find(X + 'f') is not None:
                    raise Unsupported()
                actual = number(cell.findtext(X + 'v'))
            if actual != expected:
                return 'mismatch'
    return 'verified'


def excel(deck, part, chart, ranges):
    data = chart.find(C + 'externalData')
    if data is not None:
        path = deck.links(part, 'package').get(data.get(RID))
        if path and path.lower().endswith('.xlsx'):
            try:
                with package(io.BytesIO(deck.read(path)), deck.budget) as book:
                    return verify(book, ranges)
            except Unsupported:
                pass
    return 'unchecked'


def charts(deck, side, report):
    root = deck.root()
    presentation = deck.xml(root)
    if presentation.tag != P + 'presentation':
        raise ValueError('Ожидается презентация PowerPoint OOXML Transitional.')
    slides = deck.links(root, 'slide')
    groups = defaultdict(list)
    order = presentation.findall(P + 'sldIdLst/' + P + 'sldId')
    if len(order) > 2000:
        raise ValueError('Слишком много слайдов.')
    side_name = 'До' if side == 'before' else 'После'
    for slide, node in enumerate(order, 1):
        path = slides.get(node.get(RID))
        if not path:
            raise ValueError('Не найдена внутренняя связь со слайдом.')
        links = deck.links(path, 'chart')
        refs = (el for el in deck.xml(path).iter() if el.tag in (C + 'chart', CX))
        for ordinal, ref in enumerate(refs, 1):
            deck.budget.charts -= 1
            if deck.budget.charts < 0:
                raise ValueError('Слишком много диаграмм.')
            loc = dict(slide=slide, chart=ordinal)
            prefix = f'{side_name}, слайд {slide}, диаграмма {ordinal}. '
            kind = 'unknown'
            try:
                part = links.get(ref.get(RID))
                if not part or ref.tag == CX:
                    raise Unsupported('Внешняя связь, отсутствующая диаграмма или ChartEx.')
                chart = deck.xml(part)
                area = chart.find(C + 'chart/' + C + 'plotArea')
                plots = [] if area is None else [
                    p for p in area if p.tag.startswith(C) and p.tag.endswith('Chart')]
                if len(plots) != 1:
                    raise Unsupported('Нет единственного типа диаграммы.')
                kind = plots[0].tag[len(C):]
                rows, ranges = series(plots[0], deck.budget)
                loc['excel'] = excel(deck, part, chart, ranges)
                if loc['excel'] == 'mismatch':
                    report['warnings'].append(prefix + 'Кэш отличается от XLSX.')
                elif loc['excel'] == 'unchecked':
                    report['warnings'].append(prefix + 'Сверка с XLSX не выполнена.')
                signature = tuple(sorted((k, tuple(sorted(v))) for k, v in rows.items()))
                groups[kind, signature].append((loc, rows))
            except Unsupported as exc:
                report['warnings'].append(prefix + str(exc))
                report['unmatched'].append(dict(side=side, type=kind, reason='unsupported', **loc))
    return groups


def load(path, side, report):
    path = Path(path)
    if not path.is_file() or path.stat().st_size > 128 * MIB:
        raise ValueError('Ожидается обычный файл размером до 128 МиБ.')
    with package(path, Budget()) as deck:
        return charts(deck, side, report)


def compare(before, after):
    report = dict(version=1, changed=False, changes=0, matches=[], unmatched=[], warnings=[])
    left, right = load(before, 'before', report), load(after, 'after', report)
    for key in sorted(left.keys() | right.keys()):
        kind, _ = key
        a, b = left[key], right[key]
        if len(a) != 1 or len(b) != 1:
            reason = 'ambiguous' if max(len(a), len(b)) > 1 else 'missing'
            for side, group in [('before', a), ('after', b)]:
                for loc, _ in group:
                    report['unmatched'].append(dict(side=side, type=kind, reason=reason, **loc))
            continue
        old, original = a[0]
        new, updated = b[0]
        result = dict(type=kind, before=old, after=new, series=[])
        for name, data in original.items():
            changes = []
            for category, value in data.items():
                other = updated[name][category]
                changes.append(dict(category=category, before=value, after=other, changed=value != other))
                report['changes'] += int(value != other)
            result['series'].append(dict(name=name, points=changes))
        report['matches'].append(result)
    report['changed'] = report['changes'] > 0
    if not report['matches'] and not report['unmatched']:
        report['warnings'].append('В обеих презентациях нет диаграмм для сравнения.')
    return report


def incomplete(report):
    return not report['matches'] or bool(report['unmatched']) or any(
        match[side]['excel'] == 'mismatch'
        for match in report['matches'] for side in ('before', 'after'))


def display(report):
    print('Сопоставлено диаграмм:', len(report['matches']))
    print('Изменено точек в сопоставленных диаграммах:', report['changes'])
    statuses = {'verified': 'сверено', 'unchecked': 'без сверки', 'mismatch': 'расхождение'}
    for item in report['matches']:
        a, b = item['before'], item['after']
        print(f"\n{item['type']} · слайд {a['slide']} №{a['chart']} → слайд {b['slide']} №{b['chart']}")
        print(f"  XLSX: {statuses[a['excel']]} → {statuses[b['excel']]}")
        for row in item['series']:
            print('  Ряд:', repr(row['name']) if row['name'] else 'без имени')
            for p in row['points']:
                value = p['before'] or 'нет значения'
                if p['changed']:
                    value += ' → ' + (p['after'] or 'нет значения')
                print(f"    {p['category']!r}: {value}")
    reasons = {'missing': 'нет пары', 'ambiguous': 'неоднозначная пара', 'unsupported': 'не поддерживается'}
    for item in report['unmatched']:
        side = 'До' if item['side'] == 'before' else 'После'
        print(f"{side}, слайд {item['slide']}, диаграмма {item['chart']}: {reasons[item['reason']]}")
    for message in report['warnings']:
        print('Предупреждение:', message)
    if incomplete(report):
        print('Сравнение неполное. Проверьте предупреждения и диаграммы без пары.')


def main(argv=None):
    parser = argparse.ArgumentParser(description='Сравнить числовые кэши диаграмм двух PPTX.')
    parser.add_argument('before', metavar='ДО.pptx')
    parser.add_argument('after', metavar='ПОСЛЕ.pptx')
    parser.add_argument('--json', action='store_true', help='вывести результат в JSON')
    parser.add_argument('--fail-on-change', action='store_true', help='код выхода 1 при изменении точек')
    args = parser.parse_args(argv)
    try:
        report = compare(args.before, args.after)
    except (OSError, ValueError, ET.ParseError, zipfile.BadZipFile, NotImplementedError,
            RuntimeError, EOFError, OverflowError, zlib.error) as exc:
        detail = str(exc) if type(exc) is ValueError else 'Не удалось прочитать ZIP или XML.'
        print('Ошибка:', detail, file=sys.stderr)
        return 2
    if args.json:
        print(json.dumps(report, ensure_ascii=False, indent=2))
    else:
        display(report)
    if incomplete(report):
        return 3
    return int(args.fail_on_change and report['changed'])


if __name__ == '__main__':
    sys.exit(main())
