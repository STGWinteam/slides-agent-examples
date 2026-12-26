"""Запуск из каталога примера: python3 -B -m unittest -v."""
import io
import json
import tempfile
import unittest
import zipfile
from contextlib import redirect_stderr, redirect_stdout
from pathlib import Path
from xml.sax.saxutils import escape

import chartdiff as cd

SAMPLES = Path(__file__).resolve().parent / 'samples'
START = SAMPLES / 'club-start.pptx'
RESULT = SAMPLES / 'club-result.pptx'


def archive(parts):
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, 'w', zipfile.ZIP_DEFLATED) as z:
        for name, content in parts.items():
            z.writestr(name, content)
    return buf.getvalue()


def links(*items):
    body = ''.join(f'<Relationship Id="{rid}" Type="{cd.R}/{kind}" Target="{target}"/>'
                   for rid, kind, target in items)
    return f'<Relationships xmlns="{cd.REL[1:].split("}")[0]}">{body}</Relationships>'


def literal(tag, data):
    body = ''.join(f'<c:pt idx="{i}"><c:v>{escape(str(value))}</c:v></c:pt>'
                   for i, value in reversed(list(enumerate(data))) if value is not None)
    return f'<c:{tag}><c:ptCount val="{len(data)}"/>{body}</c:{tag}>'


def row(name, labels, values):
    return (f'<c:ser><c:tx><c:v>{escape(name)}</c:v></c:tx>'
            f'<c:cat>{literal("strLit", labels)}</c:cat>'
            f'<c:val>{literal("numLit", values)}</c:val></c:ser>')


def chart(*rows, kind='lineChart'):
    return (f'<c:chartSpace xmlns:c="{cd.C[1:-1]}"><c:chart><c:plotArea>'
            f'<c:{kind}>{"".join(rows)}</c:{kind}></c:plotArea></c:chart></c:chartSpace>')


def deck(*slides):
    """Минимальные XML-части. Номера файлов идут в обратном порядке."""
    ns = f'xmlns:p="{cd.P[1:-1]}" xmlns:r="{cd.R}" xmlns:c="{cd.C[1:-1]}"'
    parts = {'_rels/.rels': links(('main', 'officeDocument', 'ppt/main.xml'))}
    ids, slide_links = [], []
    for i, plots in enumerate(slides):
        name = f'slide{len(slides)-i}.xml'
        ids.append(f'<p:sldId r:id="s{i}"/>')
        slide_links.append((f's{i}', 'slide', 'slides/' + name))
        refs, chart_links = [], []
        for j, plot in enumerate(plots):
            part = f'plot-{i}-{len(plots)-j}.xml'
            refs.append(f'<c:chart r:id="c{j}"/>')
            chart_links.append((f'c{j}', 'chart', '../charts/' + part))
            parts['ppt/charts/' + part] = plot
        parts['ppt/slides/' + name] = f'<p:sld {ns}>{"".join(refs)}</p:sld>'
        parts['ppt/slides/_rels/' + name + '.rels'] = links(*reversed(chart_links))
    parts['ppt/main.xml'] = f'<p:presentation {ns}><p:sldIdLst>{"".join(ids)}</p:sldIdLst></p:presentation>'
    parts['ppt/_rels/main.xml.rels'] = links(*reversed(slide_links))
    return parts


class ChartTests(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.a = Path(folder.name) / 'a.pptx'
        self.b = Path(folder.name) / 'b.pptx'
        self.plot = chart(row('A', ['Январь'], [3]))

    def compare(self, a, b):
        self.a.write_bytes(archive(a))
        self.b.write_bytes(archive(b))
        return cd.compare(self.a, self.b)

    def cli(self, *args):
        out, err = io.StringIO(), io.StringIO()
        with redirect_stdout(out), redirect_stderr(err):
            code = cd.main([str(a) for a in args])
        return code, out.getvalue(), err.getvalue()

    def test_samples_and_cli(self):
        code, out, err = self.cli(START, RESULT, '--json', '--fail-on-change')
        self.assertEqual((code, err), (1, ''))
        report = json.loads(out)
        self.assertEqual(report['changes'], 1)
        self.assertEqual(report['unmatched'], [])
        self.assertEqual(report['warnings'], [])
        bar, pie = report['matches']
        self.assertEqual((bar['before']['slide'], bar['after']['slide']), (3, 2))
        self.assertEqual((pie['before']['slide'], pie['after']['slide']), (2, 3))
        for match in (bar, pie):
            for side in ('before', 'after'):
                self.assertEqual(match[side]['excel'], 'verified')
        points = [p for m in (bar, pie) for p in m['series'][0]['points']]
        self.assertEqual([(p['before'], p['after']) for p in points],
                         [('8', '8'), ('12', '12'), ('14', '16'), ('60', '60'), ('40', '40')])
        self.assertEqual(self.cli(START, RESULT)[0], 0)
        self.assertEqual(self.cli(START, START, '--fail-on-change')[0], 0)

    def test_relationships_multiple_series_and_missing_zero(self):
        old = chart(row('X', ['a', 'b'], [None, 1]), row('Y', ['a', 'b'], [2, 3]))
        new = chart(row('Y', ['b', 'a'], [3, '2.0']), row('X', ['b', 'a'], ['1e0', 0]))
        report = self.compare(deck([], [self.plot, old]), deck([new], [self.plot]))
        self.assertEqual(report['changes'], 1)
        item = next(m for m in report['matches'] if len(m['series']) == 2)
        self.assertEqual((item['before']['slide'], item['before']['chart']), (2, 2))
        self.assertEqual((item['after']['slide'], item['after']['chart']), (1, 1))
        self.assertEqual(item['series'][0]['points'][0],
                         dict(category='a', before=None, after='0', changed=True))

    def test_two_decks_without_charts_are_not_a_successful_comparison(self):
        report = self.compare(deck([]), deck([], []))
        self.assertFalse(report['matches'])
        self.assertFalse(report['unmatched'])
        self.assertTrue(report['warnings'])
        self.assertEqual(self.cli(self.a, self.b, '--fail-on-change')[0], 3)

    def test_ambiguous_never_pair_by_value(self):
        other = chart(row('A', ['Январь'], [4]))
        report = self.compare(deck([self.plot, other]), deck([other]))
        self.assertFalse(report['matches'])
        self.assertEqual([x['reason'] for x in report['unmatched']], ['ambiguous'] * 3)
        self.assertEqual(self.cli(self.a, self.b)[0], 3)

    def test_new_type_or_categories(self):
        for other in [chart(row('A', ['Январь'], [3]), kind='pieChart'),
                      chart(row('A', ['Февраль'], [3]))]:
            report = self.compare(deck([self.plot]), deck([other]))
            self.assertEqual([x['reason'] for x in report['unmatched']], ['missing'] * 2)

    def test_unsupported_cache(self):
        for plot in [chart(row('X', ['a', 'a'], [1, 2])),
                     chart(row('X', ['a'], [1]), row('X', ['a'], [2])),
                     chart(row('X', ['a'], ['NaN'])),
                     chart('<c:ser/>', kind='scatterChart')]:
            report = self.compare(deck([plot]), deck([]))
            self.assertEqual(report['unmatched'][0]['reason'], 'unsupported')

    def test_external_target_skipped(self):
        parts = deck([self.plot])
        key = 'ppt/slides/_rels/slide1.xml.rels'
        parts[key] = parts[key].replace('Target=', 'TargetMode="External" Target=')
        report = self.compare(parts, deck([]))
        self.assertEqual(report['unmatched'][0]['reason'], 'unsupported')

    def test_stale_cache_and_formula(self):
        with zipfile.ZipFile(START) as src:
            parts = {name: src.read(name) for name in src.namelist()}
        for name in [n for n in parts if n.endswith('.xlsx')]:
            with zipfile.ZipFile(io.BytesIO(parts[name])) as book:
                sheets = {n: book.read(n) for n in book.namelist()}
            key = 'xl/worksheets/sheet1.xml'
            if b'<v>14</v>' not in sheets[key]:
                continue
            original = sheets[key]
            for replacement, status, code in [(b'<v>15</v>', 'mismatch', 3),
                                              (b'<f>7+7</f><v>14</v>', 'unchecked', 0)]:
                sheets[key] = original.replace(b'<v>14</v>', replacement)
                parts[name] = archive(sheets)
                self.a.write_bytes(archive(parts))
                report = cd.compare(self.a, START)
                self.assertFalse(report['changed'])
                self.assertEqual(report['matches'][0]['before']['excel'], status)
                self.assertEqual(self.cli(self.a, START)[0], code)
            return
        self.fail('Не найден числовой диапазон примера.')

    def test_too_many_charts(self):
        self.a.write_bytes(archive(deck([self.plot] * 501)))
        self.assertEqual(self.cli(self.a, START)[0], 2)

    def test_bad_zip_dtd_and_size(self):
        xml = '<!DOCTYPE x [<!ENTITY test SYSTEM "urn:example">]><x>&test;</x>'
        for data in [b'bad', archive(deck([xml])), archive(deck([xml.encode('utf-16')])),
                     archive(deck([' ' * (8 * cd.MIB + 1)]))]:
            self.a.write_bytes(data)
            code, out, err = self.cli(self.a, START)
            self.assertEqual((code, out), (2, ''))
            self.assertIn('Ошибка', err)


if __name__ == '__main__':
    unittest.main()
