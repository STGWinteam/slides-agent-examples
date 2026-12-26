'use strict';
(() => {
  const MiB = 1024 * 1024;
  const badFile = 'Не удалось прочитать презентацию. Выберите исправный файл PPTX без пароля.';
  const tooLarge = 'Презентация слишком сложная для проверки в браузере. Сохраните нужные слайды отдельно.';
  class InputError extends Error {}
  function check(value, message = badFile) {
    if (!value) throw new InputError(message);
  }

  const crcTable = Uint32Array.from({length: 256}, (_, i) => {
    for (let bit = 0; bit < 8; bit++) i = (i >>> 1) ^ ((i & 1) ? 0xedb88320 : 0);
    return i;
  });
  function checksum(bytes) {
    let crc = -1;
    for (const byte of bytes) crc = (crc >>> 8) ^ crcTable[(crc ^ byte) & 255];
    return (~crc) >>> 0;
  }

  // Read the directory at the end, then slice only the XML parts used by the comparison.
  async function archive(blob) {
    check(blob instanceof Blob && blob.size >= 22 && (!blob.name || /\.pptx$/i.test(blob.name)));
    check(blob.size <= 24 * MiB, 'Размер каждого файла PPTX должен быть не больше 24 МиБ.');
    const decoder = new TextDecoder('utf-8', {fatal: true});
    const slice = async (start, length) => new DataView(await blob.slice(start, start + length).arrayBuffer());
    const tailStart = Math.max(0, blob.size - 65557);
    const tail = await slice(tailStart, blob.size - tailStart);
    let end = tail.byteLength - 22;
    while (end >= 0 && (tail.getUint32(end, true) !== 0x06054b50 ||
           end + 22 + tail.getUint16(end + 20, true) !== tail.byteLength)) end--;
    check(end >= 0 && tail.getUint32(end + 4, true) === 0);
    const count = tail.getUint16(end + 10, true);
    const length = tail.getUint32(end + 12, true);
    const offset = tail.getUint32(end + 16, true);
    check(count === tail.getUint16(end + 8, true) && offset + length === tailStart + end);
    check(count <= 8192 && length <= 2 * MiB, tooLarge);
    const dir = await slice(offset, length);
    const entries = new Map();
    let pos = 0;
    for (let i = 0; i < count; i++) {
      const short = n => dir.getUint16(pos + n, true);
      const long = n => dir.getUint32(pos + n, true);
      check(long(0) === 0x02014b50 && !short(34) && !(short(8) & 1));
      const size = short(28);
      const name = decoder.decode(new Uint8Array(dir.buffer, pos + 46, size));
      check(size && !entries.has(name) && !/[\\\0]/.test(name) && !name.split('/').includes('..'));
      entries.set(name, {size, flags: short(8), method: short(10), crc: long(16),
        compressed: long(20), expanded: long(24), local: long(42)});
      pos += 46 + size + short(30) + short(32);
    }
    check(pos === length);
    let expanded = 0;
    return async function xml(name, optional = false) {
      const e = entries.get(name);
      if (!e && optional) return null;
      check(e && (e.method === 0 || e.method === 8));
      expanded += e.expanded;
      check(e.expanded <= 4 * MiB && expanded <= 32 * MiB, tooLarge);
      const header = await slice(e.local, 30 + e.size);
      check(header.getUint32(0, true) === 0x04034b50 && header.getUint16(6, true) === e.flags &&
        header.getUint16(8, true) === e.method && header.getUint16(26, true) === e.size &&
        decoder.decode(new Uint8Array(header.buffer, 30)) === name);
      const start = e.local + 30 + e.size + header.getUint16(28, true);
      check(start + e.compressed <= offset);
      let stream = blob.slice(start, start + e.compressed).stream();
      if (e.method === 8) {
        let inflater;
        try { inflater = new DecompressionStream('deflate-raw'); }
        catch { throw new InputError('Для распаковки PPTX обновите браузер.'); }
        stream = stream.pipeThrough(inflater);
      }
      const reader = stream.getReader();
      const bytes = new Uint8Array(e.expanded);
      let used = 0;
      try {
        while (true) {
          const {done, value} = await reader.read();
          if (done) break;
          check(used + value.length <= bytes.length, tooLarge);
          bytes.set(value, used);
          used += value.length;
        }
      } finally { await reader.cancel().catch(() => {}); }
      check(used === bytes.length && checksum(bytes) === e.crc);
      const text = decoder.decode(bytes);
      check(!/<!DOCTYPE|<!ENTITY|<\?xml-stylesheet|\0/i.test(text));
      let tags = 0;
      for (let i = text.indexOf('<'); i >= 0; i = text.indexOf('<', i + 1)) check(++tags <= 120000, tooLarge);
      const doc = new DOMParser().parseFromString(text, 'application/xml');
      check(!doc.doctype && !doc.querySelector('parsererror'));
      return doc.documentElement;
    };
  }

  const prefix = 'http://schemas.openxmlformats.org/';
  const chartNS = prefix + 'drawingml/2006/chart';
  const slidesNS = prefix + 'presentationml/2006/main';
  const relNS = prefix + 'officeDocument/2006/relationships';
  const children = (node, tag, ns = chartNS) =>
    Array.from(node?.children || []).filter(el => el.namespaceURI === ns && el.localName === tag);
  function one(node, tag, ns) {
    const found = children(node, tag, ns);
    return found.length === 1 ? found[0] : null;
  }
  async function relationships(xml, part) {
    const index = part.lastIndexOf('/') + 1;
    const folder = part.slice(0, index);
    const root = await xml(folder + '_rels/' + part.slice(index) + '.rels', !!part);
    const targets = new Map();
    for (const rel of children(root, 'Relationship', prefix + 'package/2006/relationships')) {
      const id = rel.getAttribute('Id');
      check(id && !targets.has(id));
      targets.set(id, rel);
    }
    return (kind, node) => {
      const id = node?.getAttributeNS(relNS, 'id');
      const rel = node ? targets.get(id) : [...targets.values()].find(r => r.getAttribute('Type') === relNS + '/' + kind);
      if (!rel || rel.getAttribute('Type') !== relNS + '/' + kind ||
          (rel.hasAttribute('TargetMode') && rel.getAttribute('TargetMode') !== 'Internal')) return null;
      const path = rel.getAttribute('Target');
      if (!path || /[:\\?#\0]/.test(path) || path.startsWith('//')) return null;
      const parts = [];
      for (const segment of (path.startsWith('/') ? path : folder + path).split('/')) {
        if (segment === '..') {
          if (!parts.length) return null;
          parts.pop();
        } else if (segment && segment !== '.') parts.push(segment);
      }
      return parts.join('/');
    };
  }

  // Normalize decimal notation exactly, without rounding values through IEEE 754.
  function decimal(raw) {
    if (!raw) return null;
    check(raw.length <= 128);
    const m = /^([+-]?)(\d*)(?:\.(\d*))?(?:[eE]([+-]?\d+))?$/.exec(raw);
    check(m && (m[2] || m[3]) && Math.abs(Number(m[4] || 0)) <= 400);
    const digits = m[2] + (m[3] || '');
    const point = m[2].length + Number(m[4] || 0);
    const whole = (digits.slice(0, Math.max(0, point)) + '0'.repeat(Math.max(0, point - digits.length))).replace(/^0+/, '') || '0';
    const fraction = ('0'.repeat(Math.max(0, -point)) + digits.slice(Math.max(0, point))).replace(/0+$/, '');
    return (m[1] === '-' && (whole !== '0' || fraction) ? '-' : '') + whole + (fraction ? '.' + fraction : '');
  }
  function cache(parent, numeric) {
    const fields = [one(one(parent, 'numRef'), 'numCache'), one(parent, 'numLit')];
    if (!numeric) fields.push(one(one(parent, 'strRef'), 'strCache'), one(parent, 'strLit'),
      one(one(parent, 'multiLvlStrRef'), 'multiLvlStrCache'));
    check(fields.filter(Boolean).length === 1);
    const data = fields.find(Boolean);
    const count = one(data, 'ptCount')?.getAttribute('val');
    check(/^\d+$/.test(count) && Number(count) > 0 && Number(count) <= 10000);
    const source = data.localName === 'multiLvlStrCache' ? one(data, 'lvl') : data;
    check(source);
    const values = Array(Number(count)).fill(null);
    const used = new Set();
    for (const pt of children(source, 'pt')) {
      const index = pt.getAttribute('idx');
      const i = Number(index);
      check(/^\d+$/.test(index) && i < values.length && !used.has(i));
      used.add(i);
      const v = children(pt, 'v');
      check(v.length <= 1 && (!v.length || !v[0].children.length));
      const raw = v[0]?.textContent.trim() || '';
      check(raw.length <= 1024);
      values[i] = numeric ? decimal(raw) : raw;
    }
    return values;
  }
  const supported = new Set(['areaChart','area3DChart','barChart','bar3DChart','lineChart','line3DChart',
    'pieChart','pie3DChart','doughnutChart','radarChart','ofPieChart']);
  function parseChart(root, location, budget) {
    const plot = one(one(root, 'chart'), 'plotArea');
    const types = Array.from(plot?.children || []).filter(el => el.namespaceURI === chartNS && /Chart$/.test(el.localName));
    const type = types.length === 1 ? types[0].localName : types.length ? 'combined' : 'unknown';
    const entry = {...location, type};
    if (!supported.has(type)) return {...entry, reason: 'unsupported'};
    const series = new Map();
    const signature = [];
    try {
      const rows = children(types[0], 'ser');
      for (const ser of rows) {
        const tx = one(ser, 'tx');
        const direct = one(tx, 'v');
        const names = tx && !direct ? cache(tx, false) : [direct?.textContent.trim() || ''];
        check(names.length === 1);
        const name = names[0];
        if (!name && rows.length > 1) return {...entry, reason: 'ambiguous'};
        check(typeof name === 'string' && name.length <= 1024);
        const labels = cache(one(ser, 'cat'), false);
        const numbers = cache(one(ser, 'val'), true);
        check(labels.length === numbers.length && labels.every(Boolean));
        budget.points += labels.length;
        check(budget.points <= 50000, tooLarge);
        const points = new Map(labels.map((label, i) => [label, numbers[i]]));
        if (points.size !== labels.length || series.has(name)) return {...entry, reason: 'ambiguous'};
        series.set(name, points);
        signature.push([name, labels.sort()]);
      }
      check(series.size);
    } catch (err) {
      if (!(err instanceof InputError) || err.message === tooLarge) throw err;
      return {...entry, reason: 'unsupported'};
    }
    signature.sort(([a], [b]) => a < b ? -1 : a > b ? 1 : 0);
    return {...entry, series, key: JSON.stringify([type, signature])};
  }

  async function charts(file) {
    const xml = await archive(file);
    const main = (await relationships(xml, ''))('officeDocument');
    const types = await xml('[Content_Types].xml');
    check(main && children(types, 'Override', prefix + 'package/2006/content-types').some(el =>
      el.getAttribute('PartName') === '/' + main &&
      el.getAttribute('ContentType') === 'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml'));
    const doc = await xml(main);
    check(doc.namespaceURI === slidesNS && doc.localName === 'presentation');
    const slides = children(one(doc, 'sldIdLst', slidesNS), 'sldId', slidesNS);
    check(slides.length && slides.length <= 500, 'Выберите презентацию с числом слайдов от 1 до 500.');
    const target = await relationships(xml, main);
    const budget = {points: 0};
    const result = [];
    for (const [index, id] of slides.entries()) {
      const path = target('slide', id);
      check(path);
      const slide = await xml(path);
      check(slide.namespaceURI === slidesNS && slide.localName === 'sld');
      const refs = Array.from(slide.getElementsByTagNameNS('*', 'chart')).filter(el =>
        el.namespaceURI === chartNS || el.namespaceURI === 'http://schemas.microsoft.com/office/drawing/2014/chartex');
      if (!refs.length) continue;
      check(result.length + refs.length <= 300, tooLarge);
      const resolve = await relationships(xml, path);
      for (const [number, ref] of refs.entries()) {
        const location = {slide: index + 1, chart: number + 1};
        const standard = ref.namespaceURI === chartNS;
        const chart = standard && resolve('chart', ref);
        const root = chart && await xml(chart, true);
        result.push(root ? parseChart(root, location, budget) :
          {...location, type: standard ? 'unknown' : 'chartEx', reason: 'unsupported'});
      }
    }
    return result;
  }

  function group(list) {
    const groups = new Map();
    for (const item of list) {
      if (item.reason) continue;
      if (!groups.has(item.key)) groups.set(item.key, []);
      groups.get(item.key).push(item);
    }
    return groups;
  }
  function diff(before, after) {
    const matches = [], unmatched = [], warnings = [];
    let changes = 0;
    const left = group(before), right = group(after);
    const location = ({slide, chart}) => ({slide, chart, excel: 'unchecked'});
    for (const [side, items] of [['before', before], ['after', after]]) {
      for (const entry of items) {
        const {slide, chart, type, key} = entry;
        const a = left.get(key) || [], b = right.get(key) || [];
        const reason = entry.reason || (a.length > 1 || b.length > 1 ? 'ambiguous' :
          !a.length || !b.length ? 'missing' : null);
        if (reason) {
          unmatched.push({side, slide, chart, type, reason});
          continue;
        }
        if (side === 'after') continue;
        const other = b[0];
        const series = [];
        for (const [name, oldValues] of entry.series) {
          const newValues = other.series.get(name);
          const points = [];
          for (const [category, before] of oldValues) {
            const after = newValues.get(category);
            const changed = before !== after;
            if (changed) changes++;
            points.push({category, before, after, changed});
          }
          series.push({name, points});
        }
        matches.push({type, before: location(entry), after: location(other), series});
      }
    }
    if (!before.length || !after.length) warnings.push('Хотя бы в одной презентации не найдено диаграмм на слайдах.');
    if (unmatched.length) warnings.push('Часть диаграмм не сопоставлена. Число изменений учитывает только проверенные пары.');
    return {version: 1, changed: changes > 0, changes, matches, unmatched, warnings};
  }
  async function compare(before, after) {
    try {
      return diff(await charts(before), await charts(after));
    } catch (err) {
      throw new Error(err instanceof InputError ? err.message : badFile);
    }
  }
  window.SlidesChartDiff = Object.freeze({compare});
})();
