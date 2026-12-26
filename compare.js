'use strict';
(() => {
  const root = document.getElementById('chart-compare');
  if (!root) return;
  const get = name => root.querySelector('#cd-' + name);
  const slots = [get('old'), get('new')];
  const inputs = [get('before'), get('after')];
  const selection = [null, null];
  const types = {
    barChart: 'Столбцы и полосы', bar3DChart: 'Объёмные столбцы',
    doughnutChart: 'Кольцевая диаграмма', pieChart: 'Круговая диаграмма',
    pie3DChart: 'Объёмная круговая диаграмма', lineChart: 'График',
    areaChart: 'Диаграмма с областями', radarChart: 'Лепестковая диаграмма'
  };
  const reasons = {
    missing: 'нет пары с теми же категориями и рядами',
    unsupported: 'неподдерживаемый формат данных',
    ambiguous: 'есть несколько возможных пар'
  };
  const example = root.dataset.exampleBase;
  const limit = 24 * 1024 * 1024;
  const canRead = Boolean(window.SlidesChartDiff && window.DecompressionStream);
  let generation = 0, running = false, report = null;

  function node(tag, value, style) {
    const element = document.createElement(tag);
    if (value !== undefined) element.textContent = value;
    if (style) element.className = style;
    return element;
  }
  function update() {
    slots.forEach((label, index) => {
      const file = selection[index];
      label.classList.toggle('cd-selected', Boolean(file));
      label.querySelector('.cd-filename').textContent = file ? file.name : 'Выберите или перетащите PPTX';
    });
    get('run').disabled = running || !selection.every(Boolean) || !canRead;
    get('swap').disabled = running || !selection.some(Boolean);
    get('reset').hidden = !selection.some(Boolean) && !running && !report;
    get('sample').disabled = running;
    get('run').textContent = running ? 'Сравниваем…' : 'Сравнить числа';
    get('files').setAttribute('aria-busy', String(running));
  }
  function resetResult() {
    // Changing files while comparison is in progress invalidates that result.
    generation++;
    running = false;
    report = null;
    get('output').hidden = true;
    get('differences').checked = false;
    for (const key of ['list', 'notice', 'heading', 'count', 'status']) get(key).replaceChildren();
  }
  function clear() {
    selection.fill(null);
    inputs.forEach(input => { input.value = ''; });
    resetResult();
    update();
  }
  function accept(index, files) {
    if (!files || !files.length) return;
    resetResult();
    const file = files[0];
    let message = '';
    if (files.length !== 1) message = 'Выберите по одной презентации для каждой версии.';
    else if (!/\.pptx$/i.test(file.name)) message = 'Нужен файл в формате PPTX.';
    else if (file.size > limit) message = 'Файл больше 24 МиБ. Сохраните нужные слайды отдельно.';
    else if (file.size === 0) message = 'Файл пуст. Выберите другую презентацию.';
    selection[index] = message ? null : file;
    get('status').textContent = message;
    update();
  }
  function locationText(item) {
    return 'Слайд ' + item.slide + ' · диаграмма ' + item.chart;
  }
  function renderTable() {
    const list = get('list');
    list.replaceChildren();
    const edits = get('differences').checked;
    const windowSize = 75;
    let groups = 0;
    const changed = s => s.points.some(p => p.changed);
    const hasEdits = m => m.series.some(changed);
    const order = [...report.matches].sort((a,b) => Number(hasEdits(b)) - Number(hasEdits(a)));
    for (const match of order) {
      for (const series of [...match.series].sort((a,b) => Number(changed(b)) - Number(changed(a)))) {
        const points = series.points.filter(p => !edits || p.changed);
        if (!points.length) continue;
        const section = node('section', undefined, 'cd-pair');
        const title = types[match.type] || 'Диаграмма';
        const label = series.name && !['Bar Chart', 'Pie Chart', 'Line Chart'].includes(series.name)
          ? title + ' · ' + series.name : title;
        const pos = match.before.slide === match.after.slide
          ? 'Слайд ' + match.before.slide : 'Слайд ' + match.before.slide + ' → ' + match.after.slide;
        const heading = node('div', undefined, 'cd-tabletitle');
        heading.append(node('h3', label), node('span', pos));
        section.append(heading);
        const table = node('table'), head = table.createTHead().insertRow();
        table.setAttribute('aria-label', label + '. ' + pos);
        for (const name of ['Категория', 'Было', 'Стало']) {
          const th = node('th', name); th.scope = 'col'; head.append(th);
        }
        const body = table.createTBody();
        const more = node('button', '', 'cd-extra');
        more.type = 'button';
        let index = 0;
        function addRows() {
          const until = Math.min(points.length, index + windowSize);
          for (; index < until; index++) {
            const p = points[index];
            const tr = body.insertRow();
            const category = node('th', p.category || 'Без подписи');
            category.scope = 'row';
            if (p.changed) {
              tr.classList.add('cd-change');
              category.append(node('span', 'Изменено', 'cd-flag'));
            }
            tr.append(category);
            for (const value of [p.before, p.after]) {
              const cell = tr.insertCell();
              cell.textContent = value == null ? '—' : value.replace('.', ',');
            }
          }
          more.hidden = index >= points.length;
          more.textContent = 'Показать ещё ' + Math.min(windowSize, points.length - index);
        }
        more.addEventListener('click', addRows);
        addRows();
        section.append(table, more);
        list.append(section);
        groups++;
        if (groups === 100) {
          list.append(node('p', 'На экране первые 100 рядов. Скачайте CSV, чтобы получить все сопоставленные значения.', 'cd-muted'));
          return;
        }
      }
    }
  }
  function show(data) {
    report = data;
    const count = data.matches.reduce((sum,m) => sum + m.series.reduce((n,s) => n + s.points.length, 0), 0);
    const plural = (n,forms) => forms[n%100>=11 && n%100<=14 ? 2 : n%10===1 ? 0 : [2,3,4].includes(n%10) ? 1 : 2];
    const n = data.changes;
    const found = plural(n, ['Изменилось','Изменились','Изменилось']) + ' ' + n + ' ' +
      plural(n, ['число','числа','чисел']);
    get('heading').textContent = count ? (n ? found : 'Сопоставленные числа совпали') : 'Нет данных для сверки';
    const pairs = data.matches.length;
    get('count').textContent = 'Сравнили ' + count + ' ' + plural(count,['точку','точки','точек']) + ' в ' +
      pairs + ' ' + plural(pairs,['паре','парах','парах']) + ' диаграмм. ' +
      (data.unmatched.length ? 'Без пары — ' + data.unmatched.length + '. ' : '') +
      'Встроенные книги Excel отдельно не проверялись.';
    get('filter').hidden = !data.changes || data.changes === count;
    get('csv').hidden = count === 0;
    const notice = get('notice');
    if (data.warnings.length || data.unmatched.length) {
      const details = node('details');
      details.open = true;
      details.append(node('summary', 'Что осталось проверить'));
      for (const warning of data.warnings) details.append(node('p', warning));
      const ul = node('ul');
      for (const item of data.unmatched) {
        const side = item.side === 'before' ? 'Исходная' : 'Новая';
        ul.append(node('li', side + ' · ' + locationText(item) + ' — ' +
          (reasons[item.reason] || 'сверьте вручную')));
      }
      if (ul.childElementCount) details.append(ul);
      notice.append(details);
    }
    renderTable();
    get('output').hidden = false;
    get('output').focus({preventScroll:true});
    get('output').scrollIntoView({block:'start'});
  }
  function saveCSV() {
    if (!report) return;
    const escape = (v, numeric) => {
      let text = String(v ?? '').replace(/[\u0000-\u001f\u007f]/g, ' ');
      if (!numeric && /^[\s\uFEFF]*[=+@\-＝＋＠－]/u.test(text)) text = "'" + text;
      return '"' + text.replaceAll('"','""') + '"';
    };
    const rows = [['Слайд до','Слайд после','Тип','Ряд','Категория','Было','Стало','Изменено']];
    for (const match of report.matches) {
      for (const series of match.series) {
        for (const point of series.points) {
          rows.push([match.before.slide, match.after.slide, match.type, series.name, point.category,
            point.before, point.after, point.changed ? 'да' : 'нет']);
        }
      }
    }
    const csv = rows.map((row, i) => row.map((v,k) =>
      escape(v, i > 0 && [5,6].includes(k) && /^-?\d+(?:\.\d+)?$/.test(v))).join(';')).join('\r\n');
    const link = node('a');
    link.href = URL.createObjectURL(new Blob(['\uFEFF',csv,'\r\n'], {type:'text/csv;charset=utf-8'}));
    link.download = 'chart-changes.csv';
    document.body.append(link); link.click(); link.remove();
    setTimeout(() => URL.revokeObjectURL(link.href), 30000);
  }
  const lessons = {
    club: ['club-start.pptx', 'club-result.pptx'],
    swap: ['bike-share.pptx', 'practice-swap.pptx'],
    headline: ['bike-share.pptx', 'practice-headline.pptx']
  };
  async function run(demo) {
    if (running || !canRead) return;
    if (!demo && !selection.every(Boolean)) return;
    if (demo && (!example || location.protocol === 'file:')) return;
    resetResult();
    const ticket = generation;
    running = true;
    update();
    try {
      if (demo) {
        // The only network reads are the built-in public teaching examples.
        const pair = await Promise.all(lessons[demo].map(async name => {
          const path = new URL(name, new URL(example, location.origin));
          if (path.origin !== location.origin) throw new Error();
          const response = await fetch(path, {credentials:'omit',referrerPolicy:'no-referrer',redirect:'error'});
          if (!response.ok) throw new Error();
          return new File([await response.blob()], name);
        }));
        if (ticket !== generation) return;
        selection.splice(0, 2, ...pair);
        update();
      }
      const result = await window.SlidesChartDiff.compare(...selection);
      if (ticket !== generation) return;
      show(result);
    } catch (e) {
      if (ticket !== generation) return;
      get('status').textContent = demo ? 'Не удалось разобрать учебный пример. Выберите два файла вручную.' :
        (e.message || 'Не удалось прочитать данные. Проверьте обе презентации.');
      get('status').scrollIntoView({block:'nearest'});
    } finally {
      if (ticket === generation) { running = false; update(); }
    }
  }
  inputs.forEach((input, index) => {
    input.addEventListener('change', () => { accept(index, input.files); input.value = ''; });
    const slot = slots[index];
    slot.addEventListener('dragover', e => {e.preventDefault();slot.classList.add('cd-over')});
    slot.addEventListener('dragleave', () => slot.classList.remove('cd-over'));
    slot.addEventListener('drop', e => {
      e.preventDefault();
      slot.classList.remove('cd-over');
      accept(index, e.dataTransfer.files);
    });
  });
  get('differences').addEventListener('change', renderTable);
  get('csv').addEventListener('click', saveCSV);
  get('run').addEventListener('click', () => run(false));
  get('sample').addEventListener('click', () => run('club'));
  for (const button of root.querySelectorAll('button[data-practice]')) {
    const key = button.dataset.practice;
    if (Object.prototype.hasOwnProperty.call(lessons, key)) {
      button.hidden = !example || location.protocol === 'file:' || !canRead;
      button.addEventListener('click', () => run(key));
    }
  }
  get('sample').hidden = !example || location.protocol === 'file:' || !canRead;
  get('reset').addEventListener('click', () => {clear(); inputs[0].focus()});
  get('swap').addEventListener('click', () => {resetResult(); selection.reverse(); update()});
  window.addEventListener('pagehide', clear);
  if (!canRead) {
    inputs.forEach(input => {input.disabled = true});
    get('status').textContent = 'Этот браузер не поддерживает распаковку PPTX. Обновите его или проверьте файлы через Python.';
  }
  update();
})();
