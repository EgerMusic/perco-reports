import { parseEvents, duration, localDate } from './core.mjs';
import { readWorkbook } from './xlsx.mjs';
import { parseSchedule, mergeSchedules, parsePresence, mergePresence, buildShiftReport, reportCoverage } from './plan.mjs';
import { downloadWorkbook, excelStyle as S } from './export.mjs';

const $ = id => document.getElementById(id);
const collator = new Intl.Collator('ru', { sensitivity: 'base', numeric: true });
let rawEvents = [], eventFiles = [], scheduleFiles = [], presenceFiles = [], schedule = null, presence = null, exportSheets = [];
let defaultStart = '', defaultEnd = '';
let uploadGeneration = 0;
const esc = v => String(v ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'})[c]);
const stamp = ts => ts == null ? '—' : new Date(ts).toLocaleString('ru-RU', {day:'2-digit',month:'2-digit',year:'numeric',hour:'2-digit',minute:'2-digit'});
const fmt = ms => ms == null ? '—' : duration(ms);
const source = e => e ? `${e.fileName}${e.sheetName ? ` · лист ${e.sheetName}` : ''} · строка ${e.rowNumber}` : '';
const notify = text => { $('notice').textContent = text; };
// Remove copies kept by the previous release. This version only uses page memory.
try {
  const scope = location.pathname.replace(/\/index\.html$/i, '').replace(/\/+$/, '') || '/';
  globalThis.indexedDB?.deleteDatabase(`perco-workspace-v1:${scope}`);
} catch { /* Processing files also works when browser storage is unavailable. */ }
const bySort = (a, b) => {
  const person = collator.compare(a.name, b.name) || collator.compare(a.employeeKey, b.employeeKey);
  const date = a.date.localeCompare(b.date) * ($('sort').value === 'date-desc' ? -1 : 1);
  return $('sort').value === 'name' ? person || date : date || person;
};
const colors = {
  green: { row:S.greenRow, badge:S.green, name:'Зелёный', meaning:'Вход и выход подтверждены по цеху или через АБК. Смена по графику, отклонений нет.' },
  red: { row:S.redRow, badge:S.red, name:'Красный', meaning:'Подтверждённое опоздание, ранний уход, выход с завода посреди смены или невыход на назначенную смену.' },
  amber: { row:S.amberRow, badge:S.amber, name:'Жёлтый', meaning:'Сотрудник вышел вне графика. В комментарии указано, что стояло по графику.' },
  blue: { row:S.blueRow, badge:S.blue, name:'Синий', meaning:'Нужна сверка проходов или графика, либо выгрузка не покрывает всю смену. Подробности в комментарии.' },
};
const instructions = [
  ['Как считаются часы', 'Из интервала от первого входа до последнего выхода вычитаются час обеда и подтверждённое время вне завода внутри этого интервала. При смене 07:00–19:00 и выходе с 13:00 до 15:00 получится одна смена и 9 ч без обеда.'],
  ['Выход и возврат', 'Выход через АБК и последующий возврат в пределах смены считаются перерывом. Его длительность указана в комментарии. Для расчёта нужны обе отметки АБК.'],
  ['Если совпало несколько признаков', 'Неполная пара проходов отмечается синим. При подтверждённой паре красный имеет приоритет, если отклонение установлено. Если отклонение нельзя оценить по графику или выгрузке, ставится синий. Все причины остаются в комментариях.'],
  ['Ночные смены', 'Ночная смена относится к дате начала. При 12-часовом сменном графике замена дня на ночь или наоборот допускается.'],
];

function renderGuide() {
  $('panel-guide').innerHTML = `<h3>Что означают цвета</h3><dl class="guide-legend">${Object.entries(colors).map(([level, color]) =>
    `<div><dt><span class="status-${level}">${esc(color.name)}</span></dt><dd>${esc(color.meaning)}</dd></div>`
  ).join('')}</dl><dl class="guide-notes">${instructions.map(([title,text]) => `<div><dt>${esc(title)}</dt><dd>${esc(text)}</dd></div>`).join('')}</dl>`;
}

function makeGuideSheet() {
  const entries = Object.values(colors);
  return {
    name:'Инструкция', headers:['Цвет или правило','Что означает'], columnWidths:[32,100],
    rows:[...entries.map(color=>[color.name,color.meaning]),...instructions],
    rowStyles:entries.map(color=>color.row),
    cellStyles:entries.map(color=>({0:color.badge})),
  };
}

function renderTable(id, headers, rows) {
  $(id).innerHTML = `<thead><tr>${headers.map(h => `<th>${esc(h)}</th>`).join('')}</tr></thead><tbody>${rows.length ? rows.join('') : `<tr><td colspan="${headers.length}" class="empty">Нет данных за выбранный период.</td></tr>`}</tbody>`;
}
function gapText(row) {
  if (!row.gaps.length) return '';
  const sum = row.gaps.reduce((n, v) => n + v, 0);
  return row.gaps.length === 1 ? `Выходил с завода на ${duration(sum)}` : `Выходил с завода ${row.gaps.length} раз, всего ${duration(sum)}`;
}
const comments = r => [...r.comments, gapText(r)].filter(Boolean);
const headers = ['Дата смены','Сотрудник','Таб. №','Норма смены','Первый вход','Последний выход','Часы без обеда','Статус / комментарий'];
const sourceHeaders = ['Основание учёта','Месячный график','Источник нормы','Источники входа и выхода'];
const reportTabs = [
  { id: 'plant-table', name: 'Подробные проходы', factory: false },
  { id: 'presence-table', name: 'Сводка PERCo', factory: true },
];

function makeReportSheet(tab, rows) {
  const totals = new Map();
  rows.forEach((row, index) => {
    const count = totals.get(row.employeeKey)?.count || 0;
    totals.set(row.employeeKey, { last:index, count:count + Number(row.attended) });
  });
  const lines = rows.flatMap((row, index) => {
    const { last, count } = totals.get(row.employeeKey);
    return index === last ? [{ row }, { row, count }] : [{ row }];
  });
  const totalText = count => `Отработано смен — ${count}`;
  renderTable(tab.id, headers, lines.map(({ row, count }) => {
    if (count !== undefined) {
      return `<tr class="employee-total"><td colspan="6">Итого за период · ${esc(row.name)} · № ${esc(row.id)}</td><td colspan="2">${totalText(count)}</td></tr>`;
    }
    const details = comments(row).map(text => `<span class="schedule-info">${esc(text)}</span>`).join('');
    return `<tr class="result-${row.level}">
      <td class="datecell">${esc(row.date)}</td>
      <td class="person">${esc(row.name)}<span class="sub">${esc(row.department)}</span></td>
      <td class="small-muted">${esc(row.id)}</td>
      <td class="plan-label" title="${esc(row.plan.normSource || row.planSource)}">${esc(row.plan.label)}<span class="sub">${esc(row.factSource)}</span></td>
      <td class="datecell" title="${esc(source(row.first))}"><b>${stamp(row.first?.ts)}</b></td>
      <td class="datecell" title="${esc(source(row.last))}">${stamp(row.last?.ts)}</td>
      <td class="num accent">${fmt(row.worked)}</td>
      <td class="schedule-cell"><span class="status-${row.level}">${esc(row.status)}</span>${details}</td>
    </tr>`;
  }));

  return {
    name: tab.name,
    headers: [...headers, ...sourceHeaders],
    rows: lines.map(({ row, count }) => {
      if (count !== undefined) return ['Итого за период', row.name, row.id, '', '', '', '', totalText(count), '', '', '', ''];
      return [
        row.date, row.name, row.id, row.plan.label, stamp(row.first?.ts), stamp(row.last?.ts), fmt(row.worked),
        [row.status, ...comments(row)].join('\n'), row.factSource, row.planSource, row.plan.normSource || '',
        [...new Set([source(row.first),source(row.last)].filter(Boolean))].join('\n'),
      ];
    }),
    columnWidths: [18, 30, 12, 27, 24, 24, 23, 74, 26, 43, 43, 49],
    rowStyles: lines.map(({ row, count }) => count === undefined ? colors[row.level].row : S.grayRow),
    cellStyles: lines.map(({ row, count }) => ({ 7: count === undefined ? colors[row.level].badge : S.header })),
  };
}

function recalculate() {
  const lastDate = $('to-date').max;
  if (lastDate && $('to-date').value > lastDate) $('to-date').value = lastDate;
  const report = buildShiftReport(rawEvents, schedule, presence, $('from-date').value, $('to-date').value);
  const rows = [...report.rows].sort(bySort);
  const summaryRows = rows.filter(row => row.accounting === 'factory');
  $('export-all').disabled = !rows.length;
  $('summary').innerHTML = [
    [new Set(rows.map(row => row.employeeKey)).size, 'Сотрудников'],
    [rows.length, 'Строк в отчёте'],
    [rows.filter(row => row.status === 'Не вышел на смену').length, 'Невыходов на смену'],
    [rows.filter(row => row.needsReview).length, 'Строк для ручного рассмотрения'],
  ].map(([value, label]) => `<div class="metric"><b>${value}</b><span>${label}</span></div>`).join('');
  exportSheets = reportTabs.map(tab => makeReportSheet(tab, tab.factory ? summaryRows : rows.filter(row => row.accounting !== 'factory')));
  exportSheets.push(makeGuideSheet());
}

function refresh(resetDates = false) {
  const range = reportCoverage(rawEvents, presence);
  $('workspace').hidden = !range && !schedule;
  $('clear-data').hidden = !eventFiles.length && !scheduleFiles.length && !presenceFiles.length;
  const fromInput = $('from-date'), toInput = $('to-date');
  if ($('workspace').hidden) {
    defaultStart = defaultEnd = '';
    fromInput.value = toInput.value = '';
    fromInput.max = toInput.max = '';
    exportSheets = [];
    $('export-all').disabled = true;
    for (const tab of reportTabs) renderTable(tab.id, headers, []);
    return;
  }
  const lastDate = range ? localDate(range.end) : '';
  fromInput.max = toInput.max = lastDate;
  const firstDate = range ? localDate(range.start) : '';
  let from = firstDate, to = lastDate;
  if (schedule && !range) {
    from = schedule.fromDate;
    to = schedule.toDate;
  } else if (schedule && from <= schedule.toDate && to >= schedule.fromDate) {
    if (from < schedule.fromDate) from = schedule.fromDate;
    if (to > schedule.toDate) to = schedule.toDate;
  }
  let selectedFrom = resetDates || !fromInput.value || fromInput.value === defaultStart ? from : fromInput.value;
  let selectedTo = resetDates || !toInput.value || toInput.value === defaultEnd ? to : toInput.value;
  if (lastDate && selectedTo > lastDate) selectedTo = lastDate;
  if (selectedFrom > selectedTo || (firstDate && selectedTo < firstDate)) {
    selectedFrom = from;
    selectedTo = to;
  }
  fromInput.value = selectedFrom;
  toInput.value = selectedTo;
  defaultStart = from;
  defaultEnd = to;
  recalculate();
}

function renderFileList(list, files) {
  if (!files.length) {
    list.textContent = 'Файлы не выбраны';
    list.removeAttribute('title');
    return;
  }
  list.title = files.map(file => file.name).join(' / ');
  list.innerHTML = `<ul class="file-items">${files.map((file, index) => {
    const name = esc(file.name);
    return `<li><span title="${name}">${name}</span><button type="button" class="file-remove" data-file-index="${index}" aria-label="Удалить файл ${name}" title="Удалить из расчёта">×</button></li>`;
  }).join('')}</ul>`;
}

function loadFiles({ inputId, labelId, type, message, current, parse, replace, resetDates }) {
  const input = $(inputId), list = $(labelId);
  const update = (files, reset) => {
    const notes = replace(files);
    renderFileList(list, files);
    refresh(reset);
    return notes;
  };
  input.addEventListener('change',async ()=>{
    const files = [...input.files];
    if (!files.length) return;
    const generation = uploadGeneration, added = [], errors = [];
    input.disabled = true;
    notify(message);
    try {
      for (const file of files) {
        try { added.push({ name:file.name, data:parse(await readWorkbook(file, type), file.name) }); }
        catch(error) { errors.push(`${file.name}: ${error.message}`); }
      }
      if (generation !== uploadGeneration) return;
      if (added.length) {
        errors.push(...update([...current(), ...added], resetDates));
      }
      notify(errors.join(' '));
    } catch(error) { notify(error.message); }
    finally {
      input.value = '';
      input.disabled = false;
    }
  });
  list.addEventListener('click', event => {
    const button = event.target.closest('button[data-file-index]');
    if (!button) return;
    const index = Number(button.dataset.fileIndex), files = current();
    const removed = files[index];
    if (!removed) return;
    try {
      const notes = update(files.filter((_, i) => i !== index), false);
      notify([`Удалён из расчёта файл «${removed.name}».`, ...notes].join(' '));
      const buttons = list.querySelectorAll('button[data-file-index]');
      (buttons[index] || buttons[buttons.length - 1] || input).focus();
    } catch(error) { notify(error.message); }
  });
}

loadFiles({
  inputId:'files', labelId:'file-list', type:'events', message:'Читаю проходы…', current:()=>eventFiles, parse:parseEvents,
  replace(updated) {
    rawEvents = updated.flatMap(file => file.data.events);
    eventFiles = updated;
    const invalid = updated.reduce((sum,file) => sum + file.data.rejected.length, 0);
    return invalid ? [`Некорректных строк — ${invalid}.`] : [];
  },
});
loadFiles({
  inputId:'schedule-file', labelId:'schedule-label', type:'schedule', message:'Читаю месячные графики…',
  current:()=>scheduleFiles, parse:parseSchedule, resetDates:true,
  replace(updated) {
    schedule = mergeSchedules(updated.map(file => file.data));
    scheduleFiles = updated;
    return schedule?.warnings.length ? [`Замечаний в графиках — ${schedule.warnings.length}. Подробности в строках отчёта.`] : [];
  },
});
loadFiles({
  inputId:'presence-file', labelId:'presence-label', type:'presence', message:'Читаю сводки…', current:()=>presenceFiles, parse:parsePresence,
  replace(updated) {
    presence = updated.length ? mergePresence(updated.map(file => file.data)) : null;
    presenceFiles = updated;
    return [];
  },
});
for (const id of ['calculate','sort']) $(id).addEventListener(id==='calculate'?'click':'change',()=>{try{recalculate();notify('');}catch(error){notify(error.message);}});
$('export-all').addEventListener('click',async()=>{try{recalculate();await downloadWorkbook(exportSheets,`PERCo_${$('from-date').value}_${$('to-date').value}.xlsx`);}catch(error){notify(`Не удалось создать Excel: ${error.message}`);}});
const tabs = [...document.querySelectorAll('.tab')];
function selectTab(tab) {
  for (const item of tabs) {
    const active = item === tab;
    item.classList.toggle('active', active);
    item.setAttribute('aria-selected', String(active));
    item.tabIndex = active ? 0 : -1;
    $(item.getAttribute('aria-controls')).hidden = !active;
  }
}
tabs.forEach((tab, index)=>{
  tab.addEventListener('click',()=>selectTab(tab));
  tab.addEventListener('keydown',event=>{
    const target = { ArrowLeft:(index-1+tabs.length)%tabs.length, ArrowRight:(index+1)%tabs.length, Home:0, End:tabs.length-1 }[event.key];
    if (target === undefined) return;
    event.preventDefault();
    selectTab(tabs[target]);
    tabs[target].focus();
  });
});
$('clear-data').addEventListener('click',()=>{
  if(!confirm('Удалить загруженные данные?'))return;
  uploadGeneration++;
  rawEvents=[];eventFiles=[];scheduleFiles=[];presenceFiles=[];schedule=null;presence=null;
  for (const id of ['file-list','schedule-label','presence-label']) {
    renderFileList($(id), []);
  }
  refresh();
  notify('Данные удалены.');
});
renderGuide();
refresh();
