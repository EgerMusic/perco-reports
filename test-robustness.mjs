import assert from 'node:assert/strict';
import {parseEvents,parseStamp,duration,normalizeId} from './dist/core.mjs';
import {parseSchedule,mergeSchedules,parsePresence,buildShiftReport,aggregateShops} from './dist/plan.mjs';
const O='Неконтролируемая территория',H='Территория холдинга',W='Цех №2';
const headers=['Фамилия','Имя','Отчество','Табельный номер','Дата','Выход из','Вход в','Подразделение'];
const event=(ts,from,to)=>['Тест','Иван','Иванович','1',ts,from,to,'Цех №2'];
function plan(codes=['11'],colors=['FFFFFF'],title='Ноябрь 2026',days=['1']){
  const rows=[[title],['ФИО','Таб. №',...days],['Тест И.И.','1',...codes]];
  rows.cellStyles=[[],[],[{}, {},...colors.map(fillColor=>({fillColor}))]];
  return parseSchedule(rows,'plan.xlsx');
}
const presence=template=>parsePresence([['Фамилия','Имя','Отчество','Табельный номер','Подразделение','Дата','График работы'],['Тест','Иван','Иванович','1','Цех №2','01-11-2026',template]]);
const ev=rows=>parseEvents([headers,...rows],'events.xlsx').events;
const double=ev([event('01-11-2026 06:40:00',O,H),event('01-11-2026 06:50:00',H,W),event('01-11-2026 18:30:00',W,H),event('01-11-2026 18:35:00',H,O),event('01-11-2026 18:45:00',O,H),event('01-11-2026 18:50:00',H,W),event('02-11-2026 07:35:00',W,H),event('02-11-2026 07:40:00',H,O)]);
let r=buildShiftReport(double,plan(),presence('С 07:00 до 19:00'),'2026-11-01','2026-11-01');
assert.equal(r.rows.length,2,'two visits outside the morning-to-morning duty window stay separate');
assert.deepEqual(r.rows.map(x=>[x.status,x.level]),[['Ранний уход','red'],['Вышел в свою смену','green']]);
assert.equal(duration(aggregateShops(r,'month').rows[0].lunchShop),'2:00');
const consecutive=ev([event('01-11-2026 18:40:00',O,H),event('01-11-2026 18:50:00',H,W),event('02-11-2026 06:30:00',W,H),event('02-11-2026 06:35:00',H,O),event('02-11-2026 06:45:00',O,H),event('02-11-2026 06:50:00',H,W),event('02-11-2026 19:00:00',W,H),event('02-11-2026 19:15:00',H,O)]);
r=buildShiftReport(consecutive,plan(['11','11'],['808080','FFFFFF'],'Ноябрь 2026',['1','2']),presence('С 07:00 до 19:00'),'2026-11-01','2026-11-02');
assert.equal(r.rows.filter(x=>x.observed).length,2,'night shift followed by day shift must not merge');
assert.equal(duration(r.rows[1].span),'12:10');
const unknown=buildShiftReport(double.slice(0,4),plan(['непонятно']),presence('С 07:00 до 19:00'),'2026-11-01','2026-11-01').rows[0];
assert.notEqual(unknown.status,'Выход вне графика','unknown plan code must not mean day off');
assert(unknown.comments.some(c=>c.includes('«непонятно»') && c.includes('была ли назначена смена')));
assert(unknown.comments.includes('Нужно ручное рассмотрение.'));
assert(Number.isNaN(parseStamp('01-11-2026 07:65:00')),'invalid clock must not roll forward silently');
assert.equal(normalizeId('00А1'),'00А1','alphanumeric employee IDs must preserve significant leading zeroes');
const padded=headers.map(h=>' '+h+' '), paddedEvents=parseEvents([padded,event('01-11-2026 07:00:00',H,W)]).events;
assert.equal(paddedEvents.length,1,'trim header whitespace consistently');
assert.equal(plan(['11'],['FFFFFF'],'Декабрь 2027',['31']).people[0].days['2027-12-31'].code,'11');
assert.equal(Object.keys(plan(['11','11'],['FFFFFF','FFFFFF'],'Февраль 2028',['28','29']).people[0].days).length,2);
assert.equal(Object.keys(plan(['11','11'],['FFFFFF','FFFFFF'],'Февраль 2027',['28','29']).people[0].days).length,1);
const duplicate = [
  ['Ноябрь 2026'], [' Ф.И.О. ','Табельный номер','1'], ['Тест И.И.','1','11'],
  [, 'ФИО','табельный  номер','1'], [, 'Тест И.И.','1','11'],
];
const repeated = parseSchedule(duplicate, 'duplicate.xlsx');
assert.equal(repeated.people.length,1,'merge repeated employee rows with the same shift');
assert(repeated.warnings.some(warning=>/строка 3.*строка 5/.test(warning)));
assert.equal(repeated.people[0].days['2026-11-01'].code,'11');
const repeatedReport = buildShiftReport(double.slice(0,4),mergeSchedules([repeated]),null,'2026-11-01','2026-11-01').rows;
assert.equal(repeatedReport.length,1);
assert(repeatedReport[0].comments.some(comment=>comment.includes('Повтор сотрудника')));
assert(repeatedReport[0].comments.includes('Нужно ручное рассмотрение.'));
assert.equal(duration(repeatedReport[0].worked),'10:40','the duplicate roster must not remove confirmed hours');

const sharedNumber = mergeSchedules([parseSchedule([
  ['Ноябрь 2026'], ['ФИО','Табельный номер','1'], ['Тест И.И.','001','11'], ['Дубов В.В.','1','11'],
], 'shared-number.xlsx')]);
assert.equal(sharedNumber.people.length,2);
assert.equal(sharedNumber.warnings.length,1);
assert(sharedNumber.warnings[0].includes('№ 1'));
assert.match(sharedNumber.warnings[0],/Тест И\.И\..*строка 3.*Дубов В\.В\..*строка 4/);
assert(sharedNumber.people.every(person => person.conflict === sharedNumber.warnings[0]));
const withSharedNumber = buildShiftReport(double.slice(0,4),sharedNumber,null,'2026-11-01','2026-11-01').rows;
assert(withSharedNumber.every(row=>row.level==='blue' && row.needsReview));
assert.equal(duration(withSharedNumber.find(row=>row.first).worked),'10:40');

const unnamedRoster = [[],[],[],[],[],[],['График работы на Ноябрь 2026 года'],
  ['№ п/п','Ф.И.О.','Дата и график работы'], ['','Выработка','Должн','1','2','3'],
  ['7','Тест Иван Иванович','Слесарь','11','11','В'], ['8','Дубов В.В.','Мастер','11','','В'],
  ['','Ответственный за участок', '', 'Подпись'], ['График работы на Сентябрь 2026 года'],
  ['№ п/п','Ф.И.О.','Дата и график работы'], ['', '', '', '1','2','3']];
unnamedRoster.cellStyles = [[{error:'Ошибка Excel #NAME? в ячейке A1.'}]];
const unnamedPlan = parseSchedule(unnamedRoster,'график без номеров.xlsx');
assert.equal(unnamedPlan.people.length,2);
assert(unnamedPlan.people.every(person=>person.id===''));
assert.throws(()=>parseSchedule([...unnamedRoster,['1','Дубов В.В.','Мастер','11','11','В']]),/несколько заполненных месяцев/);
const byFullName = buildShiftReport(double.slice(0,4),unnamedPlan,null,'2026-11-01','2026-11-01').rows.find(row=>row.id==='1');
assert(byFullName.comments.some(c=>c.includes('по совпавшему полному ФИО')));
assert.equal(byFullName.level,'green');
const namesakes = [...double.slice(0,4), ...ev([event('01-11-2026 06:59:00',H,W),event('01-11-2026 19:00:00',W,H)].map(row=>{row[3]='2';return row;}))];
const ambiguousName = buildShiftReport(namesakes,unnamedPlan,null,'2026-11-01','2026-11-01').rows.filter(row=>row.name==='Тест Иван Иванович');
assert.equal(ambiguousName.length,3);
assert(ambiguousName.every(row=>row.level==='blue' && row.comments.some(c=>c.includes('№ 1, № 2'))));
unnamedRoster.cellStyles[9] = [null,null,null,{error:'Ошибка Excel #VALUE! в ячейке D10.'}];
assert.throws(()=>parseSchedule(unnamedRoster),/D10/);

const disputed = parseSchedule([...duplicate.slice(0,-1),[, 'Тест И.И.','1','от']], 'disputed.xlsx');
const combined = mergeSchedules([disputed,plan()]);
const disputedRow = buildShiftReport(double.slice(0,4),combined,null,'2026-11-01','2026-11-01').rows[0];
assert.equal(disputedRow.plan.label,'Расхождение графиков');
assert(disputedRow.comments.some(comment=>comment.includes('«11»') && comment.includes('«от»')));
assert.equal(disputedRow.needsReview,true);
assert.notEqual(disputedRow.level,'red','a duplicate with a disputed shift cannot confirm a schedule deviation');
const separated=[...parseEvents([headers,...[event('01-11-2026 06:40:00',O,H),event('01-11-2026 06:50:00',H,W),event('01-11-2026 19:00:00',W,H),event('01-11-2026 19:15:00',H,O)]],'part1.xlsx').events,...parseEvents([headers,...[event('03-11-2026 06:40:00',O,H),event('03-11-2026 06:50:00',H,W),event('03-11-2026 19:00:00',W,H),event('03-11-2026 19:15:00',H,O)]],'part3.xlsx').events];
const uncovered=buildShiftReport(separated,plan(['11'],['FFFFFF'],'Ноябрь 2026',['2']),presence('С 07:00 до 19:00'),'2026-11-02','2026-11-02').rows[0];
assert.equal(uncovered.status,'Недостаточно данных','a gap between uploaded files must not become absence');
const unknownWithoutMarks=buildShiftReport(separated,plan(['б'],['FFFFFF'],'Ноябрь 2026',['2']),null,'2026-11-02','2026-11-02').rows[0];
assert.equal(unknownWithoutMarks.level,'blue','unknown code without passes still needs a row');
assert(unknownWithoutMarks.comments.some(c=>c.includes('«б»') && c.includes('не распознано')));
assert(unknownWithoutMarks.comments.includes('Нужно ручное рассмотрение.'));
console.log('Robustness checks passed: separate shifts, unknown codes, invalid timestamps, trimmed headers, new month/year, leap dates, duplicate roster rows.');
