import assert from 'node:assert/strict';
import {parseEvents,parseStamp,duration} from './dist/core.mjs';
import {parsePresence,mergePresence,parseSchedule,buildShiftReport,aggregateShops,reportCoverage} from './dist/plan.mjs';
const O='Неконтролируемая территория',H='Территория холдинга',W='Цех №2';
const header=['Фамилия','Имя','Отчество','Табельный номер','Должность','Подразделение','Дата','Вход','Выход','Присутствие','График работы'];
const p=(day,entry='',exit='',time='00:00',surname='Заводской',id='0002',dept='Участок')=>[surname,'Петр','Петрович',id,'Рабочий',dept,`${String(day).padStart(2,'0')}-11-2026`,entry,exit,time,'С 07:00 до 19:00'];
const input=[header,p(1,'18:50:00','','05:10'),p(1,'18:50:00','','05:10'),p(2,'18:55:00','07:10:00','12:15'),p(3,'','07:15:00','07:15'),p(4),p(5,'08:05:00','18:50:00','10:45'),p(6,'19:00:00','','05:00'),p(7,'','','08:00'),p(7,'06:00:00','20:00:00','14:00','Посторонний','999'),p(4,'06:00:00','20:00:00','14:00','Сменщик','998')];
input.rowSources=input.map((_,i)=>({sheetName:'Сводка',rowNumber:10+i}));
const presence=parsePresence(input,'summary.xlsx');
const person=presence.people.find(p=>p.id==='2');
assert.equal(person.events.length,7,'duplicate rows must not duplicate boundaries');
assert.equal(person.events[0].rowNumber,11);assert.equal(person.events[0].sheetName,'Сводка');
assert.equal(person.events.find(e=>e.ts===parseStamp('02-11-2026 07:10:00')).to,O,'morning exit stays on its calendar date');
assert.equal(person.events.find(e=>e.ts===parseStamp('02-11-2026 18:55:00')).from,O,'evening entry on the same row is a separate boundary');
const planRows=[['Ноябрь 2026'],['ФИО','Таб. №','1','2','3','4','5','6','7'],['Цехов И.И.','1','11','11','11','11','11','11','11'],['Заводской П.П.','2','11','11','в','11','11','11','11']];
planRows.cellStyles=[[],[],[],[{}, {},{fillColor:'808080'},{fillColor:'808080'},{fillColor:'FFFFFF'},{fillColor:'FFFFFF'},{fillColor:'FFFFFF'},{fillColor:'808080'},{fillColor:'FFFFFF'}]];
const plan=parseSchedule(planRows,'plan.xlsx');
const detailedHeader=['Фамилия','Имя','Отчество','Табельный номер','Дата','Выход из','Вход в','Подразделение'];
const readDetailed = rows => parseEvents([detailedHeader, ...rows.map(([ts,from,to])=>['Цехов','Иван','Иванович','1',ts,from,to,'Цех №2'])], 'detail.xlsx').events;
const detailed=readDetailed([
 ['01-11-2026 06:40:00',O,H],['01-11-2026 06:50:00',H,W],['01-11-2026 19:00:00',W,H],['01-11-2026 19:10:00',H,O],
 ['02-11-2026 06:40:00',O,H],['02-11-2026 06:50:00',H,W],['02-11-2026 19:00:00',W,H],['02-11-2026 19:10:00',H,O],
]);
const report=buildShiftReport(detailed,plan,presence,'2026-11-01','2026-11-30');
const factory=report.rows.filter(r=>r.id==='2'),shops=report.rows.filter(r=>r.id==='1');
assert(factory.length>0);
const unplanned = report.rows.filter(r => r.id === '999');
assert.equal(unplanned.length, 1, 'include actual marks for employees who appear only in the summary');
assert.equal(unplanned[0].accounting, 'factory');
assert.equal(unplanned[0].status, 'Был на работе');
assert(shops.every(r=>r.date<='2026-11-02'),'later summary data must not create future shop rows');
const first=factory.find(r=>r.date==='2026-11-01');
assert.equal(first.accounting,'factory');assert.equal(first.factSource,'Сводка PERCo');assert.equal(duration(first.span),'12:20');assert.equal(first.last.ts,parseStamp('02-11-2026 07:10:00'));assert.equal(first.level,'green');
assert.equal(duration(factory.find(r=>r.date==='2026-11-02').span),'12:20');
assert.equal(factory.find(r=>r.date==='2026-11-04').level,'red','known missing shift from summary is red');
const late=factory.find(r=>r.date==='2026-11-05');assert(late.comments.some(c=>c.includes('Поздний вход на завод на 65 мин')));assert(late.comments.some(c=>c.includes('Ранний выход с завода на 10 мин')));
const open=factory.find(r=>r.date==='2026-11-06');assert.equal(open.last,null);assert.equal(open.span,null,'never replace missing exit with midnight or reported calendar-day duration');
const positive=factory.find(r=>r.date==='2026-11-07');assert.equal(positive.level,'blue');assert(positive.comments.some(c=>c.includes('время присутствия')));
assert(factory.every(r=>!r.segments.length&&!r.shopGross&&!r.lunchShop),'summary boundaries must not create shop intervals or shop lunch');
assert(aggregateShops(report,'day').rows.every(r=>r.id==='1'));
assert.equal(reportCoverage(detailed,presence).end,parseStamp('07-11-2026 20:00:00'),'summary marks extend the report');
assert(buildShiftReport([],plan,presence,'2026-11-01','2026-11-30').rows.some(r=>r.id==='2'&&r.first),'summary plus monthly plan works without detailed passes');
const summaryOnly = buildShiftReport([],null,presence,'2026-11-01','2026-11-30').rows;
assert(summaryOnly.some(r=>r.id==='2' && r.first),'include summary marks with no monthly roster');
assert(!summaryOnly.some(r=>r.id==='2' && r.date==='2026-11-04'),'a blank K day with no assigned shift is not a no-show');
const overlap=parsePresence([header,...[p(1,'05:00','21:00','16:00','Цехов','1','Цех №2')].map(row=>{row[1]='Иван';row[2]='Иванович';return row;})]);
const unchanged=buildShiftReport(detailed,plan,overlap,'2026-11-01','2026-11-01').rows.find(r=>r.id==='1');
assert.equal(unchanged.first.ts,parseStamp('01-11-2026 06:50:00'));assert.equal(unchanged.accounting,'shop','detail wins for a person present in both files');
assert(!unchanged.comments.some(c=>c.includes('Проверьте табельные номера')));

const mismatchedPlan = parseSchedule([
  ...planRows.slice(0,2),
  ['Цехов И. И.','42','11'],
  ['Цехов И. П.','43','11'],
], 'plan.xlsx');
const numberRows = buildShiftReport(detailed,mismatchedPlan,overlap,'2026-11-01','2026-11-01').rows;
const plannedIdentity = numberRows.find(r=>r.id==='42');
const observedIdentity = numberRows.find(r=>r.id==='1');
for (const row of [plannedIdentity, observedIdentity]) {
  assert.equal(row.level,'blue','a number mismatch must flag both plan and fact, even with clear marks');
  assert(row.comments.some(c=>c.includes('в месячном графике — № 42') && c.includes('в выгрузках проходов — № 1')));
  assert(row.needsReview);
  assert(row.comments.includes('Нужно ручное рассмотрение.'));
}
assert.equal(plannedIdentity.status,'Недостаточно данных');
assert.equal(plannedIdentity.first,null,'a similar name must not receive another number’s timestamps');
assert.equal(observedIdentity.first.ts,unchanged.first.ts);
assert.equal(observedIdentity.last.ts,unchanged.last.ts);
assert(!numberRows.find(r=>r.id==='43').comments.some(c=>c.includes('Проверьте табельные номера')));

const otherNumber = parsePresence([header,['Цехов','Иван','Иванович','42',...p(1,'06:58','19:07').slice(4)]]);
const passConflict = buildShiftReport(detailed,null,otherNumber,'2026-11-01','2026-11-01').rows;
assert.equal(passConflict.length,2,'do not merge two different numbers across pass files');
assert(passConflict.every(row=>row.level==='blue' && row.needsReview &&
  row.comments.some(c=>c.includes('в подробных проходах — № 1, в сводке PERCo — № 42'))));
assert.deepEqual(passConflict.map(row=>duration(row.worked)).sort(),['11:09','11:10']);

const ambiguous=parsePresence([header,p(1,'06:00','19:00'),p(1,'06:00','19:00','13:00','Заводской','2','Другое подразделение')]);
const ambiguousRows=buildShiftReport([],plan,ambiguous,'2026-11-01','2026-11-01').rows.filter(r=>r.id==='2');
assert.equal(ambiguousRows.find(r=>r.factSource==='Только месячный график').level,'blue');
assert(ambiguousRows.every(r=>r.level==='blue'));
const invalid=parsePresence([header,p(1,'25:10','19:00')]);
assert(invalid.people[0].days['2026-11-01'][0].issues.length>0);
const fixedPresence = parsePresence([header, ...input.slice(1).map(row => [...row.slice(0,10), 'С 07:00 до 16:00'])], 'summary.xlsx');
const conflicted = buildShiftReport(detailed,plan,fixedPresence,'2026-11-01','2026-11-07').rows.find(r=>r.id==='2'&&r.date==='2026-11-04');
assert.equal(conflicted.level,'blue','conflicting norms require a review before a no-show is confirmed');
assert(conflicted.comments.some(c=>c.includes('07:00–19:00, 12 ч') && c.includes('07:00–16:00, 9 ч')));
assert(conflicted.comments.includes('Нужно ручное рассмотрение.'));
const transfers = parsePresence([header,p(1,'06:00','19:05','13:05','Заводской','2','Цех 1'),p(2,'06:00','19:05','13:05','Заводской','2','Цех 2')]);
const transferRows=buildShiftReport([],null,transfers,'2026-11-01','2026-11-02').rows;
assert.equal(transferRows.length,2);
assert.equal(new Set(transferRows.map(r=>r.employeeKey)).size,1,'non-overlapping department assignments use the same employee key');
const exitOnly = parsePresence([header,p(1,'','07:10','07:10')]);
const firstDay = buildShiftReport([],null,exitOnly,'2026-11-01','2026-11-01').rows[0];
assert.equal(firstDay.date,'2026-11-01');
assert.equal(firstDay.first,null);
assert(firstDay.last && firstDay.level==='red','keep the known exit, with a missing entry');
assert.equal(firstDay.shiftCount,0,'a morning exit alone does not start a new shift in the summary');
assert(firstDay.comments.some(c=>c.includes('В итог смен не включён')));

const rowForShopEmployee = (day, entry, exit) => {
  const row = p(day,entry,exit,'00:00','Цехов','1','Цех №2');
  return [row[0],'Иван','Иванович',...row.slice(3)];
};
const secondary = parsePresence([header,
  rowForShopEmployee(2,'05:00','21:00'),
  rowForShopEmployee(3,'06:57','19:12'),
  rowForShopEmployee(4,'06:45',''),
  rowForShopEmployee(5,'18:40',''),
  rowForShopEmployee(6,'','07:15'),
],'summary.xlsx');
const mixed = buildShiftReport(detailed,null,secondary,'2026-11-02','2026-11-06').rows;
assert(mixed.every(r=>r.accounting==='shop'),'gate fallback stays on the detailed sheet');
assert.equal(new Set(mixed.map(r=>r.employeeKey)).size,1);
assert.equal(mixed.filter(r=>r.date==='2026-11-02').length,1,'shop and factory data never produce a duplicate row');
assert.equal(mixed[0].first.ts,parseStamp('02-11-2026 06:50:00'),'prefer real shop boundaries when available');
const fallback = mixed.find(r=>r.date==='2026-11-03');
assert.equal(fallback.first.ts,parseStamp('03-11-2026 06:57:00'));
assert.equal(fallback.last.ts,parseStamp('03-11-2026 19:12:00'));
assert.equal(fallback.factSource,'Сводка PERCo · проходная');
assert.equal(fallback.status,'Был на работе');
assert.equal(fallback.level,'green','the hours are confirmed despite the missing monthly plan');
assert(fallback.needsReview && !fallback.shopGross);
assert.equal(mixed.find(r=>r.date==='2026-11-04').span,null,'do not use a later exit for a previous unclosed visit');
const overnightFallback=mixed.find(r=>r.date==='2026-11-05');
assert.equal(duration(overnightFallback.span),'12:35');
assert.equal(mixed.filter(r=>r.date==='2026-11-06').length,0,'morning exit belongs to the preceding night');

const detailedGateEvents = readDetailed([
  ['03-11-2026 06:55:00',O,'Гостевой'], ['03-11-2026 12:00:00',H,O],
  ['03-11-2026 12:30:00',O,H], ['03-11-2026 19:15:00',H,O],
  ['04-11-2026 18:55:00',O,H], ['05-11-2026 07:15:00',H,O],
  ['06-11-2026 06:55:00',O,H],
]);
const detailGateRows = buildShiftReport(detailedGateEvents,null,null,'2026-11-03','2026-11-06').rows;
assert.equal(detailGateRows.length,3);
const [territoryDay, territoryNight, openTerritory] = detailGateRows;
assert.equal(territoryDay.status,'Выходил с завода');
assert.equal(territoryDay.accounting,'shop','keep the original employee sheet');
assert.equal(territoryDay.factSource,'Подробные проходы · проходная');
assert.equal(territoryDay.first.fileName,'detail.xlsx');
assert.equal(duration(territoryDay.span),'12:20');
assert.equal(duration(territoryDay.gaps[0]),'0:30');
assert.equal(duration(territoryDay.worked),'10:50','a confirmed factory exit is excluded when calculating hours from the gate');
assert.equal(territoryDay.shopGross,0);
assert(territoryDay.needsReview && territoryDay.comments.some(c=>c.includes('из подробной выгрузки')));
const dayOffPlan = parseSchedule([['Ноябрь 2026'],['ФИО','Таб. №','3'],['Цехов И.И.','1','в']]);
const offScheduleGate = buildShiftReport([detailedGateEvents[0],detailedGateEvents[3]],dayOffPlan,null,'2026-11-03','2026-11-03').rows[0];
assert.equal(offScheduleGate.status,'Вышел вне графика');
assert.equal(offScheduleGate.level,'amber');
assert(offScheduleGate.comments.some(c=>c.includes('выходной')));
assert.equal(offScheduleGate.first.ts,territoryDay.first.ts);
assert.equal(territoryNight.date,'2026-11-04');
assert.equal(territoryNight.last.ts,parseStamp('05-11-2026 07:15:00'));
assert.equal(openTerritory.status,'Неполные отметки');
assert.equal(openTerritory.level,'red');
assert.equal(openTerritory.last,null);
assert.equal(openTerritory.span,null);

const transportEvents = readDetailed([
  ['01-11-2026 19:10:52',O,'Автобус 5'], ['01-11-2026 19:10:53',O,'Автобус 5'],
  ['02-11-2026 05:12:49',O,'Higer 1'], ['02-11-2026 06:12:49','Youtong 2',O],
]);
const transportRows = buildShiftReport([...detailed,...transportEvents],null,null,'2026-11-01','2026-11-02').rows;
assert.equal(transportRows.length,2,'bus passes must not open another shift');
const [firstShopShift, secondShopShift] = transportRows;
assert.equal(firstShopShift.date,'2026-11-01');
assert.equal(firstShopShift.last.ts,parseStamp('01-11-2026 19:00:00'));
assert.equal(secondShopShift.date,'2026-11-02');
assert.equal(secondShopShift.first.ts,parseStamp('02-11-2026 06:50:00'));
assert.equal(secondShopShift.factSource,'Подробные проходы');
assert.equal(buildShiftReport(transportEvents,null,null,'2026-11-01','2026-11-02').rows.length,0,'bus passes alone do not prove attendance');

const isolatedDetailedExit = buildShiftReport(readDetailed([['05-11-2026 07:15:00',H,O]]),null,null,'2026-11-05','2026-11-05').rows[0];
assert.equal(isolatedDetailedExit.status,'Неполные отметки');
assert.equal(isolatedDetailedExit.level,'red');
assert.equal(isolatedDetailedExit.first,null);
assert.equal(isolatedDetailedExit.span,null);
assert.equal(isolatedDetailedExit.shiftCount,0);
const firstOfMonth = readDetailed([
  ['01-11-2026 07:00:00',W,H],['01-11-2026 07:12:00','Гостевой',O],
  ['03-11-2026 06:45:00',O,H],['03-11-2026 19:12:00',H,O],
]);
const monthRows = buildShiftReport(firstOfMonth,null,null,'2026-11-01','2026-11-03').rows;
assert.deepEqual(monthRows.map(row=>row.shiftCount),[0,1]);
const crossingMonth = readDetailed([['30-11-2026 18:35:00',O,H],['01-12-2026 07:12:00',H,O]]);
assert.deepEqual(buildShiftReport(crossingMonth,null,null,'2026-11-30','2026-11-30').rows.map(r=>[r.date,r.shiftCount]),[['2026-11-30',1]]);
assert.equal(buildShiftReport(crossingMonth,null,null,'2026-12-01','2026-12-01').rows.length,0);
const afterMidnight = readDetailed([['01-12-2026 00:17:00',O,H],['01-12-2026 07:12:00',H,O]]);
assert.deepEqual(buildShiftReport(afterMidnight,null,null,'2026-11-30','2026-12-01').rows.map(r=>[r.date,r.shiftCount]),[['2026-12-01',1]]);
const shortGateVisit=readDetailed([['01-11-2026 13:20:42',O,'Гостевой'],['01-11-2026 15:51:18','Гостевой',O]]);
const shortGateRow=buildShiftReport(shortGateVisit,null,null,'2026-11-01','2026-11-01').rows[0];
assert.deepEqual([shortGateRow.shiftCount,duration(shortGateRow.worked)],[1,'1:31']);
const afterWorkBus=readDetailed([
  ['03-11-2026 06:11:00',O,'Гостевой'],['03-11-2026 19:14:00',H,O],
  ['03-11-2026 19:15:00',O,'Р123КН-Маршрут'],
]);
const busCopy=parsePresence([header,rowForShopEmployee(3,'19:15','')]);
for (const other of [null,busCopy]) {
  const rows=buildShiftReport(afterWorkBus,null,other,'2026-11-03','2026-11-03').rows;
  assert.equal(rows.length,1);
  assert.equal(rows[0].shiftCount,1);
  assert.equal(rows[0].last.ts,afterWorkBus[1].ts);
}
assert.equal(busCopy.people[0].events.length,1,'recalculation must not mutate the source file');
const unfamiliar = readDetailed([['03-11-2026 07:00:00',O,'Новая проходная'],['03-11-2026 19:00:00','Новая проходная',O]]);
const unknownSummary=parsePresence([header,rowForShopEmployee(3,'07:00','19:00')]);
for(const other of [null, unknownSummary]){
  const {rows}=buildShiftReport(unfamiliar,null,other,'2026-11-03','2026-11-03');
  assert.equal(rows.length,1);
  assert.deepEqual([rows[0].shiftCount,rows[0].worked,rows[0].level,rows[0].needsReview],[0,null,'blue',true]);
  assert(rows[0].comments.some(c=>c.includes('Новая проходная')&&c.includes('строка 2')));
}
const alongside=buildShiftReport([...afterWorkBus,...unfamiliar],null,null,'2026-11-03','2026-11-03').rows;
assert.equal(alongside.length,1);
assert.deepEqual([alongside[0].shiftCount,alongside[0].level,alongside[0].last.ts],[1,'blue',afterWorkBus[1].ts]);

const partialSummary = parsePresence([header,rowForShopEmployee(3,'06:55','')],'summary.xlsx');
const completeGate = buildShiftReport(detailedGateEvents,null,partialSummary,'2026-11-03','2026-11-03').rows[0];
assert.equal(completeGate.factSource,'Подробные проходы · проходная');
assert.equal(completeGate.last.ts,territoryDay.last.ts,'a complete detailed visit wins over a partial summary');
const partialShop = buildShiftReport(readDetailed([
  ['03-11-2026 06:55:00',O,H], ['03-11-2026 07:01:00',H,W], ['03-11-2026 19:15:00',H,O],
]),null,partialSummary,'2026-11-03','2026-11-03').rows[0];
assert.equal(partialShop.first.ts,parseStamp('03-11-2026 06:55:00'));
assert.equal(partialShop.last.ts,parseStamp('03-11-2026 19:15:00'));
assert.equal(duration(partialShop.worked),'11:20');
assert.equal(partialShop.factSource,'Подробные проходы · проходная');
assert(partialShop.comments.some(c=>c.includes('Отмечен вход в цех в 07:01')));

const batches = mergePresence([
  parsePresence([header,rowForShopEmployee(3,'06:55','19:15'),rowForShopEmployee(4,'18:40','')],'first.xlsx'),
  parsePresence([header,rowForShopEmployee(5,'','07:10')],'second.xlsx'),
  parsePresence([header,rowForShopEmployee(3,'06:55','19:15'),rowForShopEmployee(6,'06:45','19:10')],'third.xlsx'),
]);
assert.equal(batches.people.length,1);
assert.equal(batches.people[0].events.length,6,'overlapping files must not create duplicate gate events');
const incompleteShop = readDetailed([
  ['03-11-2026 18:52:00',W,H], // Missing shop entrance.
  ['04-11-2026 18:55:00',H,W], // Missing shop exit on a night split over two files.
  ['06-11-2026 06:50:00',H,W], ['06-11-2026 19:00:00',W,H],
]);
const fromBatches = buildShiftReport(incompleteShop,null,batches,'2026-11-03','2026-11-06').rows;
assert.equal(fromBatches.length,3,'show one row per actual shift');
assert.equal(fromBatches[0].factSource,'Сводка PERCo · проходная');
assert.equal(duration(fromBatches[0].worked),'11:20');
assert(fromBatches[0].comments.some(c=>c.includes('Отмечен выход из цеха в 18:52')));
assert.equal(duration(fromBatches[1].worked),'11:30');
assert.equal(fromBatches[1].last.fileName,'second.xlsx');
assert.equal(fromBatches[2].factSource,'Подробные проходы');
assert.equal(duration(fromBatches[2].worked),'11:10','the complete shop pair has priority');

const incompatibleGate = buildShiftReport(readDetailed([['03-11-2026 20:10:00',H,W]]),null,batches,'2026-11-03','2026-11-03').rows;
const lateShop = incompatibleGate.find(row=>row.first?.ts===parseStamp('03-11-2026 20:10:00'));
assert(lateShop && lateShop.last===null && lateShop.worked===null,'do not attach an incompatible gate exit to a shop entrance');

const summaryGap = parsePresence([header,p(1,'07:00','19:15'),p(2),p(3,'07:00','19:15')],'summary-gap.xlsx');
const gapRow=buildShiftReport([],plan,summaryGap,'2026-11-02','2026-11-02').rows.find(r=>r.id==='2');
assert.equal(gapRow.status,'Недостаточно данных');
assert(gapRow.comments.some(c=>c.includes('нет ни одной отметки за 02.11.2026')));
assert(gapRow.needsReview);

const scheduledDay = parseSchedule([['Ноябрь 2026'],['ФИО','Таб. №','3'],['Цехов И.И.','1','11']]);
const middayExit = readDetailed([
  ['03-11-2026 07:00:00',O,H], ['03-11-2026 13:00:00',H,O],
  ['03-11-2026 15:00:00',O,H], ['03-11-2026 19:00:00',H,O],
]);
const shopMiddayExit = readDetailed([
  ['03-11-2026 07:00:00',H,W], ['03-11-2026 12:58:00',W,H],
  ['03-11-2026 15:02:00',H,W], ['03-11-2026 19:00:00',W,H],
]);
const wholeDaySummary = parsePresence([header,rowForShopEmployee(3,'07:00','19:00')],'whole.xlsx');
const overlappingSummary = parsePresence([header,rowForShopEmployee(3,'13:01','14:59')],'overlap.xlsx');
for (const [actual, summary] of [
  [middayExit, wholeDaySummary], [middayExit.slice(1,3), wholeDaySummary],
  [[...middayExit,...shopMiddayExit], overlappingSummary],
]) {
  const { rows } = buildShiftReport(actual,scheduledDay,summary,'2026-11-03','2026-11-03');
  assert.equal(rows.length,1,'an overlapping report must not create another shift');
  assert.equal(rows[0].level,'red');
  assert.equal(rows[0].status,'Выходил с завода');
  assert.equal(duration(rows[0].worked),'9:00');
  assert.deepEqual(rows[0].gaps.map(duration),['2:00']);
}
const eveningReturn = readDetailed([
  ['03-11-2026 07:00:00',O,H], ['03-11-2026 14:30:00',H,O],
  ['03-11-2026 16:30:00',O,H], ['03-11-2026 19:00:00',H,O],
]);
const eveningRows = buildShiftReport(eveningReturn,scheduledDay,wholeDaySummary,'2026-11-03','2026-11-03').rows;
assert.equal(eveningRows.length,1,'returning before the day shift ends is not a second night shift');
assert.equal(duration(eveningRows[0].worked),'9:00');
const normalFactory = buildShiftReport(middayExit.filter((_,index)=>index===0 || index===3),scheduledDay,wholeDaySummary,'2026-11-03','2026-11-03').rows[0];
assert.equal(normalFactory.level,'green');
assert(normalFactory.comments.some(comment=>comment.includes('Показано время проходной')));

const mixedShopEntry = ['03-11-2026 07:04:00',H,W];
const mixedGateExit = ['03-11-2026 19:03:00',H,O];
const incompleteGateSummary = parsePresence([header,rowForShopEmployee(3,'','19:03')],'partial-summary.xlsx');
for (const [marks, source] of [[readDetailed([mixedShopEntry,mixedGateExit]),null],[readDetailed([mixedShopEntry]),incompleteGateSummary]]) {
  const { rows }=buildShiftReport(marks,scheduledDay,source,'2026-11-03','2026-11-03');
  assert.equal(rows.length,1);
  assert.equal(rows[0].level,'green');
  assert.equal(rows[0].status,'Был на работе');
  assert.equal(rows[0].worked,null);
  assert(rows[0].comments.some(c=>c.includes('отметками в цехе (07:04) и на проходной (19:03)')));
}
const oneShopMark = buildShiftReport(readDetailed([mixedShopEntry]),scheduledDay,null,'2026-11-03','2026-11-03').rows[0];
assert.equal(oneShopMark.level,'red');
assert.equal(oneShopMark.worked,null);
const mixedShopExit = ['03-11-2026 18:59:00',W,H];
const mixedGateEntry = ['03-11-2026 06:55:00',O,H];
for (const [marks, source, level, comment] of [
  [[mixedGateEntry,mixedShopExit],null,'green',/Присутствие подтверждено/],
  [[mixedShopExit],partialSummary,'green',/Присутствие подтверждено/],
  [[mixedShopEntry],partialSummary,'red',/Два входа без выхода/],
  [[mixedShopExit,mixedGateExit],null,'red',/Два выхода без входа/],
  [[mixedShopExit],incompleteGateSummary,'red',/Два выхода без входа/],
  [[mixedGateEntry,['03-11-2026 07:01:00',O,H],mixedShopExit],null,'red',/однозначно определить/],
  [[mixedShopEntry,['03-11-2026 07:04:00',H,O]],null,'red',/последовательность/],
  [[mixedShopEntry,['03-11-2026 07:07:00',H,W]],null,'red',/нет отметки «выход из цеха»/],
]) {
  const { rows }=buildShiftReport(readDetailed(marks),scheduledDay,source,'2026-11-03','2026-11-03');
  assert.equal(rows.length,1);
  assert.equal(rows[0].level,level);
  assert.equal(rows[0].worked,null);
  assert(rows[0].comments.some(c=>comment.test(c)), rows[0].comments.join(' '));
  assert(rows[0].needsReview);
}

const fullDaySummary = parsePresence([header,
  rowForShopEmployee(3,'07:00',''),rowForShopEmployee(4,'','07:00'),
].map((row,i)=>i===0 ? row : row.map((value,j)=>j===10 ? 'С 07:00 до 07:00' : value)),'duty.xlsx');
const gateDay = readDetailed([
  ['03-11-2026 07:00:00',O,H], ['03-11-2026 18:00:00',H,O],
  ['03-11-2026 20:00:00',O,H], ['04-11-2026 07:00:00',H,O],
]);
const innerShop = readDetailed([['03-11-2026 08:00:00',H,W],['03-11-2026 17:00:00',W,H]]);
const dutyCases = [
  { events:[], presence:fullDaySummary, expected:'22:00' },
  { events:gateDay, presence:fullDaySummary, expected:'20:00' },
  { events:gateDay.slice(1,3), presence:fullDaySummary, expected:'20:00' },
  { events:readDetailed([['04-11-2026 07:00:00',W,H]]), presence:fullDaySummary, expected:'22:00' },
  { events:[...gateDay,...innerShop], presence:null, expected:'20:00' },
];
for (const { events, presence, expected } of dutyCases) {
  const { rows }=buildShiftReport(events,null,presence,'2026-11-03','2026-11-04');
  assert.equal(rows.length,1,'count one daily shift from its start date');
  assert.equal(rows[0].date,'2026-11-03');
  assert.equal(rows[0].level,'amber');
  assert.equal(rows[0].status,'Суточная смена');
  assert.equal(rows[0].shiftCount,2);
  assert.equal(duration(rows[0].worked),expected);
  assert.deepEqual(rows[0].gaps.map(duration),expected==='20:00' ? ['2:00'] : []);
  assert(!rows[0].comments.some(comment=>comment.includes('Время начала и конца совпадает')));
}
const splitNight = readDetailed([
  ['01-11-2026 07:05:53',H,W],['01-11-2026 07:05:59',W,H],['01-11-2026 07:23:26','Гостевой',O],
  ['01-11-2026 18:21:26',O,H],['01-11-2026 18:36:45',H,W],
  ['02-11-2026 07:04:01',W,H],['02-11-2026 07:16:45',H,O],
]);
const splitSummary=parsePresence([header,rowForShopEmployee(1,'18:21:26','07:23:26'),rowForShopEmployee(2,'','07:16:45')]);
for(const other of [null,splitSummary]){
  const { rows }=buildShiftReport(splitNight,null,other,'2026-11-01','2026-11-02');
  assert.equal(rows.length,1);
  assert.deepEqual([rows[0].level,rows[0].shiftCount,rows[0].daily,rows[0].first.ts,duration(rows[0].worked)],['blue',1,false,splitNight[4].ts,'11:27']);
  assert(rows[0].comments.some(c=>c.includes('07:23')&&c.includes('18:21')&&c.includes('10 ч 58 мин')));
  assert(rows[0].needsReview);
}
console.log('Summary attendance checks passed: both sources, roster scope, overnight boundaries, duplicates, priority, source cutoff, missing/invalid marks and no invented shop time.');
