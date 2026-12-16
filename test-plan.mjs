import assert from 'node:assert/strict';
import { parseEvents, duration } from './dist/core.mjs';
import { parseSchedule, mergeSchedules, parsePresence, buildShiftReport, aggregateShops, shortName } from './dist/plan.mjs';

const headers = ['Фамилия','Имя','Отчество','Табельный номер','Дата','Выход из','Вход в','Подразделение'];
const O='Неконтролируемая территория', H='Территория холдинга', W='Цех №2';
const event = (ts,from,to,id='0001',surname='Тест',dept='Цех №2') => [surname,'Иван','Иванович',id,ts,from,to,dept];
const events = rows => parseEvents([headers,...rows]).events;
function schedule(code='11',color='FFFFFF',dates=['1'],month='ноябрь 2026') {
  const rows=[[month],['ФИО','Таб. №',...dates],['Тест И.И.','1',...dates.map(()=>code)]];
  rows.cellStyles=[[],[],[{}, {},...dates.map(()=>({fillColor:color}))]];
  return parseSchedule(rows,'plan.xlsx');
}
function presence(template, surname='Тест',dept='Цех №2') {
  return parsePresence([['Фамилия','Имя','Отчество','Табельный номер','Подразделение','Дата','График работы'],[surname,'Иван','Иванович','1',dept,'01-11-2026',template]],'presence.xlsx');
}
const complete=events([
  event('01-11-2026 06:30:00',O,H),event('01-11-2026 07:05:00',H,W),event('01-11-2026 18:55:00',W,H),event('01-11-2026 19:20:00',H,O),
]);
let r=buildShiftReport(complete,schedule(),presence('С 07:00 до 19:00'),'2026-11-01','2026-11-01').rows[0];
assert.equal(duration(r.span),'11:50');
assert.equal(r.level,'red');
assert.equal(r.status,'Поздний вход и ранний уход');
assert(r.comments.includes('Поздний вход в цех на 5 мин. По графику 07:00, по отметке 07:05.'));
assert(r.comments.includes('Ранний выход из цеха на 5 мин. По графику 19:00, по отметке 18:55.'));
assert.equal(duration(r.lunchShop),'1:00');

const night=events([event('30-11-2026 18:30:00',O,H),event('30-11-2026 18:50:00',H,W),event('01-12-2026 07:00:16',W,H),event('01-12-2026 07:20:00',H,O)]);
r=buildShiftReport(night,schedule('11','808080',['30']),presence('С 07:00 до 19:00'),'2026-11-01','2026-11-30').rows[0];
assert.equal(r.date,'2026-11-30');assert.equal(r.status,'Вышел в свою смену');assert.equal(duration(r.span),'12:10');
assert.equal(buildShiftReport(night,schedule('11','808080',['30']),null,'2026-12-01','2026-12-31').rows.length,0);

const reentries=events([event('01-11-2026 06:40:00',O,H),event('01-11-2026 06:50:00',H,W),event('01-11-2026 12:00:00',W,H),event('01-11-2026 12:10:00',H,O),event('01-11-2026 13:10:00',O,H),event('01-11-2026 13:20:00',H,W),event('01-11-2026 19:00:00',W,H),event('01-11-2026 19:10:00',H,O)]);
let report=buildShiftReport(reentries,schedule(),presence('С 07:00 до 19:00'),'2026-11-01','2026-11-01');
r=report.rows[0];assert.equal(report.rows.length,1);assert.equal(duration(r.span),'12:10');assert.equal(duration(r.shopGross),'10:50');assert.equal(duration(r.lunchShop),'1:00');assert.equal(duration(r.gaps[0]),'1:00');
assert.equal(duration(r.worked),'10:10','subtract an absence inside the shop span as well as lunch');
assert.equal(duration(aggregateShops(report,'month').rows[0].lunchShop),'1:00');
const beforeShop = [...events([event('01-11-2026 06:10:00',O,H),event('01-11-2026 06:15:00',H,O)]),...complete];
r=buildShiftReport(beforeShop,schedule(),null,'2026-11-01','2026-11-01').rows[0];
assert.equal(duration(r.gaps[0]),'0:15');
assert.equal(duration(r.worked),'10:50','an absence before entering the shop is already outside the time span');

const missingGateExit = [...complete.slice(0,3),...events([event('02-11-2026 06:30:00',O,H)])];
r=buildShiftReport(missingGateExit,schedule(),null,'2026-11-01','2026-11-01').rows[0];
assert.equal(duration(r.worked),'10:50','an unclosed factory visit does not discard a complete shop pair');
assert.equal(r.level,'red','a complete shop pair still proves the known timing deviations');
assert(r.comments.some(c=>c.includes('нет отметки выхода с завода')));
assert(r.needsReview);

const partial=complete.slice(0,2);
r=buildShiftReport(partial,schedule(),presence('С 07:00 до 19:00'),'2026-11-01','2026-11-01').rows[0];
assert.equal(r.last,null);assert(!r.comments.some(c=>c.startsWith('Ранний выход')));assert(r.comments.some(c=>c.includes('нет отметки «выход из цеха»')));

r=buildShiftReport(complete,schedule('11','808080'),presence('С 07:00 до 16:00'),'2026-11-01','2026-11-01').rows[0];
assert.equal(new Date(r.plan.start).getHours(),7);assert.equal(new Date(r.plan.end).getHours(),16);assert(r.comments.some(c=>c.includes('12 ч с обедом') && c.includes('07:00–16:00, 9 ч')));
assert.equal(r.level,'green','the complete shop pair confirms attendance despite conflicting norms');
assert.equal(r.status,'Был на работе');
assert(!r.comments.some(c=>c.startsWith('Поздний вход') || c.startsWith('Ранний выход')),'conflicting shift hours require manual review');
r=buildShiftReport(complete,schedule('8'),presence('С 08:00 до 17:00'),'2026-11-01','2026-11-01').rows[0];
assert.equal(new Date(r.plan.start).getHours(),8);assert.equal(new Date(r.plan.end).getHours(),17);

const foreign=presence('С 08:00 до 17:00','Чужой','Другой завод');
r=buildShiftReport(complete,schedule(),foreign,'2026-11-01','2026-11-01').rows[0];assert.equal(r.profile,null);assert.equal(new Date(r.plan.end).getHours(),19);
const normalized=events([event('01-11-2026 06:40:00',O,H,'00 01'),event('01-11-2026 06:50:00',H,W,'0001'),event('01-11-2026 19:00:00',W,H,'1'),event('01-11-2026 19:10:00',H,O,'0001')]);
assert.equal(buildShiftReport(normalized,schedule(),null,'2026-11-01','2026-11-01').rows.length,1);

const dayOff=buildShiftReport(complete,schedule('в'),null,'2026-11-01','2026-11-01').rows[0];
assert.equal(dayOff.status,'Вышел вне графика');assert.equal(dayOff.level,'amber');
assert(dayOff.comments.some(c=>c.includes('выходной')));
const dash=buildShiftReport(complete,schedule('-'),null,'2026-11-01','2026-11-01').rows[0];
assert.equal(dash.plan.label,'Нет смены');assert.equal(dash.level,'amber');
assert(!dash.comments.some(c=>c.includes('не распознано')));
const leadingExit=events([event('30-11-2026 07:00:00',W,H),event('30-11-2026 07:15:00',H,O),...night.map(e=>event(new Date(e.ts).toLocaleString('ru-RU').replace(',',''),e.from,e.to))]);
r=buildShiftReport(leadingExit,schedule('11','808080',['30']),presence('С 07:00 до 19:00'),'2026-11-30','2026-11-30').rows[0];
assert.equal(r.status,'Вышел в свою смену');assert.equal(r.level,'green');

assert.equal(shortName('Иванов Иван Иванович'),shortName('Иванов И.И.'));
assert.equal(shortName('Иванов И. И.'),shortName('Иванов И.И.'));
assert.equal(shortName('Семёнов Иван Иванович'),shortName('Семенов И.И.'));
const monthPlan=schedule('11','FFFFFF',Array.from({length:30},(_,i)=>String(i+1)));
const coveredEvents=events([
  event('01-11-2026 06:40:00',O,H),event('01-11-2026 06:50:00',H,W),event('01-11-2026 19:00:00',W,H),event('01-11-2026 19:15:00',H,O),
  event('02-11-2026 08:00:00',O,H,'2','Коллега'),
  event('03-11-2026 07:15:00',H,O,'2','Коллега'),
  event('11-11-2026 06:40:00',O,H),event('11-11-2026 06:50:00',H,W),
]);
const capped=buildShiftReport(coveredEvents,monthPlan,null,'2026-11-01','2026-11-30');
assert.equal(capped.rows.filter(x=>x.id==='1').length,11,'monthly plan must stop at last uploaded pass date');
assert(capped.rows.every(x=>x.date<='2026-11-11'));
const absent=capped.rows.find(x=>x.date==='2026-11-02');
assert.equal(absent.status,'Не вышел на смену');assert.equal(absent.level,'red');
assert.equal(absent.needsReview,false,'known no-show with complete coverage needs no extra warning');
const missingDay=capped.rows.find(x=>x.id==='1'&&x.date==='2026-11-04');
assert.equal(missingDay.level,'blue','a calendar day with no events inside a single file is not an absence');
assert(missingDay.comments.some(c=>c.includes('нет ни одной отметки за 04.11.2026')));
assert(missingDay.comments.includes('Нужно ручное рассмотрение.'));
const twoEntryPoints = capped.rows.find(x=>x.id==='1'&&x.date==='2026-11-11');
assert.equal(twoEntryPoints.level,'red','a gate entrance followed by a shop entrance is not an entry/exit pair');
assert.equal(twoEntryPoints.status,'Неполные отметки');
assert(twoEntryPoints.comments.some(c=>c.includes('Два входа без выхода') && c.includes('06:40') && c.includes('06:50')));
assert(twoEntryPoints.comments.includes('Нужно ручное рассмотрение.'));
assert.equal(twoEntryPoints.worked,null);
assert.equal(buildShiftReport([],monthPlan,null,'2026-11-01','2026-11-30').rows.length,0,'plan alone must not generate future absences');
assert.equal(buildShiftReport(coveredEvents,monthPlan,null,'2026-11-12','2026-11-30').rows.length,0);
const conflicting=structuredClone(monthPlan);conflicting.people[0].conflict='Повтор табельного номера';
assert.equal(buildShiftReport(coveredEvents,conflicting,null,'2026-11-02','2026-11-02').rows[0].level,'blue');
const stranger=events([event('01-11-2026 06:40:00',O,H,'2','Чужой'),event('11-11-2026 19:10:00',H,O,'2','Чужой')]);
const unmatched=buildShiftReport(stranger,monthPlan,null,'2026-11-02','2026-11-02').rows.find(x=>x.id==='1');
assert.equal(unmatched.level,'blue');assert.equal(unmatched.status,'Недостаточно данных');
const ambiguous=[...coveredEvents,...events([event('01-11-2026 06:40:00',O,H,'1','Тест','Другой цех'),event('11-11-2026 19:10:00',H,O,'1','Тест','Другой цех')])];
const ambiguousRow=buildShiftReport(ambiguous,monthPlan,null,'2026-11-02','2026-11-02').rows.find(x=>x.plan.isWork);
assert.equal(ambiguousRow.level,'blue');assert(ambiguousRow.comments.some(c=>c.includes('найдено несколько записей')));

const firstRoster = schedule('11','FFFFFF',['1','2']);
const nextMonthRoster = schedule('11','808080',['1'],'декабрь 2026');
const sameDayRoster = { ...schedule('11','FFFFFF',['1']), fileName:'copy.xlsx' };
sameDayRoster.people[0].days['2026-11-01'].source = 'copy.xlsx';
const merged = mergeSchedules([nextMonthRoster, firstRoster, sameDayRoster]);
assert.deepEqual([merged.fromDate,merged.toDate],['2026-11-01','2026-12-31']);
assert.equal(merged.people.length,1);
assert.deepEqual(Object.keys(merged.people[0].days).sort(),['2026-11-01','2026-11-02','2026-12-01']);
assert(merged.people[0].days['2026-11-01'].source.includes('copy.xlsx'));
assert.equal(merged.warnings.length,0);
const conflictingRoster = mergeSchedules([firstRoster,schedule('в','FFFFFF',['1'])]);
const rosterConflict = buildShiftReport(complete,conflictingRoster,null,'2026-11-01','2026-11-01').rows[0];
assert(rosterConflict.needsReview && rosterConflict.level==='green');
assert(rosterConflict.comments.some(c=>c.includes('графики расходятся') && c.includes('«11»') && c.includes('«в»')));
assert.equal(rosterConflict.first.from,H,'a conflicting plan must preserve actual marks');

const nightInsteadOfDay = events([
  event('01-11-2026 18:40:00',O,H),event('01-11-2026 18:50:00',H,W),
  event('02-11-2026 07:05:00',W,H),event('02-11-2026 07:10:00',H,O),
]);
const rotatingRoster = mergeSchedules([firstRoster]);
for (const profile of [null, presence('С 07:00 до 19:00')]) {
  const workedNight = buildShiftReport(nightInsteadOfDay,rotatingRoster,profile,'2026-11-01','2026-11-01').rows[0];
  assert.equal(workedNight.plan.night,true);
  assert.equal(workedNight.status,'Вышел в свою смену');
  assert.equal(workedNight.level,'green');
  assert(workedNight.comments.includes('По графику дневная смена, по факту ночная. Выход засчитан.'));
  assert.equal(duration(workedNight.worked),'11:15');
  assert.equal(duration(workedNight.span),'12:15','retain the gross span for existing calculations');
}
const fixedDay = buildShiftReport(nightInsteadOfDay,rotatingRoster,presence('С 07:00 до 16:00'),'2026-11-01','2026-11-01').rows[0];
assert.equal(fixedDay.status,'Был на работе');
assert.equal(fixedDay.level,'green','a conflicting fixed template does not make confirmed attendance uncertain');
const withNightInPlan = mergeSchedules([schedule('11','808080'), schedule('11','FFFFFF')]);
const dayInsteadOfNight = buildShiftReport(complete,withNightInPlan,presence('С 19:00 до 07:00'),'2026-11-01','2026-11-01').rows[0];
assert.equal(dayInsteadOfNight.plan.night,false);
assert.equal(dayInsteadOfNight.level,'red');
assert(!dayInsteadOfNight.comments.some(c=>c.includes('графики расходятся')));
assert(!dayInsteadOfNight.comments.some(c=>c.includes('по факту дневная')),'do not infer the original shift from disagreeing roster colors');
const plannedNightOnly = mergeSchedules([schedule('11','808080')]);
const dayOnNightDate = buildShiftReport(complete,plannedNightOnly,null,'2026-11-01','2026-11-01').rows[0];
assert.equal(dayOnNightDate.level,'red');
assert(dayOnNightDate.comments.includes('По графику ночная смена, по факту дневная. Выход засчитан.'));
const blueRoster = mergeSchedules([schedule('11','DCE6F2')]);
const blueRosterNight = buildShiftReport(nightInsteadOfDay,blueRoster,null,'2026-11-01','2026-11-01').rows[0];
assert.equal(blueRosterNight.level,'green');
assert(!blueRosterNight.comments.some(c=>c.includes('по факту ночная')));
assert.equal(buildShiftReport(events([event('01-11-2026 07:10:00',W,H)]),null,null,'2026-11-01','2026-11-01').rows[0].level,'red');
const separatedMarks = events([event('01-11-2026 06:50:00',O,H),event('02-11-2026 18:50:00',W,H)]);
const separatedAttendance = buildShiftReport(separatedMarks,null,null,'2026-11-01','2026-11-02').rows;
assert.deepEqual(separatedAttendance.map(row=>[row.date,row.level,row.worked]),[
  ['2026-11-01','red',null],['2026-11-02','red',null],
]);
// Put the extra exit before the first shop entry, leaving no complete gate pair to use.
const preexistingExit = [...complete.slice(0,1),...events([event('01-11-2026 06:55:00',W,H)]),...complete.slice(1,3)];
r=buildShiftReport(preexistingExit,null,null,'2026-11-01','2026-11-01').rows[0];
assert.equal(r.level,'red');
assert.equal(r.status,'Спорные отметки');
assert.equal(r.worked,null);
const shortVisit = events([event('01-11-2026 06:50:00',H,W),event('01-11-2026 07:20:00',W,H)]);
const cutoff = buildShiftReport(shortVisit,rotatingRoster,null,'2026-11-01','2026-11-01').rows[0];
assert.equal(cutoff.level,'green','when the file ends early a valid pair still proves attendance');
assert(cutoff.comments.some(c=>c.includes('ранний уход подтвердить нельзя')));
assert.equal(buildShiftReport(shortVisit,rotatingRoster,null,'2026-11-01','2026-11-01').rows[0].worked,0);
assert.equal(buildShiftReport(partial,rotatingRoster,null,'2026-11-01','2026-11-01').rows[0].worked,null);

const dutyStart = [event('01-11-2026 07:00:00',O,H),event('01-11-2026 07:00:00',H,W)];
const dutyEnd = [event('02-11-2026 07:00:00',W,H),event('02-11-2026 07:00:00',H,O)];
const morningMovement = [event('02-11-2026 06:45:00',W,'Столовая'),event('02-11-2026 06:55:00','Столовая',W)];
const extraShift = [event('02-11-2026 07:10:00',O,H),event('02-11-2026 07:10:00',H,W),event('02-11-2026 19:00:00',W,H),event('02-11-2026 19:00:00',H,O)];
let dutyRows = buildShiftReport(events([...dutyStart,...dutyEnd,...extraShift]),null,null,'2026-11-01','2026-11-02').rows;
assert.deepEqual(dutyRows.map(row=>[row.date,row.daily,duration(row.worked)]),[['2026-11-01',true,'22:00'],['2026-11-02',false,'10:50']]);
dutyRows = buildShiftReport(events([...dutyStart,...morningMovement,...dutyEnd]),schedule('22'),null,'2026-11-01','2026-11-01').rows;
assert.equal(dutyRows.length,1);
assert.equal(dutyRows[0].level,'amber');
assert.equal(dutyRows[0].status,'Суточная смена');
assert.equal(duration(dutyRows[0].worked),'22:00');
assert(dutyRows[0].comments.some(c=>c.includes('2 ч на обед')));
assert(!dutyRows[0].comments.some(c=>c.includes('Интервал длиннее 20 часов')));
console.log('Plan/fact checks passed: shop boundaries, day/night, reentries, lunch, partial coverage, fixed templates, initials, red missing shifts and report cutoff.');
