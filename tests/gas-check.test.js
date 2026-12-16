// 同步程式（daka/sync/Code.gs）的檢查規則測試。只用 Node，不連網路、不用真實資料。
// 執行：node tests/gas-check.test.js
const fs = require('fs'), vm = require('vm'), path = require('path');
const FILE = path.join(__dirname, '..', 'daka', 'sync', 'Code.gs');
const raw = fs.readFileSync(FILE, 'utf8');
const src = raw.replace("const TOKEN = 'CHANGE_ME';", "const TOKEN = 'tok';");

function sheet(rows) {
  return {
    rows, cells: {},
    getLastRow() { return this.rows.length; },
    getRange(r, c, n) {
      const self = this;
      if (typeof r === 'string') return { getValue: () => self.cells[r] || '', setValue: v => { self.cells[r] = v; } };
      return { getValues: () => self.rows.slice(r - 1, r - 1 + n), setValues: v => { self.rows[r - 1] = v[0]; } };
    },
    appendRow(v) { this.rows.push(v); }, setFrozenRows() {}
  };
}
const fmt = (d, tz, f) => {
  const p = Object.fromEntries(new Intl.DateTimeFormat('en-CA', { timeZone: tz, year: 'numeric', month: '2-digit', day: '2-digit', weekday: 'short', hour: '2-digit', minute: '2-digit', hourCycle: 'h23' }).formatToParts(d).map(x => [x.type, x.value]));
  if (f === 'HH:mm') return `${p.hour}:${p.minute}`;
  return f === 'u' ? String({ Mon: 1, Tue: 2, Wed: 3, Thu: 4, Fri: 5, Sat: 6, Sun: 7 }[p.weekday]) : `${p.year}-${p.month}-${p.day}`;
};
function env(logEntries, cfg) {
  const E = { NOW: null, props: {}, triggers: [] };
  const log = sheet([['id']].concat(logEntries.map(e => ['', '', '', '', '', '', '', '', '', JSON.stringify(e)])));
  const cs = sheet([]); cs.cells.A2 = cfg ? JSON.stringify(cfg) : '';
  const ctx = {
    Date: class extends Date { constructor(...a) { super(...(a.length ? a : [E.NOW.getTime()])); } },
    JSON, Number, Array, String, Math,
    SpreadsheetApp: { getActiveSpreadsheet: () => ({ getSheetByName: n => n === '打卡紀錄' ? log : n === '設定' ? cs : null, insertSheet: () => sheet([]) }) },
    Utilities: { formatDate: fmt },
    ContentService: { createTextOutput: t => ({ t, setMimeType() { return this; } }), MimeType: { JSON: 'json' } },
    LockService: { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }) },
    PropertiesService: { getScriptProperties: () => ({ getProperty: k => (k in E.props ? E.props[k] : null), setProperty: (k, v) => { E.props[k] = v; }, deleteProperty: k => { delete E.props[k]; } }) },
    ScriptApp: { getProjectTriggers: () => E.triggers.map(t => ({ getHandlerFunction: () => t.h, t })), deleteTrigger: x => { E.triggers = E.triggers.filter(t => t !== x.t); } },
  };
  vm.createContext(ctx); vm.runInContext(src, ctx);
  E.ctx = ctx; E.cs = cs;
  E.get = (iso, params) => { E.NOW = new Date(iso); return ctx.doGet({ parameter: params }).t; };
  E.post = (iso, body) => { E.NOW = new Date(iso); return JSON.parse(ctx.doPost({ postData: { contents: JSON.stringify(body) } }).t); };
  return E;
}
const run = (log, cfg, params, iso) => env(log, cfg).get(iso, params);

let fail = 0, n = 0;
const chk = (name, got, want) => { n++; const ok = got === want; if (!ok) { fail = 1; console.log('FAIL ' + name + ' → got: ' + got + ' | want: ' + want); } };
const at = (day, hm) => { const [h, m] = hm.split(':').map(Number); const [Y, M, D] = day.split('-').map(Number); return new Date(Date.UTC(Y, M - 1, D, h - 8, m)).toISOString(); };
const TUE = '2026-11-03', SAT = '2026-11-07', XMAS = '2026-12-25';
const IN = (d, t) => ({ id: 'i' + d + t, date: d, type: 'in', time: t });
const OUT = (d, t) => ({ id: 'o' + d + t, date: d, type: 'out', time: t });
const work = { start: '09:00', end: '18:00' };
const A = { token: 'tok', check: 'auto' }, CI = { token: 'tok', check: 'in' }, CO = { token: 'tok', check: 'out' };
const QUIET_LEAVE = '今天這段有請假或差旅，不用提醒';

// ── 基本：密碼、打過沒、刪除的不算、日期用台北時間
const cfg = { work, offDays: [XMAS], leaveDays: [{ id: 'r', date: TUE, start: '13:00', end: '18:00' }] };
chk('bad token', run([], cfg, { token: 'x', check: 'in' }, at(TUE, '09:15')), '同步密碼不對，請檢查捷徑裡的網址');
chk('in missing', run([], cfg, CI, at(TUE, '09:15')), '還沒打上班卡！');
chk('in done', run([IN(TUE, '09:01')], cfg, CI, at(TUE, '09:15')), '今天已打上班卡');
chk('deleted in counts as missing', run([Object.assign(IN(TUE, '09:01'), { deleted: true })], cfg, CI, at(TUE, '09:15')), '還沒打上班卡！');
chk('yesterday in ignored', run([IN('2026-11-02', '09:01')], cfg, CI, at(TUE, '09:15')), '還沒打上班卡！');
chk('taipei date boundary (UTC still Mon)', run([IN(TUE, '07:20')], cfg, CI, '2026-11-02T23:30:00Z'), '今天已打上班卡');
chk('no config at all', run([], null, CO, at(TUE, '18:30')), '還沒打下班卡！');
chk('health check is json', JSON.parse(run([], cfg, {}, at(TUE, '09:15'))).ok, true);
chk('weekend', run([], cfg, CI, at(SAT, '09:15')), '今天是週末，不用提醒');
chk('off day', run([], cfg, CI, at(XMAS, '09:15')), '今天放假，不用提醒');

// ── 請假：涵蓋到的那一段不提醒
chk('afternoon leave skips out', run([], cfg, CO, at(TUE, '18:30')), QUIET_LEAVE);
chk('afternoon leave does not skip in', run([], cfg, CI, at(TUE, '09:15')), '還沒打上班卡！');
const am = { work, leaveDays: [{ date: TUE, start: '09:00', end: '12:00' }] };
chk('auto: morning leave, 10:00 quiet', run([], am, A, at(TUE, '10:00')), '預計 18:00 下班，現在不用提醒');
chk('auto: morning leave, in 13:00, 18:10 remind out', run([IN(TUE, '13:00')], am, A, at(TUE, '18:10')), '還沒打下班卡！');
chk('leave day: out due is the fixed end', run([IN(TUE, '13:00')], am, CO, at(TUE, '18:00')), '還沒打下班卡！');
const full = { work, leaveDays: [{ date: TUE, start: '09:00', end: '18:00' }] };
chk('auto: full-day leave', run([], full, A, at(TUE, '10:00')), QUIET_LEAVE);

// ── 彈性上下班：上班時間 + 9 小時才提醒下班
const none = { work };
chk('flex: 17:30 after 08:45 in', run([IN(TUE, '08:45')], none, CO, at(TUE, '17:30')), '預計 17:45 下班，現在不用提醒');
chk('flex: 17:45 remind', run([IN(TUE, '08:45')], none, CO, at(TUE, '17:45')), '還沒打下班卡！');
chk('flex: 09:30 in, 18:15 quiet', run([IN(TUE, '09:30')], none, CO, at(TUE, '18:15')), '預計 18:30 下班，現在不用提醒');
chk('flex: earliest in used', run([IN(TUE, '09:20'), IN(TUE, '08:45')], none, CO, at(TUE, '17:50')), '還沒打下班卡！');
chk('flex: deleted in ignored', run([Object.assign(IN(TUE, '09:30'), { deleted: true })], none, CO, at(TUE, '17:30')), '預計 18:00 下班，現在不用提醒');
chk('flex: no in, before 18:00', run([], none, CO, at(TUE, '17:30')), '預計 18:00 下班，現在不用提醒');
chk('flex: no in, after 18:00', run([], none, CO, at(TUE, '18:05')), '還沒打下班卡！');

// ── check=auto
chk('auto: too early', run([], none, A, at(TUE, '08:10')), '上班時間前，不用提醒');
chk('auto: 08:30 no in', run([], none, A, at(TUE, '08:30')), '還沒打上班卡！');
chk('auto: 09:24 in, 17:30 quiet', run([IN(TUE, '09:24')], none, A, at(TUE, '17:30')), '預計 18:24 下班，現在不用提醒');
chk('auto: 09:24 in, 18:30 remind', run([IN(TUE, '09:24')], none, A, at(TUE, '18:30')), '還沒打下班卡！');
chk('auto: both done', run([IN(TUE, '09:24'), OUT(TUE, '18:30')], none, A, at(TUE, '19:00')), '今天已打下班卡');
chk('auto: forgot in, evening asks for in first', run([], none, A, at(TUE, '18:30')), '還沒打上班卡！');
chk('auto: weekend', run([], none, A, at(SAT, '09:15')), '今天是週末，不用提醒');

// ── 差旅：App 把每天寫成 leaveDays 的一筆（kind:'travel'）
const T = (date, start, end) => ({ id: 'tr', date, start, end, kind: 'travel' });
const whole = { work, leaveDays: [T(TUE, '00:00', '23:59')] };
['08:40', '09:30', '10:30', '18:30', '21:30'].forEach(h => chk('travel whole day, auto ' + h, run([], whole, A, at(TUE, h)), QUIET_LEAVE));
chk('travel whole day, check=in', run([], whole, CI, at(TUE, '09:30')), QUIET_LEAVE);
chk('travel whole day, check=out', run([], whole, CO, at(TUE, '18:30')), QUIET_LEAVE);
chk('travel whole day: a clock-in there still stays quiet for out', run([IN(TUE, '10:00')], whole, A, at(TUE, '20:00')), QUIET_LEAVE);
const pm = { work, leaveDays: [T(TUE, '13:00', '23:59')] };
chk('travel from 13:00: morning in still reminded', run([], pm, A, at(TUE, '09:30')), '還沒打上班卡！');
chk('travel from 13:00: out quiet', run([IN(TUE, '09:00')], pm, A, at(TUE, '18:30')), QUIET_LEAVE);
const tam = { work, leaveDays: [T(TUE, '00:00', '12:00')] };
chk('travel until 12:00: in quiet', run([], tam, A, at(TUE, '09:30')), '預計 18:00 下班，現在不用提醒');
chk('travel until 12:00: out reminded at 18:30', run([], tam, A, at(TUE, '18:30')), '還沒打下班卡！');
chk('travel on another day does not count', run([], { work, leaveDays: [T('2026-11-04', '00:00', '23:59')] }, A, at(TUE, '09:30')), '還沒打上班卡！');

// ── 加班（otDays）
const otw = { work, otDays: [{ id: 'q', date: TUE, start: '18:00', end: '20:00' }] };
chk('weekday OT: 18:30 quiet until OT end', run([IN(TUE, '08:48')], otw, A, at(TUE, '18:30')), '預計 20:00 下班，現在不用提醒');
chk('weekday OT: 20:00 remind', run([IN(TUE, '08:48')], otw, A, at(TUE, '20:00')), '還沒打下班卡！');
chk('weekday OT shorter than flex due keeps flex due', run([IN(TUE, '10:52')], { work, otDays: [{ date: TUE, start: '18:00', end: '19:00' }] }, A, at(TUE, '19:30')), '預計 19:52 下班，現在不用提醒');
chk('weekday OT does not change the in reminder', run([], otw, A, at(TUE, '09:30')), '還沒打上班卡！');
const ots = { work, offDays: [XMAS], otDays: [{ id: 'w', date: SAT, start: '10:00', end: '14:00' }, { id: 'x', date: XMAS, start: '13:00', end: '17:00' }] };
chk('weekend OT: early morning quiet', run([], ots, A, at(SAT, '09:00')), '加班時間前，不用提醒');
chk('weekend OT: 09:45 quiet', run([], ots, A, at(SAT, '09:45')), '加班 10:00 開始，現在不用提醒');
chk('weekend OT: 10:00 remind in', run([], ots, A, at(SAT, '10:00')), '還沒打上班卡！');
chk('weekend OT: 13:55 quiet', run([IN(SAT, '10:02')], ots, A, at(SAT, '13:55')), '預計 14:00 下班，現在不用提醒');
chk('weekend OT: 14:00 remind out', run([IN(SAT, '10:02')], ots, A, at(SAT, '14:00')), '還沒打下班卡！');
chk('weekend OT: done', run([IN(SAT, '10:02'), OUT(SAT, '14:05')], ots, A, at(SAT, '15:00')), '今天已打下班卡');
chk('weekend OT: check=in before start quiet', run([], ots, CI, at(SAT, '09:00')), '加班 10:00 開始，現在不用提醒');
chk('holiday OT: 13:10 remind in', run([], ots, A, at(XMAS, '13:10')), '還沒打上班卡！');
chk('holiday without OT stays quiet', run([], { work, offDays: [XMAS] }, A, at(XMAS, '13:10')), '今天放假，不用提醒');
chk('weekend OT + whole-day travel: quiet', run([], Object.assign({}, ots, { leaveDays: [T(SAT, '00:00', '23:59')] }), A, at(SAT, '10:30')), QUIET_LEAVE);
chk('OT on another day does not wake the weekend', run([], { work, otDays: [{ date: '2026-11-08', start: '10:00', end: '14:00' }] }, A, at(SAT, '10:30')), '今天是週末，不用提醒');

// ── 安靜的回覆裡不能出現「還沒」（提醒工具靠這兩個字判斷）
const quiet = raw.match(/'[^'\n]*不用提醒'/g) || [];
chk('found quiet replies', quiet.length >= 6, true);
chk('quiet replies never contain 還沒', quiet.every(m => !m.includes('還沒')), true);

// ── ntfy 已移除：舊定時器來叫 remindTick 時，刪掉自己和舊設定
let E = env([], none);
E.triggers.push({ h: 'remindTick' }, { h: 'somethingElse' }); E.props.remind = '{}'; E.props.NTFY_TOKEN = 'tk_x'; E.props.keep = '1';
E.NOW = new Date(at(TUE, '09:00')); E.ctx.remindTick();
chk('remindTick removes its own trigger only', JSON.stringify(E.triggers.map(t => t.h)), '["somethingElse"]');
chk('old properties cleared, others kept', JSON.stringify(E.props), '{"keep":"1"}');
chk('no ntfy left in the script', /ntfy\.sh|UrlFetchApp|setupReminders/.test(raw), false);
chk('old notification button URL just gets the health reply', JSON.parse(E.get(at(TUE, '09:00'), { key: 'k', act: 'snooze' })).ok, true);

// ── 同步照舊；舊版 App 的 testPush 當成一般同步處理，不會出錯
E = env([], none);
let r = E.post(at(TUE, '10:00'), { token: 'tok', upsert: [IN(TUE, '09:01')], config: { forms: {}, updatedAt: 5, leaveDays: [T(TUE, '00:00', '23:59')] } });
chk('sync stores log', r.ok && r.log.length === 1, true);
chk('sync stores config with travel days', JSON.parse(E.cs.cells.A2).leaveDays[0].kind, 'travel');
chk('check reads what sync stored', E.get(at(TUE, '09:30'), A), QUIET_LEAVE);
chk('older config does not overwrite', E.post(at(TUE, '10:01'), { token: 'tok', upsert: [], config: { updatedAt: 4 } }).config.updatedAt, 5);
chk('unauthorized sync refused', E.post(at(TUE, '10:02'), { token: 'no', upsert: [] }).error, 'unauthorized');
chk('testPush from an old app version is harmless', E.post(at(TUE, '10:03'), { token: 'tok', op: 'testPush', push: { topic: 'x' } }).ok, true);

console.log(fail ? 'FAILED' : `all ${n} checks passed`);
process.exit(fail);
