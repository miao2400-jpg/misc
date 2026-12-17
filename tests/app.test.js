// 打卡 App（daka/index.html）的測試：差旅／請假／加班的日子記到哪裡、舊申請補記、ntfy 移除、打卡連結、版面檢查。
// 用假的設定與假的同步伺服器，不連真的 Google，也沒有任何個人資料。
// 執行：node tests/app.test.js          （需要 playwright；截圖存到 TEST_OUT，沒設就不截）
const { chromium, devices } = require('playwright');
const http = require('http'), fs = require('fs'), path = require('path');
const ROOT = path.join(__dirname, '..', 'daka');
const OUT = process.env.TEST_OUT || '';
const form = id => `https://docs.google.com/forms/d/e/1FAIpQLSdummy${id}0000000000000000000000000000000000000000/viewform`;
const CFG = {
  v: 1, name: '小明', fullName: '王小明', senderEmail: 'ming@example.com',
  forms: {
    clockin: { url: form('Clockin'), title: '測試打卡表單', desc: '', reason: 'entry.1', place: 'entry.2', placeOther: true, reasons: ['上班', '下班', '上班時間公出'], places: ['辦公室', '自宅'] },
    leave: { url: form('Leave'), type: 'entry.3', types: ['事假', '病假', '特別休假'], typeOther: true, date: 'entry.4', start: 'entry.5', end: 'entry.6', reason: 'entry.7' },
    overtime: { url: form('Overtime'), date: 'entry.4', start: 'entry.5', end: 'entry.6', reason: 'entry.7', comp: 'entry.8', comps: ['補休(1:1)', '加班費'] },
    travel: { url: form('Travel'), loginRequired: true, date: 'entry.4', endDate: 'entry.9', start: 'entry.5', end: 'entry.6', reason: 'entry.7' }
  },
  supervisor: { title: '主管', email: 'boss@example.com' }, hr: { name: '人資', email: 'hr@example.com' }, ccHr: true, ccHrV: 1,
  work: { start: '09:00', end: '18:00' }, submitMode: 'iframe', holidaysV: '2027', offDays: ['2026-12-25'],
  sync: { url: 'https://script.google.com/macros/s/AKfycbDUMMY_dummy-000/exec', token: 'dummytoken' }
};
const code = obj => Buffer.from(JSON.stringify(obj), 'utf8').toString('base64');
const NOW = '2026-12-16T10:00:00+08:00'; // 週三
const TODAY = '2026-12-16';
const LINK = '#s=AKfycbDUMMY_dummy-000&t=dummytoken';

let fail = 0, count = 0;
const chk = (name, ok, extra) => { count++; if (!ok) { fail = 1; console.log('FAIL ' + name + (extra !== undefined ? ' → ' + (typeof extra === 'string' ? extra : JSON.stringify(extra)) : '')); } };

(async () => {
  const srv = http.createServer((q, r) => {
    const u = q.url.split('?')[0], f = path.join(ROOT, u === '/' ? 'index.html' : u);
    if (!f.startsWith(ROOT) || !fs.existsSync(f)) { r.writeHead(404); return r.end(); }
    r.writeHead(200, { 'content-type': { '.html': 'text/html; charset=utf-8', '.svg': 'image/svg+xml', '.png': 'image/png', '.webmanifest': 'application/manifest+json' }[path.extname(f)] || 'text/plain' });
    r.end(fs.readFileSync(f));
  }).listen(0);
  await new Promise(r => srv.on('listening', r));
  const base = `http://127.0.0.1:${srv.address().port}/`;
  const browser = await chromium.launch();

  // 一個「裝置」：自己的瀏覽器資料；server 是大家共用的假同步伺服器（設定以 updatedAt 新的為準）
  async function device(server, opts = {}) {
    const ctx = await browser.newContext({ ...devices['iPhone 13'], viewport: { width: opts.width || 390, height: 800 }, locale: 'zh-TW', timezoneId: 'Asia/Taipei', colorScheme: opts.scheme || 'light' });
    await ctx.grantPermissions(['clipboard-read', 'clipboard-write']);
    await ctx.route('**/script.google.com/**', r => {
      let b = {}; try { b = JSON.parse(r.request().postData() || '{}'); } catch (e) {}
      server.posts.push(b);
      if (b.token !== CFG.sync.token) return r.fulfill({ status: 200, contentType: 'application/json', headers: { 'access-control-allow-origin': '*' }, body: JSON.stringify({ ok: false, error: 'unauthorized' }) });
      if (b.config && (!server.config || (b.config.updatedAt || 0) > (server.config.updatedAt || 0))) server.config = b.config;
      r.fulfill({ status: 200, contentType: 'application/json', headers: { 'access-control-allow-origin': '*' }, body: JSON.stringify({ ok: true, log: server.log || [], config: server.config }) });
    });
    await ctx.route('**/docs.google.com/**', r => r.fulfill({ status: 200, contentType: 'text/html; charset=utf-8', body: '<p>已收到回覆</p>' }));
    if (opts.seed) await ctx.addInitScript(seed => { if (!localStorage.getItem('seeded')) { Object.keys(seed).forEach(k => localStorage.setItem(k, JSON.stringify(seed[k]))); localStorage.setItem('seeded', '1'); } }, opts.seed);
    const p = await ctx.newPage();
    p.on('pageerror', e => { fail = 1; console.log('PAGEERROR ' + e.message); });
    p.on('dialog', d => d.accept());
    await p.clock.install({ time: new Date(NOW) });
    await p.goto(base + (opts.hash || ''));
    // 假時鐘只管計時器，網路回應是真實時間：先等回應、再推進計時器，來回兩輪，讓「同步 → 補記 → 再同步」跑完
    const settle = async (ms = 4500) => { for (let i = 0; i < 2; i++) { await p.waitForTimeout(200); await p.clock.runFor(i ? 3500 : ms); } await p.waitForTimeout(200); await p.clock.runFor(300); await p.waitForTimeout(100); };
    const cfg = () => p.evaluate(() => JSON.parse(localStorage.getItem('daka.config')));
    const tab = name => p.click(`nav.tabs button:has-text("${name}")`);
    const openAll = () => p.evaluate(() => document.querySelectorAll('details.fold').forEach(d => { d.open = true; }));
    return { ctx, p, settle, cfg, tab, openAll };
  }
  const days = (c, id) => (c.leaveDays || []).filter(l => !id || l.id === id).map(l => [l.date, l.start, l.end, l.kind || 'leave'].join(' '));

  // ───────── 1. 新申請：差旅、請假、加班各記到哪裡 ─────────
  {
    const server = { config: null, posts: [] };
    const d = await device(server);
    chk('first run opens the setup-code card', await d.p.evaluate(() => document.getElementById('code-card').open));
    await d.p.fill('#setup-code', code({ ...CFG, push: { topic: 'daka-OLDTOPIC00000000', key: 'OLDKEY000000000000000000' }, leaveDays: [], otDays: [] }));
    await d.p.click('#btn-apply-code'); await d.settle();
    let c = await d.cfg();
    chk('applying a code drops the old push topic', c.push === undefined, c.push);
    chk('server config has no push either', server.config && server.config.push === undefined);

    // 差旅，預設勾「不進辦公室」，單日
    await d.tab('申請'); await d.p.click('#seg-kind button[data-kind="travel"]');
    await d.p.fill('#ap-reason', '研討會'); await d.p.fill('#ap-dest', '台北');
    chk('travel note explains the reminder rule', (await d.p.textContent('#apply-note, #ap-note, .note, #tab-apply')).includes('申請差旅的日子不會跳忘記打卡提醒'));
    await d.p.click('#btn-copy-mail'); await d.settle();
    c = await d.cfg();
    chk('travel (不進辦公室) → whole day in leaveDays', JSON.stringify(days(c)) === JSON.stringify([`${TODAY} 00:00 23:59 travel`]), days(c));
    chk('synced to the sheet config', JSON.stringify(days(server.config)) === JSON.stringify([`${TODAY} 00:00 23:59 travel`]), days(server.config));
    const mail = await d.p.evaluate(() => navigator.clipboard.readText());
    chk('travel mail text unchanged', mail.includes('・是否進辦公室：否') && mail.includes('・地點：台北'));

    // 差旅，多日、要進辦公室：頭尾只算差旅時段
    await d.p.fill('#ap-dest', '高雄'); await d.p.fill('#ap-end-date', '1218'); await d.p.fill('#ap-start', '1000'); await d.p.fill('#ap-end', '1600');
    await d.p.uncheck('#ap-nooffice');
    await d.p.click('#btn-copy-mail'); await d.settle();
    c = await d.cfg();
    const want2 = ['2026-12-16 10:00 23:59 travel', '2026-12-17 00:00 23:59 travel', '2026-12-18 00:00 16:00 travel'];
    const id2 = await d.p.evaluate(() => JSON.parse(localStorage.getItem('daka.requests'))[0].id);
    chk('multi-day travel with office time → window on first/last day', JSON.stringify(days(c, id2)) === JSON.stringify(want2), days(c, id2));
    chk('both requests kept (4 entries)', c.leaveDays.length === 4, c.leaveDays.length);

    // 請假、加班照舊
    await d.p.click('#seg-kind button[data-kind="leave"]'); await d.p.fill('#ap-date', '1221'); await d.p.fill('#ap-start', '1300'); await d.p.fill('#ap-reason', '看醫生');
    await d.p.click('#btn-copy-mail'); await d.settle();
    await d.p.click('#seg-kind button[data-kind="overtime"]'); await d.p.fill('#ap-date', '1219'); await d.p.fill('#ap-start', '1000'); await d.p.fill('#ap-end', '1400'); await d.p.fill('#ap-reason', '趕提案');
    await d.p.click('#btn-copy-mail'); await d.settle();
    c = await d.cfg();
    chk('leave still recorded without kind', days(c).includes('2026-12-21 13:00 18:00 leave'), days(c));
    chk('overtime recorded in otDays', JSON.stringify((c.otDays || []).map(o => [o.date, o.start, o.end].join(' '))) === '["2026-12-19 10:00 14:00"]', c.otDays);
    chk('server has all of it', server.config.leaveDays.length === 5 && server.config.otDays.length === 1, [server.config.leaveDays.length, server.config.otDays.length]);

    // 設定頁的清單標示
    await d.tab('設定'); await d.openAll();
    const list = await d.p.textContent('#off-list');
    chk('list heading', list.includes('請假、差旅與加班（申請頁自動帶入）'));
    chk('list labels', ['差旅 整天', '差旅 10:00 起', '差旅 到 16:00', '請假 13:00–18:00', '加班 10:00–14:00'].every(t => list.includes(t)), list.slice(-260));
    if (OUT) await d.p.locator('#off-card').screenshot({ path: path.join(OUT, 'off-list-390-light.png') });

    // 刪除申請 → 那筆的日子一起移除
    await d.tab('申請');
    const before = (await d.cfg()).leaveDays.length;
    await d.p.locator('#req-list li', { hasText: '高雄' }).locator('button:has-text("刪除")').click(); await d.settle();
    c = await d.cfg();
    chk('deleting the request removes only its days', c.leaveDays.length === before - 3 && days(c, id2).length === 0, days(c));

    // 差旅日：今天卡片不用二次確認就能打下班（跟請假日一樣）
    await d.tab('打卡'); await d.p.click('#btn-in'); await d.settle(9000);
    await d.p.click('#btn-out'); await d.settle(1000);
    chk('travel day: clock-out is not held back', (await d.p.evaluate(() => JSON.parse(localStorage.getItem('daka.log')).filter(r => r.type === 'out').length)) === 1);
    await d.ctx.close();
  }

  // ───────── 2. 舊版送出的申請、被蓋掉的設定：打開 App 就補回來；ntfy 的東西清掉 ─────────
  {
    const old = { ...CFG, updatedAt: 1000, leaveDays: [], push: { topic: 'daka-OLDTOPIC00000000', key: 'OLDKEY000000000000000000' } };
    const reqs = [
      { id: 'tr1', ts: '2026-12-15T02:00:00.000Z', kind: 'travel', summary: '12/16（三）–12/17（四） 出差 台北', mail: true, form: true, data: { kind: 'travel', date: TODAY, endDate: '2026-12-17', start: '09:00', end: '18:00', dest: '台北', reason: '研討會', noOffice: true } },
      { id: 'lv1', ts: '2026-12-14T02:00:00.000Z', kind: 'leave', summary: '12/21（一） 13:00–18:00 事假', mail: true, form: true, data: { kind: 'leave', date: '2026-12-21', start: '13:00', end: '18:00', days: [{ date: '2026-12-21', start: '13:00', end: '18:00' }], type: '事假', typeLabel: '事假' } },
      { id: 'ot1', ts: '2026-12-14T03:00:00.000Z', kind: 'overtime', summary: '12/19（六） 加班 10:00–14:00', mail: true, form: true, data: { kind: 'overtime', date: '2026-12-19', start: '10:00', end: '14:00', comp: '補休(1:1)' } },
      { id: 'past', ts: '2026-12-01T02:00:00.000Z', kind: 'travel', summary: '12/1（二）–12/2（三） 出差 台中', mail: true, form: true, data: { kind: 'travel', date: '2026-12-01', endDate: '2026-12-02', start: '09:00', end: '18:00', dest: '台中', reason: '拜訪', noOffice: true } }
    ];
    const server = { config: JSON.parse(JSON.stringify(old)), posts: [] };
    const d = await device(server, { seed: { 'daka.config': old, 'daka.requests': reqs, 'daka.pushres': 'ok' } });
    await d.settle();
    let c = await d.cfg();
    chk('old travel request is backfilled from today on', JSON.stringify(days(c, 'tr1')) === JSON.stringify([`${TODAY} 00:00 23:59 travel`, '2026-12-17 00:00 23:59 travel']), days(c, 'tr1'));
    chk('leave and overtime backfilled too', days(c, 'lv1').length === 1 && (c.otDays || []).length === 1, [days(c, 'lv1'), c.otDays]);
    chk('past trips are not added', days(c, 'past').length === 0);
    chk('push topic removed on the device', c.push === undefined);
    chk('…and in the sheet config', server.config.push === undefined && days(server.config, 'tr1').length === 2, server.config.push);
    chk('old test-result key cleaned up', (await d.p.evaluate(() => localStorage.getItem('daka.pushres'))) === null);

    // 再開一次不會重複加，也不會一直改設定
    const stamp = c.updatedAt;
    await d.p.reload(); await d.settle();
    c = await d.cfg();
    chk('reload is idempotent', c.updatedAt === stamp && c.leaveDays.length === 3, [c.updatedAt === stamp, c.leaveDays.length]);

    // 另一台裝置（或貼設定碼）把日子蓋掉 → 這台同步後補回來
    server.config = { ...server.config, leaveDays: [], otDays: [], updatedAt: Date.parse(NOW) + 3600e3 };
    await d.p.evaluate(() => window.daka.syncNow(true)); await d.settle();
    c = await d.cfg();
    chk('days wiped elsewhere are restored after sync', c.leaveDays.length === 3 && c.otDays.length === 1 && server.config.leaveDays.length === 3, [c.leaveDays.length, server.config.leaveDays.length]);
    // 別台的日子（這台沒有那筆申請）不會被刪
    server.config = { ...server.config, leaveDays: server.config.leaveDays.concat([{ id: 'other-device', date: '2026-12-22', start: '00:00', end: '23:59', kind: 'travel' }]), updatedAt: Date.parse(NOW) + 7200e3 };
    await d.p.evaluate(() => window.daka.syncNow(true)); await d.settle();
    c = await d.cfg();
    chk("another device's days are kept", days(c, 'other-device').length === 1 && c.leaveDays.length === 4, days(c));

    // 設定頁：沒有 ntfy 的東西，檢查網址還在
    await d.tab('設定');
    const st = await d.p.evaluate(() => ({ state: document.getElementById('remind-card-state').textContent, open: document.getElementById('remind-card').open, off: document.getElementById('off-card').open }));
    chk('reminder card folded with a plain state', st.state === '檢查網址可以用了' && !st.open && st.off, st);
    await d.openAll();
    const txt = await d.p.textContent('#tab-settings');
    chk('no ntfy wording left', !/ntfy|測試通知|Subscribe|推播/.test(txt));
    chk('no push elements left', (await d.p.locator('#push-box, #btn-test-push').count()) === 0);
    chk('two copy buttons', (await d.p.locator('#remind-box button').count()) === 2);
    await d.p.locator('#remind-box button').nth(0).click(); await d.p.waitForTimeout(100);
    const url = await d.p.evaluate(() => navigator.clipboard.readText());
    chk('copies the check URL', url === CFG.sync.url + '?token=dummytoken&check=auto', url);
    await d.p.locator('#remind-box button').nth(1).click(); await d.p.waitForTimeout(100);
    const plink = await d.p.evaluate(() => navigator.clipboard.readText());
    chk('copies the punch link', plink === base + LINK, plink);
    chk('shortcut steps folded', !(await d.p.evaluate(() => document.querySelector('details.old-way').open)));
    chk('version shown', txt.includes('版本 1.29'));
    await d.ctx.close();
  }

  // ───────── 3. 打卡連結：沒設定過的瀏覽器點了就能打卡；設定過的不被改 ─────────
  {
    const full = { ...CFG, updatedAt: 5000, leaveDays: [], otDays: [] };
    const mk = () => ({ config: JSON.parse(JSON.stringify(full)), posts: [], log: [{ id: 'x1', ts: '2026-12-16T01:05:00.000Z', date: TODAY, time: '09:05', type: 'in', place: '辦公室', status: 'sent', updatedAt: 10, device: 'Mac' }] });
    const look = d => d.p.evaluate(() => ({
      cfg: JSON.parse(localStorage.getItem('daka.config') || 'null'), punch: !document.getElementById('tab-punch').hidden, settings: !document.getElementById('tab-settings').hidden,
      url: location.hash + location.search, inTime: document.getElementById('st-in').textContent, link: document.getElementById('banner-link').hidden ? '' : document.getElementById('banner-link').textContent,
      disabled: document.getElementById('btn-in').disabled, warn: !document.getElementById('banner-config').hidden, msg: document.getElementById('code-msg').textContent
    }));
    for (const [name, hash] of [['hash link', LINK], ['query form of the link', '?s=AKfycbDUMMY_dummy-000&t=dummytoken']]) {
      const server = mk(), d = await device(server, { hash });
      await d.settle(1500);
      let st = await look(d);
      chk(name + ': sets up an empty browser', !!st.cfg && st.cfg.forms.clockin.title === '測試打卡表單' && st.cfg.sync.token === 'dummytoken' && st.cfg.sync.url === CFG.sync.url);
      chk(name + ': lands on the punch page', st.punch && !st.settings && !st.warn, [st.punch, st.settings, st.warn]);
      chk(name + ": today's record is already there", st.inTime === '09:05', st.inTime);
      chk(name + ': says which form was set up', st.link.includes('已用連結完成設定：測試打卡表單'), st.link);
      chk(name + ': buttons usable', st.disabled === false);
      chk(name + ': password removed from the address bar', st.url === '', st.url);
      chk(name + ': nothing was uploaded over the sheet config', server.config.updatedAt === 5000 && server.posts.every(b => !b.config), server.config.updatedAt);
      await d.settle(9000);
      chk(name + ': notice goes away', (await look(d)).link === '');
      await d.p.reload(); await d.settle(1500); st = await look(d);
      chk(name + ': stays set up after reload', !!st.cfg && st.punch && !st.settings);
      if (OUT && hash === LINK) await d.p.screenshot({ path: path.join(OUT, 'link-done.png') });
      await d.ctx.close();
    }
    { // 密碼不對
      const server = mk(), d = await device(server, { hash: '#s=AKfycbDUMMY_dummy-000&t=wrong' });
      await d.settle(1500); const st = await look(d);
      chk('wrong password: stays unconfigured on settings with a reason', st.cfg === null && st.settings && st.msg.includes('連結裡的同步密碼不對') && st.url === '' && st.disabled === false, st);
      if (OUT) await d.p.screenshot({ path: path.join(OUT, 'link-fail.png') });
      await d.ctx.close();
    }
    { // 試算表裡還沒有設定
      const server = mk(); server.config = null; const d = await device(server, { hash: LINK });
      await d.settle(1500); const st = await look(d);
      chk('empty sheet: settings with a reason', st.cfg === null && st.settings && st.msg.includes('同步試算表裡還沒有設定'), st.msg);
      await d.ctx.close();
    }
    { // 已經設定過的瀏覽器：連結不會改設定，也不會連到連結指的地方
      const mine = { ...CFG, updatedAt: 9000, name: '原本的我' };
      const server = { config: JSON.parse(JSON.stringify(mine)), posts: [] };
      const d = await device(server, { hash: '#s=SOMEONE_ELSE-123&t=othertoken', seed: { 'daka.config': mine } });
      await d.settle(1500); const st = await look(d);
      chk('configured browser ignores the link', st.cfg.name === '原本的我' && st.cfg.sync.url === CFG.sync.url && st.punch && !st.settings && st.url === '', st.cfg && st.cfg.sync);
      chk('…and never calls the link target', server.posts.every(b => b.token === 'dummytoken'), server.posts.map(b => b.token));
      await d.ctx.close();
    }
    { // 沒帶連結的沒設定瀏覽器：照舊停在設定頁
      const d = await device(mk()); await d.settle(1000); const st = await look(d);
      chk('plain link on an empty browser still opens settings', st.cfg === null && st.settings && !st.punch);
      await d.ctx.close();
    }
  }

  // ───────── 4. 版面：一般、小螢幕、深色 ─────────
  for (const [width, scheme] of [[390, 'light'], [320, 'light'], [390, 'dark']]) {
    const tag = `${width} ${scheme}`;
    const today = [{ id: 'a', date: TODAY, start: '00:00', end: '23:59', kind: 'travel' }, { id: 'b', date: '2026-12-17', start: '13:00', end: '23:59', kind: 'travel' }, { id: 'c', date: '2026-12-21', start: '13:00', end: '18:00' }];
    const seedCfg = { ...CFG, updatedAt: 1000, leaveDays: today, otDays: [{ id: 'o', date: '2026-12-19', start: '10:00', end: '14:00' }] };
    const d = await device({ config: JSON.parse(JSON.stringify(seedCfg)), posts: [] }, { width, scheme, seed: { 'daka.config': seedCfg } });
    await d.settle(1500);
    const small = () => d.p.evaluate(() => [...document.querySelectorAll('body *')].filter(e => e.offsetParent && e.children.length === 0 && e.textContent.trim() && parseFloat(getComputedStyle(e).fontSize) < 14).map(e => e.tagName + '.' + e.className).slice(0, 4));
    const noScroll = () => d.p.evaluate(() => document.documentElement.scrollWidth <= innerWidth);
    await d.tab('設定'); await d.openAll(); await d.p.evaluate(() => { document.querySelector('details.old-way').open = true; });
    chk(tag + ' settings: no sideways scroll', await noScroll());
    chk(tag + ' settings: no text under 14px', (await small()).length === 0, await small());
    const fits = await d.p.evaluate(() => { const b = document.querySelector('#remind-box button').getBoundingClientRect(); return b.height >= 44 && b.right <= innerWidth; });
    chk(tag + ' copy button is a full-size target', fits);
    if (OUT) { await d.p.locator('#remind-card').screenshot({ path: path.join(OUT, `remind-${width}-${scheme}.png`) }); await d.p.locator('#off-card').screenshot({ path: path.join(OUT, `off-${width}-${scheme}.png`) }); }
    await d.tab('申請'); await d.p.click('#seg-kind button[data-kind="travel"]');
    chk(tag + ' travel form: no sideways scroll', await noScroll());
    chk(tag + ' travel form: no text under 14px', (await small()).length === 0, await small());
    if (OUT) await d.p.screenshot({ path: path.join(OUT, `travel-${width}-${scheme}.png`), fullPage: true });
    // 一般日子（沒有請假或差旅）下班防呆照舊
    if (width === 390 && scheme === 'light') {
      const e = await device({ config: null, posts: [] }, { seed: { 'daka.config': { ...CFG, updatedAt: 1000 } } });
      await e.settle(1500); await e.tab('打卡'); await e.p.click('#btn-in'); await e.settle(9000);
      await e.p.click('#btn-out'); await e.p.clock.runFor(100);
      chk('normal day: early clock-out still asks for a second tap', (await e.p.getAttribute('#btn-out', 'class')).includes('arm'));
      await e.ctx.close();
    }
    await d.ctx.close();
  }

  await browser.close(); srv.close();
  console.log(fail ? 'FAILED' : `all ${count} checks passed`);
  process.exit(fail);
})();
