// Manyatta Polo Club match timer: shared store (v2: several tournaments, draws, officials, standings).
// Reads and writes the "Manyatta Polo Club match timer data" Google Sheet.
const SID = '1IdnfE3lROpMn4Pj6xhXBK63ID93veQMtTILDshnsC-o';
const HEAD = {
  Teams: ['Team', 'Colour', 'Player', 'Handicap'],
  Fixtures: ['ID', 'Tournament', 'When', 'Team 1', 'Team 2', 'Status', 'Result', 'Updated', 'Date', 'Time', 'Code', 'Stage', 'Umpires', 'Referee', 'Timekeeper', 'Score 1', 'Score 2', 'Slot 1', 'Slot 2'],
  Goals: ['Fixture ID', 'Team', 'Player', 'Chukka', 'Clock time', 'Recorded at', 'Goal ID'],
  Live: ['Fixture ID', 'Updated', 'State (used by the app)'],
  Tournaments: ['Name', 'Start date', 'End date'],
  Settings: ['Setting', 'Value']
};
const F = { id: 0, t: 1, w: 2, a: 3, b: 4, st: 5, res: 6, up: 7, d: 8, tm: 9, r: 10, g: 11, u: 12, ref: 13, tk: 14, s1: 15, s2: 16, x1: 17, x2: 18 };

function book() { return SpreadsheetApp.openById(SID); }
function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function sheet(name) {
  const b = book(); let sh = b.getSheetByName(name);
  if (!sh) { sh = b.insertSheet(name); sh.getRange(1, 1, 1, HEAD[name].length).setValues([HEAD[name]]).setFontWeight('bold'); sh.setFrozenRows(1); }
  const h = sh.getRange(1, 1, 1, HEAD[name].length).getValues()[0];
  if (h.join('|') !== HEAD[name].join('|')) sh.getRange(1, 1, 1, HEAD[name].length).setValues([HEAD[name]]).setFontWeight('bold');
  return sh;
}
function rows(name) {
  const sh = sheet(name), w = HEAD[name].length;
  if (sh.getLastRow() < 2) return [];
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, w).getValues();
  return v.filter(r => r.join('') !== '');
}
function writeAll(name, data) {
  const sh = sheet(name), w = HEAD[name].length;
  if (sh.getMaxRows() > 1) sh.getRange(2, 1, sh.getMaxRows() - 1, w).clearContent();
  if (!data.length) return;
  if (data.length + 1 > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), data.length + 1 - sh.getMaxRows());
  const rg = sh.getRange(2, 1, data.length, w);
  if (name === 'Fixtures' || name === 'Tournaments') rg.setNumberFormat('@');
  rg.setValues(data.map(r => { r = r.slice(0, w).map(x => x === null || x === undefined ? '' : x); while (r.length < w) r.push(''); return r; }));
}
function tz() { return book().getSpreadsheetTimeZone(); }
function dstr(v) { return v instanceof Date ? Utilities.formatDate(v, tz(), 'yyyy-MM-dd') : String(v || ''); }
function tstr(v) { return v instanceof Date ? Utilities.formatDate(v, tz(), 'HH:mm') : String(v || ''); }
function settings() { const s = {}; rows('Settings').forEach(r => s[r[0]] = r[1]); return s; }
function setSetting(k, v) {
  const sh = book().getSheetByName('Settings'), v2 = sh.getDataRange().getValues();
  for (let i = 1; i < v2.length; i++) if (v2[i][0] === k) { sh.getRange(i + 1, 2).setValue(v); return; }
  sh.appendRow([k, v]);
}
function fxObj(r) {
  return { id: String(r[F.id]), t: String(r[F.t]), w: String(r[F.w]), a: String(r[F.a]), b: String(r[F.b]), st: String(r[F.st]), res: String(r[F.res]),
    d: dstr(r[F.d]), tm: tstr(r[F.tm]), r: String(r[F.r]), g: String(r[F.g]), u: String(r[F.u]), ref: String(r[F.ref]), tk: String(r[F.tk]),
    s1: r[F.s1] === '' ? '' : Number(r[F.s1]), s2: r[F.s2] === '' ? '' : Number(r[F.s2]), x1: String(r[F.x1]), x2: String(r[F.x2]) };
}

function all() {
  const teams = {};
  rows('Teams').forEach(r => {
    const n = String(r[0]).trim(); if (!n) return;
    teams[n] = teams[n] || { c: String(r[1] || ''), p: [] };
    if (String(r[2]).trim()) teams[n].p.push([String(r[2]).trim(), Number(r[3]) || 0]);
  });
  const fx = rows('Fixtures').filter(r => r[0]).map(fxObj);
  const goals = rows('Goals').map(r => ({ fx: String(r[0]), team: String(r[1]), p: String(r[2]), c: Number(r[3]) || 0, tm: String(r[4]), gid: String(r[6]) }));
  const tours = rows('Tournaments').filter(r => r[0]).map(r => ({ n: String(r[0]), sd: dstr(r[1]), ed: dstr(r[2]) }));
  const active = String(settings().Tournament || '');
  fx.forEach(f => { if (f.t && !tours.some(t => t.n === f.t)) tours.push({ n: f.t, sd: '', ed: '' }); });
  if (active && !tours.some(t => t.n === active)) tours.push({ n: active, sd: '', ed: '' });
  return { ok: true, teams, fx, goals, tours, tournament: active, now: Date.now() };
}

function liveState(fx) {
  let s = CacheService.getScriptCache().get('live_' + fx);
  if (!s) { const r = rows('Live').find(r => String(r[0]) === fx); s = r ? String(r[2]) : null; }
  return s ? JSON.parse(s) : null;
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.a === 'live') return out({ ok: true, state: liveState(String(p.fx || '')), now: Date.now() });
  return out(all());
}

function doPost(e) {
  const d = JSON.parse(e.postData.contents);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (d.a === 'live') {
      const st = d.state || {}; st.sts = Date.now();
      const s = JSON.stringify(st);
      CacheService.getScriptCache().put('live_' + d.fx, s, 21600);
      const lv = rows('Live').filter(r => String(r[0]) !== d.fx);
      lv.push([d.fx, new Date(), s]);
      writeAll('Live', lv);
      if (Array.isArray(d.goals)) {
        const g = rows('Goals').filter(r => String(r[0]) !== d.fx);
        d.goals.forEach(x => g.push([d.fx, x.team, x.p || '', x.c, x.tm || '', new Date(Number(x.ts) || Date.now()), String(x.ts || '')]));
        writeAll('Goals', g);
      }
      if (d.status !== undefined) {
        const f = rows('Fixtures');
        f.forEach(r => {
          if (String(r[F.id]) !== d.fx) return;
          r[F.st] = d.status; if (d.res !== undefined) r[F.res] = d.res; r[F.up] = Utilities.formatDate(new Date(), tz(), 'yyyy-MM-dd HH:mm');
          if (d.sc1 !== undefined && d.sc1 !== '') { r[F.s1] = d.sc1; r[F.s2] = d.sc2; }
          if (d.ta && !r[F.a]) r[F.a] = d.ta; if (d.tb && !r[F.b]) r[F.b] = d.tb;
          r[F.d] = dstr(r[F.d]); r[F.tm] = tstr(r[F.tm]);
        });
        writeAll('Fixtures', f);
      }
      return out({ ok: true, now: Date.now() });
    }
    if (d.a === 'team') {
      const t = rows('Teams').filter(r => String(r[0]) !== d.name && String(r[0]) !== (d.old || ''));
      (d.p || []).forEach(x => t.push([d.name, d.c || '', x[0], Number(x[1]) || 0]));
      writeAll('Teams', t);
      if (d.old && d.old !== d.name) {
        const f = rows('Fixtures');
        f.forEach(r => { if (r[F.a] === d.old) r[F.a] = d.name; if (r[F.b] === d.old) r[F.b] = d.name; r[F.d] = dstr(r[F.d]); r[F.tm] = tstr(r[F.tm]); });
        writeAll('Fixtures', f);
      }
      return out(all());
    }
    if (d.a === 'delteam') {
      writeAll('Teams', rows('Teams').filter(r => String(r[0]) !== d.name));
      return out(all());
    }
    if (d.a === 'fixtures') {
      // Replace one tournament's matches; keep every other tournament's rows.
      const name = String(d.tournament || '').trim(), old = String(d.old || name);
      const prev = {}, keep = [];
      rows('Fixtures').forEach(r => { r[F.d] = dstr(r[F.d]); r[F.tm] = tstr(r[F.tm]); if (String(r[F.t]) === old || String(r[F.t]) === name) prev[String(r[F.id])] = r; else keep.push(r); });
      (d.fx || []).forEach(x => {
        const o = prev[x.id] || [];
        keep.push([x.id, name, x.w || '', x.x1 ? '' : (x.a || ''), x.x2 ? '' : (x.b || ''), o[F.st] || '', o[F.res] || '', o[F.up] || '',
          x.d || '', x.tm || '', x.r || '', x.g || '', x.u || '', x.ref || '', x.tk || '', o[F.s1] === undefined ? '' : o[F.s1], o[F.s2] === undefined ? '' : o[F.s2], x.x1 || '', x.x2 || '']);
      });
      writeAll('Fixtures', keep);
      const tl = rows('Tournaments').filter(r => String(r[0]) !== old && String(r[0]) !== name).map(r => [r[0], dstr(r[1]), dstr(r[2])]);
      tl.push([name, d.sd || '', d.ed || '']);
      writeAll('Tournaments', tl);
      if (d.active || String(settings().Tournament || '') === old) setSetting('Tournament', name);
      return out(all());
    }
    if (d.a === 'active') { setSetting('Tournament', d.name || ''); return out(all()); }
    if (d.a === 'deltour') {
      const ids = {};
      writeAll('Fixtures', rows('Fixtures').filter(r => { const k = String(r[F.t]) === d.name; if (k) ids[String(r[F.id])] = 1; r[F.d] = dstr(r[F.d]); r[F.tm] = tstr(r[F.tm]); return !k; }));
      writeAll('Goals', rows('Goals').filter(r => !ids[String(r[0])]));
      writeAll('Tournaments', rows('Tournaments').filter(r => String(r[0]) !== d.name).map(r => [r[0], dstr(r[1]), dstr(r[2])]));
      if (String(settings().Tournament || '') === d.name) setSetting('Tournament', '');
      return out(all());
    }
    return out({ ok: false, error: 'Unknown action' });
  } finally {
    lock.releaseLock();
  }
}
