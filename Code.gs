// Manyatta Polo Club match timer: shared store.
// Reads and writes the "Manyatta Polo Club match timer data" Google Sheet.
const SID = '1IdnfE3lROpMn4Pj6xhXBK63ID93veQMtTILDshnsC-o';
const HEAD = {
  Teams: ['Team', 'Colour', 'Player', 'Handicap'],
  Fixtures: ['ID', 'Tournament', 'When', 'Team 1', 'Team 2', 'Status', 'Result', 'Updated'],
  Goals: ['Fixture ID', 'Team', 'Player', 'Chukka', 'Clock time', 'Recorded at', 'Goal ID'],
  Live: ['Fixture ID', 'Updated', 'State (used by the app)']
};

function book() { return SpreadsheetApp.openById(SID); }
function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function rows(name) {
  const v = book().getSheetByName(name).getDataRange().getValues();
  v.shift();
  return v.filter(r => r.join('') !== '');
}
function writeAll(name, data) {
  const sh = book().getSheetByName(name), w = HEAD[name].length;
  if (sh.getMaxRows() > 1) sh.getRange(2, 1, sh.getMaxRows() - 1, w).clearContent();
  if (data.length) sh.getRange(2, 1, data.length, w).setValues(data.map(r => { r = r.slice(0, w); while (r.length < w) r.push(''); return r; }));
}
function settings() { const s = {}; rows('Settings').forEach(r => s[r[0]] = r[1]); return s; }
function setSetting(k, v) {
  const sh = book().getSheetByName('Settings'), v2 = sh.getDataRange().getValues();
  for (let i = 1; i < v2.length; i++) if (v2[i][0] === k) { sh.getRange(i + 1, 2).setValue(v); return; }
  sh.appendRow([k, v]);
}

function all() {
  const teams = {};
  rows('Teams').forEach(r => {
    const n = String(r[0]).trim(); if (!n) return;
    teams[n] = teams[n] || { c: String(r[1] || ''), p: [] };
    if (String(r[2]).trim()) teams[n].p.push([String(r[2]).trim(), Number(r[3]) || 0]);
  });
  const fx = rows('Fixtures').filter(r => r[0]).map(r => ({ id: String(r[0]), t: String(r[1]), l: String(r[2]), a: String(r[3]), b: String(r[4]), st: String(r[5]), res: String(r[6]) }));
  const goals = rows('Goals').map(r => ({ fx: String(r[0]), team: String(r[1]), p: String(r[2]), c: Number(r[3]) || 0, tm: String(r[4]), gid: String(r[6]) }));
  return { ok: true, teams, fx, goals, tournament: String(settings().Tournament || ''), now: Date.now() };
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
        f.forEach(r => { if (String(r[0]) === d.fx) { r[5] = d.status; if (d.res !== undefined) r[6] = d.res; r[7] = new Date(); } });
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
        f.forEach(r => { if (r[3] === d.old) r[3] = d.name; if (r[4] === d.old) r[4] = d.name; });
        writeAll('Fixtures', f);
      }
      return out(all());
    }
    if (d.a === 'delteam') {
      writeAll('Teams', rows('Teams').filter(r => String(r[0]) !== d.name));
      return out(all());
    }
    if (d.a === 'fixtures') {
      const old = {}; rows('Fixtures').forEach(r => old[String(r[0])] = r);
      const f = (d.fx || []).map(x => { const o = old[x.id] || []; return [x.id, d.tournament || '', x.l || '', x.a, x.b, o[5] || '', o[6] || '', o[7] || '']; });
      writeAll('Fixtures', f);
      setSetting('Tournament', d.tournament || '');
      return out(all());
    }
    return out({ ok: false, error: 'Unknown action' });
  } finally {
    lock.releaseLock();
  }
}
