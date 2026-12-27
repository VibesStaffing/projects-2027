// Vibes Projects 2027 - data service (Google Apps Script)
// Owner: Samir Haidar (Samir@vibes.ae). Stores the app's projects in this spreadsheet.
// PINs are kept only as hashes in Script Properties. Do not edit the "Data" column by hand.
const SS = SpreadsheetApp.getActive();
const PH = ['ID','Division','Status','Project name','Client','P.N','Show from','Show to','Projects in-charge','Project assistant','Vibes CPT','Last change','Changed by','Data (do not edit)'];
const LH = ['Date & time','Changed by','Action','Project ID','Division','Project name','What changed'];
const TH = ['Name','Division','Position','Type','Access'];
const BH = ['Project ID','Rev','Rev date','Created by','Last saved','Saved by','Grand total (AED)','Client total (AED)','Vibes total (AED)','Reference No.','Signed status','Project name','Data (do not edit)'];
const SIGNED_ = v => v === 'Yes' || v === 'Approved by email';
function budRows_(id) {
  const s = SS.getSheetByName('Budgets'); if (!s || s.getLastRow() < 2) return [];
  const v = s.getRange(2, 1, s.getLastRow() - 1, BH.length).getValues(), out = [];
  v.forEach((r, i) => { if (String(r[0]) === String(id)) { let d = {}; try { d = JSON.parse(r[12] || '{}'); } catch (e) {} out.push({ row: i + 2, rev: Number(r[1]), date: String(r[2]), by: String(r[3]), saved: String(r[4]), savedBy: String(r[5]), total: Number(r[6]) || 0, sig: String(r[10] || ''), data: d }); } });
  return out.sort((a, b) => a.rev - b.rev);
}
function findProj_(id) { const s = sheet_('Projects', PH); const row = findRow_(s, id); if (row < 0) return null; return { s: s, row: row, p: JSON.parse(s.getRange(row, 14).getValue() || '{}') }; }
function readTeam_() {
  const s = SS.getSheetByName('Team'); if (!s || s.getLastRow() < 2) return [];
  return s.getRange(2, 1, s.getLastRow() - 1, TH.length).getValues().filter(r => r[0]).map(r => ({ name: String(r[0]), div: String(r[1]), pos: String(r[2]), type: String(r[3] || 'Full time'), active: String(r[4]).toLowerCase() !== 'off' }));
}
function seen_(r, role, P) {
  const by = String(r.by || '').slice(0, 60); if (!by) return;
  const c = CacheService.getScriptCache(), now = Date.now();
  c.put('p_' + by, JSON.stringify({ t: now, tab: String(r.tab || '').slice(0, 20), away: !!r.away, proj: String(r.proj || '').slice(0, 80), role: role }), 180);
  if (!c.get('l_' + by)) { P.setProperty('ls_' + by, String(now)); c.put('l_' + by, '1', 300); }
}
function online_(P) {
  const all = P.getProperties(), names = Object.keys(all).filter(k => k.indexOf('ls_') === 0).map(k => k.slice(3));
  const got = names.length ? CacheService.getScriptCache().getAll(names.map(n => 'p_' + n)) : {};
  const now = Date.now(), on = [], seen = {};
  names.forEach(n => { seen[n] = Number(all['ls_' + n]) || 0; const v = got['p_' + n]; if (v) { try { const o = JSON.parse(v); if (now - o.t < 70000) { o.name = n; on.push(o); } seen[n] = Math.max(seen[n], o.t); } catch (e) {} } });
  return { online: on, seen: seen, now: now };
}
function sheet_(name, head) {
  let s = SS.getSheetByName(name);
  if (!s) { s = SS.insertSheet(name); s.appendRow(head); s.setFrozenRows(1);
    s.getRange(1, 1, 1, head.length).setFontWeight('bold').setBackground('#0b0b0b').setFontColor('#ffffff'); }
  return s;
}
function setupSheets() {
  sheet_('Projects', PH); sheet_('Change log', LH);
  const d = SS.getSheetByName('Sheet1'); if (d && SS.getSheets().length > 2) SS.deleteSheet(d);
}
function hash_(p) { return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, 'vibes-projects-2027:' + String(p))); }
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function doGet() { return out_({ ok: true, app: 'vibes-projects-2027' }); }
function row_(p) {
  const j = (a) => Array.isArray(a) ? a.join(' / ') : (a || '');
  return [p.id, p.div || '', p.status || '', p.name || '', p.client || '', p.pno || '', p.start || '', p.end || '', j(p.mgr), j(p.asst), p.cpt || '', p.upd || '', p.updBy || '', JSON.stringify(p)];
}
function readAll_() {
  const s = sheet_('Projects', PH); const v = s.getDataRange().getValues(); const res = [];
  for (let i = 1; i < v.length; i++) { if (v[i][13]) { try { res.push(JSON.parse(v[i][13])); } catch (e) {} } }
  return res;
}
function findRow_(s, id) {
  const ids = s.getRange(1, 1, s.getLastRow(), 1).getValues();
  for (let i = 1; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 1;
  return -1;
}
function rev_(P) { const r = Number(P.getProperty('REV') || 0) + 1; P.setProperty('REV', String(r)); return r; }
function clean_(p) {
  const o = {}; Object.keys(p || {}).forEach(k => { if (/^[a-zA-Z]{1,30}$/.test(k)) o[k] = p[k]; });
  const t = JSON.stringify(o); if (t.length > 45000) throw new Error('too big');
  return o;
}
function doPost0_(e) {
  let r; try { r = JSON.parse(e.postData.contents); } catch (x) { return out_({ ok: false, err: 'bad' }); }
  const P = PropertiesService.getScriptProperties();
  const team = P.getProperty('TEAM'), admin = P.getProperty('ADMIN'), view = P.getProperty('VIEW'), tmp = P.getProperty('TMP');
  if (r.action === 'status') return out_({ ok: true, setup: !team || !admin || !view });
  if (r.action === 'setup') {
    if (team && admin && view) return out_({ ok: false, err: 'done' });
    const a = String(r.admin || ''), t = String(r.team || ''), v = String(r.view || '');
    if (a.length < 4 || t.length < 4 || v.length < 4 || a === t || a === v || t === v) return out_({ ok: false, err: 'pin' });
    P.setProperty('ADMIN', hash_(a)); P.setProperty('TEAM', hash_(t)); P.setProperty('VIEW', hash_(v)); setupSheets();
    return out_({ ok: true, role: 'admin' });
  }
  if (r.action === 'report') {
    const rk = P.getProperty('REPORTKEY');
    if (!rk || !r.key || hash_('report:' + String(r.key)) !== rk) { Utilities.sleep(800); return out_({ ok: false, err: 'key' }); }
    const hide = ['staffNames', 'contactNo', 'contactName', 'history', 'bud'];
    const list = readAll_().map(p => { const o = Object.assign({}, p); hide.forEach(k => delete o[k]); return o; });
    P.setProperty('REPORTLAST', Utilities.formatDate(new Date(), 'Asia/Dubai', 'yyyy-MM-dd HH:mm'));
    return out_({ ok: true, at: Utilities.formatDate(new Date(), 'Asia/Dubai', "yyyy-MM-dd'T'HH:mm"), count: list.length, projects: list });
  }
  if (r.action === 'import' && r.key && P.getProperty('IMPORTKEY') && r.key === P.getProperty('IMPORTKEY')) return import_(r, P, 'Bella (import)');
  const h = hash_(r.pin || '');
  const role = (admin && h === admin) ? 'admin' : (team && h === team) ? 'team' : (view && h === view) ? 'view' : (tmp && h === tmp) ? 'temp' : null;
  if (!role) { Utilities.sleep(800); return out_({ ok: false, err: 'pin' }); }
  let me = null;
  if (role === 'temp') {
    const temps = readTeam_().filter(x => x.active && x.type === 'Temporary');
    if (r.action === 'login' || (r.action === 'load' && !r.by)) return out_({ ok: true, role, needName: true, temps: temps.map(x => ({ name: x.name, div: x.div })) });
    me = temps.find(x => x.name === String(r.by || ''));
    if (!me) return out_({ ok: false, err: 'noaccess' });
    if (r.action === 'load' || r.action === 'rev') seen_(r, role, P);
    if (r.action === 'load') return out_({ ok: true, role, div: me.div, rev: Number(P.getProperty('REV') || 0), projects: readAll_().filter(p => p.div === me.div), team: readTeam_() });
    if (r.action !== 'rev' && r.action !== 'save' && r.action !== 'budgets' && r.action !== 'saveBudget') return out_({ ok: false, err: 'admin' });
    if (r.action === 'budgets' || r.action === 'saveBudget') { const f = findProj_(r.id); if (!f || f.p.div !== me.div) return out_({ ok: false, err: 'div' }); }
  }
  if (r.action === 'login') return out_({ ok: true, role });
  if ((r.action === 'rev' || r.action === 'load') && role !== 'temp') seen_(r, role, P);
  const pres = role === 'admin' && (r.action === 'rev' || r.action === 'load') ? { pres: online_(P) } : {};
  if (r.action === 'rev') return out_(Object.assign({ ok: true, rev: Number(P.getProperty('REV') || 0) }, pres));
  if (r.action === 'load') return out_(Object.assign({ ok: true, role, rev: Number(P.getProperty('REV') || 0), projects: readAll_(), team: readTeam_() }, pres));
  if (r.action === 'budgets') return out_({ ok: true, list: budRows_(r.id).map(x => { delete x.row; return x; }) });
  if (role === 'view') return out_({ ok: false, err: 'readonly' });
  const by = String(r.by || '').slice(0, 60);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const s = sheet_('Projects', PH), log = sheet_('Change log', LH), now = new Date();
    const stamp = Utilities.formatDate(now, 'Asia/Dubai', "yyyy-MM-dd'T'HH:mm:ss.SSS");
    if (r.action === 'save') {
      let p = clean_(r.project); let row = -1, old = null;
      if (p.id) { row = findRow_(s, p.id); if (row > 0) old = JSON.parse(s.getRange(row, 14).getValue() || '{}'); }
      if (me && (p.div !== me.div || (old && old.div !== me.div))) return out_({ ok: false, err: 'div' });
      if (old && (old.upd || '') !== (r.base || '')) return out_({ ok: false, err: 'conflict', current: old });
      if (!old) { let n = Number(P.getProperty('NEXTID') || 1); p.id = n; P.setProperty('NEXTID', String(n + 1)); }
      if (old && old.bud) p.bud = old.bud; else delete p.bud;
      if (old && old.bud && (old.budget || '') !== (p.budget || '')) { const L = budRows_(p.id); if (L.length) SS.getSheetByName('Budgets').getRange(L[L.length - 1].row, 11).setValue(p.budget || 'No'); }
      p.upd = stamp; p.updBy = by;
      const what = String(r.what || (old ? 'Changed' : 'Created project')).slice(0, 500);
      p.history = (old && old.history ? old.history : []).concat([{ t: stamp.slice(0, 16), by: by, what: what }]).slice(-60);
      if (row > 0) s.getRange(row, 1, 1, PH.length).setValues([row_(p)]); else s.appendRow(row_(p));
      log.appendRow([now, by, old ? 'Edit' : 'New', p.id, p.div || '', p.name || '', what]);
      return out_({ ok: true, project: p, rev: rev_(P) });
    }
    if (r.action === 'saveBudget') {
      const f = findProj_(r.id); if (!f) return out_({ ok: false, err: 'missing' });
      const p = f.p; if ((p.upd || '') !== (r.base || '')) return out_({ ok: false, err: 'conflict', current: p });
      const data = r.budget || {}; const txt = JSON.stringify(data); if (txt.length > 45000) return out_({ ok: false, err: 'big' });
      const bs = sheet_('Budgets', BH), L = budRows_(p.id), last = L[L.length - 1], num = v => Math.round((Number(v) || 0) * 100) / 100;
      const today = Utilities.formatDate(now, 'Asia/Dubai', 'yyyy-MM-dd');
      let rev;
      if (r.mode === 'edit') {
        if (!last || last.rev !== Number(r.rev)) return out_({ ok: false, err: 'revstale' });
        if (SIGNED_(p.budget)) return out_({ ok: false, err: 'signed' });
        rev = last.rev; bs.getRange(last.row, 5, 1, 9).setValues([[stamp, by, num(r.total), num(r.client), num(r.vibes), String(r.ref || ''), p.budget || 'No', p.name || '', txt]]);
      } else {
        rev = last ? last.rev + 1 : 0; if (rev !== Number(r.rev)) return out_({ ok: false, err: 'revstale' });
        if (last) bs.getRange(last.row, 11).setValue(p.budget || 'No');
        p.budget = 'No';
        bs.appendRow([p.id, rev, "'" + today, by, stamp, by, num(r.total), num(r.client), num(r.vibes), String(r.ref || ''), 'No', p.name || '', txt]);
      }
      const first = r.mode === 'edit' ? last : { date: today, by: by };
      p.bud = { rev: rev, total: num(r.total), client: num(r.client), vibes: num(r.vibes), ref: String(r.ref || ''), date: first.date, by: first.by };
      p.upd = stamp; p.updBy = by;
      const what = String(r.what || 'Budget saved').slice(0, 300);
      p.history = (p.history || []).concat([{ t: stamp.slice(0, 16), by: by, what: what }]).slice(-60);
      f.s.getRange(f.row, 1, 1, PH.length).setValues([row_(p)]);
      log.appendRow([now, by, 'Budget', p.id, p.div || '', p.name || '', what + ' (AED ' + num(r.total) + ')']);
      return out_({ ok: true, project: p, rev: rev_(P) });
    }
    if (r.action === 'delete') {
      if (role !== 'admin') return out_({ ok: false, err: 'admin' });
      const row = findRow_(s, r.id); if (row < 0) return out_({ ok: false, err: 'missing' });
      const old = JSON.parse(s.getRange(row, 14).getValue() || '{}');
      sheet_('Deleted', PH).appendRow(row_(old)); s.deleteRow(row);
      log.appendRow([now, by, 'Delete', old.id, old.div || '', old.name || '', 'Deleted (copy kept in the Deleted tab)']);
      return out_({ ok: true, rev: rev_(P) });
    }
    if (r.action === 'changePins') {
      if (role !== 'admin') return out_({ ok: false, err: 'admin' });
      const nw = { ADMIN: r.admin, TEAM: r.team, VIEW: r.view, TMP: r.temp }; const cur = { ADMIN: admin, TEAM: team, VIEW: view, TMP: tmp };
      for (const k in nw) { if (nw[k]) { if (String(nw[k]).length < 4) return out_({ ok: false, err: 'pin' }); cur[k] = hash_(nw[k]); } }
      const vals = Object.values(cur).filter(Boolean); if (new Set(vals).size !== vals.length) return out_({ ok: false, err: 'same' });
      for (const k in cur) if (cur[k]) P.setProperty(k, cur[k]);
      log.appendRow([now, by, 'PINs', '', '', '', 'PINs changed: ' + Object.keys(nw).filter(k => nw[k]).join(', ')]);
      return out_({ ok: true });
    }
    if (r.action === 'saveTeam') {
      if (role !== 'admin') return out_({ ok: false, err: 'admin' });
      const list = (r.team || []).slice(0, 300).map(x => [String(x.name || '').trim().slice(0, 80), String(x.div || '').slice(0, 30), String(x.pos || '').slice(0, 60), x.type === 'Temporary' ? 'Temporary' : 'Full time', x.active === false ? 'Off' : 'On']).filter(x => x[0]);
      const ts = sheet_('Team', TH); if (ts.getLastRow() > 1) ts.getRange(2, 1, ts.getLastRow() - 1, TH.length).clearContent();
      if (list.length) ts.getRange(2, 1, list.length, TH.length).setValues(list);
      log.appendRow([now, by, 'Team list', '', '', '', String(r.what || 'Team list updated').slice(0, 500)]);
      return out_({ ok: true, team: readTeam_(), rev: rev_(P) });
    }
    if (r.action === 'reportKey') {
      if (role !== 'admin') return out_({ ok: false, err: 'admin' });
      if (r.off) { P.deleteProperty('REPORTKEY'); log.appendRow([now, by, 'Report key', '', '', '', 'Read-only report key turned off']); return out_({ ok: true, off: true }); }
      const key = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '').slice(0, 40);
      P.setProperty('REPORTKEY', hash_('report:' + key)); P.setProperty('REPORTKEYAT', Utilities.formatDate(now, 'Asia/Dubai', 'yyyy-MM-dd HH:mm'));
      log.appendRow([now, by, 'Report key', '', '', '', 'New read-only report key created (old key stopped working)']);
      return out_({ ok: true, key: key });
    }
    if (r.action === 'reportKeyInfo') { if (role !== 'admin') return out_({ ok: false, err: 'admin' }); return out_({ ok: true, on: !!P.getProperty('REPORTKEY'), at: P.getProperty('REPORTKEYAT') || '', last: P.getProperty('REPORTLAST') || '' }); }
    if (r.action === 'import') { if (role !== 'admin') return out_({ ok: false, err: 'admin' }); return import_(r, P, by); }
    return out_({ ok: false, err: 'action' });
  } finally { lock.releaseLock(); }
}
function import_(r, P, by) {
  const s = sheet_('Projects', PH); sheet_('Change log', LH);
  const list = (r.projects || []).map(clean_); if (!list.length) return out_({ ok: false, err: 'empty' });
  const stamp = Utilities.formatDate(new Date(), 'Asia/Dubai', "yyyy-MM-dd'T'HH:mm:ss.SSS");
  if (r.replace && s.getLastRow() > 1) s.getRange(2, 1, s.getLastRow() - 1, PH.length).clearContent();
  let n = Number(P.getProperty('NEXTID') || 1);
  const rows = list.map(p => { if (!p.id || p.id >= n) n = Math.max(n, (p.id || n) + 1); p.upd = p.upd || stamp; p.updBy = p.updBy || by; return row_(p); });
  const start = r.replace ? 2 : s.getLastRow() + 1;
  s.getRange(start, 1, rows.length, PH.length).setValues(rows);
  if (r.replace && s.getLastRow() > start + rows.length - 1) {}
  P.setProperty('NEXTID', String(n));
  SS.getSheetByName('Change log').appendRow([new Date(), by, 'Import', '', '', '', rows.length + ' projects imported']);
  return out_({ ok: true, count: rows.length, rev: rev_(P) });
}

const ACT_SKIP_ = ['status', 'setup', 'login', 'report'];
const ACT_READ_ = ['load', 'rev', 'budgets', 'reportKeyInfo'];
const ACT_TAB_ = r => String(r.tab || '').slice(0, 20);
function actDesc_(r, j) {
  const p = j.project || r.project || {}, nm = p.name ? ' – ' + String(p.name).slice(0, 120) : '';
  if (r.action === 'save') return String(r.what || (r.project && r.project.id ? 'Changed project' : 'Created project')).slice(0, 300) + nm;
  if (r.action === 'saveBudget') return String(r.what || 'Budget saved').slice(0, 200) + nm;
  if (r.action === 'delete') return 'Deleted project #' + r.id;
  if (r.action === 'changePins') return 'Changed PINs';
  if (r.action === 'saveTeam') return 'Team list: ' + String(r.what || 'updated').slice(0, 200);
  if (r.action === 'reportKey') return r.off ? 'Turned off the report key' : 'Created a new report key';
  if (r.action === 'import') return 'Imported projects';
  return r.action;
}

// ===== Activity history (same in all Vibes apps) =====
// One row per visit: who opened the app, when, how long, device, tabs used and what they changed.
// Only the admin can read it (action 'activity').
const AH_ = ['Visit ID', 'Name', 'Role', 'Date', 'Opened at', 'Last active', 'Minutes', 'Device', 'Tabs used', 'Changes', 'What changed'];
function doPost(e) {
  let r = null; try { r = JSON.parse(e.postData.contents); } catch (x) {}
  if (r && r.action === 'activity') {
    const P = PropertiesService.getScriptProperties(), a = P.getProperty('ADMIN');
    if (!a || hash_(r.pin || '') !== a) { Utilities.sleep(800); return out_({ ok: false, err: 'admin' }); }
    return out_({ ok: true, rows: actRead_(r) });
  }
  const res = doPost0_(e);
  try { if (r) act_(r, JSON.parse(res.getContent())); } catch (x) {}
  return res;
}
function actFind_(s, sid) {
  const n = s.getLastRow(); if (n < 2) return -1;
  const k = Math.min(n - 1, 400), v = s.getRange(n - k + 1, 1, k, 1).getValues();
  for (let i = v.length - 1; i >= 0; i--) if (String(v[i][0]) === sid) return n - k + 1 + i;
  return -1;
}
function act_(r, j) {
  if (!j || !j.ok) return;
  const by = String(r.by || '').slice(0, 60), sid = String(r.sid || '').replace(/[^a-zA-Z0-9]/g, '').slice(0, 40);
  if (!by || !sid || ACT_SKIP_.indexOf(r.action) >= 0) return;
  const change = ACT_READ_.indexOf(r.action) >= 0 ? '' : actDesc_(r, j);
  const c = CacheService.getScriptCache(), key = 'a_' + sid, tz = 'Asia/Dubai', now = new Date(), t = now.getTime();
  const s = sheet_('Activity log', AH_);
  let st = null; try { st = JSON.parse(c.get(key) || 'null'); } catch (x) {}
  if (st && String(s.getRange(st.row, 1).getValue()) !== sid) st = null;
  if (!st) {
    const row = actFind_(s, sid);
    if (row > 0) {
      const v = s.getRange(row, 1, 1, AH_.length).getValues()[0];
      st = { row: row, t0: t - (Number(v[6]) || 0) * 60000, la: t, w: 0, role: String(v[2]), tabs: String(v[8] || '').split(', ').filter(String), ch: Number(v[9]) || 0, what: String(v[10] || '') };
    } else {
      const day = Utilities.formatDate(now, tz, 'yyyy-MM-dd'), hm = Utilities.formatDate(now, tz, 'HH:mm');
      s.appendRow([sid, by, '', "'" + day, "'" + hm, "'" + hm, 0, String(r.dvt || r.dev || '').slice(0, 30), '', 0, '']);
      const row2 = actFind_(s, sid);
      st = { row: row2 > 0 ? row2 : s.getLastRow(), t0: t, la: t, w: 0, role: '', tabs: [], ch: 0, what: '' };
    }
  }
  let dirty = !st.w;
  if (j.role && st.role !== j.role) { st.role = j.role; dirty = true; }
  if (!st.role && !j.role) { const rr = actRole_(r); if (rr) { st.role = rr; dirty = true; } }
  const tab = ACT_TAB_(r);
  if (tab && st.tabs.indexOf(tab) < 0) { st.tabs.push(tab); dirty = true; }
  if (!r.away) st.la = t;
  if (change) {
    st.ch++; const line = Utilities.formatDate(now, tz, 'HH:mm') + ' ' + change;
    st.what = (st.what ? st.what + '\n' : '') + line; if (st.what.length > 45000) st.what = st.what.slice(-45000);
    dirty = true;
  }
  if (dirty || t - st.w > 120000) {
    s.getRange(st.row, 3).setValue(st.role);
    s.getRange(st.row, 6, 1, 1).setValue("'" + Utilities.formatDate(new Date(st.la), tz, 'HH:mm'));
    s.getRange(st.row, 7).setValue(Math.max(0, Math.round((st.la - st.t0) / 60000)));
    s.getRange(st.row, 9, 1, 3).setValues([[st.tabs.join(', '), st.ch, st.what]]);
    st.w = t;
  }
  c.put(key, JSON.stringify(st), 21600);
}
function actRole_(r) {
  const P = PropertiesService.getScriptProperties(), h = hash_(r.pin || ''), m = { ADMIN: 'admin', TEAM: 'team', FULL: 'full', TEMP: 'temp', TMP: 'temp', VIEW: 'view', HR: 'hr' };
  for (const k in m) { const v = P.getProperty(k); if (v && v === h) return m[k]; }
  return '';
}
function actRead_(r) {
  const s = SS.getSheetByName('Activity log'); if (!s || s.getLastRow() < 2) return [];
  const n = s.getLastRow(), k = Math.min(n - 1, 30000);
  const v = s.getRange(n - k + 1, 1, k, AH_.length).getValues();
  const from = String(r.from || ''), to = String(r.to || '9999'), who = String(r.name || '');
  const out = [];
  for (let i = v.length - 1; i >= 0; i--) {
    const x = v[i], d = x[3] instanceof Date ? Utilities.formatDate(x[3], 'Asia/Dubai', 'yyyy-MM-dd') : String(x[3]);
    if (d < from || d > to || (who && String(x[1]) !== who) || !x[0]) continue;
    const hm = y => y instanceof Date ? Utilities.formatDate(y, 'Asia/Dubai', 'HH:mm') : String(y);
    out.push({ name: String(x[1]), role: String(x[2]), date: d, open: hm(x[4]), last: hm(x[5]), min: Number(x[6]) || 0, dev: String(x[7]), tabs: String(x[8]), ch: Number(x[9]) || 0, what: String(x[10]) });
    if (out.length >= 3000) break;
  }
  return out;
}
// ===== end Activity history =====
