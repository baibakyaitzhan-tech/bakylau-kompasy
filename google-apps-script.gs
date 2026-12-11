/**
 * «Бақылау компасы» — ортақ база (Google Sheets + Apps Script)
 *
 * Орнату:
 * 1) Орынбасар паролін сайттың «Орынбасар» қойындысынан бірінші кіргенде қоясыз.
 * 2) Deploy → New deployment → түрі: Web app
 *    Execute as: Me   ·   Who has access: Anyone
 * 3) Шыққан /exec сілтемесін сайтқа қосу үшін жіберіңіз.
 *
 * Кестеде пайда болатын парақтар:
 *   «Ұстаздар» — тіркелген ұстаздар тізімі (оқуға ыңғайлы)
 *   «Хаттар»   — ұстаздар мен орынбасардың барлық хаттары
 *   _data, _keys — сайттың қызметтік деректері (өзгертпеңіз)
 */
/* Орынбасар паролі кодта жазылмайды: сайтқа бірінші кіргенде қойылады, мұнда тек хэші сақталады. */
/* Деректер сақталатын Google кесте («Бақылау компасы — база»). Бос болса, скрипт тіркелген кесте қолданылады. */
const SHEET_ID = '15PtcroYyhB5X2IlhWW09GOdg6gnlJQm-CSEEDTfd3i4';
const FOLDER ='Бақылау компасы — жүктелген құжаттар';

function doGet() {
  return out({ ok: true, msg: 'Бақылау компасы базасы жұмыс істеп тұр' });
}

function doPost(e) {
  let q;
  try { q = JSON.parse(e.postData.contents); } catch (x) { return out({ ok: false, error: 'bad_json' }); }
  const lock = LockService.getScriptLock();
  try {
    const props = PropertiesService.getScriptProperties();
    const adminHash = props.getProperty('ADMIN_HASH');
    const admin = !!q.pass && !!adminHash && hex(String(q.pass)) === adminHash;
    if (q.op === 'status') return out({ ok: true, hasPass: !!adminHash });
    if (q.op === 'auth') return out({ ok: admin, error: admin ? '' : 'wrong_password' });
    if (q.op === 'setpass') {
      lock.waitLock(20000);
      const cur = props.getProperty('ADMIN_HASH');
      if (cur && !(q.pass && hex(String(q.pass)) === cur)) return out({ ok: false, error: 'wrong_password' });
      if (String(q.newpass || '').length < 6) return out({ ok: false, error: 'short_password' });
      props.setProperty('ADMIN_HASH', hex(String(q.newpass)));
      return out({ ok: true });
    }
    const write = ['set', 'update', 'delete', 'upload'].indexOf(q.op) >= 0;
    if (write) lock.waitLock(20000);
    const me = { admin: admin, uid: null };
    if (!admin && q.uid && q.key) {
      const st = keyState(q.uid, q.key);
      if (st === 'ok') me.uid = q.uid;
      else if (st === 'new' && write) { saveKey(q.uid, q.key); me.uid = q.uid; }
    }
    if (q.op === 'get') return out({ ok: true, res: getDoc(load(), q.path, me) });
    if (q.op === 'list') return out({ ok: true, res: list(load(), q.path, me) });
    if (q.op === 'multi') { const db = load(); return out({ ok: true, res: q.q.map(function (x) { return x.col ? list(db, x.path, me) : getDoc(db, x.path, me); }) }); }
    if (!write) return out({ ok: false, error: 'bad_op' });
    if (q.op === 'upload') {
      if (!admin) throw new Error('permission_denied');
      return out({ ok: true, url: upload(q) });
    }
    const path = String(q.path || '');
    if (!can(path, me, 'w')) throw new Error('permission_denied');
    const db = load();
    if (q.op === 'set') put(db, path, q.data);
    else if (q.op === 'update') {
      const r = db.map[path];
      if (!r) throw new Error('not_found');
      put(db, path, Object.assign(JSON.parse(r.json), q.data));
    } else if (q.op === 'delete') del(db, path);
    if (/^profiles\/[^/]+$/.test(path) && q.op === 'set') teacherRow(path.split('/')[1], q.data);
    if (/^threads\/[^/]+\/m\/[^/]+$/.test(path) && q.op === 'set') msgRow(db, path.split('/')[1], q.data);
    return out({ ok: true });
  } catch (err) {
    return out({ ok: false, error: String((err && err.message) || err) });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

/* ---------- рұқсаттар ---------- */
function can(path, me, mode) {
  const p = path.split('/');
  if (me.admin) return true;
  if (mode === 'r' && (p[0] === 'sections' || p[0] === 'meta')) return true;
  if (['profiles', 'activity', 'threads'].indexOf(p[0]) >= 0 && p.length >= 2 && me.uid && p[1] === me.uid) return true;
  return false;
}

/* ---------- сақтау ---------- */
function sh(name, head) {
  const ss = SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActive();
  let s = ss.getSheetByName(name);
  if (!s) { s = ss.insertSheet(name); s.appendRow(head); s.setFrozenRows(1); }
  return s;
}
function load() {
  const s = sh('_data', ['path', 'parent', 'json', 'at']);
  const v = s.getDataRange().getValues();
  const map = {};
  for (let i = 1; i < v.length; i++) if (v[i][0]) map[v[i][0]] = { row: i + 1, parent: v[i][1], json: v[i][2] };
  return { s: s, map: map };
}
function put(db, path, data) {
  const json = JSON.stringify(data);
  if (json.length > 45000) throw new Error('too_large');
  const parent = path.split('/').slice(0, -1).join('/');
  const vals = [path, parent, json, new Date()];
  const r = db.map[path];
  if (r) db.s.getRange(r.row, 1, 1, 4).setValues([vals]);
  else { db.s.appendRow(vals); }
  db.map[path] = { row: r ? r.row : db.s.getLastRow(), parent: parent, json: json };
}
function del(db, path) { const r = db.map[path]; if (r) { db.s.deleteRow(r.row); delete db.map[path]; } }
function getDoc(db, path, me) {
  if (!can(path, me, 'r')) return { exists: false };
  const r = db.map[path];
  return r ? { exists: true, data: JSON.parse(r.json) } : { exists: false };
}
function list(db, path, me) {
  if (!can(path + '/_', me, 'r')) return { docs: [] };
  const docs = [];
  for (const k in db.map) if (db.map[k].parent === path) docs.push({ id: k.split('/').pop(), data: JSON.parse(db.map[k].json) });
  return { docs: docs };
}

/* ---------- ұстаз кілттері ---------- */
function hex(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8)
    .map(function (b) { return ((b + 256) % 256).toString(16).padStart(2, '0'); }).join('');
}
function keyState(uid, key) {
  const v = sh('_keys', ['uid', 'hash']).getDataRange().getValues();
  for (let i = 1; i < v.length; i++) if (v[i][0] === uid) return v[i][1] === hex(key) ? 'ok' : 'bad';
  return 'new';
}
function saveKey(uid, key) { if (keyState(uid, key) === 'new') sh('_keys', ['uid', 'hash']).appendRow([uid, hex(key)]); }

/* ---------- оқуға ыңғайлы парақтар ---------- */
function t(x) { x = String(x == null ? '' : x); return /^[=+\-@]/.test(x) ? "'" + x : x; }
function teacherRow(uid, p) {
  const s = sh('Ұстаздар', ['ID', 'Аты-жөні', 'Пәні', 'Қиындықтар', 'Өз сөзімен', 'Тіркелген', 'Жаңартылған']);
  const row = [uid, t(p.name), t(p.subject), t((p.diffTags || []).join(', ')), t(p.difficulty), new Date(p.createdAt || Date.now()), new Date()];
  const v = s.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) if (v[i][0] === uid) { s.getRange(i + 1, 1, 1, row.length).setValues([row]); return; }
  s.appendRow(row);
}
function msgRow(db, uid, m) {
  const s = sh('Хаттар', ['Уақыты', 'Ұстаз', 'Кімнен', 'Мәтін']);
  const pr = db.map['profiles/' + uid];
  const name = pr ? JSON.parse(pr.json).name : uid;
  s.appendRow([new Date(m.at || Date.now()), t(name), m.from === 'a' ? 'Орынбасар' : 'Ұстаз', t(m.text)]);
}

/* ---------- құжат жүктеу (Google Drive) ---------- */
function upload(q) {
  const it = DriveApp.getFoldersByName(FOLDER);
  const folder = it.hasNext() ? it.next() : DriveApp.createFolder(FOLDER);
  const f = folder.createFile(Utilities.newBlob(Utilities.base64Decode(q.b64), q.mime || 'application/octet-stream', String(q.name || 'құжат')));
  f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return f.getUrl();
}

function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
