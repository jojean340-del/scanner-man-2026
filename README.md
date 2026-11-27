// ===== CONFIGURATION =====
const PIN = 'MAN2026';            // <-- CHANGEZ ce code organisateur
const SHEET = 'Participants';
const TZ = 'Africa/Abidjan';
const COLS = ['id','nom','prenom','age','branche','fonction','district','badge_bois','tente','deplacement','present','arrivee','inscrit_le'];
// =========================
// Cette version est une API pure : l'interface est hébergée sur GitHub Pages.

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function doGet() { return json_({ ok: true, data: 'API Man 2026 active' }); }

function doPost(e) {
  try {
    const r = JSON.parse(e.postData.contents);
    check_(r.pin);
    let out;
    switch (r.action) {
      case 'login':    out = true; break;
      case 'register': out = register(r.data); break;
      case 'find':     out = find(r.id); break;
      case 'arrive':   out = arrive(r.id); break;
      case 'list':     out = list(); break;
      default: throw new Error('Action inconnue.');
    }
    return json_({ ok: true, data: out });
  } catch (err) {
    return json_({ ok: false, error: err.message });
  }
}

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(SHEET);
  if (!s) { s = ss.insertSheet(SHEET); s.appendRow(COLS); s.setFrozenRows(1); }
  return s;
}
function check_(pin) { if (pin !== PIN) throw new Error('Code organisateur incorrect.'); }
function safe_(v) { v = String(v == null ? '' : v).trim(); return /^[=+\-@]/.test(v) ? "'" + v : v; }
function now_() { return Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy HH:mm'); }
function toObj_(row) { const o = {}; COLS.forEach((c, i) => o[c] = String(row[i])); return o; }

function register(d) {
  const need = ['nom','prenom','age','branche','fonction','district','badge_bois','tente','deplacement'];
  need.forEach(k => { if (!d[k] || !String(d[k]).trim()) throw new Error('Champ manquant : ' + k); });
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const s = sheet_();
    const ids = s.getLastRow() > 1 ? s.getRange(2, 1, s.getLastRow() - 1, 1).getValues().flat() : [];
    const AL = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
    let id;
    do { id = 'MAN-'; for (let i = 0; i < 4; i++) id += AL[Math.floor(Math.random() * AL.length)]; } while (ids.indexOf(id) >= 0);
    s.appendRow([id, safe_(d.nom), safe_(d.prenom), safe_(d.age), safe_(d.branche), safe_(d.fonction), safe_(d.district),
                 safe_(d.badge_bois), safe_(d.tente), safe_(d.deplacement), '', '', now_()]);
    return id;
  } finally { lock.releaseLock(); }
}
function find_(id) {
  const s = sheet_();
  if (s.getLastRow() < 2) return null;
  const v = s.getRange(2, 1, s.getLastRow() - 1, COLS.length).getValues();
  for (let i = 0; i < v.length; i++) if (v[i][0] === id) return { row: i + 2, data: toObj_(v[i]) };
  return null;
}
function find(id) {
  const r = find_(String(id).trim().toUpperCase());
  return r ? r.data : null;
}
function arrive(id) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const r = find_(String(id).trim().toUpperCase());
    if (!r) throw new Error('Identifiant introuvable.');
    if (r.data.present === 'Oui') throw new Error('Déjà validé le ' + r.data.arrivee);
    const t = now_();
    sheet_().getRange(r.row, 11, 1, 2).setValues([['Oui', t]]);
    return t;
  } finally { lock.releaseLock(); }
}
function list() {
  const s = sheet_();
  if (s.getLastRow() < 2) return [];
  return s.getRange(2, 1, s.getLastRow() - 1, COLS.length).getValues().map(toObj_);
}
