/* Zählererfassung Gartenbad St. Jakob
 * Lokale App ohne Server: Daten im Browser (localStorage), Austausch über die Excel-Datei.
 * Windows (Edge/Chrome): Ordner wählen, App liest und schreibt die Excel-Datei direkt.
 * Android: Excel per Dateiauswahl einlesen, Speichern als Download.
 */
'use strict';

const APP_VERSION = '1.2.1';
const STORE_KEY = 'zaehlererfassung_gstjakob_v1';
const FILE_NAME = 'Zaehler_GstJakob.xlsx';
const MONTHS = ['Januar','Februar','März','April','Mai','Juni','Juli','August','September','Oktober','November','Dezember'];
const MON3 = ['Jan','Feb','Mrz','Apr','Mai','Jun','Jul','Aug','Sep','Okt','Nov','Dez'];
const KONFIG_COLS = ['ID','Aktiv','Block','Position','Standort','Bezeichnung','Zaehlernummer','Medium','Einheit','Faktor',
  'Einheit_Verbrauch','Vorkomma','Nachkomma','Format_geprueft','Art','Formel','Im_Total','Im_Protokoll','Hinweis'];
const ABL_COLS = ['Rundgang','Art','Periode','Datum','Zeit','ID','Block','Bezeichnung','Zaehlernummer','Stand','Status',
  'Wechsel_Endstand_alt','Wechsel_Anfangsstand_neu','Tage','Verbrauch_roh','Faktor','Verbrauch','Einheit',
  'Verbrauch_pro_Tag','Pruefung','Meldung','Bemerkung','Kuerzel','Erfasst'];
const JUMP_FACTOR = 3;          // Warnung, wenn Verbrauch/Tag > 3 × Richtwert
const DATE_TOL = 2;             // Tage Abweichung vom Solldatum
const HAS_FS = typeof window.showDirectoryPicker === 'function';

/* ------------------------------------------------------------------ Zustand */
let S = loadState();
let UI = { view: 'home', rid: null, block: null };

function blankState() {
  return { version: 1, konfig: [], richtwerte: {}, info: null, ablesungen: [], rundgaenge: {},
    settings: { kuerzel: '', lastArt: 'Halbmonatlich', mailTo: '' }, file: { lastSaved: null, lastModified: 0, konfigImport: null } };
}
function loadState() {
  try { const s = JSON.parse(localStorage.getItem(STORE_KEY)); if (s && s.version === 1) return Object.assign(blankState(), s); }
  catch (e) { console.error(e); }
  return blankState();
}
function saveState() {
  try { localStorage.setItem(STORE_KEY, JSON.stringify(S)); }
  catch (e) { alert('Speichern auf dem Gerät fehlgeschlagen: ' + e.message + '\nBitte sofort «Excel speichern».'); }
}

/* ------------------------------------------------------------------ IndexedDB (nur für den Ordner-Zugriff) */
function idb() {
  return new Promise((res, rej) => {
    const r = indexedDB.open('zaehlererfassung_gstjakob', 1);
    r.onupgradeneeded = () => r.result.createObjectStore('kv');
    r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error);
  });
}
async function idbGet(k) { const db = await idb(); return new Promise(r => { const q = db.transaction('kv').objectStore('kv').get(k); q.onsuccess = () => r(q.result); q.onerror = () => r(undefined); }); }
async function idbSet(k, v) { const db = await idb(); return new Promise(r => { const t = db.transaction('kv', 'readwrite'); t.objectStore('kv').put(v, k); t.oncomplete = () => r(); }); }
async function idbDel(k) { const db = await idb(); return new Promise(r => { const t = db.transaction('kv', 'readwrite'); t.objectStore('kv').delete(k); t.oncomplete = () => r(); }); }

/* ------------------------------------------------------------------ Hilfsfunktionen */
const $ = (sel, el = document) => el.querySelector(sel);
const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const pad = n => String(n).padStart(2, '0');
function todayISO() { const d = new Date(); return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`; }
function nowTime() { const d = new Date(); return `${pad(d.getHours())}:${pad(d.getMinutes())}`; }
function nowStamp() { const d = new Date(); return `${todayISO()} ${pad(d.getHours())}:${pad(d.getMinutes())}:${pad(d.getSeconds())}`; }
function isoToCH(iso) { if (!iso) return ''; const [y, m, d] = iso.split('-'); return `${d}.${m}.${y}`; }
function isoToDate(iso) { const [y, m, d] = iso.split('-').map(Number); return new Date(Date.UTC(y, m - 1, d)); }
function daysBetween(a, b) { return Math.round((isoToDate(b) - isoToDate(a)) / 86400000); }
function addDays(iso, n) { const d = isoToDate(iso); d.setUTCDate(d.getUTCDate() + n); return d.toISOString().slice(0, 10); }
function lastDay(y, m) { return new Date(Date.UTC(y, m, 0)).getUTCDate(); }
function serialToISO(n) { const d = new Date(Date.UTC(1899, 11, 30) + Math.round(n) * 86400000); return d.toISOString().slice(0, 10); }
function isoToSerial(iso) { return Math.round((isoToDate(iso) - Date.UTC(1899, 11, 30)) / 86400000); }
function anyToISO(v) {
  if (v == null || v === '') return '';
  if (typeof v === 'number') return serialToISO(v);
  if (v instanceof Date) return `${v.getFullYear()}-${pad(v.getMonth() + 1)}-${pad(v.getDate())}`;
  const s = String(v).trim();
  let m = s.match(/^(\d{4})-(\d{2})-(\d{2})/); if (m) return `${m[1]}-${m[2]}-${m[3]}`;
  m = s.match(/^(\d{1,2})\.(\d{1,2})\.(\d{4})/); if (m) return `${m[3]}-${pad(m[2])}-${pad(m[1])}`;
  return '';
}
function num(v) { if (v === '' || v == null) return null; if (typeof v === 'number') return v; const n = Number(String(v).replace(/['’\s]/g, '').replace(',', '.')); return isNaN(n) ? null : n; }
function fmt(n, dec = 0) {
  if (n == null || isNaN(n)) return '';
  const neg = n < 0; const s = Math.abs(n).toFixed(dec);
  let [i, d] = s.split('.'); i = i.replace(/\B(?=(\d{3})+(?!\d))/g, "'");
  return (neg ? '-' : '') + i + (d ? '.' + d : '');
}
function fmtAuto(n) { if (n == null) return ''; const a = Math.abs(n); return fmt(n, a >= 100 ? 0 : a >= 10 ? 1 : 2).replace(/(\.\d*?)0+$/, '$1').replace(/\.$/, ''); }
function unitLabel(u) { return u === 'm3' ? 'm³' : u || ''; }
function safeName(s) { return s.normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/[^A-Za-z0-9_.-]+/g, '_').replace(/_+/g, '_'); }
function toast(msg, ms = 3500) { const t = $('#toast'); t.textContent = msg; t.style.display = 'block'; clearTimeout(toast._t); toast._t = setTimeout(() => t.style.display = 'none', ms); }

/* ------------------------------------------------------------------ Konfig */
function activeMeters() { return S.konfig.filter(k => String(k.Aktiv).toLowerCase() !== 'nein').sort((a, b) => a.Position - b.Position); }
function readMeters() { return activeMeters().filter(k => k.Art !== 'berechnet'); }
function calcMeters() { return activeMeters().filter(k => k.Art === 'berechnet' && k.Im_Protokoll === 'ja'); }
function allCalcMeters() { return activeMeters().filter(k => k.Art === 'berechnet'); }
function meter(id) { return S.konfig.find(k => k.ID === id); }
function blocksOf(list) { const b = []; list.forEach(k => { if (!b.includes(k.Block)) b.push(k.Block); }); return b; }
function formatHint(k) {
  const vk = num(k.Vorkomma), nk = num(k.Nachkomma) || 0;
  const left = vk ? '0'.repeat(vk) : '0…';
  return left + (nk ? '.' + '0'.repeat(nk) : '') + ' ' + unitLabel(k.Einheit) + (num(k.Faktor) && num(k.Faktor) !== 1 ? `  (× ${k.Faktor})` : '');
}

/* ------------------------------------------------------------------ Ablesungen */
function rowsOf(rid) { return S.ablesungen.filter(r => r.rid === rid); }
function rowOf(rid, id) { return S.ablesungen.find(r => r.rid === rid && r.id === id); }
function sortRows(a, b) { return a.datum < b.datum ? -1 : a.datum > b.datum ? 1 : (a.erfasst || '') < (b.erfasst || '') ? -1 : 1; }
/** letzter gültiger Stand vor dieser Ablesung (ohne den Rundgang rid) */
function prevReading(id, rid, datum) {
  const c = S.ablesungen.filter(r => r.id === id && r.rid !== rid && r.stand != null && r.datum <= datum);
  c.sort(sortRows); return c.length ? c[c.length - 1] : null;
}
function consumption(row, prev) {
  if (!row || row.stand == null || !prev) return null;
  const raw = row.wechselAlt != null ? (row.wechselAlt - prev.stand) + (row.stand - (row.wechselNeu || 0)) : row.stand - prev.stand;
  const days = daysBetween(prev.datum, row.datum);
  return { raw, days, rate: raw / Math.max(days, 1) };
}
function refRate(k, prev, row) {
  // Richtwert des Monats in der Mitte des Zeitraums, sonst Tagesverbrauch der Vorperiode
  const mid = addDays(prev.datum, Math.floor(daysBetween(prev.datum, row.datum) / 2));
  const mo = Number(mid.slice(5, 7));
  const rw = S.richtwerte[k.ID];
  if (rw && rw[mo - 1] != null && rw[mo - 1] !== '') return { rate: Number(rw[mo - 1]), src: 'Richtwert ' + MON3[mo - 1] };
  const pp = prevReading(k.ID, prev.rid, prev.datum);
  if (pp && pp !== prev && pp.datum < prev.datum) { const c = consumption(prev, pp); if (c) return { rate: c.rate, src: 'Vorperiode' }; }
  return null;
}

/* ------------------------------------------------------------------ Prüfung einer Eingabe */
function checkInput(k, str, ctx) {
  // ctx: {prev, datum, wechselAlt, wechselNeu}
  const res = { level: 'ok', block: false, msgs: [], value: null, cons: null };
  const rank = { info: 0, ok: 0, gelb: 1, rot: 2 };
  const add = (lvl, msg, block) => { res.msgs.push({ lvl, msg }); if (rank[lvl] > rank[res.level]) res.level = lvl; if (block) res.block = true; };
  str = (str || '').trim();
  if (!str) { res.level = 'leer'; return res; }
  const m = str.match(/^(\d*)([.,](\d*))?$/);
  if (!m || (!m[1] && !m[3])) { add('rot', 'Nur Ziffern und ein Dezimalzeichen (Komma oder Punkt).', true); return res; }
  const intPart = (m[1] || '0').replace(/^0+(?=\d)/, ''); const dec = m[3] || ''; const hasSep = !!m[2];
  const vk = num(k.Vorkomma), nk = num(k.Nachkomma) || 0, strict = String(k.Format_geprueft).toLowerCase() === 'ja';
  const pv = ctx.prev;
  if (pv && ctx.wechselAlt == null && nk > 0 && !hasSep && pv.stand > 0 && Number(intPart) >= pv.stand * Math.pow(10, nk) / 2) {
    add('rot', `Komma vergessen? Erwartet etwa ${fmt(pv.stand, nk)}.`, true); return res;
  }
  if (vk && intPart.length > vk) add(strict ? 'rot' : 'gelb', `Mehr Stellen vor dem Komma als der Zähler hat (${intPart.length} statt ${vk}).` + (strict ? '' : ' Format noch nicht geprüft.'), strict);
  if (dec.length > nk) add(strict ? 'rot' : 'gelb', nk ? `Zu viele Dezimalstellen (erwartet ${nk}).` : 'Dieser Zähler wird ohne Dezimalstellen abgelesen.', strict);
  if (nk > 0 && dec.length < nk) add('gelb', `Dezimalstellen fehlen? Erwartet ${nk}, z.B. ${fmt(Number(intPart), nk)}.`);
  if (res.block) return res;
  const v = Number(intPart + (dec ? '.' + dec : '')); res.value = v;
  const prev = ctx.prev;
  if (!prev) { add('info', 'Kein Vorwert: Dieser Stand gilt als Startstand.'); return res; }
  const wechsel = ctx.wechselAlt != null;
  if (wechsel && ctx.wechselAlt < prev.stand) add('rot', 'Endstand des alten Zählers ist tiefer als der letzte Stand.');
  const prevDigits = String(Math.trunc(prev.stand)).length;
  if (!wechsel && intPart.length !== prevDigits) add('gelb', `Andere Stellenzahl als beim letzten Stand (${intPart.length} statt ${prevDigits}).`);
  if (!wechsel && v < prev.stand) { add('rot', `Stand ist tiefer als der letzte Stand (${fmt(prev.stand, nk)} am ${isoToCH(prev.datum)}). Zählerwechsel?`); return res; }
  const row = { stand: v, datum: ctx.datum, wechselAlt: ctx.wechselAlt, wechselNeu: ctx.wechselNeu };
  const c = consumption(row, prev); res.cons = c;
  if (c) {
    const ref = refRate(k, prev, row); res.ref = ref;
    const minAbs = 2 * Math.pow(10, -nk);
    if (ref) {
      if (ref.rate === 0 && c.raw > minAbs) add('gelb', `Zähler läuft, steht in dieser Zeit sonst still (${ref.src}).`);
      else if (ref.rate > 0 && c.rate > JUMP_FACTOR * ref.rate && c.raw - ref.rate * Math.max(c.days, 1) > minAbs)
        add('gelb', `Ungewöhnlich hoher Verbrauch: ${fmtAuto(c.rate)}/Tag, ${ref.src} ${fmtAuto(ref.rate)}/Tag.`);
    }
  }
  if (!res.msgs.length) add('ok', 'Plausibel.');
  return res;
}

/* ------------------------------------------------------------------ Rundgang */
function suggestPeriod(art, iso) {
  const [y, m, d] = iso.split('-').map(Number);
  if (art === 'Halbmonatlich') {
    if (d <= 7) { const pm = m === 1 ? 12 : m - 1, py = m === 1 ? y - 1 : y; return { label: `Ende ${MONTHS[pm - 1]} ${py}`, soll: `${py}-${pad(pm)}-${pad(lastDay(py, pm))}` }; }
    if (d <= 22) return { label: `Mitte ${MONTHS[m - 1]} ${y}`, soll: `${y}-${pad(m)}-15` };
    return { label: `Ende ${MONTHS[m - 1]} ${y}`, soll: `${y}-${pad(m)}-${pad(lastDay(y, m))}` };
  }
  if (d <= 15) { const pm = m === 1 ? 12 : m - 1, py = m === 1 ? y - 1 : y; return { label: `Ende ${MONTHS[pm - 1]} ${py}`, soll: `${py}-${pad(pm)}-${pad(lastDay(py, pm))}` }; }
  return { label: `Ende ${MONTHS[m - 1]} ${y}`, soll: `${y}-${pad(m)}-${pad(lastDay(y, m))}` };
}
function periodOptions(art, iso) {
  const [y, m] = iso.split('-').map(Number); const out = [];
  for (let off = -1; off <= 0; off++) {
    let mm = m + off, yy = y; if (mm < 1) { mm = 12; yy--; }
    if (art === 'Halbmonatlich') out.push({ label: `Mitte ${MONTHS[mm - 1]} ${yy}`, soll: `${yy}-${pad(mm)}-15` });
    out.push({ label: `Ende ${MONTHS[mm - 1]} ${yy}`, soll: `${yy}-${pad(mm)}-${pad(lastDay(yy, mm))}` });
  }
  return out;
}
function openRound() { return Object.values(S.rundgaenge).find(r => r.status === 'offen'); }
function roundMeters(rg) { const list = readMeters(); return rg.art === 'Zwischenablesung' ? list.filter(k => (rg.ids || []).includes(k.ID)) : list; }

function rowState(rg, k) {
  const row = rowOf(rg.id, k.ID);
  if (!row) return 'leer';
  if (row.status && row.status !== 'abgelesen') return 'status';
  if (row.stand == null) return 'leer';
  return row.pruefung || 'ok';
}
function roundProgress(rg) {
  const ms = roundMeters(rg); let done = 0, gelb = 0, rot = 0, offen = 0;
  ms.forEach(k => {
    const st = rowState(rg, k); const row = rowOf(rg.id, k.ID);
    if (st !== 'leer') done++;
    if ((st === 'gelb' || st === 'rot') && !row.bestaetigt) offen++;
    if (st === 'gelb') gelb++; if (st === 'rot') rot++;
  });
  return { total: ms.length, done, gelb, rot, unbestaetigt: offen };
}

/* ------------------------------------------------------------------ Berechnete Zähler */
/** Formel in Koeffizienten der abgelesenen Zähler auflösen (rekursiv) */
function expand(id, depth = 0) {
  const k = meter(id); if (!k || depth > 20) return null;
  if (k.Art !== 'berechnet') return new Map([[id, 1]]);
  const out = new Map(); let sign = 1;
  for (const t of String(k.Formel || '').trim().split(/\s+/)) {
    if (!t) continue;
    if (t === '+') { sign = 1; continue; } if (t === '-' || t === '−') { sign = -1; continue; }
    const sub = expand(t, depth + 1); if (!sub) return null;
    sub.forEach((c, i) => out.set(i, (out.get(i) || 0) + sign * c)); sign = 1;
  }
  return out;
}
function calcValue(k, rid) {
  const ex = expand(k.ID); if (!ex || !ex.size) return null;
  let sum = 0;
  for (const [id, c] of ex) {
    if (!c) continue;
    const row = rowOf(rid, id); if (!row) return null;
    const cons = consumption(row, prevReading(id, rid, row.datum)); if (!cons) return null;
    sum += c * cons.raw * (num(meter(id).Faktor) || 1);
  }
  return sum;
}

/* ------------------------------------------------------------------ Excel lesen */
function readWorkbook(buf) {
  const wb = XLSX.read(buf, { type: 'array' });
  const need = ['Konfig', 'Ablesungen'];
  for (const n of need) if (!wb.Sheets[n]) throw new Error(`Reiter «${n}» fehlt in der Excel-Datei.`);
  const konfig = XLSX.utils.sheet_to_json(wb.Sheets.Konfig, { defval: '' }).filter(r => String(r.ID).trim())
    .map(r => {
      const k = {}; KONFIG_COLS.forEach(c => k[c] = r[c] == null ? '' : r[c]);
      k.ID = String(k.ID).trim(); k.Position = num(k.Position) ?? 9999; k.Faktor = num(k.Faktor) || 1;
      k.Nachkomma = num(k.Nachkomma) || 0; k.Vorkomma = num(k.Vorkomma) ?? '';
      k.Art = String(k.Art || 'ablesen').trim().toLowerCase() === 'berechnet' ? 'berechnet' : 'ablesen';
      k.Aktiv = String(k.Aktiv || 'ja').trim().toLowerCase() === 'nein' ? 'nein' : 'ja';
      k.Zaehlernummer = String(k.Zaehlernummer); k.Block = String(k.Block || 'Ohne Block');
      k.Im_Protokoll = String(k.Im_Protokoll || 'nein').trim().toLowerCase() === 'ja' ? 'ja' : 'nein';
      return k;
    });
  const ids = new Set(); const dup = [];
  konfig.forEach(k => { if (ids.has(k.ID)) dup.push(k.ID); ids.add(k.ID); });
  if (dup.length) throw new Error('Doppelte ID in der Konfig: ' + dup.join(', '));
  konfig.filter(k => k.Art === 'berechnet').forEach(k => String(k.Formel).split(/\s+/).forEach(t => {
    if (t && !['+', '-', '−'].includes(t) && !ids.has(t)) throw new Error(`Formel von ${k.ID} nennt unbekannte ID ${t}.`);
  }));
  const byId = new Map(konfig.map(k => [k.ID, k]));
  const visit = (id, path) => {
    const k = byId.get(id); if (!k || k.Art !== 'berechnet') return;
    if (path.includes(id)) throw new Error('Formeln verweisen im Kreis: ' + path.concat(id).join(' → '));
    String(k.Formel).split(/\s+/).filter(t => t && !['+', '-', '−'].includes(t)).forEach(t => visit(t, path.concat(id)));
  };
  konfig.forEach(k => visit(k.ID, []));
  const richtwerte = {};
  if (wb.Sheets.Richtwerte) XLSX.utils.sheet_to_json(wb.Sheets.Richtwerte, { defval: '' }).forEach(r => {
    if (!r.ID) return; richtwerte[String(r.ID).trim()] = MON3.map(m => num(r[m]));
  });
  const ablesungen = XLSX.utils.sheet_to_json(wb.Sheets.Ablesungen, { defval: '' })
    .filter(r => r.ID && r.Rundgang && String(r.Status).toLowerCase() !== 'berechnet')
    .map(r => ({
      rid: String(r.Rundgang), id: String(r.ID).trim(), art: String(r.Art || ''), periode: String(r.Periode || ''),
      datum: anyToISO(r.Datum), zeit: String(r.Zeit || ''), zaehlernummer: String(r.Zaehlernummer || ''),
      stand: num(r.Stand), status: String(r.Status || 'abgelesen'), wechselAlt: num(r.Wechsel_Endstand_alt), wechselNeu: num(r.Wechsel_Anfangsstand_neu),
      pruefung: String(r.Pruefung || 'ok'), meldung: String(r.Meldung || ''), bestaetigt: true,
      bemerkung: String(r.Bemerkung || ''), kuerzel: String(r.Kuerzel || ''), erfasst: String(r.Erfasst || '')
    })).filter(r => r.datum);
  let info = null;
  if (wb.Sheets.Info) info = XLSX.utils.sheet_to_json(wb.Sheets.Info, { header: 1, defval: '' });
  return { konfig, richtwerte, ablesungen, info };
}

function importPlan(data) {
  const oldIds = new Map(S.konfig.map(k => [k.ID, k]));
  const neu = [], geaendert = [], deaktiviert = [], fehlt = [];
  data.konfig.forEach(k => {
    const o = oldIds.get(k.ID);
    if (!o) { neu.push(k.ID); return; }
    if (o.Aktiv !== 'nein' && k.Aktiv === 'nein') deaktiviert.push(k.ID);
    else if (KONFIG_COLS.some(c => String(o[c]) !== String(k[c]))) geaendert.push(k.ID);
  });
  S.konfig.forEach(k => { if (!data.konfig.find(n => n.ID === k.ID)) fehlt.push(k.ID); });
  const open = new Set(Object.values(S.rundgaenge).filter(r => r.status === 'offen').map(r => r.id));
  let added = 0, updated = 0, kept = 0;
  const idx = new Map(S.ablesungen.map(r => [r.rid + '|' + r.id, r]));
  data.ablesungen.forEach(r => {
    const o = idx.get(r.rid + '|' + r.id);
    if (!o) added++;
    else if (open.has(r.rid)) kept++;
    else if (o.stand !== r.stand || o.datum !== r.datum || o.status !== r.status || o.bemerkung !== r.bemerkung) updated++;
  });
  return { neu, geaendert, deaktiviert, fehlt, added, updated, kept };
}

function applyImport(data) {
  S.konfig = data.konfig; S.richtwerte = data.richtwerte; if (data.info) S.info = data.info;
  const open = new Set(Object.values(S.rundgaenge).filter(r => r.status === 'offen').map(r => r.id));
  const idx = new Map(S.ablesungen.map((r, i) => [r.rid + '|' + r.id, i]));
  data.ablesungen.forEach(r => {
    const key = r.rid + '|' + r.id;
    if (!idx.has(key)) { S.ablesungen.push(r); idx.set(key, S.ablesungen.length - 1); }
    else if (!open.has(r.rid)) S.ablesungen[idx.get(key)] = r;
  });
  // Rundgänge aus den Ablesungen ableiten
  S.ablesungen.forEach(r => {
    if (!S.rundgaenge[r.rid]) S.rundgaenge[r.rid] = { id: r.rid, art: r.art || 'Import', periode: r.periode || '', datum: r.datum, kuerzel: r.kuerzel, status: 'abgeschlossen', erstellt: r.erfasst || '' };
    const rg = S.rundgaenge[r.rid]; if (rg.status !== 'offen' && r.datum > rg.datum) rg.datum = r.datum;
  });
  S.file.konfigImport = nowStamp();
  saveState();
}

/* ------------------------------------------------------------------ Excel schreiben */
function cellDate(iso) { return iso ? { t: 'n', v: isoToSerial(iso), z: 'dd.mm.yyyy' } : null; }
function buildWorkbook() {
  const wb = XLSX.utils.book_new();
  const info = S.info || [['Zählererfassung Gartenbad St. Jakob'], ['Konfiguration und Sicherung der App «Zählererfassung».']];
  const wsI = XLSX.utils.aoa_to_sheet(info); wsI['!cols'] = [{ wch: 14 }, { wch: 120 }]; XLSX.utils.book_append_sheet(wb, wsI, 'Info');
  const kRows = [KONFIG_COLS].concat(S.konfig.slice().sort((a, b) => a.Position - b.Position).map(k => KONFIG_COLS.map(c => k[c] === '' ? null : k[c])));
  const wsK = XLSX.utils.aoa_to_sheet(kRows);
  wsK['!cols'] = [8, 7, 16, 9, 34, 60, 18, 13, 8, 7, 10, 9, 10, 10, 10, 40, 10, 11, 40].map(w => ({ wch: w }));
  wsK['!autofilter'] = { ref: wsK['!ref'] }; XLSX.utils.book_append_sheet(wb, wsK, 'Konfig');
  const rRows = [['ID', 'Bezeichnung', 'Einheit'].concat(MON3)];
  S.konfig.slice().sort((a, b) => a.Position - b.Position).forEach(k => { const rw = S.richtwerte[k.ID]; if (rw) rRows.push([k.ID, k.Bezeichnung, k.Einheit].concat(rw.map(v => v == null ? null : v))); });
  const wsR = XLSX.utils.aoa_to_sheet(rRows); wsR['!cols'] = [8, 60, 8].concat(Array(12).fill(9)).map(w => ({ wch: w }));
  XLSX.utils.book_append_sheet(wb, wsR, 'Richtwerte');
  const aRows = [ABL_COLS];
  const rows = S.ablesungen.slice().sort((a, b) => sortRows(a, b) || (a.id < b.id ? -1 : 1));
  rows.forEach(r => {
    const k = meter(r.id) || {}; const c = consumption(r, prevReading(r.id, r.rid, r.datum)); const f = num(k.Faktor) || 1;
    aRows.push([r.rid, r.art, r.periode, cellDate(r.datum), r.zeit, r.id, k.Block || '', k.Bezeichnung || '', r.zaehlernummer || k.Zaehlernummer || '',
      r.stand, r.status, r.wechselAlt, r.wechselNeu, c ? c.days : null, c ? round(c.raw, 3) : null, f, c ? round(c.raw * f, 3) : null,
      k.Einheit_Verbrauch || '', c ? round(c.rate * f, 3) : null, r.pruefung, r.meldung, r.bemerkung, r.kuerzel, r.erfasst]);
  });
  Object.values(S.rundgaenge).filter(rg => rg.status === 'abgeschlossen' && rg.art !== 'Startstand' && !String(rg.art).startsWith('Import')).forEach(rg => {
    calcMeters().forEach(k => {
      const v = calcValue(k, rg.id); if (v == null) return;
      aRows.push([rg.id, rg.art, rg.periode, cellDate(rg.datum), '', k.ID, k.Block, k.Bezeichnung, '', null, 'berechnet', null, null, null, null, 1, round(v, 3), k.Einheit_Verbrauch, null, '', 'Formel: ' + k.Formel, '', '', '']);
    });
  });
  const wsA = XLSX.utils.aoa_to_sheet(aRows);
  wsA['!cols'] = [20, 14, 16, 11, 7, 8, 16, 50, 16, 12, 13, 12, 12, 7, 12, 7, 12, 8, 12, 9, 40, 36, 8, 18].map(w => ({ wch: w }));
  wsA['!autofilter'] = { ref: wsA['!ref'] }; XLSX.utils.book_append_sheet(wb, wsA, 'Ablesungen');
  return XLSX.write(wb, { bookType: 'xlsx', type: 'array', compression: true });
}
function round(v, d) { const p = Math.pow(10, d); return Math.round(v * p) / p; }

/* ------------------------------------------------------------------ Dateien: Windows-Ordner oder Download */
async function getDir(interactive) {
  if (!HAS_FS) return null;
  const h = await idbGet('dir'); if (!h) return null;
  try {
    let p = await h.queryPermission({ mode: 'readwrite' });
    if (p !== 'granted' && interactive) p = await h.requestPermission({ mode: 'readwrite' });
    return p === 'granted' ? h : null;
  } catch (e) { return null; }
}
async function chooseDir() {
  try {
    const h = await window.showDirectoryPicker({ id: 'zaehlererfassung', mode: 'readwrite' });
    await idbSet('dir', h); S.file.dirName = h.name; saveState(); toast('Ordner «' + h.name + '» verbunden.'); return h;
  } catch (e) { if (e.name !== 'AbortError') alert('Ordner konnte nicht gewählt werden: ' + e.message); return null; }
}
function download(data, name, mime) {
  const blob = data instanceof Blob ? data : new Blob([data], { type: mime });
  const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name;
  document.body.appendChild(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 2000);
}
async function writeFile(dir, name, data) {
  const fh = await dir.getFileHandle(name, { create: true }); const w = await fh.createWritable(); await w.write(data); await w.close();
  return (await fh.getFile()).lastModified;
}
async function saveExcel(silentOk) {
  const data = buildWorkbook();
  const dir = await getDir(true);
  if (dir) {
    try {
      // Sicherung der bisherigen Datei
      try {
        const old = await (await dir.getFileHandle(FILE_NAME)).getFile();
        const sich = await dir.getDirectoryHandle('Sicherung', { create: true });
        const d = new Date(); const stamp = `${d.getFullYear()}${pad(d.getMonth() + 1)}${pad(d.getDate())}-${pad(d.getHours())}${pad(d.getMinutes())}${pad(d.getSeconds())}`;
        await writeFile(sich, `Zaehler_GstJakob_${stamp}.xlsx`, await old.arrayBuffer());
        await pruneBackups(sich, 30);
      } catch (e) { /* keine alte Datei */ }
      const lm = await writeFile(dir, FILE_NAME, data);
      S.file.lastSaved = nowStamp(); S.file.lastModified = lm; saveState();
      if (!silentOk) toast('Excel gespeichert in «' + dir.name + '».');
      return true;
    } catch (e) {
      console.error(e);
      if (confirm('Die Excel-Datei konnte nicht im Ordner gespeichert werden. Ist sie gerade in Excel geöffnet?\n\nOK = Datei stattdessen herunterladen\nAbbrechen = Excel schliessen und nochmals versuchen')) {
        download(data, FILE_NAME, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
        S.file.lastSaved = nowStamp(); saveState(); return true;
      }
      return false;
    }
  }
  download(data, FILE_NAME, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  S.file.lastSaved = nowStamp(); saveState();
  if (!silentOk) toast('Excel heruntergeladen. Bitte die alte Datei damit ersetzen.', 6000);
  return true;
}
async function pruneBackups(dir, keep) {
  const names = []; for await (const [n, h] of dir.entries()) if (h.kind === 'file' && n.endsWith('.xlsx')) names.push(n);
  names.sort(); for (const n of names.slice(0, Math.max(0, names.length - keep))) await dir.removeEntry(n);
}
async function savePdf(rid) {
  const { blob, name } = buildPdf(rid);
  const dir = await getDir(true);
  if (dir) {
    try { const p = await dir.getDirectoryHandle('Protokolle', { create: true }); await writeFile(p, name, blob); toast('PDF gespeichert: Protokolle/' + name); return; }
    catch (e) { console.error(e); }
  }
  download(blob, name, 'application/pdf');
}
async function excelFromFolder() {
  const dir = await getDir(true); if (!dir) return null;
  try { const f = await (await dir.getFileHandle(FILE_NAME)).getFile(); return f; }
  catch (e) { alert(`Im Ordner «${dir.name}» liegt keine Datei «${FILE_NAME}».`); return null; }
}
function pickFile() {
  return new Promise(res => {
    const i = document.createElement('input'); i.type = 'file'; i.accept = '.xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
    i.onchange = () => res(i.files[0] || null); i.click();
  });
}

/* ------------------------------------------------------------------ Import-Ablauf */
async function doImport(fromFolder) {
  const f = fromFolder ? await excelFromFolder() : await pickFile();
  if (!f) return;
  let data;
  try { data = readWorkbook(await f.arrayBuffer()); }
  catch (e) { alert('Excel konnte nicht gelesen werden:\n' + e.message); return; }
  const p = importPlan(data);
  const first = !S.konfig.length;
  const li = (t, ids) => ids.length ? `<li>${t}: ${ids.length} <span class="muted small">(${esc(ids.slice(0, 12).join(', '))}${ids.length > 12 ? ' …' : ''})</span></li>` : '';
  const html = `<h2>Excel einlesen</h2><p class="muted small">${esc(f.name)}, geändert ${new Date(f.lastModified).toLocaleString('de-CH')}</p>
    <h3>Zählerliste</h3>${first ? `<p>${data.konfig.length} Zähler werden übernommen.</p>` : `<ul>${li('Neu', p.neu)}${li('Geändert', p.geaendert)}${li('Deaktiviert', p.deaktiviert)}${li('Fehlen in der Datei (werden entfernt, Ablesungen bleiben)', p.fehlt)}</ul>
    ${!p.neu.length && !p.geaendert.length && !p.deaktiviert.length && !p.fehlt.length ? '<p>Keine Änderungen.</p>' : ''}`}
    <h3>Ablesungen</h3><ul><li>Neu aus der Datei: ${p.added}</li><li>Aus der Datei aktualisiert: ${p.updated}</li>${p.kept ? `<li>Offener Rundgang in der App bleibt unverändert: ${p.kept}</li>` : ''}</ul>
    <div class="row" style="justify-content:flex-end;margin-top:14px"><button data-x="no">Abbrechen</button><button class="primary" data-x="ok">Übernehmen</button></div>`;
  if (await modal(html)) {
    applyImport(data);
    if (fromFolder) S.file.lastModified = f.lastModified;
    saveState(); toast('Excel übernommen.'); render();
  }
}

/* ------------------------------------------------------------------ Modal */
function modal(html) {
  return new Promise(res => {
    const bg = document.createElement('div'); bg.className = 'modal-bg'; bg.innerHTML = `<div class="modal">${html}</div>`;
    document.body.appendChild(bg);
    bg.addEventListener('click', e => { const x = e.target.closest('[data-x]'); if (!x) return; const v = x.dataset.x; bg.remove(); res(v === 'ok' ? true : v === 'no' ? false : v); });
  });
}

/* ------------------------------------------------------------------ Ansichten */
function setHeader(title, home) { $('#title').textContent = title; $('#btnHome').hidden = !home; }
function render() { ({ home: viewHome, start: viewStart, round: viewRound, close: viewClose, done: viewDone, history: viewHistory, analysis: viewAnalysis })[UI.view](); window.scrollTo(0, 0); }
function go(view, extra) { Object.assign(UI, { view }, extra || {}); render(); }
$('#btnHome').onclick = () => go('home');

/* ---------- Übersicht */
const ICON = {
  meter: '<svg viewBox="0 0 24 24" width="34" height="34" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="9"/><path d="M12 12l4-3"/><rect x="8" y="14.5" width="8" height="3" rx="1"/><path d="M7 7.5h.01M17 7.5h.01M12 5.5h.01"/></svg>',
  chart: '<svg viewBox="0 0 24 24" width="34" height="34" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M4 20h16"/><rect x="6" y="11" width="3" height="7" rx="1"/><rect x="11" y="6" width="3" height="12" rx="1"/><rect x="16" y="13" width="3" height="5" rx="1"/></svg>',
  doc: '<svg viewBox="0 0 24 24" width="34" height="34" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M14 3H7a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2V8z"/><path d="M14 3v5h5M9 13h6M9 17h6"/></svg>'
};
/** nächste Soll-Ablesung nach dem gewählten Rhythmus, die noch keinen Rundgang hat */
function nextReading() {
  const t = todayISO(); const [y, m] = t.split('-').map(Number);
  const art = m >= 3 && m <= 10 ? 'Halbmonatlich' : 'Monatlich';   // Rhythmus: 1.3.–31.10. halbmonatlich, sonst monatlich
  const done = new Set(Object.values(S.rundgaenge).filter(r => r.art === art || r.art === 'Halbmonatlich' || r.art === 'Monatlich').map(r => r.periode));
  const c = [];
  for (let off = -1; off <= 2; off++) {
    let mm = m + off, yy = y; if (mm < 1) { mm += 12; yy--; } if (mm > 12) { mm -= 12; yy++; }
    if (art === 'Halbmonatlich') c.push({ label: `Mitte ${MONTHS[mm - 1]} ${yy}`, soll: `${yy}-${pad(mm)}-15` });
    c.push({ label: `Ende ${MONTHS[mm - 1]} ${yy}`, soll: `${yy}-${pad(mm)}-${pad(lastDay(yy, mm))}` });
  }
  return { art, next: c.find(x => !done.has(x.label) && daysBetween(x.soll, t) <= DATE_TOL) };
}
function teaser() {
  try {
    if (typeof value !== 'function' || !meter('AW-01')) return '';
    SEG_CACHE = new Map();
    const ys = [...new Set(S.ablesungen.filter(r => r.stand != null && r.datum.slice(5, 7) >= '03' && r.datum.slice(5, 7) <= '10').map(r => Number(r.datum.slice(0, 4))))].sort((a, b) => b - a);
    for (const y of ys) { const r = value('AW-01', dayNo(`${y}-03-01`), dayNo(`${y}-11-01`)); if (r.v != null) return `Netzwasser Saison ${y}: ${fmtAuto(r.v)} m³`; }
  } catch (e) { console.warn(e); }
  return 'Verbrauch nach Ansicht, Zeitraum und Zähler';
}

async function viewHome() {
  setHeader('Zählererfassung Gartenbad St. Jakob', false);
  const app = $('#app'); const rg = openRound(); const nRead = readMeters().length;
  const closed = Object.values(S.rundgaenge).filter(r => r.status === 'abgeschlossen' && !String(r.art).startsWith('Import') && r.art !== 'Startstand')
    .sort((a, b) => ((a.abgeschlossen || a.datum) < (b.abgeschlossen || b.datum) ? 1 : -1));
  const last = closed[0];
  const unsaved = last && last.abgeschlossen && (!S.file.lastSaved || S.file.lastSaved < last.abgeschlossen);
  const dirH = HAS_FS ? await idbGet('dir') : null;
  const nr = nextReading(); const p = rg ? roundProgress(rg) : null;
  const hasData = S.konfig.length > 0;
  app.innerHTML = `
    ${!hasData ? `<div class="banner info"><b>Erster Start:</b> Bitte zuerst die Excel-Datei «${FILE_NAME}» einlesen. ${HAS_FS ? 'Unter Windows den Ordner wählen, in dem sie liegt.' : ''}
      <div class="row" style="margin-top:8px">${HAS_FS ? '<button class="small primary" id="bFirstDir">Ordner wählen</button>' : ''}<button class="small" id="bFirstImp">Excel-Datei einlesen</button></div></div>` : ''}
    ${unsaved ? `<div class="banner warn"><b>Nicht gesichert:</b> Der letzte Rundgang ist noch nicht im Excel gespeichert. <button class="small" id="bSaveNow">Jetzt speichern</button></div>` : ''}
    <div id="newerBanner"></div>
    <div class="hero">
      <button class="htile main" id="bMain" ${hasData ? '' : 'disabled'}>
        <span class="hicon">${ICON.meter}</span>
        <span class="htitle">${rg ? 'Rundgang fortsetzen' : 'Neuer Rundgang'}</span>
        ${rg ? `<span class="hsub">${esc(rg.periode)} · ${esc(rg.kuerzel)}</span>
          <span class="bar"><span style="width:${Math.round(100 * p.done / Math.max(p.total, 1))}%"></span></span><span class="hsub">${p.done} von ${p.total} erfasst</span>`
          : `<span class="hsub">${nr.next ? `Nächste Ablesung: ${esc(nr.next.label.replace(/ \d{4}$/, ''))} (${isoToCH(nr.next.soll).slice(0, 6)}) · ${esc(nr.art)}` : esc(nr.art)}</span>`}
      </button>
      <button class="htile" id="bAn" ${S.ablesungen.length ? '' : 'disabled'}>
        <span class="hicon">${ICON.chart}</span><span class="htitle">Auswertung</span><span class="hsub">${esc(teaser())}</span>
      </button>
      <div class="htile" id="tHist" role="button" tabindex="0">
        <span class="hicon">${ICON.doc}</span><span class="htitle">Verlauf und PDF</span>
        <span class="hsub">${last ? `Letzter Rundgang: ${esc(last.periode)}<br>${isoToCH(last.datum)} · ${esc(last.kuerzel || '')}` : 'Noch kein Rundgang abgeschlossen'}</span>
        ${last ? '<span class="row" style="margin-top:8px"><button class="small" id="bLastMail">E-Mail</button><button class="small" id="bLastPdf">PDF</button></span>' : ''}
      </div>
    </div>
    <div class="statusline">
      <span class="dot ${!hasData ? 'grau' : unsaved ? 'gelb' : 'gruen'}"></span>
      <span>${nRead} Zähler</span><span class="sep">·</span>
      <span>${HAS_FS ? (dirH ? 'Ordner ' + esc(dirH.name) : 'kein Ordner verbunden') : 'Datei-Modus'}</span><span class="sep">·</span>
      <span>${S.file.lastSaved ? 'gesichert ' + esc(isoToCH(S.file.lastSaved.slice(0, 10)).slice(0, 6) + ' ' + S.file.lastSaved.slice(11, 16)) : 'noch nicht gesichert'}</span>
    </div>
    <details class="card settings"><summary>Daten und Einstellungen</summary>
      <h3>Excel-Datei</h3>
      <div class="row">
        ${HAS_FS && dirH ? '<button id="bImpDir">Excel aus Ordner einlesen</button>' : ''}
        <button id="bImp">${HAS_FS ? 'Andere Excel-Datei einlesen' : 'Excel einlesen'}</button>
        <button id="bSave" ${hasData ? '' : 'disabled'}>Excel speichern</button>
      </div>
      <p class="small muted">Zählerliste: ${S.file.konfigImport ? 'eingelesen ' + esc(S.file.konfigImport) : 'noch nicht eingelesen'} · Excel: ${S.file.lastSaved ? 'gespeichert ' + esc(S.file.lastSaved) : 'noch nie gespeichert'}</p>
      ${HAS_FS ? `<h3>Ordner</h3><div class="row"><button id="bDir">${dirH ? 'Ordner wechseln' : 'Ordner wählen'}</button>${dirH ? '<button id="bDirOff">Ordner trennen</button>' : ''}</div>` : ''}
      <h3>E-Mail</h3>
      <div class="field"><span>Empfänger nach dem Abschluss (mehrere mit Komma)</span><input type="text" id="fMailHome" value="${esc(S.settings.mailTo)}" inputmode="email" autocomplete="off"></div>
      <h3>Gerät</h3>
      <button id="bWipe" class="small danger">Daten auf diesem Gerät löschen</button>
      <p class="small muted">Version ${APP_VERSION}. Die Ablesungen sind nur auf diesem Gerät gespeichert, bis sie ins Excel gespeichert werden.</p>
    </details>`;
  const on = (id, fn) => { const e = $('#' + id); if (e) e.onclick = fn; };
  on('bMain', () => rg ? go('round', { rid: rg.id, block: null }) : go('start'));
  on('bAn', () => go('analysis'));
  const th = $('#tHist'); th.onclick = e => { if (e.target.closest('button')) return; if (Object.keys(S.rundgaenge).length) go('history'); };
  th.onkeydown = e => { if (e.key === 'Enter') th.click(); };
  on('bLastMail', () => sendMail(last.id));
  on('bLastPdf', () => savePdf(last.id));
  const dirFlow = async () => { if (await chooseDir()) { render(); if (confirm('Excel-Datei aus diesem Ordner jetzt einlesen?')) doImport(true); } };
  on('bDir', dirFlow); on('bFirstDir', dirFlow);
  on('bImpDir', () => doImport(true));
  on('bImp', () => doImport(false)); on('bFirstImp', () => doImport(false));
  on('bSave', async () => { await saveExcel(); render(); });
  on('bSaveNow', async () => { await saveExcel(); render(); });
  on('bDirOff', async () => { await idbDel('dir'); render(); });
  const mh = $('#fMailHome'); if (mh) mh.onchange = () => { S.settings.mailTo = mh.value.trim(); saveState(); toast('Empfänger gespeichert.'); };
  on('bWipe', async () => {
    if (!confirm('Alle Daten dieser App auf diesem Gerät löschen? Was nicht im Excel gespeichert ist, geht verloren.')) return;
    if (!confirm('Wirklich löschen?')) return;
    localStorage.removeItem(STORE_KEY); S = blankState(); render();
  });
  if (dirH) {
    try {
      const perm = await dirH.queryPermission({ mode: 'readwrite' });
      if (perm === 'granted') {
        const f = await (await dirH.getFileHandle(FILE_NAME)).getFile();
        if (f.lastModified > (S.file.lastModified || 0) + 2000) {
          $('#newerBanner').innerHTML = `<div class="banner warn">Die Excel-Datei im Ordner wurde seit dem letzten Einlesen oder Speichern geändert (${new Date(f.lastModified).toLocaleString('de-CH')}). <button class="small" id="bImpNew">Jetzt einlesen</button></div>`;
          $('#bImpNew').onclick = () => doImport(true);
        }
      } else {
        $('#newerBanner').innerHTML = `<div class="banner info">Zugriff auf den Ordner «${esc(dirH.name)}» bestätigen. <button class="small" id="bPerm">Zugriff erlauben</button></div>`;
        $('#bPerm').onclick = async () => { await getDir(true); render(); };
      }
    } catch (e) { /* Datei fehlt */ }
  }
}

function viewStart() {
  const edit = UI.editRid ? S.rundgaenge[UI.editRid] : null;
  setHeader(edit ? 'Rundgang bearbeiten' : 'Neuer Rundgang', true);
  const app = $('#app'); const today = todayISO();
  let art = edit ? edit.art : (S.settings.lastArt || 'Halbmonatlich');
  const datum0 = edit ? edit.datum : today, kuerzel0 = edit ? edit.kuerzel : S.settings.kuerzel;
  app.innerHTML = `
    ${edit ? '<div class="banner info">Änderungen gelten für alle bereits erfassten Werte dieses Rundgangs. Die erfassten Stände bleiben erhalten.</div>' : ''}
    <div class="card">
      <div class="field"><span>Art der Ablesung</span>
        <div class="grid2">${['Halbmonatlich', 'Monatlich', 'Zwischenablesung'].map(a => `<label class="opt"><input type="radio" name="art" value="${a}" ${a === art ? 'checked' : ''}><span><b>${a}</b><br><span class="small muted">${a === 'Halbmonatlich' ? 'Mitte und Ende Monat (Saison)' : a === 'Monatlich' ? 'Ende Monat (ausserhalb der Saison)' : 'Einzelne Zähler bei einem Ereignis'}</span></span></label>`).join('')}</div></div>
      <div class="grid2">
        <div class="field"><span>Ablesedatum</span><input type="date" id="fDatum" value="${datum0}" max="${today}"></div>
        <div class="field"><span>Kürzel</span><input type="text" id="fKuerzel" value="${esc(kuerzel0)}" maxlength="10" autocomplete="off"></div>
      </div>
      <div class="field" id="perField"><span>Periode</span><select id="fPeriode"></select></div>
      <div id="dateWarn"></div>
      <div id="zwField" hidden>
        <div class="field"><span>Grund (z.B. Beckenfüllung SB, Umstellung auf Netzwasser)</span><input type="text" id="fGrund" value="${esc(edit && edit.grund || '')}"></div>
        <div class="field"><span>Zähler auswählen</span><div id="zwList"></div></div>
      </div>
    </div>
    <div class="bottombar"><button id="bCancel">${edit ? 'Zurück zum Rundgang' : 'Abbrechen'}</button><button class="primary" id="bGo">${edit ? 'Änderungen übernehmen' : 'Rundgang starten'}</button></div>`;
  const zw = $('#zwList'); const sel = new Set(edit && edit.ids || []);
  zw.innerHTML = blocksOf(readMeters()).map(b => `<h3>${esc(b)}</h3>` + readMeters().filter(k => k.Block === b).map(k =>
    `<label class="opt" style="margin:6px 0"><input type="checkbox" value="${esc(k.ID)}" ${sel.has(k.ID) ? 'checked' : ''}><span>${esc(k.Bezeichnung)} <span class="muted small">${esc(k.Zaehlernummer)}</span></span></label>`).join('')).join('');
  let first = true;
  const upd = () => {
    art = app.querySelector('input[name=art]:checked').value; const d = $('#fDatum').value || today;
    $('#zwField').hidden = art !== 'Zwischenablesung'; $('#perField').hidden = art === 'Zwischenablesung';
    if (art !== 'Zwischenablesung') {
      const sug = suggestPeriod(art, d); const opts = periodOptions(art, d);
      let cur = $('#fPeriode').value;
      if (first && edit && edit.periode && !opts.find(o => o.label === edit.periode) && edit.soll) opts.push({ label: edit.periode, soll: edit.soll });
      if (first && edit && edit.periode) cur = '|' + edit.periode;
      first = false;
      $('#fPeriode').innerHTML = opts.map(o => `<option value="${o.soll}|${esc(o.label)}" ${(cur ? cur.endsWith('|' + o.label) : o.label === sug.label) ? 'selected' : ''}>${esc(o.label)}</option>`).join('');
      const [soll, label] = $('#fPeriode').value.split('|');
      const diff = daysBetween(soll, d);
      const exists = Object.values(S.rundgaenge).find(r => r.periode === label && r.art === art && (!edit || r.id !== edit.id));
      $('#dateWarn').innerHTML = (Math.abs(diff) > DATE_TOL ? `<div class="banner warn">Das Ablesedatum liegt ${Math.abs(diff)} Tage ${diff > 0 ? 'nach' : 'vor'} dem Solldatum ${isoToCH(soll)}. Ablesen ist trotzdem möglich.</div>` : '')
        + (exists ? `<div class="banner warn">Für «${esc(label)}» gibt es bereits einen Rundgang (${isoToCH(exists.datum)}).</div>` : '');
    } else { first = false; $('#dateWarn').innerHTML = ''; }
  };
  app.querySelectorAll('input[name=art]').forEach(r => r.onchange = () => { $('#fPeriode').value = ''; upd(); });
  $('#fDatum').onchange = () => { $('#fPeriode').value = ''; upd(); }; $('#fPeriode').onchange = upd; upd();
  $('#bCancel').onclick = () => { UI.editRid = null; edit ? go('round', { rid: edit.id }) : go('home'); };
  $('#bGo').onclick = () => {
    const datum = $('#fDatum').value; const kuerzel = $('#fKuerzel').value.trim();
    if (!datum) return alert('Bitte Ablesedatum wählen.');
    if (!kuerzel) return alert('Bitte Kürzel eingeben.');
    const rg = edit || { status: 'offen', erstellt: nowStamp() };
    rg.art = art; rg.datum = datum; rg.kuerzel = kuerzel;
    if (art === 'Zwischenablesung') {
      rg.grund = $('#fGrund').value.trim(); rg.ids = [...zw.querySelectorAll('input:checked')].map(i => i.value);
      if (!rg.grund) return alert('Bitte den Grund der Zwischenablesung angeben.');
      if (!rg.ids.length) return alert('Bitte mindestens einen Zähler auswählen.');
      rg.periode = 'Zwischenablesung: ' + rg.grund; delete rg.soll;
    } else { const [soll, label] = $('#fPeriode').value.split('|'); rg.periode = label; rg.soll = soll; delete rg.ids; delete rg.grund; }
    if (edit) {
      // erfasste Werte nachführen; bei Zwischenablesung Werte nicht gewählter Zähler entfernen
      if (art === 'Zwischenablesung') {
        const drop = rowsOf(rg.id).filter(r => !rg.ids.includes(r.id) && (r.stand != null || r.status !== 'abgelesen'));
        if (drop.length && !confirm(`${drop.length} erfasste Werte gehören zu Zählern, die nicht mehr ausgewählt sind. Diese Werte löschen?`)) return;
        S.ablesungen = S.ablesungen.filter(r => r.rid !== rg.id || rg.ids.includes(r.id));
      }
      rowsOf(rg.id).forEach(r => { r.datum = datum; r.kuerzel = kuerzel; r.art = art; r.periode = rg.periode; });
    } else {
      const d = new Date(); rg.id = `R${datum.replace(/-/g, '')}-${pad(d.getHours())}${pad(d.getMinutes())}${pad(d.getSeconds())}`;
      S.rundgaenge[rg.id] = rg;
    }
    S.settings.kuerzel = kuerzel; if (art !== 'Zwischenablesung') S.settings.lastArt = art;
    UI.editRid = null; saveState(); navigator.storage && navigator.storage.persist && navigator.storage.persist();
    go('round', { rid: rg.id, block: edit ? UI.block : null });
  };
}

async function discardRound(rg) {
  const n = rowsOf(rg.id).filter(r => r.stand != null || r.status !== 'abgelesen').length;
  const ok = await modal(`<h2>Rundgang verwerfen?</h2><p>${esc(rg.periode)} · ${isoToCH(rg.datum)} · ${esc(rg.kuerzel)}</p>
    <p><b>${n} erfasste Werte</b> werden gelöscht. Das lässt sich nicht rückgängig machen.</p>
    <div class="row" style="justify-content:flex-end;margin-top:14px"><button data-x="no">Abbrechen</button><button class="primary" style="background:var(--err);border-color:var(--err)" data-x="ok">Ja, verwerfen</button></div>`);
  if (!ok) return;
  S.ablesungen = S.ablesungen.filter(r => r.rid !== rg.id); delete S.rundgaenge[rg.id]; saveState(); toast('Rundgang verworfen.'); go('home');
}

/* ---------- Rundgang erfassen */
function viewRound() {
  const rg = S.rundgaenge[UI.rid]; if (!rg) return go('home');
  setHeader(`${rg.periode} · ${isoToCH(rg.datum)}`, true);
  const ms = roundMeters(rg); const blocks = blocksOf(ms);
  if (!UI.block || !blocks.includes(UI.block)) UI.block = blocks.find(b => ms.some(k => k.Block === b && rowState(rg, k) === 'leer')) || blocks[0];
  const app = $('#app');
  app.innerHTML = `<div class="tabs" id="tabs"></div>
    <div class="row muted small" style="margin:4px 0 10px"><span>${esc(rg.art)} · Kürzel ${esc(rg.kuerzel)}</span><button class="small" id="bEdit">Rundgang bearbeiten</button><button class="small danger" id="bDiscard">Rundgang verwerfen</button></div>
    <div id="cards"></div>
    <div class="bottombar"><button id="bPrevB">← Block</button><button id="bNextB">Block →</button><button class="primary" id="bClose">Abschluss</button></div>`;
  const drawTabs = () => {
    $('#tabs').innerHTML = blocks.map(b => {
      const list = ms.filter(k => k.Block === b); const done = list.filter(k => rowState(rg, k) !== 'leer').length;
      const warn = list.some(k => { const st = rowState(rg, k); const r = rowOf(rg.id, k.ID); return (st === 'gelb' || st === 'rot') && !r.bestaetigt; });
      return `<button data-b="${esc(b)}" class="${b === UI.block ? 'act' : ''}">${esc(b)}<span class="cnt">${done}/${list.length}${warn ? ' ⚠' : ''}</span></button>`;
    }).join('');
    $('#tabs').querySelectorAll('button').forEach(t => t.onclick = () => { UI.block = t.dataset.b; drawCards(); drawTabs(); window.scrollTo(0, 0); });
  };
  const drawCards = () => {
    const list = ms.filter(k => k.Block === UI.block);
    $('#cards').innerHTML = list.map(k => meterCard(rg, k)).join('');
    list.forEach(k => bindCard(rg, k, () => drawTabs()));
  };
  drawTabs(); drawCards();
  const bi = () => blocks.indexOf(UI.block);
  $('#bPrevB').onclick = () => { if (bi() > 0) { UI.block = blocks[bi() - 1]; drawTabs(); drawCards(); window.scrollTo(0, 0); } };
  $('#bNextB').onclick = () => { if (bi() < blocks.length - 1) { UI.block = blocks[bi() + 1]; drawTabs(); drawCards(); window.scrollTo(0, 0); } else go('close'); };
  $('#bClose').onclick = () => go('close');
  $('#bEdit').onclick = () => { UI.editRid = rg.id; go('start'); };
  $('#bDiscard').onclick = () => discardRound(rg);
}

function meterCard(rg, k) {
  const row = rowOf(rg.id, k.ID) || {};
  const prev = prevReading(k.ID, rg.id, rg.datum); const nk = num(k.Nachkomma) || 0;
  const val = row.stand != null ? String(row.inputRaw != null ? row.inputRaw : row.stand.toFixed(nk)) : '';
  return `<div class="card meter" id="m_${esc(k.ID)}" data-id="${esc(k.ID)}">
    <div class="head"><span class="pos">${esc(k.ID)}</span><span class="name">${esc(k.Bezeichnung)}</span><span class="st"></span></div>
    <div class="meta">Nr. <b>${esc(row.zaehlernummer || k.Zaehlernummer || '–')}</b>${k.Standort ? ' · ' + esc(k.Standort) : ''}${k.Hinweis ? ` · <i>${esc(k.Hinweis)}</i>` : ''}</div>
    <div class="body">
      <div class="prev">${prev ? `Letzter Stand: <b>${fmt(prev.stand, nk)}</b> ${unitLabel(k.Einheit)} am ${isoToCH(prev.datum)}` : 'Kein Vorwert vorhanden'}</div>
      <div class="inputline" style="margin-top:6px">
        <input class="val" type="text" inputmode="decimal" autocomplete="off" enterkeyhint="next" value="${esc(val)}" placeholder="Stand">
        <span class="fmt">${esc(formatHint(k))}</span>
      </div>
      <div class="wechsel" ${row.wechselAlt != null ? '' : 'hidden'}>
        <b>Zählerwechsel</b>
        <div class="grid2"><label class="field"><span>Endstand alter Zähler</span><input type="text" inputmode="decimal" class="wAlt" value="${row.wechselAlt != null ? row.wechselAlt : ''}"></label>
        <label class="field"><span>Anfangsstand neuer Zähler</span><input type="text" inputmode="decimal" class="wNeu" value="${row.wechselNeu != null ? row.wechselNeu : ''}"></label>
        <label class="field"><span>Neue Zählernummer (falls anders)</span><input type="text" class="wNr" value="${esc(row.wechselNr || '')}"></label></div>
        <p class="small muted">Oben den aktuellen Stand des neuen Zählers eintragen. Die neue Nummer danach auch in der Konfig nachführen.</p>
      </div>
      <ul class="msgs"></ul>
      <div class="cons small muted"></div>
      <div class="checkrow confirm" hidden><input type="checkbox" class="cBest" ${row.bestaetigt ? 'checked' : ''} id="c_${esc(k.ID)}"><label for="c_${esc(k.ID)}">Wert nochmals am Zähler geprüft, er stimmt</label></div>
      <div class="field" style="margin-bottom:0"><textarea class="bem" placeholder="Bemerkung (bei rot Pflicht)">${esc(row.bemerkung || '')}</textarea></div>
      <div class="actions">
        ${prev ? '<button class="small aSame">Unverändert</button>' : ''}
        <button class="small aNA">Nicht ablesbar</button><button class="small aStoer">Störung</button>
        <button class="small aWech">Zählerwechsel</button><button class="small aClr">Zurücksetzen</button>
      </div>
    </div></div>`;
}

function bindCard(rg, k, onChange) {
  const el = document.getElementById('m_' + k.ID); if (!el) return;
  const inp = $('input.val', el), bem = $('.bem', el), cBest = $('.cBest', el), wBox = $('.wechsel', el);
  const nk = num(k.Nachkomma) || 0;
  const getRow = () => {
    let r = rowOf(rg.id, k.ID);
    if (!r) { r = { rid: rg.id, id: k.ID, art: rg.art, periode: rg.periode, datum: rg.datum, status: 'abgelesen', stand: null, zaehlernummer: k.Zaehlernummer, kuerzel: rg.kuerzel, bemerkung: '', bestaetigt: false }; S.ablesungen.push(r); }
    return r;
  };
  const show = (res, row) => {
    el.classList.remove('lvl-ok', 'lvl-gelb', 'lvl-rot', 'lvl-status');
    const st = $('.st', el), msgs = $('.msgs', el), cons = $('.cons', el), conf = $('.confirm', el);
    if (row && row.status && row.status !== 'abgelesen') {
      el.classList.add('lvl-status'); st.innerHTML = `<span class="badge grau">${esc(row.status)}</span>`; msgs.innerHTML = ''; cons.textContent = ''; conf.hidden = true; return;
    }
    if (!res || res.level === 'leer') { st.innerHTML = ''; msgs.innerHTML = ''; cons.textContent = ''; conf.hidden = true; return; }
    const lvl = res.level === 'info' ? 'ok' : res.level;
    el.classList.add('lvl-' + lvl);
    st.innerHTML = res.block ? '<span class="badge rot">nicht gespeichert</span>' : `<span class="badge ${lvl}">${lvl === 'ok' ? 'ok' : lvl === 'gelb' ? 'prüfen' : 'auffällig'}</span>`;
    msgs.innerHTML = res.msgs.filter(m => m.lvl !== 'ok').map(m => `<li class="${m.lvl}">${esc(m.msg)}</li>`).join('');
    const f = num(k.Faktor) || 1;
    if (res.cons) {
      const c = res.cons; const u = unitLabel(k.Einheit_Verbrauch);
      cons.textContent = `Verbrauch: ${fmtAuto(c.raw * f)} ${u} in ${c.days} Tagen · ${fmtAuto(c.rate * f)} ${u}/Tag` + (res.ref ? ` · ${res.ref.src} ${fmtAuto(res.ref.rate * f)} ${u}/Tag` : '');
    } else cons.textContent = '';
    conf.hidden = !(lvl === 'gelb' || lvl === 'rot') || res.block;
  };
  const evaluate = (save) => {
    const row = rowOf(rg.id, k.ID);
    if (row && row.status !== 'abgelesen') { show(null, row); return; }
    const wAlt = wBox.hidden ? null : num($('.wAlt', el).value); const wNeu = wBox.hidden ? null : num($('.wNeu', el).value);
    const prev = prevReading(k.ID, rg.id, rg.datum);
    const res = checkInput(k, inp.value, { prev, datum: rg.datum, wechselAlt: wAlt, wechselNeu: wNeu });
    show(res, null);
    if (!save) return res;
    if (res.level === 'leer' || res.block) {
      if (row) { row.stand = null; row.inputRaw = null; row.pruefung = ''; row.meldung = ''; if (!row.bemerkung && row.wechselAlt == null) S.ablesungen.splice(S.ablesungen.indexOf(row), 1); }
    } else {
      const r = getRow(); const changed = r.stand !== res.value;
      r.stand = res.value; r.inputRaw = inp.value.trim(); r.status = 'abgelesen'; r.datum = rg.datum;
      r.pruefung = res.level === 'info' ? 'ok' : res.level; r.meldung = res.msgs.filter(m => m.lvl !== 'ok').map(m => m.msg).join(' ');
      r.wechselAlt = wAlt; r.wechselNeu = wNeu; r.wechselNr = wBox.hidden ? '' : $('.wNr', el).value.trim();
      if (r.wechselNr) r.zaehlernummer = r.wechselNr; else r.zaehlernummer = k.Zaehlernummer;
      if (changed) { r.bestaetigt = false; cBest.checked = false; r.zeit = nowTime(); r.erfasst = nowStamp(); }
      r.kuerzel = rg.kuerzel;
    }
    saveState(); onChange(); return res;
  };
  inp.addEventListener('input', () => { const r0 = rowOf(rg.id, k.ID); if (r0 && r0.status !== 'abgelesen') r0.status = 'abgelesen'; const p = inp.selectionStart; const clean = inp.value.replace(/[^0-9.,]/g, ''); if (clean !== inp.value) { inp.value = clean; inp.setSelectionRange(p - 1, p - 1); } evaluate(true); });
  inp.addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); const all = [...document.querySelectorAll('#cards input.val')]; const i = all.indexOf(inp); if (all[i + 1]) { all[i + 1].focus(); all[i + 1].scrollIntoView({ block: 'center', behavior: 'smooth' }); } else inp.blur(); } });
  ['.wAlt', '.wNeu', '.wNr'].forEach(s => $(s, el).addEventListener('input', () => evaluate(true)));
  bem.addEventListener('input', () => { const r = getRow(); r.bemerkung = bem.value; saveState(); });
  cBest.addEventListener('change', () => {
    const r = rowOf(rg.id, k.ID); if (!r) return;
    if (cBest.checked && r.pruefung === 'rot' && !bem.value.trim()) { cBest.checked = false; alert('Bei einem auffälligen (roten) Wert bitte zuerst eine Bemerkung erfassen.'); bem.focus(); return; }
    r.bestaetigt = cBest.checked; saveState(); onChange();
  });
  const setStatus = (status) => {
    const r = getRow(); r.status = status; r.stand = null; r.inputRaw = null; r.pruefung = ''; r.meldung = ''; r.bestaetigt = true;
    r.zeit = nowTime(); r.erfasst = nowStamp(); inp.value = ''; saveState(); show(null, r); onChange();
    if (!bem.value.trim()) bem.focus();
  };
  const a = s => $(s, el);
  if (a('.aSame')) a('.aSame').onclick = () => { const prev = prevReading(k.ID, rg.id, rg.datum); const r = rowOf(rg.id, k.ID); if (r) r.status = 'abgelesen'; inp.value = prev.stand.toFixed(nk); evaluate(true); };
  a('.aNA').onclick = () => setStatus('nicht ablesbar');
  a('.aStoer').onclick = () => setStatus('Störung');
  a('.aWech').onclick = () => { wBox.hidden = !wBox.hidden; const r = rowOf(rg.id, k.ID); if (r && r.status !== 'abgelesen') r.status = 'abgelesen'; evaluate(true); };
  a('.aClr').onclick = () => {
    const r = rowOf(rg.id, k.ID); if (r) S.ablesungen.splice(S.ablesungen.indexOf(r), 1);
    inp.value = ''; bem.value = ''; wBox.hidden = true; cBest.checked = false; saveState(); show(null, null); onChange();
  };
  evaluate(false);
  const r0 = rowOf(rg.id, k.ID); if (r0 && r0.status !== 'abgelesen') show(null, r0);
}

/* ---------- Abschluss */
function viewClose() {
  const rg = S.rundgaenge[UI.rid]; if (!rg) return go('home');
  setHeader('Abschluss: ' + rg.periode, true);
  const ms = roundMeters(rg); const p = roundProgress(rg);
  const missing = ms.filter(k => rowState(rg, k) === 'leer');
  const pending = ms.filter(k => { const st = rowState(rg, k); return (st === 'gelb' || st === 'rot') && !rowOf(rg.id, k.ID).bestaetigt; });
  const status = ms.filter(k => rowState(rg, k) === 'status');
  const flagged = ms.filter(k => ['gelb', 'rot'].includes(rowState(rg, k)));
  const link = k => `<a href="#" data-j="${esc(k.ID)}">${esc(k.ID)} ${esc(k.Bezeichnung)}</a>`;
  const calc = calcMeters().map(k => ({ k, v: calcValue(k, rg.id) }));
  $('#app').innerHTML = `
    <div class="card"><h2 style="margin-top:0">${esc(rg.periode)}</h2>
      <p>${esc(rg.art)} · ${isoToCH(rg.datum)} · ${esc(rg.kuerzel)}</p>
      <p><b>${p.done}</b> von ${p.total} erfasst · <span class="badge gelb">${p.gelb} prüfen</span> <span class="badge rot">${p.rot} auffällig</span></p></div>
    ${missing.length ? `<div class="card"><h3 style="margin-top:0">Noch nicht erfasst (${missing.length})</h3><p class="small muted">Werden beim Abschliessen als «nicht abgelesen» gespeichert.</p><ul>${missing.map(k => `<li>${link(k)}</li>`).join('')}</ul></div>` : ''}
    ${pending.length ? `<div class="card"><h3 style="margin-top:0">Warnungen noch nicht bestätigt (${pending.length})</h3><ul>${pending.map(k => `<li>${link(k)}: <span class="small">${esc(rowOf(rg.id, k.ID).meldung)}</span></li>`).join('')}</ul></div>` : ''}
    ${flagged.length && !pending.length ? `<div class="card"><h3 style="margin-top:0">Bestätigte Warnungen (${flagged.length})</h3><ul>${flagged.map(k => `<li>${link(k)}</li>`).join('')}</ul></div>` : ''}
    ${status.length ? `<div class="card"><h3 style="margin-top:0">Nicht ablesbar / Störung (${status.length})</h3><ul>${status.map(k => `<li>${link(k)}: ${esc(rowOf(rg.id, k.ID).status)}</li>`).join('')}</ul></div>` : ''}
    ${calc.length && rg.art !== 'Zwischenablesung' ? `<div class="card"><h3 style="margin-top:0">Berechnet</h3><table class="list">${calc.map(c => `<tr><td>${esc(c.k.Block)}: ${esc(c.k.Bezeichnung)}</td><td class="num">${c.v == null ? '<span class="muted">fehlt</span>' : fmtAuto(c.v) + ' ' + unitLabel(c.k.Einheit_Verbrauch)}</td></tr>`).join('')}</table></div>` : ''}
    <div class="banner info">«Abschliessen» speichert die Excel-Datei${HAS_FS ? ' im Ordner' : ' (Download)'} und erstellt das PDF-Protokoll. Erst danach gilt der Rundgang als gesichert.</div>
    <div class="bottombar"><button id="bBack">Zurück zum Rundgang</button><button id="bDel" class="danger">Rundgang verwerfen</button><button class="primary" id="bFin">Abschliessen</button></div>`;
  $('#app').querySelectorAll('[data-j]').forEach(a => a.onclick = e => {
    e.preventDefault(); const k = meter(a.dataset.j); UI.block = k.Block; go('round');
    setTimeout(() => { const c = document.getElementById('m_' + k.ID); if (c) { c.scrollIntoView({ block: 'center' }); const i = $('input.val', c); i && i.focus(); } }, 50);
  });
  $('#bBack').onclick = () => go('round');
  $('#bDel').onclick = () => discardRound(rg);
  $('#bFin').onclick = async () => {
    const ok = await modal(`<h2>Rundgang abschliessen?</h2><p>${esc(rg.periode)} · ${isoToCH(rg.datum)} · ${esc(rg.kuerzel)}</p>
      <ul><li>${p.done} von ${p.total} Zählern erfasst</li>
      ${missing.length ? `<li><b>${missing.length} nicht erfasst</b>, werden als «nicht abgelesen» gespeichert</li>` : ''}
      ${pending.length ? `<li><b>${pending.length} Warnung(en) nicht bestätigt</b></li>` : ''}</ul>
      <p>Danach lassen sich die Werte in der App nicht mehr ändern (nur noch im Excel). Excel und PDF werden gespeichert.</p>
      <div class="row" style="justify-content:flex-end;margin-top:14px"><button data-x="no">Zurück</button><button class="primary" data-x="ok">Ja, abschliessen</button></div>`);
    if (!ok) return;
    missing.forEach(k => S.ablesungen.push({ rid: rg.id, id: k.ID, art: rg.art, periode: rg.periode, datum: rg.datum, status: 'nicht abgelesen', stand: null, zaehlernummer: k.Zaehlernummer, kuerzel: rg.kuerzel, bemerkung: '', bestaetigt: true, pruefung: '', meldung: '', zeit: '', erfasst: nowStamp() }));
    rowsOf(rg.id).forEach(r => { r.art = rg.art; r.periode = rg.periode; delete r.inputRaw; });
    rg.status = 'abgeschlossen'; rg.abgeschlossen = nowStamp(); saveState();
    const saved = await saveExcel(true);
    await savePdf(rg.id);
    go('done', { rid: rg.id, saved });
  };
}

/* ---------- Verlauf */
function viewHistory() {
  setHeader('Verlauf', true);
  const list = Object.values(S.rundgaenge).sort((a, b) => (a.datum + a.id) < (b.datum + b.id) ? 1 : -1);
  $('#app').innerHTML = `<div class="card"><table class="list"><tr><th>Datum</th><th>Rundgang</th><th>Werte</th><th></th></tr>
    ${list.map(rg => { const rows = rowsOf(rg.id); const n = rows.filter(r => r.stand != null).length;
      return `<tr><td>${isoToCH(rg.datum)}</td><td>${esc(rg.periode || rg.art)}<br><span class="small muted">${esc(rg.art)} · ${esc(rg.kuerzel || '')} · ${rg.status}</span></td><td class="num">${n}</td>
        <td>${rg.status === 'offen' ? `<button class="small" data-o="${esc(rg.id)}">Öffnen</button>` : `<button class="small" data-p="${esc(rg.id)}">PDF</button> <button class="small" data-m="${esc(rg.id)}">E-Mail</button>`}</td></tr>`; }).join('')}
    </table></div>`;
  $('#app').querySelectorAll('[data-p]').forEach(b => b.onclick = () => savePdf(b.dataset.p));
  $('#app').querySelectorAll('[data-o]').forEach(b => b.onclick = () => go('round', { rid: b.dataset.o, block: null }));
  $('#app').querySelectorAll('[data-m]').forEach(b => b.onclick = () => sendMail(b.dataset.m));
}


/* ------------------------------------------------------------------ E-Mail */
const IS_ANDROID = /Android/i.test(navigator.userAgent);
function readCount(rg) {
  const ms = roundMeters(rg); const rows = ms.map(k => rowOf(rg.id, k.ID)).filter(Boolean);
  return { total: ms.length, read: rows.filter(r => r.stand != null).length, missing: rows.filter(r => r.status === 'nicht abgelesen').length + ms.filter(k => !rowOf(rg.id, k.ID)).length };
}
function mailText(rg) {
  const ms = roundMeters(rg); const c = readCount(rg);
  const flagged = ms.filter(k => ['gelb', 'rot'].includes(rowState(rg, k))).map(k => `- ${k.ID} ${k.Bezeichnung}: ${rowOf(rg.id, k.ID).meldung}`);
  const stat = ms.filter(k => rowState(rg, k) === 'status' && rowOf(rg.id, k.ID).status !== 'nicht abgelesen').map(k => `- ${k.ID} ${k.Bezeichnung}: ${rowOf(rg.id, k.ID).status}`);
  const subject = `Zählerablesung Gartenbad St. Jakob – ${rg.periode} (${isoToCH(rg.datum)})`;
  let body = `Zählerablesung Gartenbad St. Jakob\n${rg.art} · ${rg.periode}\nAblesedatum ${isoToCH(rg.datum)} · Kürzel ${rg.kuerzel}\n\n`
    + `${c.read} von ${c.total} Zählern abgelesen` + (c.missing ? `, ${c.missing} nicht abgelesen` : '') + '.\n';
  if (flagged.length) body += `\nHinweise der Prüfung:\n${flagged.slice(0, 15).join('\n')}${flagged.length > 15 ? '\n…' : ''}\n`;
  if (stat.length) body += `\nNicht ablesbar / Störung:\n${stat.join('\n')}\n`;
  return { subject, body };
}
function gmailUrl(to, subject, body) {
  return 'https://mail.google.com/mail/?view=cm&fs=1' + (to ? '&to=' + encodeURIComponent(to) : '') + '&su=' + encodeURIComponent(subject) + '&body=' + encodeURIComponent(body);
}
/** Android: Teilen-Menü mit Anhängen (Gmail-App übernimmt die Dateien). Windows: Gmail im Browser, Dateien von Hand anhängen. */
function sendMail(rid) {
  const rg = S.rundgaenge[rid]; const { subject, body } = mailText(rg); const to = (S.settings.mailTo || '').trim();
  if (IS_ANDROID && navigator.canShare) {
    const xl = new File([buildWorkbook()], FILE_NAME, { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const pdf = buildPdf(rid); const pf = new File([pdf.blob], pdf.name, { type: 'application/pdf' });
    const data = { files: [xl, pf], title: subject, text: (to ? 'An: ' + to + '\n\n' : '') + body + '\nExcel und PDF im Anhang.' };
    if (navigator.canShare(data)) {
      navigator.share(data).catch(e => { if (e.name !== 'AbortError') alert('Teilen nicht möglich: ' + e.message); });
      toast('Im Menü «Gmail» wählen.' + (to ? '' : ' Empfänger in der Mail eintragen.'), 5000);
      return;
    }
  }
  const pdfName = buildPdfName(rg);
  const hint = HAS_FS ? `\n\nAnhänge (bitte anhängen): Ordner daten: ${FILE_NAME} und Protokolle/${pdfName}` : `\n\nAnhänge (bitte anhängen, im Download-Ordner): ${FILE_NAME} und ${pdfName}`;
  const w = window.open(gmailUrl(to, subject, body + hint), '_blank');
  if (!w) location.href = gmailUrl(to, subject, body + hint);
}
function buildPdfName(rg) { return safeName(`Zaehlerablesung_${rg.datum}_${(rg.periode || rg.art).replace(/^Zwischenablesung: /, 'Zwischen_')}`).slice(0, 80) + '.pdf'; }

/* ---------- Nach dem Abschluss */
function viewDone() {
  const rg = S.rundgaenge[UI.rid]; if (!rg) return go('home');
  setHeader('Rundgang abgeschlossen', true); const c = readCount(rg);
  $('#app').innerHTML = `
    <div class="card"><h2 style="margin-top:0">✓ ${esc(rg.periode)}</h2>
      <p>${isoToCH(rg.datum)} · ${esc(rg.kuerzel)} · ${c.read} von ${c.total} abgelesen${c.missing ? `, ${c.missing} nicht abgelesen` : ''}</p>
      <p>${UI.saved ? (HAS_FS ? 'Excel und PDF sind im Ordner gespeichert.' : 'Excel und PDF wurden heruntergeladen. Bitte die alte Excel-Datei mit der neuen ersetzen.') : '<b>Excel wurde nicht gespeichert.</b> Bitte auf der Übersicht «Excel speichern».'}</p></div>
    <div class="card"><h3 style="margin-top:0">E-Mail senden</h3>
      <div class="field"><span>Empfänger (mehrere mit Komma)</span><input type="text" id="fMailTo" value="${esc(S.settings.mailTo)}" inputmode="email" autocomplete="off"></div>
      <p class="small muted">${IS_ANDROID ? 'Öffnet das Teilen-Menü mit Excel und PDF als Anhang. Dort «Gmail» wählen.' : 'Öffnet Gmail im Browser mit Betreff und Text. Excel und PDF bitte von Hand anhängen' + (HAS_FS ? ' (Ordner daten und daten/Protokolle).' : ' (Download-Ordner).')}</p>
      <button class="primary" id="bMail">E-Mail senden</button></div>
    <div class="bottombar"><button id="bPdf">PDF nochmals</button><button class="primary" id="bHome">Zur Übersicht</button></div>`;
  $('#fMailTo').onchange = e => { S.settings.mailTo = e.target.value.trim(); saveState(); };
  $('#bMail').onclick = () => { S.settings.mailTo = $('#fMailTo').value.trim(); saveState(); sendMail(rg.id); };
  $('#bPdf').onclick = () => savePdf(rg.id);
  $('#bHome').onclick = () => go('home');
}

/* ------------------------------------------------------------------ PDF */
function buildPdf(rid) {
  const rg = S.rundgaenge[rid]; const { jsPDF } = window.jspdf;
  const T = s => String(s == null ? '' : s).replace(/[−–]/g, '-');
  const doc = new jsPDF({ orientation: 'landscape', unit: 'mm', format: 'a4' });
  const W = doc.internal.pageSize.getWidth();
  doc.setFont('helvetica', 'bold'); doc.setFontSize(15); doc.text('Zählerablesung Gartenbad St. Jakob', 14, 16);
  doc.setFont('helvetica', 'normal'); doc.setFontSize(10);
  doc.text(`${rg.periode || rg.art}  ·  ${rg.art}  ·  Ablesedatum ${isoToCH(rg.datum)}  ·  Kürzel ${rg.kuerzel || '–'}  ·  Rundgang ${rg.id}`, 14, 23);
  const ms = (rg.art === 'Zwischenablesung' ? roundMeters(rg) : readMeters()).filter(k => rowOf(rid, k.ID) || rg.status === 'offen');
  let y = 28; const notes = [];
  blocksOf(ms).forEach(b => {
    const body = ms.filter(k => k.Block === b).map(k => {
      const r = rowOf(rid, k.ID) || {}; const nk = num(k.Nachkomma) || 0; const f = num(k.Faktor) || 1;
      const prev = prevReading(k.ID, rid, r.datum || rg.datum); const c = consumption(r, prev); const u = unitLabel(k.Einheit_Verbrauch);
      const stand = r.stand != null ? fmt(r.stand, nk) : (r.status || '–');
      const prf = r.status && r.status !== 'abgelesen' ? '' : r.pruefung === 'gelb' ? 'prüfen' : r.pruefung === 'rot' ? 'auffällig' : r.stand != null ? 'ok' : '';
      if (r.meldung && (r.pruefung === 'gelb' || r.pruefung === 'rot')) notes.push(`${k.ID} ${k.Bezeichnung}: ${r.meldung}${r.bestaetigt ? ' (bestätigt)' : ' (nicht bestätigt)'}`);
      return [k.ID, T(k.Bezeichnung) + '\n' + (r.zaehlernummer || k.Zaehlernummer || ''), prev ? `${fmt(prev.stand, nk)}\n${isoToCH(prev.datum)}` : '',
        stand + (r.wechselAlt != null ? `\nWechsel: alt ${fmt(r.wechselAlt, nk)}, neu ab ${fmt(r.wechselNeu || 0, nk)}` : ''),
        c ? `${fmtAuto(c.raw * f)} ${u}` + (f !== 1 ? `\n(× ${f})` : '') : '', c ? `${fmtAuto(c.rate * f)}` : '', prf, T(r.bemerkung)];
    });
    doc.autoTable({
      startY: y, head: [[{ content: b, colSpan: 8, styles: { fillColor: [20, 120, 168], halign: 'left' } }],
        ['ID', 'Zähler', 'Vorwert', 'Stand', 'Verbrauch', 'pro Tag', 'Prüfung', 'Bemerkung']],
      body, theme: 'grid', rowPageBreak: 'avoid', styles: { fontSize: 8, cellPadding: 1.5, valign: 'top' },
      headStyles: { fillColor: [230, 243, 250], textColor: 20 },
      columnStyles: { 0: { cellWidth: 14 }, 1: { cellWidth: 82 }, 2: { cellWidth: 26, halign: 'right' }, 3: { cellWidth: 30, halign: 'right' }, 4: { cellWidth: 28, halign: 'right' }, 5: { cellWidth: 18, halign: 'right' }, 6: { cellWidth: 17 }, 7: { cellWidth: 'auto' } },
      didParseCell: d => { if (d.section === 'body' && d.column.index === 6) { if (d.cell.raw === 'auffällig') d.cell.styles.textColor = [197, 34, 31]; if (d.cell.raw === 'prüfen') d.cell.styles.textColor = [178, 106, 0]; } },
      margin: { left: 14, right: 14 }
    });
    y = doc.lastAutoTable.finalY + 5;
  });
  const calc = rg.art !== 'Zwischenablesung' ? calcMeters().map(k => [T(k.Block + ': ' + k.Bezeichnung), (v => v == null ? 'fehlt' : fmtAuto(v) + ' ' + unitLabel(k.Einheit_Verbrauch))(calcValue(k, rid))]) : [];
  if (calc.length) { doc.autoTable({ startY: y, head: [['Berechnet', 'Wert']], body: calc, theme: 'grid', styles: { fontSize: 8, cellPadding: 1.5 }, headStyles: { fillColor: [230, 243, 250], textColor: 20 }, margin: { left: 14, right: 14 }, columnStyles: { 1: { halign: 'right', cellWidth: 40 } } }); y = doc.lastAutoTable.finalY + 5; }
  if (notes.length) { doc.autoTable({ startY: y, head: [['Hinweise der Prüfung']], body: notes.map(n => [T(n)]), theme: 'grid', styles: { fontSize: 8, cellPadding: 1.5 }, headStyles: { fillColor: [255, 244, 214], textColor: 20 }, margin: { left: 14, right: 14 } }); y = doc.lastAutoTable.finalY + 5; }
  if (y > 180) { doc.addPage(); y = 20; }
  doc.setFontSize(10); doc.text('Visum: ______________________________     Datum: ______________', 14, y + 10);
  const n = doc.getNumberOfPages();
  for (let i = 1; i <= n; i++) { doc.setPage(i); doc.setFontSize(8); doc.setTextColor(110); doc.text(`Zählererfassung Gartenbad St. Jakob · erstellt ${nowStamp()}`, 14, 204); doc.text(`Seite ${i} von ${n}`, W - 14, 204, { align: 'right' }); doc.setTextColor(0); }
  const name = buildPdfName(rg);
  return { blob: doc.output('blob'), name };
}

/* ------------------------------------------------------------------ Start */
if ('serviceWorker' in navigator && location.protocol.startsWith('http')) {
  navigator.serviceWorker.register('sw.js').catch(e => console.warn('SW', e));
  let reloading = false;
  navigator.serviceWorker.addEventListener('controllerchange', () => { if (!reloading && UI.view === 'home') { reloading = true; location.reload(); } });
}
window.addEventListener('beforeunload', saveState);
render();
