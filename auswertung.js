/* Auswertung: Filter, Diagramm (Chart.js) und Tabelle.
 * Verbrauch zwischen zwei Ablesungen wird gleichmässig auf die Tage verteilt und pro Periode summiert.
 * Berechnete Zeilen der Konfig werden über ihre Formel aus den abgelesenen Zählern gebildet.
 */
'use strict';

const PALETTE = ['#257de0', '#f47230', '#00b894', '#f2a600', '#ee7fac', '#008a17', '#6a4ce2', '#ec4647'];
const LUECKE_HIERARCHIE = 'Lücke: Noch nicht geklärt, welche Zähler Unterzähler anderer Zähler sind. Die Werte deshalb nicht zusammenzählen. Ein Total folgt, sobald die Zuordnung geklärt ist.';
const PRESETS = [
  { key: 'quelle', name: 'Wasser nach Quelle', ids: ['AW-01', 'AW-02'], stack: true },
  { key: 'becken', name: 'Beckenwasser nach Kreislauf', ids: ['AW-07', 'AW-03', 'AW-05'], extra: ['FB-06', 'AW-04', 'AW-06'],
    hint: 'SB/LSB und KB werden über die Wasseruhren gerechnet (massgebend). Die Uhren werden erst seit Dezember 2026 abgelesen, für 2026 gibt es dort deshalb noch keine Werte. Die Displays (TR-03, RE-06) zeigen 2026 deutlich zu wenig.',
    extraLabel: { 'FB-06': 'davon Grundwasser FB/RB', 'AW-04': 'davon Grundwasser SB/LSB', 'AW-06': 'davon Grundwasser KB' } },
  { key: 'ha', name: 'Netzwasser nach Hausanschluss', ids: ['KA-01', 'FB-01', 'FB-03', 'RE-01', 'TR-01', 'BG-01'], stack: true },
  { key: 'ohne', name: 'Verbrauch ohne eigenen Zähler', ids: ['AW-10', 'AW-11', 'AW-12', 'AW-13'],
    hint: 'Differenz aus Hausanschluss und Unterzählern. Negative Werte entstehen, wenn Haupt- und Unterzähler nicht am gleichen Tag abgelesen wurden.' },
  { key: 'waerme', name: 'Wärme', ids: ['TR-07', 'RE-14', 'TR-09', 'FB-10', 'RE-16', 'BG-06', 'BG-08'], hint: LUECKE_HIERARCHIE, gap: true },
  { key: 'strom', name: 'Strom', ids: ['AE-01', 'AE-02', 'AE-03', 'AE-04', 'AE-05', 'FB-09'], hint: LUECKE_HIERARCHIE, gap: true },
  { key: 'solar', name: 'Solar', ids: ['AS-01', 'AS-02', 'AS-03'], hint: 'Die Zähler der Gesamtproduktion (Wechselrichter) werden erst ab 2027 abgelesen. Produktion und Eigenbedarf gibt es deshalb erst ab dann.' },
  { key: 'kontrolle', name: 'Winter-Kontrolle (Leck-Suche)', special: 'kontrolle' },
  { key: 'frei', name: 'Freie Auswahl', special: 'frei' }
];

let AN = null;   // Zustand der Auswertung
let CHART = null;

/* ---------- Tage als Zahlen */
const dayNo = iso => Math.round(isoToDate(iso) / 86400000);
const noToISO = n => new Date(n * 86400000).toISOString().slice(0, 10);

/* ---------- Segmente pro abgelesenem Zähler (Verbrauch inkl. Faktor) */
let SEG_CACHE = null;
function segments(id) {
  if (SEG_CACHE && SEG_CACHE.has(id)) return SEG_CACHE.get(id);
  const k = meter(id); const f = num(k && k.Faktor) || 1;
  const rows = S.ablesungen.filter(r => r.id === id && r.stand != null).sort(sortRows);
  const seg = [];
  for (let i = 1; i < rows.length; i++) {
    const a = rows[i - 1], b = rows[i]; const c = consumption(b, a); if (!c) continue;
    let from = dayNo(a.datum), to = dayNo(b.datum); if (to <= from) to = from + 1;
    seg.push({ from, to, total: c.raw * f });
  }
  SEG_CACHE && SEG_CACHE.set(id, seg);
  return seg;
}
function readValue(id, p0, p1) {   // p1 exklusiv
  let v = 0, cov = 0, pro = false;
  for (const s of segments(id)) {
    const o = Math.min(p1, s.to) - Math.max(p0, s.from); if (o <= 0) continue;
    v += s.total * o / (s.to - s.from); cov += o; if (p0 - s.from > 3 || s.to - p1 > 3) pro = true;   // nur deutliche Verteilung markieren
  }
  return { v, cov, pro };
}
/** Wert eines Zählers oder einer berechneten Zeile im Zeitraum [p0, p1) */
function value(id, p0, p1) {
  const ex = expand(id); if (!ex) return { v: null, cov: 0, pro: false, days: p1 - p0 };
  let v = 0, cov = Infinity, any = false, pro = false;
  for (const [mid, c] of ex) {
    if (!c) continue;
    const r = readValue(mid, p0, p1); v += c * r.v; cov = Math.min(cov, r.cov); if (r.cov > 0) any = true; pro = pro || r.pro;
  }
  if (!any || cov === 0 || cov === Infinity) return { v: null, cov: 0, pro, days: p1 - p0 };
  return { v, cov: cov === Infinity ? 0 : cov, pro, days: p1 - p0 };
}

/* ---------- Zeitraum und Perioden */
function rangeOf(a) {
  const t = todayISO(); const y = a.year;
  if (a.range === 'saison') return [dayNo(`${y}-03-01`), dayNo(`${y}-11-01`)];
  if (a.range === 'jahr') return [dayNo(`${y}-01-01`), dayNo(`${y + 1}-01-01`)];
  if (a.range === 'frei') return [dayNo(a.from), dayNo(a.to) + 1];
  const n = Number(a.range.replace('m', '')); const d = isoToDate(t); d.setUTCMonth(d.getUTCMonth() - n);
  return [dayNo(d.toISOString().slice(0, 10)) + 1, dayNo(t) + 1];
}
function periods(r0, r1, res) {
  const out = []; let d = isoToDate(noToISO(r0));
  const label = (y, m, h) => res === 'Jahr' ? String(y) : res === 'Halbmonat' ? `${MON3[m]} ${h} ${String(y).slice(2)}` : `${MON3[m]} ${String(y).slice(2)}`;
  let y = d.getUTCFullYear(), m = d.getUTCMonth();
  let start = res === 'Jahr' ? dayNo(`${y}-01-01`) : dayNo(`${y}-${pad(m + 1)}-01`);
  while (start < r1) {
    if (res === 'Jahr') {
      const end = dayNo(`${y + 1}-01-01`); out.push({ label: label(y), p0: Math.max(start, r0), p1: Math.min(end, r1) }); y++; start = end;
    } else if (res === 'Monat') {
      const ny = m === 11 ? y + 1 : y, nm = (m + 1) % 12; const end = dayNo(`${ny}-${pad(nm + 1)}-01`);
      out.push({ label: label(y, m), p0: Math.max(start, r0), p1: Math.min(end, r1) }); y = ny; m = nm; start = end;
    } else {
      const mid = dayNo(`${y}-${pad(m + 1)}-16`); const ny = m === 11 ? y + 1 : y, nm = (m + 1) % 12; const end = dayNo(`${ny}-${pad(nm + 1)}-01`);
      if (mid > r0) out.push({ label: label(y, m, 'I'), p0: Math.max(start, r0), p1: Math.min(mid, r1) });
      if (mid < r1) out.push({ label: label(y, m, 'II'), p0: Math.max(mid, r0), p1: Math.min(end, r1) });
      y = ny; m = nm; start = end;
    }
  }
  return out.filter(p => p.p1 > p.p0);
}
function dataYears() {
  const ys = new Set(S.ablesungen.filter(r => r.stand != null).map(r => Number(r.datum.slice(0, 4))));
  ys.add(Number(todayISO().slice(0, 4))); return [...ys].sort((a, b) => b - a);
}

/* ---------- Anzeige-Hilfen */
function label(id, preset) { const k = meter(id); return (preset && preset.extraLabel && preset.extraLabel[id]) || (k ? k.Bezeichnung : id); }
function unit(id) { const k = meter(id); return unitLabel(k ? k.Einheit_Verbrauch : ''); }
function cellVal(r, metric) {
  if (r.v == null) return { t: '–', cls: 'muted' };
  const v = metric === 'proTag' ? (r.cov ? r.v / r.cov : null) : r.v;
  if (v == null) return { t: '–', cls: 'muted' };
  const inc = r.cov < r.days; const t = fmtAuto(v) + (inc ? ' *' : r.pro ? ' ≈' : '');
  return { t, cls: inc ? 'inc' : r.pro ? 'pro' : '', v };
}

/* ---------- Ansicht */
function viewAnalysis() {
  setHeader('Auswertung', true);
  if (!AN) { const ys = dataYears(); const y = ys.find(y => S.ablesungen.some(r => r.datum.startsWith(y + '') && r.stand != null)) || ys[0];
    AN = { preset: 'quelle', range: 'saison', year: y, from: `${y}-03-01`, to: `${y}-10-31`, res: 'Monat', metric: 'Verbrauch', free: [] }; }
  const ys = dataYears();
  $('#app').innerHTML = `
    <div class="card an-filter">
      <div class="grid4">
        <label class="field"><span>Ansicht</span><select id="aPreset">${PRESETS.map(p => `<option value="${p.key}" ${p.key === AN.preset ? 'selected' : ''}>${esc(p.name)}</option>`).join('')}</select></label>
        <label class="field"><span>Zeitraum</span><select id="aRange">
          ${[['saison', 'Saison (1.3.–31.10.)'], ['jahr', 'Kalenderjahr'], ['3m', 'Letzte 3 Monate'], ['6m', 'Letzte 6 Monate'], ['12m', 'Letzte 12 Monate'], ['frei', 'Frei von–bis']].map(([v, t]) => `<option value="${v}" ${v === AN.range ? 'selected' : ''}>${t}</option>`).join('')}</select></label>
        <label class="field" id="aYearF"><span>Jahr</span><select id="aYear">${ys.map(y => `<option ${y === AN.year ? 'selected' : ''}>${y}</option>`).join('')}</select></label>
        <div class="field" id="aFreeF"><span>Von – bis</span><div class="row" style="flex-wrap:nowrap"><input type="date" id="aFrom" value="${AN.from}"><input type="date" id="aTo" value="${AN.to}"></div></div>
        <label class="field"><span>Auflösung</span><select id="aRes">${['Halbmonat', 'Monat', 'Jahr'].map(v => `<option ${v === AN.res ? 'selected' : ''}>${v}</option>`).join('')}</select></label>
        <label class="field"><span>Kennzahl</span><select id="aMetric">${[['Verbrauch', 'Verbrauch'], ['proTag', 'Verbrauch pro Tag'], ['Stand', 'Zählerstand']].map(([v, t]) => `<option value="${v}" ${v === AN.metric ? 'selected' : ''}>${t}</option>`).join('')}</select></label>
      </div>
      <details id="aFreeBox" ${AN.preset === 'frei' ? 'open' : ''} ${AN.preset === 'frei' ? '' : 'hidden'}><summary>Zähler auswählen (${AN.free.length})</summary>
        <input type="text" id="aSearch" placeholder="Suchen …" style="margin:8px 0">
        <div id="aFreeList" class="freelist"></div></details>
    </div>
    <div id="aHint"></div>
    <div id="aTiles" class="tiles"></div>
    <div class="card"><div style="position:relative;height:380px"><canvas id="aChart" aria-label="Diagramm"></canvas></div><p id="aChartNote" class="small muted" style="margin:6px 0 0"></p></div>
    <div class="card" style="overflow-x:auto"><div id="aTable"></div>
      <p class="small muted" style="margin:8px 0 0">≈ anteilig verteilt (Ablesung mehr als 3 Tage neben der Periodengrenze) · * nicht vollständig abgedeckt (Ablesung fehlt) · – keine Daten</p></div>
    <div class="row"><button id="aCsv">Tabelle als CSV</button><button id="aPng">Diagramm als Bild</button></div>`;
  const list = activeMeters();
  const fl = $('#aFreeList');
  const drawFree = q => {
    q = (q || '').toLowerCase();
    fl.innerHTML = blocksOf(list).map(b => {
      const items = list.filter(k => k.Block === b && (!q || (k.ID + ' ' + k.Bezeichnung + ' ' + k.Medium).toLowerCase().includes(q)));
      if (!items.length) return '';
      return `<h3>${esc(b)}</h3>` + items.map(k => `<label class="opt" style="margin:4px 0;padding:8px 12px"><input type="checkbox" value="${esc(k.ID)}" ${AN.free.includes(k.ID) ? 'checked' : ''}><span>${esc(k.ID)} ${esc(k.Bezeichnung)} <span class="small muted">${esc(k.Medium)} · ${unitLabel(k.Einheit_Verbrauch)}</span></span></label>`).join('');
    }).join('');
    fl.querySelectorAll('input').forEach(i => i.onchange = () => {
      AN.free = i.checked ? AN.free.concat(i.value) : AN.free.filter(x => x !== i.value);
      $('#aFreeBox summary').textContent = `Zähler auswählen (${AN.free.length})`; compute();
    });
  };
  drawFree('');
  $('#aSearch').oninput = e => drawFree(e.target.value);
  const vis = () => { $('#aYearF').hidden = !['saison', 'jahr'].includes(AN.range); $('#aFreeF').hidden = AN.range !== 'frei'; const fb = $('#aFreeBox'); fb.hidden = AN.preset !== 'frei'; if (AN.preset === 'frei' && !AN.free.length) fb.open = true; };
  const bind = (id, key, conv) => $(id).onchange = e => { AN[key] = conv ? conv(e.target.value) : e.target.value; vis(); compute(); };
  bind('#aPreset', 'preset'); bind('#aRange', 'range'); bind('#aYear', 'year', Number); bind('#aFrom', 'from'); bind('#aTo', 'to'); bind('#aRes', 'res'); bind('#aMetric', 'metric');
  vis(); compute();
  $('#aCsv').onclick = exportCsv;
  $('#aPng').onclick = () => { if (!CHART) return; const a = document.createElement('a'); a.href = CHART.toBase64Image('image/png', 1); a.download = safeName(`Auswertung_${AN.preset}_${todayISO()}`) + '.png'; a.click(); };
}

let LAST_TABLE = null;
function compute() {
  SEG_CACHE = new Map();
  const preset = PRESETS.find(p => p.key === AN.preset);
  if (AN.range === 'frei' && (!AN.from || !AN.to || AN.to < AN.from)) { $('#aTable').innerHTML = '<p class="muted">Bitte einen gültigen Zeitraum wählen.</p>'; return; }
  const [r0, r1] = rangeOf(AN); const per = periods(r0, r1, AN.res);
  let hint = preset.hint ? `<div class="banner ${preset.gap ? 'warn' : 'info'}">${esc(preset.hint)}</div>` : '';
  if (preset.special === 'kontrolle') return computeKontrolle(r0, r1, hint);
  let ids = preset.special === 'frei' ? AN.free.slice() : preset.ids.filter(id => meter(id));
  const extra = (preset.extra || []).filter(id => meter(id));
  const notes = ids.concat(extra).map(id => meter(id)).filter(k => k && k.Hinweis && k.Art === 'berechnet').map(k => `${k.ID}: ${k.Hinweis}`);
  if (notes.length) hint += `<div class="banner info small">${notes.map(esc).join('<br>')}</div>`;
  const missing = (preset.ids || []).filter(id => !meter(id));
  if (missing.length) hint += `<div class="banner warn small">In der Konfig fehlen: ${esc(missing.join(', '))}. Bitte die aktuelle Excel-Datei einlesen.</div>`;
  $('#aHint').innerHTML = hint;
  if (!ids.length) { drawChart([], [], ''); $('#aTable').innerHTML = '<p class="muted">Bitte Zähler auswählen.</p>'; $('#aTiles').innerHTML = ''; return; }

  if (AN.metric === 'Stand') return computeStand(ids.filter(id => meter(id).Art !== 'berechnet'), r0, r1, ids.some(id => meter(id).Art === 'berechnet'));

  // Werte pro Periode
  const all = ids.concat(extra);
  const rows = per.map(p => ({ p, vals: all.map(id => value(id, p.p0, p.p1)) }));
  const tot = all.map(id => value(id, r0, r1));
  const prevYear = all.map(id => value(id, dayNo(shiftYear(noToISO(r0), -1)), dayNo(shiftYear(noToISO(r1), -1))));
  // Einheiten: Diagramm nur mit einer Einheit
  const u0 = unit(ids[0]); const chartIds = ids.filter(id => unit(id) === u0);
  const note = chartIds.length < ids.length ? `Unterschiedliche Einheiten: Das Diagramm zeigt nur die Werte in ${u0}, die übrigen stehen in der Tabelle.` : '';
  const datasets = chartIds.map((id, i) => ({
    label: label(id, preset), id,
    data: rows.map(r => { const c = cellVal(r.vals[all.indexOf(id)], AN.metric); return c.v == null ? null : c.v; }),
    color: PALETTE[i % PALETTE.length]
  }));
  drawChart(per.map(p => p.label), datasets, (AN.metric === 'proTag' ? u0 + '/Tag' : u0), preset.stack && AN.metric === 'Verbrauch', AN.metric === 'proTag' ? 'line' : 'bar');
  $('#aChartNote').textContent = note + (chartIds.length > 8 ? ' Mehr als 8 Reihen: Farben wiederholen sich, bitte die Tabelle beachten.' : '');

  // Kacheln (nur bei Summen-Ansichten oder einer Reihe)
  const days = r1 - r0;
  if (preset.stack || ids.length === 1) {
    const sum = chartIds.reduce((a, id) => { const v = tot[all.indexOf(id)].v; return v == null ? a : (a || 0) + v; }, null);
    const sumPrev = chartIds.reduce((a, id) => { const v = prevYear[all.indexOf(id)].v; return v == null ? a : (a || 0) + v; }, null);
    const cov = Math.min(...chartIds.map(id => tot[all.indexOf(id)].cov));
    $('#aTiles').innerHTML = tile('Total im Zeitraum', sum == null ? '–' : fmtAuto(sum) + ' ' + u0, cov < days ? 'nicht vollständig abgedeckt' : '')
      + tile('Ø pro Tag', sum == null || !cov ? '–' : fmtAuto(sum / cov) + ' ' + u0, `${cov} von ${days} Tagen mit Daten`)
      + tile('Vorjahr gleicher Zeitraum', sumPrev == null ? '–' : fmtAuto(sumPrev) + ' ' + u0, sum != null && sumPrev ? `Veränderung ${fmtPct((sum - sumPrev) / Math.abs(sumPrev))}` : 'keine Daten');
  } else $('#aTiles').innerHTML = '';

  // Tabelle: Zeilen = Perioden, Spalten = Reihen
  const head = all.map(id => `<th class="num">${esc(label(id, preset))}<br><span class="small muted">${esc(id)} · ${esc(AN.metric === 'proTag' ? unit(id) + '/Tag' : unit(id))}</span></th>`).join('');
  const body = rows.map(r => `<tr><td>${esc(r.p.label)}</td>${r.vals.map(v => { const c = cellVal(v, AN.metric); return `<td class="num ${c.cls}">${c.t}</td>`; }).join('')}</tr>`).join('');
  const totRow = `<tr class="sum"><td>${AN.metric === 'proTag' ? 'Ø Zeitraum' : 'Total'}</td>${tot.map(v => { const c = cellVal(v, AN.metric); return `<td class="num ${c.cls}">${c.t}</td>`; }).join('')}</tr>`;
  const pyRow = `<tr><td>Vorjahr gleicher Zeitraum</td>${prevYear.map(v => { const c = cellVal(v, AN.metric); return `<td class="num ${c.cls}">${c.t}</td>`; }).join('')}</tr>`;
  const dRow = `<tr><td>Veränderung</td>${tot.map((v, i) => { const a = cellVal(v, AN.metric).v, b = cellVal(prevYear[i], AN.metric).v; return `<td class="num">${a != null && b ? fmtPct((a - b) / Math.abs(b)) : '–'}</td>`; }).join('')}</tr>`;
  $('#aTable').innerHTML = `<table class="list an"><thead><tr><th>Periode</th>${head}</tr></thead><tbody>${body}${totRow}${pyRow}${dRow}</tbody></table>`;
  LAST_TABLE = [['Periode'].concat(all.map(id => `${label(id, preset)} [${id}] (${AN.metric === 'proTag' ? unit(id) + '/Tag' : unit(id)})`))]
    .concat(rows.map(r => [r.p.label].concat(r.vals.map(v => csvNum(cellVal(v, AN.metric).v)))))
    .concat([[AN.metric === 'proTag' ? 'Ø Zeitraum' : 'Total'].concat(tot.map(v => csvNum(cellVal(v, AN.metric).v)))])
    .concat([['Vorjahr gleicher Zeitraum'].concat(prevYear.map(v => csvNum(cellVal(v, AN.metric).v)))]);
}

function computeStand(ids, r0, r1, hadCalc) {
  $('#aTiles').innerHTML = '';
  if (hadCalc) $('#aHint').innerHTML += '<div class="banner info small">Zählerstände gibt es nur für abgelesene Zähler, nicht für berechnete Zeilen.</div>';
  if (!ids.length) { drawChart([], [], ''); $('#aTable').innerHTML = '<p class="muted">Keine abgelesenen Zähler in dieser Ansicht.</p>'; return; }
  const rows = S.ablesungen.filter(r => ids.includes(r.id) && r.stand != null && dayNo(r.datum) >= r0 && dayNo(r.datum) < r1);
  const dates = [...new Set(rows.map(r => r.datum))].sort();
  const u0 = unitLabel(meter(ids[0]).Einheit); const cIds = ids.filter(id => unitLabel(meter(id).Einheit) === u0);
  drawChart(dates.map(isoToCH), cIds.map((id, i) => ({ label: label(id), id, color: PALETTE[i % PALETTE.length],
    data: dates.map(d => { const r = rows.find(x => x.id === id && x.datum === d); return r ? r.stand : null; }) })), u0, false, 'line', false);
  $('#aChartNote').textContent = 'Zählerstand wie abgelesen (ohne Faktor).' + (cIds.length < ids.length ? ' Unterschiedliche Einheiten: Diagramm nur in ' + u0 + '.' : '');
  $('#aTable').innerHTML = `<table class="list an"><thead><tr><th>Datum</th>${ids.map(id => `<th class="num">${esc(label(id))}<br><span class="small muted">${esc(id)} · ${esc(unitLabel(meter(id).Einheit))}</span></th>`).join('')}</tr></thead><tbody>
    ${dates.map(d => `<tr><td>${isoToCH(d)}</td>${ids.map(id => { const r = rows.find(x => x.id === id && x.datum === d); return `<td class="num">${r ? fmt(r.stand, num(meter(id).Nachkomma) || 0) : ''}</td>`; }).join('')}</tr>`).join('')}</tbody></table>`;
  LAST_TABLE = [['Datum'].concat(ids.map(id => `${label(id)} [${id}]`))].concat(dates.map(d => [isoToCH(d)].concat(ids.map(id => { const r = rows.find(x => x.id === id && x.datum === d); return r ? csvNum(r.stand) : ''; }))));
}

function computeKontrolle(r0, r1, hint) {
  $('#aHint').innerHTML = hint + '<div class="banner info small">Zeigt Zähler, die im gewählten Zeitraum laufen, obwohl sie 2026 in diesen Monaten stillstanden, oder mehr als das Dreifache des Richtwerts verbrauchen. Am besten mit «Letzte 3 Monate» im Winter.</div>';
  const res = [];
  readMeters().forEach(k => {
    const r = value(k.ID, r0, r1); if (r.v == null || !r.cov) return;
    const rw = S.richtwerte[k.ID]; const f = num(k.Faktor) || 1; if (!rw) return;
    let exp = 0, known = true;
    for (let d = r0; d < r1; d++) { const mo = Number(noToISO(d).slice(5, 7)); const x = rw[mo - 1]; if (x == null || x === '') { known = false; break; } exp += x * f; }
    if (!known) return;
    exp = exp * r.cov / (r1 - r0);
    const minAbs = 2 * Math.pow(10, -(num(k.Nachkomma) || 0)) * f;
    let why = '';
    if (exp === 0 && r.v > minAbs) why = 'läuft, steht sonst still';
    else if (exp > 0 && r.v > JUMP_FACTOR * exp && r.v - exp > minAbs) why = `${fmtAuto(r.v / exp)} × Richtwert`;
    if (why) res.push({ k, v: r.v, exp, why, cov: r.cov });
  });
  $('#aTiles').innerHTML = tile('Auffällige Zähler', String(res.length), `geprüft: ${readMeters().length} Zähler`);
  const byU = res.length ? unitLabel(res[0].k.Einheit_Verbrauch) : '';
  const cr = res.filter(x => unitLabel(x.k.Einheit_Verbrauch) === byU);
  drawChart(cr.map(x => x.k.ID), [{ label: 'Verbrauch', id: 'v', color: PALETTE[0], data: cr.map(x => x.v) }, { label: 'Erwartet (Richtwert)', id: 'e', color: PALETTE[1], data: cr.map(x => x.exp) }], byU, false, 'bar');
  $('#aChartNote').textContent = cr.length < res.length ? `Diagramm nur in ${byU}, alle Zähler in der Tabelle.` : '';
  $('#aTable').innerHTML = res.length ? `<table class="list an"><thead><tr><th>Zähler</th><th class="num">Verbrauch</th><th class="num">Erwartet</th><th>Hinweis</th></tr></thead><tbody>
    ${res.map(x => `<tr><td>${esc(x.k.ID)} ${esc(x.k.Bezeichnung)}</td><td class="num">${fmtAuto(x.v)} ${unitLabel(x.k.Einheit_Verbrauch)}</td><td class="num">${fmtAuto(x.exp)} ${unitLabel(x.k.Einheit_Verbrauch)}</td><td>${esc(x.why)}</td></tr>`).join('')}</tbody></table>`
    : '<p>Keine Auffälligkeiten im gewählten Zeitraum.</p>';
  LAST_TABLE = [['ID', 'Zähler', 'Verbrauch', 'Erwartet', 'Einheit', 'Hinweis']].concat(res.map(x => [x.k.ID, x.k.Bezeichnung, csvNum(x.v), csvNum(x.exp), x.k.Einheit_Verbrauch, x.why]));
}

/* ---------- Diagramm */
function drawChart(labels, sets, yUnit, stacked, type = 'bar', zero = true) {
  if (CHART) { CHART.destroy(); CHART = null; }
  const ctx = document.getElementById('aChart'); if (!ctx || !window.Chart) return;
  CHART = new Chart(ctx, {
    type,
    data: { labels, datasets: sets.map(s => ({
      label: s.label, data: s.data, backgroundColor: s.color, borderColor: type === 'line' ? s.color : '#ffffff',
      borderWidth: type === 'line' ? 2 : (stacked ? { top: 2 } : 0), borderRadius: type === 'bar' ? 4 : 0, borderSkipped: 'start',
      pointRadius: type === 'line' ? 4 : 0, pointHoverRadius: 6, spanGaps: true, tension: 0, maxBarThickness: 48
    })) },
    options: {
      responsive: true, maintainAspectRatio: false, animation: false,
      interaction: { mode: 'index', intersect: false },
      plugins: {
        legend: { display: sets.length > 1, position: 'top', align: 'start', labels: { boxWidth: 12, boxHeight: 12, color: '#1b1f23', font: { size: 13 } } },
        tooltip: { callbacks: { label: c => `${c.dataset.label}: ${c.raw == null ? '–' : fmtAuto(c.raw)} ${yUnit}` } }
      },
      scales: {
        x: { stacked, grid: { display: false }, ticks: { color: '#5f6b75', maxRotation: 0, autoSkip: true } },
        y: { stacked, beginAtZero: zero, grid: { color: '#e8ecef' }, border: { display: false },
          ticks: { color: '#5f6b75', callback: v => fmtAuto(v) }, title: { display: !!yUnit, text: yUnit, color: '#5f6b75' } }
      }
    }
  });
}

/* ---------- Export */
function exportCsv() {
  if (!LAST_TABLE) return;
  const csv = '\ufeff' + LAST_TABLE.map(r => r.map(c => { const s = String(c == null ? '' : c); return /[;"\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s; }).join(';')).join('\r\n');
  download(new Blob([csv], { type: 'text/csv;charset=utf-8' }), safeName(`Auswertung_${AN.preset}_${todayISO()}`) + '.csv', 'text/csv');
}

/* ---------- kleine Helfer */
function tile(title, val, sub) { return `<div class="tile"><div class="small muted">${esc(title)}</div><div class="tval">${esc(val)}</div><div class="small muted">${esc(sub || '')}</div></div>`; }
function fmtPct(x) { return (x > 0 ? '+' : '') + (x * 100).toFixed(1).replace('-', '-') + ' %'; }
function csvNum(v) { return v == null ? '' : String(Math.round(v * 1000) / 1000); }
function shiftYear(iso, n) { const y = Number(iso.slice(0, 4)) + n; let r = `${y}${iso.slice(4)}`; if (r.endsWith('02-29')) r = `${y}-02-28`; return r; }
