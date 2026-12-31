'use strict';
/* Wilfrieds Journal – Seiten für Personen, Orte und Projekte (typisierte Objekte im Tagebuch)
   und Bilder aus dem Android-Teilen-Menü („Journal“ in der Galerie).
   Seiten sind Tagebuch-Objekte mit kind 'person' | 'ort' | 'projekt' und Angaben in props:
     person:  rolle, alias (weitere Namen, durch Komma getrennt), email, telefon, geburtstag (JJJJ-MM-TT)
     ort:     adresse, lat, lon, radius (km, Vorgabe 2)
     projekt: status ('aktiv' | 'ruhend' | 'fertig'), von, bis (JJJJ-MM-TT)
   Einträge gehören zu einer Seite über [[Titel]] bzw. [[weiterer Name]], über den Namen im Text
   und – bei Orten – über die Koordinaten des Eintrags (weather.lat/lon) im Umkreis.
   Wird nach tagebuch.js und vor app.js geladen; benutzt deren Hilfsfunktionen erst zur Laufzeit. */

Object.assign(TB_KIND, { person: 'Person', ort: 'Ort', projekt: 'Projekt' });
const TB_PAGES = {
  person: { plural: 'Personen', icon: '👤', leer: 'Noch keine Personen. [[Name]] in einem Eintrag oder „+ Neu“.' },
  ort: { plural: 'Orte', icon: '📍', leer: 'Noch keine Orte.' },
  projekt: { plural: 'Projekte', icon: '📁', leer: 'Noch keine Projekte.' }
};
const TB_PSTATUS = { aktiv: 'aktiv', ruhend: 'ruht', fertig: 'abgeschlossen' };
const tbIsPage = m => !!(m && TB_PAGES[m.kind]);
const tbEntries = () => tbLive().filter(m => !tbIsPage(m));
const tbPages = kind => tbLive().filter(m => m.kind === kind).sort((a, b) => (a.title || '').localeCompare(b.title || '', 'de'));
const tbAliases = m => String((m.props && m.props.alias) || '').split(',').map(s => s.trim()).filter(Boolean);
const tbPageNames = m => new Set([m.title, ...tbAliases(m)].map(tbNorm).filter(Boolean));

/* ---------- Orte: Entfernung, Umkreis ---------- */
function tbKm(a, b) {
  const r = Math.PI / 180, x = (b.lon - a.lon) * r * Math.cos((a.lat + b.lat) / 2 * r), y = (b.lat - a.lat) * r;
  return Math.hypot(x, y) * 6371;
}
const tbGeo = m => m && m.weather && m.weather.lat != null && m.weather.lon != null ? { lat: +m.weather.lat, lon: +m.weather.lon } : null;
const tbOrtGeo = m => m && m.props && m.props.lat != null && m.props.lat !== '' && m.props.lon != null && m.props.lon !== '' ? { lat: +m.props.lat, lon: +m.props.lon, r: +m.props.radius > 0 ? +m.props.radius : 2 } : null;
function tbPlaceFor(geo) {   // Ortsseite, in deren Umkreis der Punkt liegt (die nächste)
  if (!geo) return null;
  let best = null, bd = Infinity;
  for (const p of tbPages('ort')) { const g = tbOrtGeo(p); if (!g) continue; const d = tbKm(g, geo); if (d <= g.r && d < bd) { best = p; bd = d; } }
  return best;
}
function tbAtPlace(p, list) {   // Einträge im Umkreis einer Ortsseite oder mit ihrem Namen als Ortsangabe
  const g = tbOrtGeo(p), names = tbPageNames(p);
  return list.filter(x => { const xg = tbGeo(x); return (g && xg && tbKm(g, xg) <= g.r) || (x.weather && x.weather.place && names.has(tbNorm(x.weather.place))); });
}
function tbPlaceChip(o) {   // in der Einzelansicht eines Eintrags: zugehörige Ortsseite
  const p = !tbIsPage(o) && tbPlaceFor(tbGeo(o));
  return p ? h('button', { type: 'button', class: 'jr-placechip', title: 'Ortsseite öffnen', onclick: () => tbRead(p.id) }, '📍 ' + p.title) : null;
}
const tbMapUrl = g => `https://www.openstreetmap.org/?mlat=${g.lat}&mlon=${g.lon}#map=14/${g.lat}/${g.lon}`;
function tbLinked(p, list) { const names = tbPageNames(p); return list.filter(x => x.id !== p.id && (x.refs || []).some(r => names.has(r))); }
function tbPageCount(p) {
  const ents = tbEntries(), ids = new Set(tbLinked(p, ents).map(x => x.id));
  if (p.kind === 'ort') tbAtPlace(p, ents).forEach(x => ids.add(x.id));
  return ids.size;
}
function tbNameRe(p) {   // Name oder weiterer Name als ganzes Wort im Text
  const names = [p.title, ...tbAliases(p)].map(s => String(s || '').trim()).filter(s => s.length >= 3);
  if (!names.length) return null;
  return new RegExp('(^|[^\\p{L}\\p{N}])(' + names.map(s => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')).join('|') + ')(?![\\p{L}\\p{N}])', 'iu');
}

/* ---------- Linker Streifen: Personen, Orte, Projekte ---------- */
function tbRenderPages() {
  const host = $('jrPages'); if (!host) return;
  const k = TB_PAGES[tb.pageTab] ? tb.pageTab : 'person', list = tbPages(k);
  const tabs = h('div', { class: 'segmented', role: 'group', 'aria-label': 'Seiten' }, Object.entries(TB_PAGES).map(([kind, p]) => h('button', {
    type: 'button', 'aria-selected': String(kind === k), onclick: () => { tb.pageTab = kind; tbRenderPages(); }
  }, p.plural, h('small', {}, ' ' + tbPages(kind).length))));
  const rows = list.map(p => {
    const n = tbPageCount(p), st = k === 'projekt' && p.props && p.props.status && p.props.status !== 'aktiv' ? TB_PSTATUS[p.props.status] : '';
    return h('button', { type: 'button', class: 'jr-ref' + (st ? ' faded' : ''), title: (p.props && p.props.rolle) || '', onclick: () => tbRead(p.id) },
      h('span', { class: 'jr-ref-title' }, TB_PAGES[k].icon + ' ' + p.title), st ? h('span', { class: 'muted small' }, st) : null, h('span', { class: 'jr-pg-n' }, n ? String(n) : '–'));
  });
  const det = h('details', { class: 'jr-ar jr-pg', open: !!tb.pagesOpen },
    h('summary', {}, h('h2', {}, 'Personen · Orte · Projekte'), h('span', { class: 'muted small' }, String(Object.keys(TB_PAGES).reduce((s, x) => s + tbPages(x).length, 0)))),
    tabs,
    h('div', { class: 'jr-pg-list' }, rows.length ? rows : h('span', { class: 'muted small' }, TB_PAGES[k].leer)),
    h('div', { class: 'jr-pg-foot' }, h('button', { type: 'button', class: 'linkish', onclick: () => tbEdit(null, { kind: k }) }, '+ Neu: ' + TB_KIND[k])),
    k === 'ort' ? tbPlaceSuggestions() : null);
  det.addEventListener('toggle', () => { tb.pagesOpen = det.open; });
  host.replaceChildren(det);
}
const tbPlaceNames = new Map();   // Ortsnamen nur einmal abfragen (BigDataCloud)
function tbPlaceNameOnce(lat, lon) { const k = lat + ',' + lon; if (!tbPlaceNames.has(k)) tbPlaceNames.set(k, placeName(lat, lon)); return tbPlaceNames.get(k); }
// Häufige Aufenthaltsorte (aus den Koordinaten der Einträge), für die es noch keine Ortsseite gibt
function tbPlaceSuggestions() {
  const cells = new Map();
  for (const m of tbEntries()) {
    const g = tbGeo(m); if (!g || tbPlaceFor(g)) continue;
    const key = Math.round(g.lat * 50) + ':' + Math.round(g.lon * 30);   // Raster von etwa 2 km
    const c = cells.get(key) || { n: 0, lat: 0, lon: 0 }; c.n++; c.lat += g.lat; c.lon += g.lon; cells.set(key, c);
  }
  const top = [...cells.values()].filter(c => c.n >= 5).sort((a, b) => b.n - a.n).slice(0, 4);
  if (!top.length) return null;
  return h('div', { class: 'jr-pg-sug' }, h('h4', {}, 'Häufig hier, noch ohne Ortsseite'), top.map(c => {
    const lat = +(c.lat / c.n).toFixed(4), lon = +(c.lon / c.n).toFixed(4);
    const lbl = h('span', { class: 'jr-ref-title' }, `${lat.toFixed(2)}, ${lon.toFixed(2)}`);
    tbPlaceNameOnce(lat, lon).then(n => { if (n) lbl.textContent = n; });
    return h('button', { type: 'button', class: 'jr-ref', title: 'Als Ortsseite anlegen', onclick: async () => {
      const name = await tbPlaceNameOnce(lat, lon);
      tbEdit(null, { kind: 'ort', title: name || '', props: { lat, lon, radius: 2 } });
    } }, '＋', lbl, h('span', { class: 'jr-pg-n' }, c.n + ' Einträge'));
  }));
}

/* ---------- Einzelansicht einer Seite: Angaben, dann die zugehörigen Einträge über die Jahre ---------- */
function tbPageHead(o) {
  const p = o.props || {}, rows = [];
  const row = (k, v) => { if (v) rows.push(h('dt', {}, k), h('dd', {}, v)); };
  if (o.kind === 'person') {
    row('Rolle', p.rolle);
    row('Auch genannt', tbAliases(o).join(', '));
    row('E-Mail', p.email ? h('a', { href: 'mailto:' + p.email }, p.email) : '');
    row('Telefon', p.telefon ? h('a', { href: 'tel:' + p.telefon.replace(/[^\d+]/g, '') }, p.telefon) : '');
    if (p.geburtstag) {
      const b = parseDay(p.geburtstag), t = new Date(); let age = t.getFullYear() - b.getFullYear();
      if (t.getMonth() < b.getMonth() || (t.getMonth() === b.getMonth() && t.getDate() < b.getDate())) age--;
      row('Geburtstag', fmtDate(b, { day: 'numeric', month: 'long', year: 'numeric' }) + (age >= 0 && age < 130 ? ` (${age})` : ''));
    }
  } else if (o.kind === 'ort') {
    row('Adresse', p.adresse);
    const g = tbOrtGeo(o);
    row('Lage', g ? h('span', {}, `${g.lat.toFixed(4)}, ${g.lon.toFixed(4)} · Umkreis ${String(g.r).replace('.', ',')} km · `, h('a', { href: tbMapUrl(g), target: '_blank', rel: 'noopener' }, 'Karte')) : h('span', { class: 'muted' }, 'keine Koordinaten – unter „Bearbeiten“ den Ort suchen'));
  } else if (o.kind === 'projekt') {
    row('Status', p.status ? h('span', { class: 'jr-pstatus ' + p.status }, TB_PSTATUS[p.status] || p.status) : '');
    const span = [p.von && tbShortDate(p.von), p.bis && tbShortDate(p.bis)];
    row('Zeitraum', span[0] || span[1] ? (span[0] || '…') + ' – ' + (span[1] || 'offen') : '');
  }
  return rows.length ? h('dl', { class: 'jr-pagehead' }, rows) : null;
}
let tbScanRun = 0;
function tbPageSections(o) {
  const ents = tbEntries(), linked = tbLinked(o, ents), seen = new Set(linked.map(x => x.id));
  const place = o.kind === 'ort' ? tbAtPlace(o, ents).filter(x => !seen.has(x.id)) : [];
  place.forEach(x => seen.add(x.id));
  const fromPages = tbLinked(o, tbLive().filter(tbIsPage));
  const span = h('p', { class: 'jr-span' });
  const setSpan = all => {
    if (!all.length) { span.textContent = 'Noch keine Einträge dazu.'; return; }
    const ds = all.map(x => x.date).sort();
    span.textContent = `${all.length} ${all.length === 1 ? 'Eintrag' : 'Einträge'} · ${tbShortDate(ds[0])}${ds.length > 1 ? ' bis ' + tbShortDate(ds[ds.length - 1]) : ''}`;
  };
  const found = [...linked, ...place]; setSpan(found);
  const g = o.kind === 'ort' && tbOrtGeo(o);
  const out = [span,
    tbHitList('Verknüpft mit [[' + o.title + ']]', linked),
    o.kind === 'ort' ? tbHitList(g ? `Im Umkreis von ${String(g.r).replace('.', ',')} km` : 'Mit diesem Ortsnamen', place) : null];
  // Im Text erwähnt: sofort in Überschrift und Auszug, auf Wunsch im vollen Text (lädt alle Einträge einmal)
  const re = tbNameRe(o), textHost = h('div', {});
  if (re) {
    const rest = ents.filter(x => !seen.has(x.id));
    const quick = rest.filter(x => re.test((x.title || '') + '\n' + (x.excerpt || '')));
    const show = (list, note) => { textHost.replaceChildren(tbHitList('Im Text erwähnt', list, note) || h('section', { class: 'jr-refs' }, h('h4', {}, 'Im Text erwähnt'), note || h('span', { class: 'muted small' }, 'Nichts gefunden.'))); setSpan([...found, ...list]); };
    const full = () => {
      const run = ++tbScanRun, todo = rest.slice(), hits = [], st = { done: 0 };
      const prog = h('span', { class: 'muted small' }, 'Volltext wird durchsucht …');
      show(quick, prog);
      const worker = async () => {
        while (todo.length && run === tbScanRun && $('jrDlg').open) {
          const m = todo.shift();
          try { const e = await tbFtText(m); if (re.test(e.t)) hits.push(m); } catch { }
          st.done++; if (st.done % 40 === 0) prog.textContent = `Volltext: ${st.done} von ${rest.length} …`;
        }
      };
      Promise.all([0, 1, 2, 3].map(worker)).then(() => { if (run === tbScanRun) show(hits.sort((a, b) => b.date.localeCompare(a.date)), null); });
    };
    const cached = rest.length && rest.filter(x => { const c = tb.ft.get(x.id); return c && c.u === x.updated; }).length >= rest.length * 0.9;
    if (cached) full();
    else show(quick, h('button', { type: 'button', class: 'linkish small', onclick: full }, 'Auch im vollen Text suchen'));
  }
  out.push(textHost);
  if (o.kind === 'person') {
    const evs = found.filter(x => x.event).map(x => ({ x, s: x.event.subject }));
    if (evs.length) out.push(h('section', { class: 'jr-refs' }, h('h4', {}, 'Termine in diesen Einträgen'),
      evs.slice(0, 20).map(({ x, s }) => h('button', { type: 'button', class: 'jr-ref', onclick: () => tbRead(x.id) }, h('span', { class: 'jr-ref-title' }, '📅 ' + s), h('span', { class: 'muted small' }, tbShortDate(x.date))))));
  }
  out.push(tbHitList('Verweist hierher', fromPages));
  return out;
}
// Liste von Einträgen, neueste zuerst, bei vielen nach Jahren gegliedert
function tbHitList(label, arr, note) {
  if (!arr.length && !note) return null;
  const list = arr.slice().sort((a, b) => (b.date + (b.time || '')).localeCompare(a.date + (a.time || '')));
  const body = h('div', {}), byYear = list.length > 8;
  const paint = n => {
    const rows = []; let y = '';
    for (const x of list.slice(0, n)) {
      if (byYear && x.date.slice(0, 4) !== y) { y = x.date.slice(0, 4); rows.push(h('div', { class: 'jr-year-h' }, y)); }
      rows.push(h('button', { type: 'button', class: 'jr-ref', onclick: () => tbRead(x.id) },
        x.thumbs && x.thumbs[0] ? h('img', { 'data-img': x.thumbs[0] + '-k.jpg', alt: '' }) : null,
        h('span', { class: 'jr-kind ' + x.kind }, TB_KIND[x.kind]), h('span', { class: 'jr-ref-title' }, tbTitleOf(x) || 'Bild'), h('span', { class: 'muted small' }, tbShortDate(x.date))));
    }
    if (list.length > n) rows.push(h('button', { type: 'button', class: 'linkish small', onclick: () => paint(n + 60) }, `Weitere ${Math.min(60, list.length - n)} zeigen`));
    body.replaceChildren(...rows); tbFillImages(body);
  };
  paint(30);
  return h('section', { class: 'jr-refs' }, h('h4', {}, label, list.length ? h('span', { class: 'jr-pg-n' }, ' ' + list.length) : null), body, note || null);
}
// [[Titel]] gibt es noch nicht: als Person, Ort, Projekt oder Notiz anlegen
function tbCreateChooser(t) {
  const d = $('jrDlg');
  d.className = 'dlg jr-dlg read';
  d.replaceChildren(h('div', { class: 'jr-read jr-choose' },
    h('h2', { class: 'jr-read-title' }, `„${t}“ anlegen als …`),
    h('div', { class: 'jr-choose-row' }, ['person', 'ort', 'projekt', 'notiz'].map(k => h('button', { type: 'button', class: 'ghost', onclick: () => tbEdit(null, { kind: k, title: t.trim() }) },
      (TB_PAGES[k] ? TB_PAGES[k].icon : '✎') + ' ' + TB_KIND[k]))),
    h('div', { class: 'dlg-actions' }, h('span', { class: 'spacer' }), h('button', { type: 'button', class: 'ghost', onclick: tbLeaveDlg }, 'Abbrechen'))));
  tbShowDlg();
}

/* ---------- Bearbeiten: Angaben einer Seite ---------- */
function tbCleanProps(p) {   // leere Angaben weglassen, Zahlen als Zahlen
  const out = {};
  for (const [k, v] of Object.entries(p || {})) {
    const s = typeof v === 'string' ? v.trim() : v;
    if (s === '' || s == null) continue;
    out[k] = ['lat', 'lon', 'radius'].includes(k) && isFinite(+String(s).replace(',', '.')) ? +String(s).replace(',', '.') : s;
  }
  return out;
}
function tbPropsEditor(ed, fTitle) {
  const p = ed.props;
  const field = (label, key, attrs = {}, wide) => h('label', { class: wide ? 'wide' : null }, label,
    h('input', { value: p[key] != null ? String(p[key]) : '', ...attrs, oninput: e => { p[key] = e.target.value; tbDirty(); } }));
  if (ed.kind === 'person') return h('div', { class: 'jr-props' },
    field('Rolle / Beziehung', 'rolle', { placeholder: 'z. B. Kollegin, Freund' }),
    field('Auch genannt', 'alias', { placeholder: 'Vorname, Spitzname – mit Komma' }),
    field('E-Mail', 'email', { type: 'email' }), field('Telefon', 'telefon', { type: 'tel' }),
    field('Geburtstag', 'geburtstag', { type: 'date' }));
  if (ed.kind === 'projekt') return h('div', { class: 'jr-props' },
    h('label', {}, 'Status', h('select', { onchange: e => { p.status = e.target.value; tbDirty(); } },
      Object.entries(TB_PSTATUS).map(([k, l]) => h('option', { value: k, selected: (p.status || 'aktiv') === k }, l)))),
    field('Von', 'von', { type: 'date' }), field('Bis', 'bis', { type: 'date' }));
  // Ort: Suche (Open-Meteo), aktueller Standort, Umkreis
  const where = h('span', { class: 'muted small' });
  const showWhere = () => { const g = tbOrtGeo({ props: p }); where.replaceChildren(g ? h('span', {}, `${g.lat.toFixed(4)}, ${g.lon.toFixed(4)} · `, h('a', { href: tbMapUrl(g), target: '_blank', rel: 'noopener' }, 'Karte')) : 'Noch keine Koordinaten.'); };
  const hits = h('div', { class: 'jr-ortpick' });
  const set = (lat, lon, name) => { p.lat = +(+lat).toFixed(4); p.lon = +(+lon).toFixed(4); if (name && !fTitle.value.trim()) fTitle.value = name; hits.replaceChildren(); showWhere(); tbDirty(); };
  const q = h('input', { placeholder: 'Ort suchen, z. B. Witten-Annen', 'aria-label': 'Ort suchen', value: '' });
  const search = async () => {
    const s = (q.value || fTitle.value).trim(); if (!s) return;
    hits.replaceChildren(h('span', { class: 'muted small' }, 'Wird gesucht …'));
    try {
      const j = await (await fetch(`https://geocoding-api.open-meteo.com/v1/search?name=${encodeURIComponent(s)}&count=5&language=de`)).json();
      const rs = j.results || [];
      hits.replaceChildren(...(rs.length ? rs.map(g => h('button', { type: 'button', class: 'jr-chip', onclick: () => set(g.latitude, g.longitude, g.name) },
        [g.name, g.admin1, g.country_code].filter(Boolean).join(', '))) : [h('span', { class: 'muted small' }, 'Nichts gefunden.')]));
    } catch { hits.replaceChildren(h('span', { class: 'small error' }, 'Die Ortssuche ist gerade nicht erreichbar.')); }
  };
  q.addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); search(); } });
  const here = h('button', { type: 'button', class: 'ghost', onclick: async () => {
    where.textContent = 'Standort wird bestimmt …';
    try { const c = await geoPosition(0); set(c.latitude, c.longitude, await placeName(c.latitude, c.longitude)); }
    catch { where.textContent = 'Der Standort ist nicht verfügbar.'; }
  } }, '📍 Hier');
  showWhere();
  return h('div', { class: 'jr-props' },
    field('Adresse / Beschreibung', 'adresse', {}, true),
    h('div', { class: 'wide jr-ortpick' }, q, h('button', { type: 'button', class: 'ghost', onclick: search }, 'Suchen'), here),
    h('div', { class: 'wide' }, hits),
    h('div', { class: 'wide jr-ortpick' }, where),
    field('Umkreis in km', 'radius', { type: 'number', min: '0.1', step: '0.1', placeholder: '2' }));
}

/* ---------- Ort eines Eintrags von Hand wählen (wenn das Bild keinen Ort mitbringt) ----------
   pick(lat, lon, name) wird mit dem gewählten Ort aufgerufen; Vorschläge: hier, Ortsseiten, zuletzt benutzte Orte, Suche. */
function tbPlacePicker(pick, close) {
  const box = h('div', { class: 'jr-placepick' }), hits = h('div', { class: 'jr-ortpick' });
  const chip = (label, lat, lon, name) => h('button', { type: 'button', class: 'jr-chip', onclick: () => pick(+lat, +lon, name) }, label);
  const seen = new Set(), recent = [];
  for (const m of tbLive().filter(m => m.weather && m.weather.place && m.weather.lat != null).sort((a, b) => (b.date + (b.time || '')).localeCompare(a.date + (a.time || '')))) {
    const k = tbNorm(m.weather.place); if (seen.has(k)) continue; seen.add(k); recent.push(m.weather); if (recent.length >= 8) break;
  }
  const orte = tbPages('ort').filter(p => tbOrtGeo(p));
  const q = h('input', { placeholder: 'Ort suchen …', 'aria-label': 'Ort suchen' });
  const search = async () => {
    const s = q.value.trim(); if (!s) return;
    hits.replaceChildren(h('span', { class: 'muted small' }, 'Wird gesucht …'));
    try {
      const j = await (await fetch(`https://geocoding-api.open-meteo.com/v1/search?name=${encodeURIComponent(s)}&count=6&language=de`)).json(), rs = j.results || [];
      hits.replaceChildren(...(rs.length ? rs.map(g => chip([g.name, g.admin1, g.country_code].filter(Boolean).join(', '), g.latitude, g.longitude, g.name)) : [h('span', { class: 'muted small' }, 'Nichts gefunden.')]));
    } catch { hits.replaceChildren(h('span', { class: 'small error' }, 'Die Ortssuche ist gerade nicht erreichbar.')); }
  };
  q.addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); search(); } });
  const here = h('button', { type: 'button', class: 'jr-chip', onclick: async () => {
    here.textContent = '📍 …';
    try { const c = await geoPosition(0); pick(c.latitude, c.longitude, (await placeName(c.latitude, c.longitude)) || 'Standort'); }
    catch { here.textContent = '📍 Standort nicht verfügbar'; }
  } }, '📍 Hier');
  box.append(
    h('div', { class: 'jr-ortpick' }, h('b', { class: 'small' }, 'Ort wählen'), h('span', { class: 'spacer' }), h('button', { type: 'button', class: 'jr-tag-x', 'aria-label': 'Schließen', onclick: close }, '×')),
    h('div', { class: 'jr-ortpick' }, here, ...orte.map(p => { const g = tbOrtGeo(p); return chip('🏠 ' + p.title, g.lat, g.lon, p.title); }),
      ...recent.filter(w => !orte.some(p => tbNorm(p.title) === tbNorm(w.place))).map(w => chip(w.place, w.lat, w.lon, w.place))),
    h('div', { class: 'jr-ortpick' }, q, h('button', { type: 'button', class: 'ghost', onclick: search }, 'Suchen')), hits);
  setTimeout(() => { if (!MOBILE) q.focus(); }, 0);
  return box;
}

/* ---------- Bilder aus der Galerie teilen (Android) ----------
   sw.js nimmt die geteilten Dateien entgegen (POST an index.html?teilen=1), legt sie im Zwischenspeicher
   „wj-geteilt“ ab und öffnet index.html?geteilt=1. Hier: Aufnahmedatum und GPS aus den EXIF-Daten lesen,
   dann neuer Eintrag mit Datum, Zeit, Ort und Wetter des Bildes – oder Bilder an einen vorhandenen Eintrag hängen. */
const TB_SHARE_CACHE = 'wj-geteilt';
async function tbShareFromWorker() {
  let data = null;
  try {
    if ('caches' in window) {
      const c = await caches.open(TB_SHARE_CACHE), base = new URL('geteilt/', location.href).href, r = await c.match(base + 'info');
      if (r) {
        const info = await r.json(), files = [];
        for (let i = 0; i < (info.n || 0); i++) {
          const x = await c.match(base + i); if (!x) continue;
          files.push(new File([await x.blob()], (info.names && info.names[i]) || `bild${i + 1}.jpg`, { type: x.headers.get('Content-Type') || 'image/jpeg', lastModified: (info.mods && info.mods[i]) || Date.now() }));
        }
        data = { files, title: info.title || '', text: info.text || '', url: info.url || '' };
      }
      await caches.delete(TB_SHARE_CACHE);
    }
  } catch { }
  if (!data) return status('Das Geteilte ist nicht angekommen – bitte noch einmal teilen.', 'error');
  if (!data.files.length) { tbShareTake(new URLSearchParams({ title: data.title, text: data.text, url: data.url })); return tbSharePending(); }
  tbSharePhotos(data);
}
async function tbExif(file) {   // { date: {day, time}, gps: {lat, lon} } aus JPEG-EXIF, sonst null
  try {
    const v = new DataView(await file.slice(0, 512 * 1024).arrayBuffer());
    if (v.getUint16(0) !== 0xFFD8) return null;
    for (let p = 2; p + 10 < v.byteLength;) {
      const mk = v.getUint16(p), len = v.getUint16(p + 2);
      if ((mk & 0xFF00) !== 0xFF00 || mk === 0xFFDA) break;
      if (mk === 0xFFE1 && v.getUint32(p + 4) === 0x45786966) return tbTiff(v, p + 10);
      p += 2 + len;
    }
  } catch { }
  return null;
}
function tbTiff(v, t) {
  const le = v.getUint16(t) === 0x4949;
  const u16 = o => v.getUint16(t + o, le), u32 = o => v.getUint32(t + o, le);
  const ifd = o => { const n = u16(o), m = {}; for (let i = 0; i < n; i++) { const e = o + 2 + i * 12; m[u16(e)] = { count: u32(e + 4), off: e + 8 }; } return m; };
  const str = e => { const at = e.count > 4 ? u32(e.off) : e.off; let s = ''; for (let i = 0; i < e.count; i++) { const c = v.getUint8(t + at + i); if (!c) break; s += String.fromCharCode(c); } return s; };
  const rat = (e, i) => { const at = u32(e.off) + i * 8, d = u32(at + 4); return d ? u32(at) / d : 0; };
  const out = { date: null, gps: null }, ifd0 = ifd(u32(4));
  try {
    const ex = ifd0[0x8769] ? ifd(u32(ifd0[0x8769].off)) : {};
    const ds = ex[0x9003] || ex[0x9004] || ifd0[0x0132];
    const m = ds && str(ds).match(/^(\d{4}):(\d\d):(\d\d) (\d\d):(\d\d)/);
    if (m && m[1] !== '0000') out.date = { day: `${m[1]}-${m[2]}-${m[3]}`, time: `${m[4]}:${m[5]}` };
  } catch { }
  try {
    const g = ifd0[0x8825] ? ifd(u32(ifd0[0x8825].off)) : null;
    if (g && g[2] && g[4]) {
      const dms = e => rat(e, 0) + rat(e, 1) / 60 + rat(e, 2) / 3600;
      let lat = dms(g[2]), lon = dms(g[4]);
      if (g[1] && str(g[1]) === 'S') lat = -lat;
      if (g[3] && str(g[3]) === 'W') lon = -lon;
      if ((lat || lon) && Math.abs(lat) <= 90 && Math.abs(lon) <= 180) out.gps = { lat: +lat.toFixed(4), lon: +lon.toFixed(4) };
    }
  } catch { }
  return out;
}
/* Aufnahmezeit ohne EXIF (WhatsApp, Signal, Telegram, Bildschirmfotos entfernen es): aus dem Dateinamen,
   sonst aus dem Änderungsdatum der Datei – aber nicht, wenn das nur der Augenblick des Teilens ist.
   Ergebnis { day, time, how: 'bild' | 'name' | 'datei' } oder null; time kann '' sein (WhatsApp kennt nur den Tag). */
function tbNameDate(name) {
  const base = String(name || '').replace(/^.*[\\/]/, '');
  const ok = (y, mo, d, hh = 0, mi = 0) => {
    const t = new Date(+y, +mo - 1, +d, +hh, +mi);
    return +y >= 1990 && t.getMonth() === +mo - 1 && t.getDate() === +d && +hh < 24 && +mi < 60 && t - Date.now() < 864e5;
  };
  const pad = s => String(s).padStart(2, '0');
  let m = base.match(/(?:^|[^a-z\d])(?:IMG|VID|PTT|AUD|STK|DOC)-(\d{4})(\d\d)(\d\d)-WA\d+/i);   // WhatsApp: nur der Tag
  if (m && ok(m[1], m[2], m[3])) return { day: `${m[1]}-${m[2]}-${m[3]}`, time: '', how: 'name' };
  // IMG_20261215_140322, PXL_20261215_140322123, Screenshot_2026-12-15-14-03-22, photo_2026-12-15_14-03-22, signal-2026-12-15-140322
  m = base.match(/(?:^|\D)((?:19|20)\d\d)[-_.]?(\d\d)[-_.]?(\d\d)[-_ T.]{0,2}(\d\d)[-_.:h]?(\d\d)/);
  if (m && ok(m[1], m[2], m[3], m[4], m[5])) return { day: `${m[1]}-${m[2]}-${m[3]}`, time: `${m[4]}:${m[5]}`, how: 'name' };
  m = base.match(/(?:^|\D)(1[3-9]\d{11})(?!\d)/);   // Zeitstempel in Millisekunden
  if (m) { const t = new Date(+m[1]); if (t - Date.now() < 864e5) return { day: dayKey(t), time: hhmm(t), how: 'name' }; }
  m = base.match(/(?:^|\D)((?:19|20)\d\d)[-_.]?(\d\d)[-_.]?(\d\d)(?!\d)/);
  if (m && ok(m[1], m[2], m[3])) return { day: `${m[1]}-${m[2]}-${m[3]}`, time: '', how: 'name' };
  return null;
}
function tbPhotoDate(file, ex) {
  if (ex && ex.date) return { ...ex.date, how: 'bild' };
  const n = tbNameDate(file && file.name), lm = file && file.lastModified;
  const md = lm && Date.now() - lm > 15 * 6e4 ? new Date(lm) : null;   // jünger als 15 Minuten: Zeitpunkt des Teilens/Kopierens
  if (n) return !n.time && md && dayKey(md) === n.day ? { ...n, time: hhmm(md) } : n;
  return md ? { day: dayKey(md), time: hhmm(md), how: 'datei' } : null;
}
async function tbWeatherAt(day, time, lat, lon) {   // Wetter zur Stunde der Aufnahme (Open-Meteo; ältere Tage aus dem Archiv)
  const old = (Date.now() - parseDay(day)) / 864e5 > 7;
  const base = old ? 'https://archive-api.open-meteo.com/v1/archive' : 'https://api.open-meteo.com/v1/forecast';
  try {
    const j = await (await fetch(`${base}?latitude=${lat}&longitude=${lon}&start_date=${day}&end_date=${day}&hourly=temperature_2m,weather_code&timezone=auto`)).json();
    const i = Math.min(23, +(time || '12:00').slice(0, 2)), c = j.hourly && j.hourly.weather_code[i], t = j.hourly && j.hourly.temperature_2m[i];
    if (c == null || t == null) return null;
    const [icon, text] = wmo(c); return { icon, text, temp: Math.round(t) };
  } catch { return null; }
}
async function tbSharePhotos(data) {
  if (!tb.open) tbOpenJournal();
  const d = $('jrDlg');
  d.className = 'dlg jr-dlg read';
  d.replaceChildren(h('div', { class: 'jr-read' }, h('p', { class: 'muted' }, 'Bilder werden gelesen …')));
  tbShowDlg();
  if (!tb.loaded) await tbLoad(true);
  const infos = await Promise.all(data.files.map(async f => ({ f, ex: await tbExif(f) })));
  // Aufnahmezeit: zuerst EXIF, dann Dateiname, dann Dateidatum – jeweils das erste Bild, das eines hat
  const whens = infos.map(x => tbPhotoDate(x.f, x.ex)), rank = { bild: 0, name: 1, datei: 2 };
  const dated = whens.filter(Boolean).sort((a, b) => rank[a.how] - rank[b.how])[0] || null, gpsI = infos.find(x => x.ex && x.ex.gps);
  let day = dated ? dated.day : '', time = dated ? dated.time : '';
  let geo = gpsI ? gpsI.ex.gps : null;
  const ort = tbPlaceFor(geo);
  const placeEl = h('span', {}, geo ? (ort ? '📍 ' + ort.title : '📍 …') : '');
  let place = ort ? ort.title : '';
  if (geo && !ort) tbPlaceNameOnce(geo.lat, geo.lon).then(n => { place = n || ''; placeEl.textContent = n ? '📍 ' + n : '📍 ' + geo.lat.toFixed(3) + ', ' + geo.lon.toFixed(3); });
  // Ohne Ort im Bild (Android entfernt ihn beim Teilen meist): gleich hier wählen lassen
  const pickHost = h('div', {});
  const showPick = () => pickHost.replaceChildren(
    h('p', { class: 'muted small' }, data.pc ? 'Im Bild ist kein Ort gespeichert. Wo wurde es aufgenommen?' : 'Im Bild ist kein Ort gespeichert – Android entfernt ihn beim Teilen meist. Wo wurde es aufgenommen?'),
    tbPlacePicker((lat, lon, name) => {
      geo = { lat: +(+lat).toFixed(4), lon: +(+lon).toFixed(4) }; place = name || '';
      placeEl.textContent = '📍 ' + (place || geo.lat + ', ' + geo.lon);
      pickHost.replaceChildren(h('button', { type: 'button', class: 'linkish small', onclick: showPick }, 'Ort ändern'));
    }, () => pickHost.replaceChildren(h('button', { type: 'button', class: 'linkish small', onclick: showPick }, '📍 Ort wählen'))));
  if (!geo) showPick();
  const urls = data.files.map(f => URL.createObjectURL(f));
  d.addEventListener('close', () => setTimeout(() => urls.forEach(u => URL.revokeObjectURL(u)), 60000), { once: true });
  const n = data.files.length, what = n === 1 ? 'Das Bild' : `Die ${n} Bilder`;
  const neu = async btn => {
    btn.disabled = true;
    let wx = null;
    if (geo) {
      if (!place) place = (await tbPlaceNameOnce(geo.lat, geo.lon)) || geo.lat.toFixed(3) + ', ' + geo.lon.toFixed(3);   // Ortsname abwarten, falls noch unterwegs
      const w = day ? await tbWeatherAt(day, time, geo.lat, geo.lon) : null;
      wx = { ...(w || { icon: '📍', text: '', temp: null }), place, lat: geo.lat, lon: geo.lon };
    }
    tbEdit(null, { kind: 'eintrag', date: day || undefined, time: day ? time || '' : undefined, weather: wx, files: data.files, text: [data.text, data.url].filter(Boolean).join('\n') });
  };
  const add = async id => {
    try { const o = await tbGetObj(id); tbEdit(o, { files: data.files }); }
    catch (e) { status('Der Eintrag konnte nicht geladen werden: ' + errText(e), 'error'); }
  };
  // Vorschläge: Einträge vom Aufnahmetag (± 1 Tag), sonst die neuesten; dazu Suche
  const nearOf = day => day ? tbEntries().filter(m => Math.abs(parseDay(m.date) - parseDay(day)) <= 864e5 * 1.01).sort((a, b) => Math.abs(parseDay(a.date) - parseDay(day)) - Math.abs(parseDay(b.date) - parseDay(day)) || (b.time || '').localeCompare(a.time || '')) : [];
  const latest = tbEntries().sort((a, b) => (b.date + (b.time || '')).localeCompare(a.date + (a.time || '')));
  const row = m => h('button', { type: 'button', class: 'jr-ref', onclick: () => add(m.id) },
    m.thumbs && m.thumbs[0] ? h('img', { 'data-img': m.thumbs[0] + '-k.jpg', alt: '' }) : null,
    h('span', { class: 'jr-kind ' + m.kind }, TB_KIND[m.kind]), h('span', { class: 'jr-ref-title' }, tbTitleOf(m) || 'Bild'), h('span', { class: 'muted small' }, tbShortDate(m.date) + (m.time ? ' ' + m.time : '')));
  const listHost = h('div', {});
  const paintList = q => {
    q = tbNorm(q);
    const near = nearOf(day), recent = latest.filter(m => !near.includes(m)).slice(0, 6);
    const hits = q ? tbEntries().filter(m => [m.title, m.excerpt, ...(m.tags || [])].join(' ').toLowerCase().includes(q)).sort((a, b) => b.date.localeCompare(a.date)).slice(0, 12) : null;
    listHost.replaceChildren(...(hits ? (hits.length ? hits.map(row) : [h('span', { class: 'muted small' }, 'Nichts gefunden.')])
      : [near.length ? h('div', { class: 'jr-year-h' }, 'Am Aufnahmetag') : null, ...near.slice(0, 8).map(row), h('div', { class: 'jr-year-h' }, 'Zuletzt'), ...recent.map(row)]));
    tbFillImages(listHost);
  };
  paintList('');
  const newBtn = h('button', { type: 'button', class: 'primary' });
  const btnText = () => { newBtn.textContent = day ? `Neuer Eintrag am ${tbShortDate(day)}` : 'Neuer Eintrag'; };
  btnText();
  // Aufnahmezeit sichtbar und änderbar – ohne EXIF (WhatsApp & Co.) ist sie nur geschätzt
  const HOW = { bild: 'aus dem Bild', name: 'aus dem Dateinamen', datei: 'Dateidatum – bitte prüfen' };
  const howEl = h('span', { class: 'muted small' }, dated ? '(' + HOW[dated.how] + ')' : 'Ohne Aufnahmedatum – bitte wählen');
  const dayIn = h('input', { type: 'date', value: day, 'aria-label': 'Aufnahmetag' });
  const timeIn = h('input', { type: 'time', value: time, 'aria-label': 'Aufnahmezeit' });
  const setWhen = () => { day = dayIn.value; time = day ? timeIn.value : ''; howEl.textContent = day ? '(geändert)' : 'Ohne Aufnahmedatum'; btnText(); paintList(''); };
  dayIn.onchange = setWhen; timeIn.onchange = setWhen;
  newBtn.onclick = () => neu(newBtn);
  d.replaceChildren(h('div', { class: 'jr-read jr-share' },
    h('div', { class: 'jr-read-head' }, h('h2', { class: 'jr-read-title' }, data.pc ? (n === 1 ? 'Bild vom PC' : `${n} Bilder vom PC`) : n === 1 ? 'Geteiltes Bild' : `${n} geteilte Bilder`), h('span', { class: 'spacer' }),
      h('button', { class: 'icon-btn', 'aria-label': 'Schließen', onclick: tbLeaveDlg }, '×')),
    h('div', { class: 'jr-share-pics' }, urls.map(u => h('img', { src: u, alt: '' }))),
    h('p', { class: 'jr-meta jr-share-when' }, h('span', {}, 'Aufgenommen'), dayIn, timeIn, howEl),
    h('p', { class: 'jr-meta' }, placeEl),
    pickHost,
    h('div', { class: 'dlg-actions' }, newBtn),
    h('section', { class: 'jr-refs' }, h('h4', {}, what + ' zu einem Eintrag hinzufügen'),
      h('input', { type: 'search', class: 'jr-share-q', placeholder: 'Eintrag suchen …', 'aria-label': 'Eintrag suchen', oninput: e => paintList(e.target.value) }),
      listHost)));
}

/* ---------- Bilder vom PC (Desktop und Browser): Knopf „🖼 Bilder“ und Ziehen auf das Tagebuch ----------
   Am PC haben die Originale (z. B. aus der OneDrive-Kamerasicherung) noch GPS und Aufnahmezeit – derselbe Dialog wie beim Teilen. */
const tbIsImg = f => /^image\/(jpeg|png|webp)$/.test(f.type) || /\.(jpe?g|png|webp)$/i.test(f.name);
function tbPickPhotos() {
  if (!state.account && !state.demo) return status('Bitte zuerst mit Microsoft anmelden oder „Demo“ wählen.', 'error');
  const inp = h('input', { type: 'file', accept: 'image/jpeg,image/png,image/webp', multiple: true, class: 'hidden' });
  inp.onchange = () => { const files = [...inp.files].filter(tbIsImg); inp.remove(); if (files.length) tbSharePhotos({ files, title: '', text: '', url: '', pc: true }); };
  document.body.append(inp); inp.click();
}
function tbBindPhotoDrop() {
  const view = $('journal'); if (!view) return;
  const hasFiles = e => e.dataTransfer && [...e.dataTransfer.types].includes('Files');
  let depth = 0;
  const off = () => { depth = 0; view.classList.remove('jr-dropping'); };
  view.addEventListener('dragenter', e => { if (!hasFiles(e) || $('jrDlg').open) return; e.preventDefault(); depth++; view.classList.add('jr-dropping'); });
  view.addEventListener('dragleave', () => { if (depth && --depth === 0) off(); });
  view.addEventListener('dragover', e => { if (hasFiles(e)) { e.preventDefault(); e.dataTransfer.dropEffect = 'copy'; } });
  view.addEventListener('drop', e => {
    if (!hasFiles(e)) return; e.preventDefault(); off();
    if ($('jrDlg').open) return;
    const files = [...e.dataTransfer.files].filter(tbIsImg);
    if (!files.length) return status('Nur JPEG-, PNG- und WebP-Bilder lassen sich übernehmen.', 'error');
    if (!state.account && !state.demo) return status('Bitte zuerst mit Microsoft anmelden oder „Demo“ wählen.', 'error');
    tbSharePhotos({ files, title: '', text: '', url: '', pc: true });
  });
  // Neben das Tagebuch fallen gelassene Dateien nicht im Fenster öffnen
  window.addEventListener('dragover', e => { if (hasFiles(e)) e.preventDefault(); });
  window.addEventListener('drop', e => { if (hasFiles(e)) e.preventDefault(); });
}

/* ---------- Eingangsordner (nur Desktop-Programm): Bilder\Journal-Eingang ----------
   MeineWoche.cs beobachtet den Ordner und ruft mwEingang() auf; zusätzlich beim Start und nach der Anmeldung.
   Bilder eines Aufnahmetags werden ein Eintrag (Zeit des ersten Bildes, Ort/Wetter aus dem ersten Bild mit GPS);
   gibt es für den Tag schon einen Eintrag aus dem Eingang, kommen sie dazu. Danach landen die Dateien in „übernommen“. */
const tbInbox = { run: null, again: false };
window.mwEingang = () => tbInboxCheck();
const tbInboxApi = (path, opts = {}) => fetch('/api/eingang' + path, { cache: 'no-store', ...opts, headers: { 'X-MeineWoche': '1', ...(opts.headers || {}) } });
function tbInboxCheck() {
  if (!HOST || QUICK || !store.remote || state.demo || !state.account) return;
  if (tbInbox.run) { tbInbox.again = true; return; }
  tbInbox.run = tbInboxRun().catch(e => status('Eingangsordner: ' + errText(e), 'error')).finally(() => {
    tbInbox.run = null; if (tbInbox.again) { tbInbox.again = false; setTimeout(tbInboxCheck, 1000); }
  });
}
async function tbInboxRun() {
  const r = await tbInboxApi(''); if (!r.ok) return;
  const list = (await r.json()).dateien || [];
  if (!list.length || !tbOnline()) return;
  if (!tb.loaded) await tbLoad(false);
  if (!tb.loaded) return;
  status(list.length === 1 ? 'Ein Bild aus dem Eingangsordner wird übernommen …' : `${list.length} Bilder aus dem Eingangsordner werden übernommen …`);
  const done = async (names, ziel) => { if (names.length) await tbInboxApi('/fertig' + (ziel ? '?ziel=' + ziel : ''), { method: 'POST', headers: { 'Content-Type': 'text/plain; charset=utf-8' }, body: names.join('\n') }); };
  // Dateien holen, Aufnahmezeit und Ort lesen (ohne EXIF-Datum: Änderungszeit der Datei)
  const pics = [], bad = [];
  for (const it of list) {
    try {
      const x = await tbInboxApi('/datei?name=' + encodeURIComponent(it.name)); if (!x.ok) continue;   // wird evtl. noch kopiert
      const file = new File([await x.blob()], it.name, { type: /\.png$/i.test(it.name) ? 'image/png' : /\.webp$/i.test(it.name) ? 'image/webp' : 'image/jpeg', lastModified: it.mtime });
      const ex = await tbExif(file), m = new Date(it.mtime), w = tbNameDate(it.name);   // ohne EXIF: Dateiname, sonst Änderungszeit
      const small = await tbResize(file, 480, 0.8);
      pics.push({ name: it.name, file, small, dh: await tbHashBlob(small.blob), day: ex && ex.date ? ex.date.day : w ? w.day : dayKey(m), time: ex && ex.date ? ex.date.time : w ? w.time || (w.day === dayKey(m) ? hhmm(m) : '') : hhmm(m), gps: ex && ex.gps, ex });
    } catch { bad.push(it.name); }
  }
  // Doppelte: im selben Schwung das Bild mit Ort behalten; schon im Tagebuch → nicht noch einmal,
  // aber dem vorhandenen Eintrag den Ort geben, wenn er keinen hat. Die Dateien kommen nach „doppelt“.
  const dup = [], kept = [];
  let nPlace = 0, dupHere = 0;
  for (const p of [...pics].sort((a, b) => (b.gps ? 1 : 0) - (a.gps ? 1 : 0))) {
    if (p.dh && kept.some(k => k.dh && tbHashDist(k.dh, p.dh) <= TB_DUP)) { dup.push(p.name); dupHere++; continue; }
    const m = p.dh && tbFindDup(p.dh);
    if (m) { dup.push(p.name); if (await tbDupPlace(m.id, p.file, p.dh).catch(() => false)) nPlace++; continue; }
    kept.push(p);
  }
  await done(dup, 'doppelt');
  const days = new Map();
  for (const p of kept.sort((a, b) => (a.day + a.time).localeCompare(b.day + b.time))) { if (!days.has(p.day)) days.set(p.day, []); days.get(p.day).push(p); }
  let nNew = 0, nAdd = 0, nImg = 0;
  for (const [day, group] of days) {
    const imgs = [], used = [];
    for (const p of group) {
      try {
        const big = await tbResize(p.file, 2000, 0.85), small = p.small, id = tbId('b');
        await tbStore.saveImg(id + '.jpg', big.blob);
        await tbStore.saveImg(id + '-k.jpg', small.blob);
        tbDb.set(tbKey('img:' + id + '.jpg'), big.blob); tbDb.set(tbKey('img:' + id + '-k.jpg'), small.blob);
        tb.urls.set(id + '-k.jpg', Promise.resolve(URL.createObjectURL(small.blob)));
        imgs.push({ id, w: big.w, h: big.h, ...(p.dh ? { dh: p.dh } : {}) }); used.push(p.name);
      } catch (e) {
        if (tbOffline(e)) throw new Error('keine Verbindung – die Bilder bleiben im Ordner und werden später übernommen.');
        bad.push(p.name);
      }
    }
    if (!imgs.length) continue;
    const now = new Date().toISOString();
    const prev = Object.values(tb.index.items).find(m => !m.deleted && m.src === 'eingang' && m.date === day && m.kind === 'eintrag');
    let obj;
    if (prev) {
      obj = await tbGetObj(prev.id);
      obj = { ...obj, images: [...obj.images, ...imgs], updated: now };
      nAdd++;
    } else {
      const first = group.find(p => p.gps);
      let weather = null;
      if (first) {
        const geo = first.gps, ort = tbPlaceFor(geo);
        const place = ort ? ort.title : (await tbPlaceNameOnce(geo.lat, geo.lon)) || geo.lat.toFixed(3) + ', ' + geo.lon.toFixed(3);
        const w = await tbWeatherAt(day, first.time, geo.lat, geo.lon);
        weather = { ...(w || { icon: '📍', text: '', temp: null }), place, lat: geo.lat, lon: geo.lon, src: 'bild' };
      }
      obj = { v: 1, id: tbId('e'), kind: 'eintrag', date: day, time: group[0].time, title: '', text: '', event: null, termin: 'neu', task: null, tags: [], images: imgs, weather, src: 'eingang', created: now, updated: now };
      nNew++;
    }
    await tbStore.saveObj(obj);
    tb.objs.set(obj.id, obj); tbDb.set(tbKey('obj:' + obj.id), obj);
    await tbPushIndex([tbMeta(obj)]);
    await done(used);
    nImg += used.length;
  }
  await done(bad, 'fehler');
  tbRefreshViews();
  const parts = [];
  if (nImg) parts.push((nImg === 1 ? '1 Bild' : nImg + ' Bilder') + ' aus dem Eingangsordner übernommen' + (nNew ? ` – ${nNew === 1 ? 'ein neuer Eintrag' : nNew + ' neue Einträge'}` : '') + (nAdd ? `${nNew ? ',' : ' –'} ${nAdd === 1 ? 'ein Eintrag ergänzt' : nAdd + ' Einträge ergänzt'}` : '') + '.');
  if (dup.length) parts.push(`${dup.length === 1 ? 'Ein Bild war' : dup.length + ' Bilder waren'} doppelt` + (dupHere < dup.length ? ' oder schon im Tagebuch' : '') + ' (Ordner „doppelt“)' + (nPlace ? ` – bei ${nPlace === 1 ? 'einem Eintrag' : nPlace + ' Einträgen'} jetzt das Bild mit Ort und Wetter.` : '.'));
  if (bad.length) parts.push(`${bad.length === 1 ? 'Ein Bild war' : bad.length + ' Bilder waren'} nicht lesbar (Ordner „nicht lesbar“).`);
  if (parts.length) status(parts.join(' '), bad.length ? 'error' : 'info');
}

/* ---------- Doppelte Bilder ----------
   Fingerabdruck: 16×16-Differenz-Hash des Vorschaubilds (480 px), als 64 Hex-Zeichen in images[].dh und im Verzeichnis (dh).
   Gleich berechnet wie in desktop/bild_doppelte.py: Grauwert (299 R + 587 G + 114 B) / 1000, 17 × 16 Felder als Mittelwerte,
   Bit = Feld heller als sein rechter Nachbar. Doppelt bei höchstens TB_DUP abweichenden Bits (Serienbilder liegen deutlich darüber). */
const TB_DUP = 10;
async function tbHashBlob(blob) {
  try {
    const bmp = await createImageBitmap(blob), w = bmp.width, hh = bmp.height;
    const c = document.createElement('canvas'); c.width = w; c.height = hh;
    const g = c.getContext('2d', { willReadFrequently: true }); g.drawImage(bmp, 0, 0); bmp.close && bmp.close();
    const px = g.getImageData(0, 0, w, hh).data;
    const cells = (n, size) => { const a = new Int16Array(size); for (let i = 0; i < n; i++) for (let x = Math.floor(i * size / n), e = i === n - 1 ? size : Math.floor((i + 1) * size / n); x < e; x++) a[x] = i; return a; };
    const col = cells(17, w), row = cells(16, hh), sum = new Float64Array(16 * 17), cnt = new Float64Array(16 * 17);
    for (let y = 0; y < hh; y++) for (let x = 0; x < w; x++) {
      const p = (y * w + x) * 4, k = row[y] * 17 + col[x];
      sum[k] += (px[p] * 299 + px[p + 1] * 587 + px[p + 2] * 114) / 1000; cnt[k]++;
    }
    let hex = '', nib = 0, nb = 0;
    for (let j = 0; j < 16; j++) for (let i = 0; i < 16; i++) {
      const a = sum[j * 17 + i] / cnt[j * 17 + i], b = sum[j * 17 + i + 1] / cnt[j * 17 + i + 1];
      nib = nib << 1 | (a > b ? 1 : 0);
      if (++nb === 4) { hex += nib.toString(16); nib = 0; nb = 0; }
    }
    return hex;
  } catch { return ''; }
}
const tbHashWords = new Map();
function tbHashW(hex) { let w = tbHashWords.get(hex); if (!w) { w = new Uint32Array(8); for (let i = 0; i < 8; i++) w[i] = parseInt(hex.slice(i * 8, i * 8 + 8), 16); tbHashWords.set(hex, w); } return w; }
function tbHashDist(a, b) {
  if (!a || !b || a.length !== 64 || b.length !== 64) return 999;
  const x = tbHashW(a), y = tbHashW(b), pc = v => { v -= (v >>> 1) & 0x55555555; v = (v & 0x33333333) + ((v >>> 2) & 0x33333333); return (((v + (v >>> 4)) & 0x0F0F0F0F) * 0x01010101) >>> 24; };
  let n = 0, bx = 0, by = 0;
  for (let i = 0; i < 8; i++) { n += pc(x[i] ^ y[i]); bx += pc(x[i]); by += pc(y[i]); }
  return bx < 8 || by < 8 ? 999 : n;   // fast einfarbige Bilder haben keinen brauchbaren Fingerabdruck
}
function tbFindDup(dh, exceptId) {   // Eintrag (Verzeichnis), der schon ein gleiches Bild hat
  for (const m of Object.values(tb.index.items)) {
    if (m.deleted || m.id === exceptId || !m.dh) continue;
    if (m.dh.some(x => tbHashDist(x, dh) <= TB_DUP)) return m;
  }
  return null;
}
// Doppeltes Bild mit Ort, vorhandener Eintrag ohne Ort: das Bild mit Ort nehmen – es ersetzt das vorhandene (gleiche Kennung),
// und der Eintrag bekommt Ort und Wetter zur Aufnahmezeit.
async function tbDupPlace(id, file, dh) {
  const m = tb.index.items[id]; if (!m || (m.weather && m.weather.place) || tbIsPage(m)) return false;
  const ex = await tbExif(file); if (!ex || !ex.gps) return false;
  const o = await tbGetObj(id); if (o.weather && o.weather.place) return false;
  const geo = ex.gps, ort = tbPlaceFor(geo);
  const place = ort ? ort.title : (await tbPlaceNameOnce(geo.lat, geo.lon)) || geo.lat.toFixed(3) + ', ' + geo.lon.toFixed(3);
  const w = await tbWeatherAt(o.date, (ex.date && ex.date.day === o.date ? ex.date.time : o.time) || '12:00', geo.lat, geo.lon);
  const images = o.images.map(i => ({ ...i })), old = dh && images.find(i => i.dh && tbHashDist(i.dh, dh) <= TB_DUP);
  if (old) {
    const big = await tbResize(file, 2000, 0.85), small = await tbResize(file, 480, 0.8);
    await tbStore.saveImg(old.id + '.jpg', big.blob);
    await tbStore.saveImg(old.id + '-k.jpg', small.blob);
    if (!state.demo) { tbDb.set(tbKey('img:' + old.id + '.jpg'), big.blob); tbDb.set(tbKey('img:' + old.id + '-k.jpg'), small.blob); }
    tb.urls.set(old.id + '-k.jpg', Promise.resolve(URL.createObjectURL(small.blob))); tb.urls.delete(old.id + '.jpg');
    Object.assign(old, { w: big.w, h: big.h, dh: (await tbHashBlob(small.blob)) || dh });
  }
  const obj = { ...o, images, weather: { ...(w || { icon: '📍', text: '', temp: null }), place, lat: geo.lat, lon: geo.lon, src: 'bild' }, updated: new Date().toISOString() };
  await tbStore.saveObj(obj);
  tb.objs.set(obj.id, obj); if (!state.demo) tbDb.set(tbKey('obj:' + obj.id), obj);
  await tbPushIndex([tbMeta(obj)]);
  tbRefreshViews();
  return true;
}
