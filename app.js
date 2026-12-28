'use strict';
/* Wilfrieds Journal – Dashboard für Outlook-Kalender, Microsoft To Do und OneNote (v5) */

const C = window.MEINE_WOCHE_CONFIG;
const G = 'https://graph.microsoft.com/v1.0';
const SCOPES = ['User.Read', 'Calendars.Read', 'Tasks.ReadWrite', 'Notes.ReadWrite', 'MailboxSettings.Read', 'offline_access'];
const WRITE_CAL = ['Calendars.ReadWrite']; // wird erst beim ersten Anlegen/Ändern/Löschen eines Termins angefordert
const HOST = window.chrome && window.chrome.webview ? window.chrome.webview : null; // Desktop-Fenster
const QUICK = new URLSearchParams(location.search).get('notiz') === '1'; // eigenes Notizfenster im Desktop-Programm
const MOBILE = !HOST && /Android|iPhone|iPad/i.test(navigator.userAgent); // Handy: Anmeldung per Weiterleitung statt Aufklappfenster
const TZ = Intl.DateTimeFormat().resolvedOptions().timeZone || 'Europe/Berlin';
const DAY_NAMES = ['Mo', 'Di', 'Mi', 'Do', 'Fr', 'Sa', 'So'];
const DAY_LONG = ['Montag', 'Dienstag', 'Mittwoch', 'Donnerstag', 'Freitag', 'Samstag', 'Sonntag'];
const OUTLOOK_COLORS = { preset0: '#e74856', preset1: '#ff8c00', preset2: '#8e562e', preset3: '#e3c800', preset4: '#47d041', preset5: '#00b7c3', preset6: '#9fbb07', preset7: '#0078d7', preset8: '#8764b8', preset9: '#c239b3', preset10: '#7a7574', preset11: '#4c4a48', preset12: '#69797e', preset13: '#393939', preset14: '#000000', preset15: '#a80000', preset16: '#ca5010', preset17: '#5d2e0c', preset18: '#986f0b', preset19: '#0b6a0b', preset20: '#038387', preset21: '#537000', preset22: '#004e8c', preset23: '#5c2d91', preset24: '#881798' };

const state = {
  view: 'day',
  seelen: null,
  anchor: startOfDay(new Date()),
  events: [],
  cache: new Map(),
  tasks: [],
  lists: [],
  sections: [],
  categoryMap: {},
  selectedId: null,
  account: null,
  demo: false,
  loadSeq: 0
};
let msalApp = null;

/* ---------- Hilfsfunktionen ---------- */
const $ = id => document.getElementById(id);
function h(tag, props, ...children) {
  const el = document.createElement(tag);
  for (const [k, v] of Object.entries(props || {})) {
    if (v == null || v === false) continue;
    if (k === 'class') el.className = v;
    else if (k === 'style') el.style.cssText = v;
    else if (k.startsWith('on')) el.addEventListener(k.slice(2), v);
    else el.setAttribute(k, v === true ? '' : v);
  }
  for (const c of children.flat()) if (c != null && c !== false) el.append(c);
  return el;
}
const esc = s => String(s ?? '').replace(/[&<>"']/g, m => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[m]));
function startOfDay(d) { d = new Date(d); d.setHours(0, 0, 0, 0); return d; }
function addDays(d, n) { d = new Date(d); d.setDate(d.getDate() + n); return d; }
function mondayOf(d) { d = startOfDay(d); return addDays(d, -((d.getDay() + 6) % 7)); }
function dayKey(d) { return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`; }
function parseDay(s) { const [y, m, d] = s.slice(0, 10).split('-').map(Number); return new Date(y, m - 1, d); }
function isoWeek(d) { const t = new Date(Date.UTC(d.getFullYear(), d.getMonth(), d.getDate())); const n = t.getUTCDay() || 7; t.setUTCDate(t.getUTCDate() + 4 - n); return Math.ceil(((t - Date.UTC(t.getUTCFullYear(), 0, 1)) / 864e5 + 1) / 7); }
const fmtTime = d => d.toLocaleTimeString('de-DE', { hour: '2-digit', minute: '2-digit' });
const fmtDate = (d, o) => d.toLocaleDateString('de-DE', o);
const weekKey = () => dayKey(mondayOf(state.anchor));

/* Graph liefert Zeiten ohne Zonenkennung (Standard: UTC). Ganztägige Termine sind reine Kalendertage. */
function graphDate(dt, allDay) {
  if (!dt) return null;
  if (allDay) return parseDay(dt.dateTime);
  const s = dt.dateTime.slice(0, 23);
  return new Date(!dt.timeZone || dt.timeZone === 'UTC' ? s + 'Z' : s);
}
const evStart = e => graphDate(e.start, e.isAllDay);
const evEnd = e => graphDate(e.end, e.isAllDay) || evStart(e);
function evDays(e) {
  const s = startOfDay(evStart(e)); let end = evEnd(e);
  if (end > evStart(e)) end = new Date(end - 1);
  const out = []; for (let d = s, i = 0; d <= end && i < 62; d = addDays(d, 1), i++) out.push(dayKey(d));
  return out.length ? out : [dayKey(s)];
}
function taskDue(t) { return t.dueDateTime ? startOfDay(graphDate(t.dueDateTime, false)) : null; }
function eventColor(e) { const n = (e.categories || [])[0]; return (n && state.categoryMap[n]) || null; }
// Manche Termine tragen als Ort den Text „false“ o. Ä. – nicht anzeigen.
const realText = s => (s && !/^(false|null|undefined)$/i.test(String(s).trim())) ? s : '';
// Tagebuch-Einträge und -Notizen eines Tages (ohne Seiten), nach Uhrzeit.
function dayNotes(k) { try { return tbLive().filter(m => m.date === k && (m.kind === 'notiz' || m.kind === 'eintrag')).sort((a, b) => (a.time || '').localeCompare(b.time || '')); } catch { return []; } }
const noteMin = m => { const [hh, mm] = String(m.time || '').split(':').map(Number); return isNaN(hh) ? null : hh * 60 + (mm || 0); };
// Beruflicher Termin → Notiz in OneNote, privater Termin → Notiz im Tagebuch.
// Reihenfolge: eigene Wahl für diesen Betreff, dann vorhandene Notiz, dann Outlook-Kategorie (privat, persönlich, Familie, Freizeit, Freunde).
const PRIV_CAT = /privat|persönlich|famil|freizeit|freund/i;
function evKind(e) {
  const subj = (e.subject || '').trim().toLowerCase(), own = (store.data.prefs.noteKind || {})[subj];
  if (own) return own;
  if (store.data.links[e.id]) return 'beruflich';
  try { if (tbLive().some(m => m.event && m.event.id === e.id)) return 'privat'; } catch { }
  return (e.categories || []).some(c => PRIV_CAT.test(c)) ? 'privat' : 'beruflich';
}
function setEvKind(e, kind) {
  const p = store.data.prefs; (p.noteKind = p.noteKind || {})[(e.subject || '').trim().toLowerCase()] = kind;
  store.save(); renderSelection();
}
// Notiz als Zeile im Termin (Tagesansicht): Klick öffnet sie zum Lesen und Ergänzen.
function noteLine(m) {
  const open = ev => { ev.stopPropagation(); ev.preventDefault(); tbRead(m.id); };
  return h('span', { class: 'ev-tbnote', role: 'button', tabindex: '0', title: 'Notiz lesen oder ergänzen', onclick: open, onkeydown: ev => { if (ev.key === 'Enter' || ev.key === ' ') open(ev); } },
    h('span', { class: 'ev-tbnote-i' }, '✎'), h('span', {}, tbTitleOf(m)));
}
// Notiz ohne Termin als eigene Karte in der Tagesansicht.
function noteChip(m) {
  return h('button', { class: 'nt', title: 'Notiz lesen oder ergänzen', onclick: ev => { ev.stopPropagation(); tbRead(m.id); } },
    h('span', { class: 'nt-time' }, m.time || '✎'), h('span', { class: 'nt-title' }, tbTitleOf(m)),
    m.thumbs && m.thumbs.length ? h('span', { class: 'nt-img', title: m.thumbs.length + ' Bild(er)' }, '▣') : null);
}
// Termine und Notizen eines Tages für die Tagesansicht: Notizen zum Termin stehen im Termin, die übrigen als eigene Karten nach Uhrzeit.
function dayItems(k, events) {
  const notes = dayNotes(k), ids = new Set(events.map(e => e.id));
  const evItems = events.map(e => ({ min: e.isAllDay || dayKey(evStart(e)) !== k ? -1 : evStart(e).getHours() * 60 + evStart(e).getMinutes(), e, notes: notes.filter(m => m.event && m.event.id === e.id) }));
  const free = notes.filter(m => !(m.event && ids.has(m.event.id))).map(m => ({ min: noteMin(m) ?? -1, m }));
  return [...evItems, ...free].sort((a, b) => a.min - b.min);
}
const itemEl = (x, k) => x.e ? eventChip(x.e, false, k, x.notes) : noteChip(x.m);
const itemBand = x => x.min < 0 ? -1 : BANDS.findIndex(b => x.min / 60 < b.until);

/* ---------- Statusanzeige ---------- */
let statusTimer;
function status(text, kind = 'info') {
  const el = $('status'); clearTimeout(statusTimer);
  el.textContent = text || ''; el.className = 'status' + (text ? ' show ' + kind : '');
  el.title = kind === 'error' ? 'Klicken zum Ausblenden' : '';
  if (text && kind === 'info') statusTimer = setTimeout(() => el.classList.remove('show'), 4500);
}
function errText(e) {
  const m = String(e && e.message || e);
  try { const j = JSON.parse(m.slice(m.indexOf('{'))); return j.error?.message || m; } catch { return m; }
}

/* ---------- Datenspeicher: localStorage + (im Desktop-Fenster) Datei im App-Ordner ---------- */
const store = {
  data: { links: {}, focus: {}, prefs: {} }, remote: false, timer: null,
  readLocal() {
    const d = { links: {}, focus: {}, prefs: {} };
    try { d.prefs = JSON.parse(localStorage.getItem('mw-prefs') || '{}') || {}; } catch { }
    try { d.links = JSON.parse(localStorage.getItem('mw-links') || '{}') || {}; } catch { }
    for (let i = 0; i < localStorage.length; i++) {
      const k = localStorage.key(i);
      if (!k.startsWith('mw-focus-')) continue;
      // Ältere Versionen haben den Wochenschlüssel um die Zeitzone verschoben (Sonntag statt Montag).
      let day = parseDay(k.slice(9)); if (isNaN(day)) continue;
      if (day.getDay() !== 1) day = mondayOf(addDays(day, 1));
      const key = dayKey(day); if (!(key in d.focus) || day.getDay() === 1) d.focus[key] = localStorage.getItem(k);
    }
    return d;
  },
  writeLocal() {
    try {
      localStorage.setItem('mw-links', JSON.stringify(this.data.links));
      localStorage.setItem('mw-prefs', JSON.stringify(this.data.prefs));
      for (const [k, v] of Object.entries(this.data.focus)) localStorage.setItem('mw-focus-' + k, v);
    } catch { }
  },
  async init() {
    this.data = this.readLocal();
    try {
      const r = await fetch('/api/state', { headers: { 'X-MeineWoche': '1' }, cache: 'no-store' });
      if (r.ok && (r.headers.get('content-type') || '').includes('json')) {
        const remote = await r.json(); this.remote = true;
        const before = JSON.stringify(remote);
        this.data = { links: { ...this.data.links, ...(remote.links || {}) }, focus: { ...this.data.focus, ...(remote.focus || {}) }, prefs: { ...this.data.prefs, ...(remote.prefs || {}) } };
        if (JSON.stringify(this.data) !== before) this.push();
      }
    } catch { }
    this.writeLocal();
  },
  save() { this.writeLocal(); if (this.remote) { clearTimeout(this.timer); this.timer = setTimeout(() => this.push(), 400); } },
  push() { return fetch('/api/state', { method: 'PUT', headers: { 'X-MeineWoche': '1', 'Content-Type': 'application/json' }, body: JSON.stringify(this.data) }).catch(() => { }); }
};

/* ---------- Microsoft Graph ---------- */
async function token(scopes = SCOPES) {
  try { return (await msalApp.acquireTokenSilent({ scopes, account: state.account })).accessToken; }
  catch (e) {
    if (e instanceof msal.InteractionRequiredAuthError && MOBILE) { await msalApp.acquireTokenRedirect({ scopes, account: state.account }); return new Promise(() => { }); } // Seite wechselt zur Anmeldung
    if (e instanceof msal.InteractionRequiredAuthError) return (await msalApp.acquireTokenPopup({ scopes, account: state.account })).accessToken;
    throw e;
  }
}
async function graph(path, { scopes, ...opt } = {}) {
  const t = await token(scopes);
  const r = await fetch(path.startsWith('http') ? path : G + path, { ...opt, headers: { Authorization: `Bearer ${t}`, ...(opt.headers || {}) } });
  if (!r.ok) throw new Error(`${r.status}: ${await r.text()}`);
  return r.status === 204 ? null : r.json();
}
async function graphAll(path) {
  const out = []; let url = path;
  while (url) { const r = await graph(url); out.push(...(r.value || [])); url = r['@odata.nextLink'] || null; }
  return out;
}
const jsonBody = (method, body) => ({ method, headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body) });

async function login() {
  if (!msalApp) return status('Zuerst in config.js die Client-ID eintragen.', 'error');
  try {
    if (MOBILE) return await msalApp.loginRedirect({ scopes: SCOPES, extraScopesToConsent: [...WRITE_CAL, ...TB_SCOPES], prompt: 'select_account' });
    const r = await msalApp.loginPopup({ scopes: SCOPES, extraScopesToConsent: [...WRITE_CAL, ...TB_SCOPES], prompt: 'select_account' });
    state.account = r.account; state.demo = false; tbReset(); setSignedIn(true); tbSharePending(); await refresh(); tbInboxCheck();
  } catch (e) { status('Anmeldung fehlgeschlagen: ' + errText(e), 'error'); }
}
function setSignedIn(v) {
  $('refreshBtn').disabled = !v; $('addTaskBtn').disabled = !v; $('weekPageBtn').disabled = !v;
  $('loginBtn').textContent = v ? state.account.username : 'Mit Microsoft anmelden';
  $('loginBtn').classList.toggle('primary', !v); $('loginBtn').classList.toggle('ghost', v);
  $('loginBtn').title = v ? 'Konto wechseln' : '';
  $('demoBtn').classList.toggle('hidden', v);
}

/* ---------- Zeitraum ---------- */
function range() {
  if (state.view === 'day') return { start: startOfDay(state.anchor), end: addDays(startOfDay(state.anchor), 1) };
  if (state.view === 'week') { const s = mondayOf(state.anchor); return { start: s, end: addDays(s, 7) }; }
  const y = state.anchor.getFullYear(), m = state.anchor.getMonth();
  return { start: mondayOf(new Date(y, m, 1)), end: addDays(mondayOf(new Date(y, m + 1, 0)), 7) };
}
function shift(n) {
  const a = state.anchor;
  state.anchor = state.view === 'day' ? addDays(a, n) : state.view === 'week' ? addDays(a, 7 * n) : new Date(a.getFullYear(), a.getMonth() + n, 1);
  navigate();
}
function goToday() { state.anchor = startOfDay(new Date()); navigate(); }
function setView(v, anchor) {
  if (anchor) state.anchor = startOfDay(anchor);
  else if (v !== 'month' && state.view === 'month') {
    const t = new Date();
    if (t.getFullYear() === state.anchor.getFullYear() && t.getMonth() === state.anchor.getMonth()) state.anchor = startOfDay(t);
  }
  state.view = v; try { localStorage.setItem('mw-view', v); } catch { }
  navigate();
}
function navigate() { render(); loadEvents(); }

/* ---------- Laden ---------- */
async function loadEvents() {
  const { start, end } = range(), key = state.view + dayKey(start);
  if (state.demo) { state.events = demoApply(demoEvents(start, end), start, end); render(); return; }
  if (!state.account) return;
  if (state.cache.has(key)) { state.events = state.cache.get(key); render(); }
  const seq = ++state.loadSeq; document.body.classList.add('loading');
  try {
    const list = await graphAll(`/me/calendarView?startDateTime=${encodeURIComponent(start.toISOString())}&endDateTime=${encodeURIComponent(end.toISOString())}&$orderby=start/dateTime&$top=100&$select=id,subject,start,end,isAllDay,location,categories,type,isOrganizer`);
    state.cache.set(key, list);
    if (seq !== state.loadSeq) return;
    state.events = list; render();
  } catch (e) { if (seq === state.loadSeq) status('Kalender konnte nicht geladen werden: ' + errText(e), 'error'); }
  finally { if (seq === state.loadSeq) document.body.classList.remove('loading'); }
}
async function loadTasks() {
  const lists = await graphAll('/me/todo/lists');
  state.lists = lists;
  const filter = encodeURIComponent("status ne 'completed'");
  const per = await Promise.all(lists.map(l => graphAll(`/me/todo/lists/${l.id}/tasks?$filter=${filter}&$top=100&$expand=linkedResources`).catch(() => graphAll(`/me/todo/lists/${l.id}/tasks?$filter=${filter}&$top=100`)).then(ts => ts.map(t => ({ ...t, listId: l.id, listName: l.displayName }))).catch(() => [])));
  state.tasks = per.flat();
  const sel = $('taskList'), def = lists.find(l => l.wellknownListName === 'defaultList') || lists[0];
  const prev = sel.value;
  sel.replaceChildren(...lists.map(l => h('option', { value: l.id }, l.displayName)));
  sel.value = lists.some(l => l.id === prev) ? prev : (def ? def.id : '');
  sel.classList.toggle('hidden', lists.length < 2);
}
async function loadCategories() {
  const r = await graph('/me/outlook/masterCategories?$select=displayName,color');
  state.categoryMap = {};
  (r.value || []).forEach(c => { state.categoryMap[c.displayName] = OUTLOOK_COLORS[String(c.color).toLowerCase()] || null; });
}
async function loadSections() {
  try { state.sections = await graphAll('/me/onenote/sections?$select=id,displayName&$expand=parentNotebook($select=displayName)'); }
  catch { state.sections = await graphAll('/me/onenote/sections?$select=id,displayName'); }
  const sel = $('sectionSelect'), prev = sel.value, def = sectionByName('Terminnotizen');
  sel.replaceChildren(...state.sections.map(s => h('option', { value: s.id }, (s.parentNotebook?.displayName ? s.parentNotebook.displayName + ' › ' : '') + s.displayName)));
  renderDiary();
  sel.value = state.sections.some(s => s.id === prev) ? prev : (def ? def.id : sel.value);
}
async function refresh() {
  if (!state.account) return;
  status('Daten werden geladen …', 'busy'); state.cache.clear();
  const problems = [];
  const part = (p, label) => p.catch(e => { problems.push(label + ': ' + errText(e)); });
  await part(loadCategories(), 'Outlook-Farben');
  render();
  await Promise.all([
    loadEvents(),
    part(loadTasks().then(render), 'Aufgaben'),
    part(loadSections(), 'OneNote')
  ]);
  tbLoad(tb.open);
  if (problems.length) status(problems.join(' · '), 'error');
  else if (!$('status').classList.contains('error')) status('Aktualisiert um ' + fmtTime(new Date()) + ' Uhr.');
}

/* ---------- Kalender zeichnen ---------- */
function buckets() {
  const map = new Map(); const get = k => map.get(k) || (map.set(k, { events: [], tasks: [] }), map.get(k));
  for (const e of state.events) for (const k of evDays(e)) get(k).events.push(e);
  for (const t of state.tasks) { const d = taskDue(t); if (d) get(dayKey(d)).tasks.push(t); }
  for (const b of map.values()) b.events.sort((a, b2) => (b2.isAllDay ? 1 : 0) - (a.isAllDay ? 1 : 0) || evStart(a) - evStart(b2));
  return map;
}
function eventChip(e, compact, day, notes) {
  const s = evStart(e), end = evEnd(e), color = eventColor(e), hasNote = !!store.data.links[e.id];
  const multi = evDays(e).length > 1, firstDay = dayKey(s) === day;
  const time = e.isAllDay ? (compact ? '' : 'Ganztägig') : (multi && !firstDay ? '' : (compact ? fmtTime(s) : `${fmtTime(s)} – ${fmtTime(end)}`));
  const tip = [e.subject, e.isAllDay ? 'Ganztägig' : `${fmtDate(s, { weekday: 'short', day: '2-digit', month: '2-digit' })} ${fmtTime(s)} – ${fmtTime(end)}`, realText(e.location?.displayName), (e.categories || []).join(', '), hasNote ? 'OneNote-Notiz vorhanden' : ''].filter(Boolean).join('\n');
  return h('button', {
    class: 'ev' + (compact ? ' compact' : '') + (e.isAllDay ? ' allday' : '') + (e.id === state.selectedId ? ' selected' : ''),
    style: color ? `--c:${color}` : null, title: tip, 'data-id': e.id,
    onclick: ev => { ev.stopPropagation(); selectEvent(e, true); },
    oncontextmenu: ev => { ev.preventDefault(); ev.stopPropagation(); selectEvent(e, false); openEventDialog({ event: e }); }
  },
    time && h('span', { class: 'ev-time' }, time),
    h('span', { class: 'ev-title' }, e.subject || '(Ohne Titel)'),
    !compact && realText(e.location?.displayName) && h('span', { class: 'ev-loc' }, e.location.displayName),
    hasNote && h('span', { class: 'ev-note', 'aria-label': 'OneNote-Notiz vorhanden' }, 'N'),
    (docsOf(e).length || docsCache.get(e.id)?.att?.length) ? h('span', { class: 'ev-clip' + (hasNote ? ' with-n' : ''), title: 'Dokumente verknüpft' }, '📎') : null,
    notes && notes.length > 0 && h('span', { class: 'ev-tbnotes' }, notes.map(noteLine)));
}
function taskChip(t) {
  return h('button', { class: 'tk', title: `Aufgabe: ${t.title}\n${t.listName || ''}`, onclick: ev => { ev.stopPropagation(); revealTask(t.id); } },
    h('span', { class: 'tk-box' }), h('span', { class: 'tk-title' }, t.title));
}
function planOn(d) { $('taskDue').value = dayKey(d); $('taskTitle').focus(); status(`Neue Aufgabe für ${fmtDate(d, { weekday: 'long', day: 'numeric', month: 'long' })} – Titel eingeben.`); }

const BANDS = [{ name: 'Vormittags', range: '8 – 13', until: 13 }, { name: 'Mittags', range: '13 – 15', until: 15 }, { name: 'Nachmittags', range: '15 – 18', until: 18 }, { name: 'Abends', range: '18 – 22', until: 99 }];
function bandOf(e, day) {
  // Ganztägige Termine und Folgetage mehrtägiger Termine stehen oben; Frühes zählt zum Vormittag, Spätes zum Abend.
  const s = evStart(e); if (e.isAllDay || dayKey(s) !== day) return -1;
  const hr = s.getHours() + s.getMinutes() / 60; return BANDS.findIndex(b => hr < b.until);
}
// Mondphase aus dem Mondalter (mittlere Lunation seit dem Neumond vom 6.1.2000) – genau genug für das Symbol.
function moonPhaseOf(day) {
  const age = (((new Date(day.getFullYear(), day.getMonth(), day.getDate(), 12) - Date.UTC(2000, 0, 6, 18, 14)) / 864e5) % 29.530588853 + 29.530588853) % 29.530588853;
  const f = age / 29.530588853, lit = Math.round((1 - Math.cos(f * 2 * Math.PI)) * 50);
  const name = f < 0.03 || f > 0.97 ? 'Neumond' : Math.abs(f - 0.5) < 0.03 ? 'Vollmond' : f < 0.5 ? 'zunehmender Mond' : 'abnehmender Mond';
  return { f, name, lit };
}
// Schlichte Liniensymbole für den Tageskopf.
function icon(svg) { const el = h('span', { class: 'da-icon' }); el.innerHTML = `<svg viewBox="0 0 24 24" width="24" height="24" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${svg}</svg>`; return el; }
const sunIcon = up => icon(`<path d="M3 18h18M7 18a5 5 0 0 1 10 0"/><path d="M12 9V3M${up ? '9.5 5.5 12 3l2.5 2.5' : '9.5 6.5 12 9l2.5-2.5'}"/><path d="M4.2 12.2l1.4 1.2M19.8 12.2l-1.4 1.2" />`);
function moonIcon(f) {
  // Beleuchteter Teil als Fläche: außen der Mondrand, innen die Schattengrenze (Ellipse); abnehmend gespiegelt.
  const k = Math.cos(2 * Math.PI * f), rx = (Math.abs(k) * 8).toFixed(2), lit = `M12 4A8 8 0 0 1 12 20A${rx} 8 0 0 ${k > 0 ? 0 : 1} 12 4Z`;
  return icon(`<path d="${lit}" fill="currentColor" stroke="none"${f > 0.5 ? ' transform="translate(24 0) scale(-1 1)"' : ''}/><circle cx="12" cy="12" r="8"/>`);
}
// Kopf der Tagesansicht: Sonnenauf- und -untergang, Mondphase, vollständiges Datum.
function dayHeadExtras(d) {
  const pl = store.data.prefs.place, m = moonPhaseOf(d), sun = pl ? riseSet.sun(d, pl.lat, pl.lon) : null, t = x => x ? fmtTime(x) : '–';
  return [h('span', { class: 'day-astro' },
    sun && h('span', { title: `Sonnenaufgang in ${pl.name}` }, sunIcon(true), t(sun.rise)),
    sun && h('span', { title: `Sonnenuntergang in ${pl.name}` }, sunIcon(false), t(sun.set)),
    h('span', { title: `${m.name}, ${m.lit} % beleuchtet` }, moonIcon(m.f))),
  h('span', { class: 'day-full' }, fmtDate(d, { day: 'numeric', month: 'long', year: 'numeric' })), skyLine(d, true)];
}
function renderWeek(host, map, single) {
  const m = single ? startOfDay(state.anchor) : mondayOf(state.anchor), today = dayKey(new Date());
  const days = [...Array(single ? 1 : 7)].map((_, n) => { const d = addDays(m, n), k = dayKey(d), i = (d.getDay() + 6) % 7; return { d, k, i, b: map.get(k) || { events: [], tasks: [] }, cls: (k === today ? ' today' : '') + (i > 4 ? ' weekend' : '') + (k < today ? ' past' : '') }; });
  const grid = h('div', { class: 'week' + (single ? ' one' : '') });
  grid.append(h('div', { class: 'w-corner' }), ...days.map(x => h('div', { class: 'day-head' + x.cls },
    h('span', { class: 'day-name' }, h('span', { class: 'long' }, DAY_LONG[x.i]), h('span', { class: 'short' }, DAY_NAMES[x.i])), single ? dayHeadExtras(x.d) : [h('span', { class: 'day-num' }, String(x.d.getDate())), skyLine(x.d, false)])));
  const one = single ? dayItems(days[0].k, days[0].b.events) : null;   // Tagesansicht: Termine und Notizen gemeinsam
  const cell = (x, items, extra, band) => h('div', { class: 'w-cell' + x.cls + (extra || ''), onclick: () => openEventDialog({ date: x.d, band }), title: 'Klicken, um einen Termin oder eine Aufgabe anzulegen' }, items);
  const top = single ? [[...one.filter(x => itemBand(x) === -1).map(x => itemEl(x, days[0].k)), ...days[0].b.tasks.map(taskChip)]]
    : days.map(x => [...x.b.events.filter(e => bandOf(e, x.k) === -1).map(e => eventChip(e, false, x.k)), ...x.b.tasks.map(taskChip)]);
  if (top.some(t => t.length)) grid.append(h('div', { class: 'w-label top' }, h('span', { class: 'w-name' }, 'Ganztägig'), h('span', { class: 'w-range' }, 'Aufgaben')), ...days.map((x, i) => cell(x, top[i], ' top', -1)));
  BANDS.forEach((band, bi) => grid.append(
    h('div', { class: 'w-label band' + bi }, h('span', { class: 'w-name' }, band.name), h('span', { class: 'w-range' }, band.range + ' Uhr')),
    ...days.map(x => cell(x, single ? one.filter(y => itemBand(y) === bi).map(y => itemEl(y, x.k)) : x.b.events.filter(e => bandOf(e, x.k) === bi).map(e => eventChip(e, false, x.k)), ' band' + bi, bi))));
  host.replaceChildren(grid);
}
// Handy: nur der Tag als einfache Liste – Sonnenzeiten, dann Ganztägiges und Aufgaben, dann die Termine mit Uhrzeit (ohne Zeitleiste).
function renderPhoneDay(host, map) {
  const d = startOfDay(state.anchor), k = dayKey(d), b = map.get(k) || { events: [], tasks: [] };
  const all = dayItems(k, b.events), top = all.filter(x => x.min < 0), timed = all.filter(x => x.min >= 0);
  const items = [...top.map(x => itemEl(x, k)), ...b.tasks.map(taskChip), ...timed.map(x => itemEl(x, k))];
  host.replaceChildren(h('div', { class: 'phone-day' },
    h('div', { class: 'phone-sun' }, dayHeadExtras(d)[0]), skyLine(d, true),
    items.length ? items : h('div', { class: 'empty' }, state.account || state.demo ? 'Keine Termine, Aufgaben und Notizen an diesem Tag.' : 'Nach der Anmeldung erscheinen hier deine Termine.'),
    h('button', { class: 'ghost phone-add', onclick: () => openEventDialog({ date: d }) }, '+ Termin oder Aufgabe')));
}
function renderMonth(host, map) {
  const { start, end } = range(), weeks = Math.round((end - start) / 6048e5), month = state.anchor.getMonth(), today = dayKey(new Date());
  const rowH = Math.max(60, (host.clientHeight - 30) / weeks), max = Math.max(1, Math.floor((rowH - 32) / 22));
  const grid = h('div', { class: 'month', style: `grid-template-rows:auto repeat(${weeks},minmax(0,1fr))` });
  grid.append(h('div', { class: 'm-head kw' }, 'KW'), ...DAY_NAMES.map((n, i) => h('div', { class: 'm-head' + (i > 4 ? ' weekend' : '') }, n)));
  for (let w = 0; w < weeks; w++) {
    const ws = addDays(start, w * 7);
    grid.append(h('button', { class: 'm-kw', title: 'Diese Woche öffnen', onclick: () => setView('week', ws) }, String(isoWeek(ws))));
    for (let i = 0; i < 7; i++) {
      const d = addDays(ws, i), k = dayKey(d), b = map.get(k) || { events: [], tasks: [] };
      const items = [...b.events.map(e => eventChip(e, true, k)), ...b.tasks.map(taskChip)];
      const shown = items.length > max ? items.slice(0, Math.max(0, max - 1)) : items, more = items.length - shown.length;
      grid.append(h('div', { class: 'm-day' + (d.getMonth() !== month ? ' other' : '') + (k === today ? ' today' : '') + (i > 4 ? ' weekend' : ''), onclick: () => openEventDialog({ date: d }), title: 'Klicken, um einen Termin oder eine Aufgabe anzulegen' },
        h('div', { class: 'm-top' },
          h('button', { class: 'm-num', title: 'Woche öffnen', onclick: ev => { ev.stopPropagation(); setView('week', d); } }, d.getDate() === 1 ? fmtDate(d, { day: 'numeric', month: 'short' }) : String(d.getDate())),
          skyLine(d, false)),
        shown, more > 0 && h('button', { class: 'm-more', onclick: ev => { ev.stopPropagation(); setView('week', d); } }, `+ ${more} weitere`)));
    }
  }
  host.replaceChildren(grid);
}
function render() {
  if (MOBILE) state.view = 'day';                                           // auf dem Handy gibt es nur die Tagesansicht
  const m = mondayOf(state.anchor), sun = addDays(m, 6);
  document.body.dataset.view = state.view;
  $('periodLabel').textContent = state.view === 'day' ? `${fmtDate(state.anchor, { weekday: 'long', day: 'numeric', month: 'long', year: 'numeric' })} · KW ${isoWeek(state.anchor)}` : state.view === 'week'
    ? `${m.getMonth() === sun.getMonth() ? m.getDate() + '.' : fmtDate(m, { day: 'numeric', month: 'long' })} – ${fmtDate(sun, { day: 'numeric', month: 'long', year: 'numeric' })} · KW ${isoWeek(m)}`
    : fmtDate(state.anchor, { month: 'long', year: 'numeric' });
  $('viewDayBtn').setAttribute('aria-selected', state.view === 'day'); $('viewWeekBtn').setAttribute('aria-selected', state.view === 'week'); $('viewMonthBtn').setAttribute('aria-selected', state.view === 'month');
  const map = buckets(), host = $('calendar');
  host.dataset.view = state.view;
  if (MOBILE) renderPhoneDay(host, map); else if (state.view === 'month') renderMonth(host, map); else renderWeek(host, map, state.view === 'day');
  renderTasks(); renderFocus(); renderSelection(); renderDiary();
  if (state.view === 'day') ensureDayCards();
}

/* ---------- Aufgaben ---------- */
function renderTasks() {
  const host = $('tasks'), today = startOfDay(new Date());
  const ts = [...state.tasks].sort((a, b) => (taskDue(a) || 9e15) - (taskDue(b) || 9e15) || a.title.localeCompare(b.title, 'de'));
  $('taskCount').textContent = ts.length ? String(ts.length) : '';
  if (!ts.length) { host.replaceChildren(h('div', { class: 'empty' }, state.account || state.demo ? 'Keine offenen Aufgaben.' : 'Nach der Anmeldung erscheinen hier deine Aufgaben.')); return; }
  host.replaceChildren(...ts.map(t => {
    const due = taskDue(t), diff = due ? Math.round((due - today) / 864e5) : null;
    const label = due == null ? '' : diff === 0 ? 'Heute' : diff === 1 ? 'Morgen' : diff === -1 ? 'Gestern' : fmtDate(due, { day: '2-digit', month: '2-digit' });
    const cb = h('input', { type: 'checkbox', 'aria-label': `${t.title} erledigen` });
    const row = h('label', { class: 'task', 'data-id': t.id }, cb,
      h('span', { class: 'task-text' }, h('span', { class: 'task-title' }, t.title), state.lists.length > 1 && h('span', { class: 'task-list' }, t.listName)),
      label && h('span', { class: 'due' + (diff < 0 ? ' overdue' : diff === 0 ? ' now' : '') }, label),
      taskNoteBtn(t));
    cb.addEventListener('change', () => completeTask(t, row, cb));
    return row;
  }));
}
// Notiz zur Aufgabe: vorhandene öffnen (Verweis in To Do), sonst neue Notiz schreiben und verknüpfen.
function taskNoteBtn(t) {
  if (!state.account && !state.demo) return null;
  const id = tbTaskNote(t), has = id && tb.index.items[id] && !tb.index.items[id].deleted;
  const go = ev => { ev.preventDefault(); ev.stopPropagation(); if (has) tbRead(id); else tbEdit(null, { kind: 'notiz', title: t.title, task: t }); };
  return h('button', { type: 'button', class: 'task-note' + (has ? ' on' : ''), title: has ? 'Notiz zu dieser Aufgabe öffnen' : 'Notiz zu dieser Aufgabe schreiben', onclick: go }, '✎');
}
function revealTask(id) {
  const row = [...document.querySelectorAll('.task')].find(r => r.dataset.id === id); if (!row) return;
  row.scrollIntoView({ block: 'nearest', behavior: 'smooth' }); row.classList.remove('flash'); void row.offsetWidth; row.classList.add('flash');
}
async function completeTask(t, row, cb) {
  cb.disabled = true; row.classList.add('task-completed');
  try {
    if (!state.demo) await graph(`/me/todo/lists/${t.listId}/tasks/${t.id}`, jsonBody('PATCH', { status: 'completed' }));
    setTimeout(() => { state.tasks = state.tasks.filter(x => x.id !== t.id); render(); }, 350);
    status('Aufgabe erledigt.');
  } catch (e) { cb.checked = false; cb.disabled = false; row.classList.remove('task-completed'); status('Aufgabe konnte nicht abgeschlossen werden: ' + errText(e), 'error'); }
}
async function addTask(ev) {
  ev.preventDefault();
  const title = $('taskTitle').value.trim(), listId = $('taskList').value; if (!title) return;
  if (state.demo) { state.tasks.push({ id: 'demo' + Date.now(), title, listName: 'Aufgaben', dueDateTime: $('taskDue').value ? { dateTime: new Date($('taskDue').value + 'T12:00').toISOString().slice(0, -1), timeZone: 'UTC' } : null }); $('taskTitle').value = ''; return render(); }
  if (!listId) return;
  const body = { title }; if ($('taskDue').value) body.dueDateTime = { dateTime: $('taskDue').value + 'T00:00:00', timeZone: TZ };
  $('addTaskBtn').disabled = true;
  try {
    const t = await graph(`/me/todo/lists/${listId}/tasks`, jsonBody('POST', body));
    state.tasks.push({ ...t, listId, listName: state.lists.find(l => l.id === listId)?.displayName });
    $('taskTitle').value = ''; render(); status('Aufgabe angelegt.');
  } catch (e) { status('Aufgabe konnte nicht angelegt werden: ' + errText(e), 'error'); }
  finally { $('addTaskBtn').disabled = false; }
}

/* ---------- Termine anlegen, ändern, löschen (direkt im Outlook-Kalender) ---------- */
const pad2 = n => String(n).padStart(2, '0'), hhmm = d => pad2(d.getHours()) + ':' + pad2(d.getMinutes());
const dlg = { mode: 'event', editing: null, lastStart: null };
const demoEdits = { added: [], removed: new Set() };
function demoApply(list, start, end) {
  return [...list, ...demoEdits.added.filter(e => evStart(e) < end && evEnd(e) >= start)].filter(e => !demoEdits.removed.has(e.id));
}
function setDlgMode(mode) {
  dlg.mode = mode; $('eventForm').dataset.mode = mode;
  $('modeEventBtn').setAttribute('aria-selected', mode === 'event'); $('modeTaskBtn').setAttribute('aria-selected', mode === 'task');
  $('evSaveBtn').textContent = dlg.editing ? 'Speichern' : mode === 'task' ? 'Aufgabe anlegen' : 'Termin anlegen';
}
function dlgStart() { return new Date($('evStartDate').value + 'T' + ($('evStartTime').value || '00:00')); }
function openEventDialog(o) {
  if (!state.account && !state.demo) return status('Bitte zuerst mit Microsoft anmelden.', 'error');
  const e = o.event || null; dlg.editing = e;
  $('dlgTitle').textContent = e ? 'Termin bearbeiten' : 'Neu anlegen';
  $('dlgMode').classList.toggle('hidden', !!e); $('evDeleteBtn').classList.toggle('hidden', !e);
  const cats = Object.keys(state.categoryMap), cur = e ? (e.categories || [])[0] || '' : '';
  if (cur && !cats.includes(cur)) cats.push(cur);
  $('evCategory').replaceChildren(h('option', { value: '' }, 'Keine'), ...cats.map(c => h('option', { value: c }, c)));
  $('evTaskList').replaceChildren(...state.lists.map(l => h('option', { value: l.id }, l.displayName))); $('evTaskList').value = $('taskList').value;
  $('evTaskList').closest('label').classList.toggle('hidden', state.lists.length < 2);
  if (e) {
    const s = evStart(e), en = evEnd(e), lastDay = e.isAllDay && en > s ? addDays(en, -1) : en;
    $('evSubject').value = e.subject || ''; $('evAllDay').checked = !!e.isAllDay;
    $('evStartDate').value = dayKey(s); $('evEndDate').value = dayKey(lastDay);
    $('evStartTime').value = e.isAllDay ? '09:00' : hhmm(s); $('evEndTime').value = e.isAllDay ? '10:00' : hhmm(en);
    $('evLocation').value = e.location?.displayName || ''; $('evCategory').value = cur;
  } else {
    const [from, to] = [['09:00', '10:00'], ['13:00', '14:00'], ['15:00', '16:00'], ['18:00', '19:00']][o.band] || ['09:00', '10:00'];
    $('evSubject').value = ''; $('evAllDay').checked = o.band === -1;
    $('evStartDate').value = $('evEndDate').value = dayKey(o.date); $('evStartTime').value = from; $('evEndTime').value = to;
    $('evLocation').value = ''; $('evCategory').value = '';
  }
  const hint = $('dlgHint'); hint.className = 'dlg-hint';
  hint.textContent = !e ? '' : e.type === 'occurrence' || e.type === 'exception' ? 'Serientermin: Ändern und Löschen betreffen nur diesen einen Termin der Serie.'
    : e.isOrganizer === false ? 'Diesen Termin hat jemand anderes angelegt; Änderungen sind eventuell nicht möglich.' : '';
  setDlgMode('event'); $('eventForm').dataset.allday = $('evAllDay').checked; dlg.lastStart = dlgStart();
  $('eventDlg').showModal(); $('evSubject').focus();
}
function dlgStartChanged() {
  // Beginn verschoben: Ende um dieselbe Spanne mitnehmen.
  const s = dlgStart(); if (isNaN(s) || !dlg.lastStart || isNaN(dlg.lastStart)) { dlg.lastStart = s; return; }
  const end = new Date($('evEndDate').value + 'T' + ($('evEndTime').value || '00:00'));
  if (!isNaN(end)) { const n = new Date(+end + (s - dlg.lastStart)); $('evEndDate').value = dayKey(n); $('evEndTime').value = hhmm(n); }
  dlg.lastStart = s;
}
function eventBody(f, allDayZone) {
  const old = dlg.editing, rest = old ? (old.categories || []).slice(1) : [];
  const body = { subject: f.subject, isAllDay: f.allDay, location: { displayName: f.location }, categories: f.category ? [f.category, ...rest.filter(c => c !== f.category)] : [] };
  if (f.allDay) {
    body.start = { dateTime: f.sd + 'T00:00:00', timeZone: allDayZone };
    body.end = { dateTime: dayKey(addDays(parseDay(f.ed), 1)) + 'T00:00:00', timeZone: allDayZone };
  } else {
    body.start = { dateTime: new Date(f.sd + 'T' + f.st).toISOString().slice(0, 19), timeZone: 'UTC' };
    body.end = { dateTime: new Date(f.ed + 'T' + f.et).toISOString().slice(0, 19), timeZone: 'UTC' };
  }
  return body;
}
async function saveEventDialog(ev) {
  ev.preventDefault();
  const hint = $('dlgHint'), fail = t => { hint.textContent = t; hint.className = 'dlg-hint error'; };
  const subject = $('evSubject').value.trim(); if (!subject) return fail('Bitte einen Titel eingeben.');
  if (dlg.mode === 'task') {
    $('taskTitle').value = subject; $('taskDue').value = $('evStartDate').value;
    if ($('evTaskList').value) $('taskList').value = $('evTaskList').value;
    $('eventDlg').close(); return addTask({ preventDefault() { } });
  }
  const f = { subject, allDay: $('evAllDay').checked, sd: $('evStartDate').value, ed: $('evEndDate').value || $('evStartDate').value, st: $('evStartTime').value || '09:00', et: $('evEndTime').value || '10:00', location: $('evLocation').value.trim(), category: $('evCategory').value };
  if (!f.sd) return fail('Bitte ein Datum wählen.');
  if (f.allDay ? f.ed < f.sd : new Date(f.ed + 'T' + f.et) <= new Date(f.sd + 'T' + f.st)) return fail('Das Ende muss nach dem Beginn liegen.');
  const editing = dlg.editing; $('evSaveBtn').disabled = true;
  try {
    let saved;
    if (state.demo) {
      saved = { ...eventBody(f, 'UTC'), id: 'demo-neu-' + Date.now() };
      if (editing) demoEdits.removed.add(editing.id);
      demoEdits.added.push(saved);
    } else {
      const send = zone => graph(editing ? `/me/events/${encodeURIComponent(editing.id)}` : '/me/events', { ...jsonBody(editing ? 'PATCH' : 'POST', eventBody(f, zone)), scopes: WRITE_CAL });
      try { saved = await send(TZ); }
      catch (err) { if (f.allDay && /^400/.test(String(err.message))) saved = await send('UTC'); else throw err; }
    }
    state.selectedId = saved.id; state.selectedCopy = saved;
    $('eventDlg').close(); state.cache.clear(); await loadEvents(); renderSelection();
    status(editing ? 'Termin geändert – auch in Outlook.' : 'Termin angelegt – auch in Outlook.');
  } catch (err) { fail('Speichern fehlgeschlagen: ' + errText(err)); }
  finally { $('evSaveBtn').disabled = false; }
}
async function deleteEvent(e) {
  if (!e || !confirm(`Termin „${e.subject || '(Ohne Titel)'}“ wirklich löschen?\n\nEr wird auch in Outlook gelöscht.`)) return;
  try {
    if (state.demo) demoEdits.removed.add(e.id);
    else await graph(`/me/events/${encodeURIComponent(e.id)}`, { method: 'DELETE', scopes: WRITE_CAL });
    if ($('eventDlg').open) $('eventDlg').close();
    if (state.selectedId === e.id) { state.selectedId = null; state.selectedCopy = null; }
    state.cache.clear(); await loadEvents(); renderSelection(); status('Termin gelöscht – auch in Outlook.');
  } catch (err) { status('Termin konnte nicht gelöscht werden: ' + errText(err), 'error'); }
}

/* ---------- Wochenfokus ---------- */
let focusTimer;
function renderFocus() {
  const k = weekKey(), ta = $('focus');
  $('focusWeek').textContent = 'KW ' + isoWeek(mondayOf(state.anchor));
  if (ta.dataset.week !== k) { ta.dataset.week = k; ta.value = store.data.focus[k] || ''; $('focusSaved').textContent = ''; }
  $('weekPageBtn').textContent = store.data.links['week:' + k] ? 'Wochenjournal öffnen' : 'Wochenjournal in OneNote';
}
function focusChanged() {
  const ta = $('focus'); clearTimeout(focusTimer);
  focusTimer = setTimeout(() => {
    if (ta.value.trim()) store.data.focus[ta.dataset.week] = ta.value; else { delete store.data.focus[ta.dataset.week]; try { localStorage.removeItem('mw-focus-' + ta.dataset.week); } catch { } }
    store.save(); $('focusSaved').textContent = 'Gespeichert';
  }, 500);
}

/* ---------- Termin und OneNote ---------- */
function openExternal(url) {
  if (!url) return status('Für diese Notiz ist kein OneNote-Link gespeichert.', 'error');
  if (HOST) HOST.postMessage('open:' + url);
  else if (/^https?:/i.test(url)) window.open(url, '_blank', 'noopener');
  else location.href = url;
}
function openApp(name) {
  if (HOST) return HOST.postMessage('app:' + name);
  if (name === 'horoskop') return status('Die Horoskop-Werkstatt lässt sich nur aus dem Windows-Fenster öffnen.', 'error');
  if (name === 'capacities') { location.href = 'capacities://'; return; }
  if (name === 'outlook') window.open('https://outlook.live.com/calendar/', '_blank', 'noopener'); else location.href = 'onenote:';
}
const openOneNote = link => openExternal(link?.clientUrl || link?.webUrl);
async function resolveLink(link) {
  if (link.clientUrl || !link.pageId || !state.account) return link;
  try { const p = await graph(`/me/onenote/pages/${link.pageId}?$select=id,links`); link.clientUrl = p.links?.oneNoteClientUrl?.href; link.webUrl = p.links?.oneNoteWebUrl?.href; store.save(); } catch { }
  return link;
}
function sectionByName(name) { return state.sections.find(s => s.displayName.trim().toLowerCase() === name.toLowerCase()); }
function backlink(params) { const u = new URL(C.dashboardUrl); Object.entries(params).forEach(([k, v]) => v && u.searchParams.set(k, v)); return u.href; }
const selectedEvent = () => state.events.find(e => e.id === state.selectedId) || state.selectedCopy || null;

async function selectEvent(e, open) {
  state.selectedId = e.id; state.selectedCopy = e;
  document.querySelectorAll('.ev').forEach(x => x.classList.toggle('selected', x.dataset.id === e.id));
  renderSelection();
  const link = store.data.links[e.id];
  if (link && open) { status('OneNote-Terminnotiz wird geöffnet.'); await openEventNote(e, link); }
}
function renderSelection() {
  const e = selectedEvent(), host = $('selection');
  $('eventActions').classList.toggle('hidden', !e);
  if (!e) { $('noteActions').classList.add('hidden'); host.className = 'selection muted'; host.textContent = 'Wähle einen Termin aus.'; return; }
  const s = evStart(e), end = evEnd(e), link = store.data.links[e.id], color = eventColor(e), kind = evKind(e), priv = kind === 'privat';
  const when = e.isAllDay ? fmtDate(s, { weekday: 'long', day: 'numeric', month: 'long' }) + ' · ganztägig'
    : `${fmtDate(s, { weekday: 'long', day: 'numeric', month: 'long' })} · ${fmtTime(s)} – ${fmtTime(end)} Uhr`;
  host.className = 'selection'; host.style.cssText = color ? `--c:${color}` : '';
  // replaceChildren schreibt false/null sonst als Text („false“) – deshalb vorher aussieben.
  host.replaceChildren(...[h('div', { class: 'sel-title' }, e.subject || '(Ohne Titel)'), h('div', { class: 'sel-meta' }, when),
    realText(e.location?.displayName) && h('div', { class: 'sel-meta' }, e.location.displayName),
    (e.categories || []).length > 0 && h('div', { class: 'tags' }, e.categories.map(c => h('span', { class: 'tag', style: state.categoryMap[c] ? `--c:${state.categoryMap[c]}` : null }, c))),
    kindSwitch(e, kind), tbEventNotes(e, priv), docsBox(e)].filter(x => x != null && x !== false && x !== ''));
  $('noteActions').classList.toggle('hidden', priv && !link);
  $('createPageBtn').classList.toggle('hidden', !!link); $('openPageBtn').classList.toggle('hidden', !link);
  $('sectionSelect').closest('.field').classList.toggle('hidden', !!link);
}
// Umschalter in der Karte „Termin“: Die Wahl gilt für alle Termine mit diesem Betreff.
function kindSwitch(e, kind) {
  const b = (k, label) => h('button', { type: 'button', class: kind === k ? 'on' : null, 'aria-pressed': kind === k, onclick: () => kind !== k && setEvKind(e, k) }, label);
  return h('div', { class: 'ev-kind', role: 'group', title: 'Gilt für alle Termine „' + (e.subject || '') + '“' }, b('beruflich', 'OneNote'), b('privat', 'Tagebuch'));
}
/* ---------- Dokumente zum Termin ----------
   Verknüpfte OneDrive-Dokumente stehen als Zeile „Dokument: <Link>“ im Outlook-Termin (so auch am Handy und in Outlook sichtbar)
   und zusätzlich in store.data.docs; hat der Termin eine OneNote-Terminnotiz, wird der Link dort ebenfalls angehängt.
   Anhänge, die in Outlook am Termin hängen, werden mit angezeigt. */
const DOC_SCOPES = ['Files.Read'];   // erst beim ersten Verknüpfen angefordert
const docsOf = e => ((store.data.docs || {})[e.id]) || [];
function setDocs(e, list) { const d = store.data.docs = store.data.docs || {}; if (list.length) d[e.id] = list; else delete d[e.id]; store.save(); }
const demoEv = e => state.demo || String(e.id).startsWith('demo') || !state.account;
const docsCache = new Map();   // Termin-ID → { at, att: [Outlook-Anhänge] }
function docLinksIn(html) {
  const doc = new DOMParser().parseFromString(html || '', 'text/html'), out = [];
  doc.querySelectorAll('a[href]').forEach(a => { const b = a.closest('p,div,li') || a.parentElement; if (b && /^\s*Dokument:/.test(b.textContent)) out.push({ name: a.textContent.trim() || a.getAttribute('href'), url: a.getAttribute('href') }); });
  return out;
}
// Liest und ändert den Beschreibungstext eines Termins. Gibt 'teilnehmer' zurück, wenn der Termin Eingeladene hat (dann nichts eintragen).
async function editEventBody(e, change) {
  const path = `/me/events/${encodeURIComponent(e.id)}`, ev = await graph(path + '?$select=id,body,attendees');
  if ((ev.attendees || []).length) return 'teilnehmer';
  const old = ev.body?.contentType === 'html' ? (ev.body.content || '') : (ev.body?.content?.trim() ? `<p>${esc(ev.body.content).replace(/\r?\n/g, '<br />')}</p>` : '');
  const content = change(old); if (content == null || content === old) return 'gleich';
  await graph(path, { ...jsonBody('PATCH', { body: { contentType: 'html', content } }), scopes: WRITE_CAL });
  return 'ok';
}
const beforeBodyEnd = (html, line) => { const i = html.toLowerCase().lastIndexOf('</body>'); return i >= 0 ? html.slice(0, i) + line + html.slice(i) : html + line; };
async function loadEventDocs(e, force) {
  if (demoEv(e)) return;
  const c = docsCache.get(e.id); if (!force && c && Date.now() - c.at < 60000) return;
  docsCache.set(e.id, { at: Date.now(), att: c ? c.att : [] });
  const [body, att] = await Promise.all([
    graph(`/me/events/${encodeURIComponent(e.id)}?$select=body`).catch(() => null),
    graph(`/me/events/${encodeURIComponent(e.id)}/attachments?$select=id,name,size,isInline`).then(r => (r.value || []).filter(a => !a.isInline)).catch(() => [])]);
  docsCache.set(e.id, { at: Date.now(), att });
  if (body) {   // Links, die in Outlook (z. B. am Handy) dazugekommen oder entfernt worden sind, übernehmen
    const inBody = docLinksIn(body.body?.content), mine = docsOf(e);
    const merged = [...inBody, ...mine.filter(d => d.notInOutlook && !inBody.some(x => x.url === d.url))];
    if (JSON.stringify(merged) !== JSON.stringify(mine)) setDocs(e, merged);
  }
  if (selectedEvent()?.id === e.id) renderSelection();
  if (docsOf(e).length || att.length) render();
}
function docsBox(e) {
  const c = docsCache.get(e.id), att = c ? c.att : [], docs = docsOf(e);
  if (!c) loadEventDocs(e).catch(() => { });
  const fmtSize = n => n > 1048576 ? (n / 1048576).toFixed(1).replace('.', ',') + ' MB' : Math.max(1, Math.round(n / 1024)) + ' KB';
  return h('div', { class: 'ev-docs' },
    h('div', { class: 'ev-docs-h' }, 'Dokumente'),
    docs.map(d => h('div', { class: 'ev-doc-row' },
      h('button', { type: 'button', class: 'ev-doc-link', title: d.url, onclick: () => openExternal(d.url) }, '📄 ', d.name),
      h('button', { type: 'button', class: 'ev-doc-x', title: 'Verknüpfung lösen', onclick: () => removeDoc(e, d) }, '×'))),
    att.map(a => h('div', { class: 'ev-doc-row' },
      h('button', { type: 'button', class: 'ev-doc-link', title: 'Anhang aus Outlook herunterladen', onclick: () => openAttachment(e, a) }, '📎 ', a.name, h('small', {}, ' · ' + fmtSize(a.size || 0))))),
    !docs.length && !att.length && h('div', { class: 'muted small' }, demoEv(e) ? 'Im Demomodus nicht verfügbar.' : 'Noch keine Dokumente.'),
    h('button', { type: 'button', class: 'ghost', disabled: demoEv(e), onclick: () => pickDoc(e) }, '+ Dokument verknüpfen'));
}
async function openAttachment(e, a) {
  try {
    status(`„${a.name}“ wird geladen …`, 'busy');
    const x = await graph(`/me/events/${encodeURIComponent(e.id)}/attachments/${encodeURIComponent(a.id)}`);
    if (x.sourceUrl) { status(''); return openExternal(x.sourceUrl); }   // Verweis-Anhang (Cloud-Datei)
    if (!x.contentBytes) return status('Dieser Anhang lässt sich hier nicht öffnen – bitte in Outlook.', 'error');
    const bin = atob(x.contentBytes), u8 = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) u8[i] = bin.charCodeAt(i);
    const url = URL.createObjectURL(new Blob([u8], { type: x.contentType || 'application/octet-stream' }));
    const link = h('a', { href: url, download: a.name }); document.body.append(link); link.click(); link.remove();
    setTimeout(() => URL.revokeObjectURL(url), 60000);
    status(`„${a.name}“ wurde in den Download-Ordner gespeichert.`);
  } catch (err) { status('Anhang konnte nicht geladen werden: ' + errText(err), 'error'); }
}
// Auswahl aus OneDrive: zuletzt benutzte Dateien, Suche über Namen und Inhalt.
function pickDoc(e) {
  let dlg = $('docDlg');
  if (!dlg) { dlg = h('dialog', { id: 'docDlg', class: 'dlg doc-dlg' }); document.body.append(dlg); }
  const list = h('div', { class: 'doc-list' }, h('div', { class: 'muted small' }, 'Zuletzt benutzte Dateien werden geladen …'));
  const q = h('input', { type: 'search', placeholder: 'In OneDrive suchen …', 'aria-label': 'In OneDrive suchen' });
  const show = (items, empty) => list.replaceChildren(...(items.length ? items.map(it => {
    const path = decodeURIComponent((it.parentReference?.path || '').replace(/^\/drive(s\/[^/]+)?\/root:?/, '')) || '/';
    return h('button', { type: 'button', class: 'doc-item', onclick: () => { dlg.close(); addDoc(e, { name: it.name, url: it.webUrl }); } },
      h('span', { class: 'doc-name' }, (it.folder ? '📁 ' : '📄 ') + it.name), h('span', { class: 'doc-path' }, path));
  }) : [h('div', { class: 'muted small' }, empty)]));
  const fail = err => list.replaceChildren(h('div', { class: 'small jr-dp-err' }, 'OneDrive nicht erreichbar: ' + errText(err)));
  const norm = r => (r.value || []).map(x => x.remoteItem ? { ...x.remoteItem, name: x.name || x.remoteItem.name, webUrl: x.webUrl || x.remoteItem.webUrl } : x).filter(x => x.webUrl);
  let timer;
  q.addEventListener('input', () => {
    clearTimeout(timer); const s = q.value.trim();
    timer = setTimeout(async () => {
      if (!s) return recent();
      list.replaceChildren(h('div', { class: 'muted small' }, 'Suche …'));
      try { show(norm(await graph(`/me/drive/root/search(q='${encodeURIComponent(s.replace(/'/g, "''"))}')?$top=30&$select=id,name,webUrl,file,folder,parentReference`, { scopes: DOC_SCOPES })), 'Nichts gefunden.'); } catch (err) { fail(err); }
    }, 350);
  });
  const recent = async () => { try { show(norm(await graph('/me/drive/recent?$top=20', { scopes: DOC_SCOPES })), 'Keine zuletzt benutzten Dateien.'); } catch (err) { fail(err); } };
  dlg.replaceChildren(h('div', { class: 'doc-box' },
    h('div', { class: 'dlg-head' }, h('h2', {}, 'Dokument verknüpfen – ' + (e.subject || 'Termin')), h('button', { type: 'button', class: 'icon-btn', 'aria-label': 'Schließen', onclick: () => dlg.close() }, '×')),
    q, list));
  dlg.showModal(); q.focus(); recent();
}
async function addDoc(e, doc) {
  if (docsOf(e).some(d => d.url === doc.url)) return status('Dieses Dokument ist schon verknüpft.');
  const line = `<p>Dokument: <a href="${esc(doc.url)}">${esc(doc.name)}</a></p>`, done = [];
  let inOutlook = false;
  try { const r = await editEventBody(e, html => beforeBodyEnd(html, line)); inOutlook = r !== 'teilnehmer'; done.push(inOutlook ? 'im Outlook-Termin' : 'nicht in Outlook (Termin hat Teilnehmer)'); }
  catch (err) { done.push('nicht in Outlook (' + errText(err) + ')'); }
  setDocs(e, [...docsOf(e), { ...doc, ...(inOutlook ? {} : { notInOutlook: true }) }]);
  const page = store.data.links[e.id];
  if (page?.pageId) {
    try { await graph(`/me/onenote/pages/${page.pageId}/content`, jsonBody('PATCH', [{ target: 'body', action: 'append', content: line }])); done.push('in der OneNote-Terminnotiz'); }
    catch (err) { done.push('nicht in OneNote (' + errText(err) + ')'); }
  }
  docsCache.delete(e.id); renderSelection(); render();
  status(`„${doc.name}“ verknüpft – ${done.join(', ')}.`);
}
async function removeDoc(e, doc) {
  setDocs(e, docsOf(e).filter(d => d.url !== doc.url));
  let note = '';
  try {
    const r = await editEventBody(e, html => {
      const dom = new DOMParser().parseFromString(html, 'text/html');
      dom.querySelectorAll('a[href]').forEach(a => { const b = a.closest('p,div,li') || a; if (a.getAttribute('href') === doc.url && /^\s*Dokument:/.test(b.textContent)) b.remove(); });
      return /<html/i.test(html) ? '<html>' + dom.documentElement.innerHTML + '</html>' : dom.body.innerHTML;
    });
    if (r === 'ok') note = ' Auch aus dem Outlook-Termin entfernt.';
  } catch (err) { note = ' In Outlook steht der Link noch (' + errText(err) + ').'; }
  if (store.data.links[e.id]?.pageId) note += ' In der OneNote-Terminnotiz bitte von Hand löschen.';
  docsCache.delete(e.id); renderSelection(); render();
  status(`Verknüpfung mit „${doc.name}“ gelöst.` + note);
}
async function createPage(sectionId, html) {
  return graph(`/me/onenote/sections/${sectionId}/pages`, { method: 'POST', headers: { 'Content-Type': 'text/html' }, body: html });
}
const pageLink = p => ({ pageId: p.id, clientUrl: p.links?.oneNoteClientUrl?.href, webUrl: p.links?.oneNoteWebUrl?.href });
async function createPageForEvent() {
  const e = selectedEvent(); if (!e) return;
  if (!state.account) return status('Im Demomodus werden keine OneNote-Seiten erstellt.', 'error');
  const sectionId = $('sectionSelect').value || sectionByName('Terminnotizen')?.id;
  if (!sectionId) return status('Kein OneNote-Abschnitt gefunden. Lege z. B. den Abschnitt „Terminnotizen“ an.', 'error');
  const s = evStart(e), when = e.isAllDay ? fmtDate(s) + ' (ganztägig)' : s.toLocaleString('de-DE', { dateStyle: 'full', timeStyle: 'short' });
  // Seitentitel in OneNote: „Betreff - Datum“, z. B. „EW 2 - 29.11.2026“.
  const title = `${e.subject || '(Ohne Titel)'} - ${s.toLocaleDateString('de-DE', { day: '2-digit', month: '2-digit', year: 'numeric' })}`;
  const html = `<!DOCTYPE html><html><head><title>${esc(title)}</title><meta name="created" content="${new Date().toISOString()}" /></head><body><h1>${esc(e.subject)}</h1><p><b>Datum:</b> ${esc(when)}</p><p><b>Ort:</b> ${esc(e.location?.displayName || '')}</p><p><a href="${esc(backlink({ eventId: e.id }))}">Zurück zum Dashboard „Wilfrieds Journal“</a></p><h2>Vorbereitung</h2><p>Leitfrage:</p><p>Literatur und Materialien:</p><h2>Notizen</h2><p></p><h2>Aufgaben und Nachbereitung</h2><p></p></body></html>`;
  $('createPageBtn').disabled = true;
  try {
    const link = pageLink(await createPage(sectionId, html));
    store.data.links[e.id] = link; store.save(); render();
    status('OneNote-Terminnotiz erstellt.'); openOneNote(link);
    const r = await linkInOutlook(e, link); status('OneNote-Terminnotiz erstellt. ' + r.text, r.kind);
  } catch (err) { status('OneNote-Seite konnte nicht erstellt werden: ' + errText(err), 'error'); }
  finally { $('createPageBtn').disabled = false; }
}
// Trägt den Web-Link der OneNote-Seite in den Beschreibungstext des Outlook-Termins ein,
// damit die Notiz auch von Outlook aus erreichbar ist. Gibt einen kurzen Hinweistext zurück.
async function linkInOutlook(e, link) {
  try {
    if (!link.webUrl) return { text: 'Kein Web-Link vorhanden – in Outlook nicht verknüpft.', kind: 'error' };
    const path = `/me/events/${encodeURIComponent(e.id)}`;
    const ev = await graph(path + '?$select=id,body,attendees');
    // Bei Terminen mit Teilnehmern nichts eintragen: Alle Eingeladenen sähen sonst den Link.
    if ((ev.attendees || []).length) return { text: 'Termin hat Teilnehmer – Link nicht in Outlook eingetragen.', kind: 'info' };
    let old = ev.body?.content || '';
    const hasWeb = old.includes(link.webUrl) || old.includes(esc(link.webUrl));
    // Zwei Verweise: „in der App“ (onenote:…, öffnet das OneNote-Programm) und „im Browser“ (https, geht überall).
    if (hasWeb && (!link.clientUrl || /in der App\s+öffnen/.test(old))) return { text: '', kind: 'info' };
    // Frühere Fassung der Zeile (nur Web-Link) entfernen, damit sie nicht doppelt steht.
    old = old.replace(/<p>\s*<a href="[^"]*">\s*OneNote-Notiz\s+öffnen\s*<\/a>\s*<\/p>/g, '');
    const web = `<a href="${esc(link.webUrl)}">im Browser öffnen</a>`;
    const line = link.clientUrl ? `<p>OneNote-Notiz: <a href="${esc(link.clientUrl)}">in der App öffnen</a> · ${web}</p>` : `<p>OneNote-Notiz: ${web}</p>`;
    const html = ev.body?.contentType === 'html' ? old : (old.trim() ? `<p>${esc(old).replace(/\r?\n/g, '<br />')}</p>` : '');
    const i = html.toLowerCase().lastIndexOf('</body>');
    const content = i >= 0 ? html.slice(0, i) + line + html.slice(i) : html + line;
    await graph(path, { ...jsonBody('PATCH', { body: { contentType: 'html', content } }), scopes: WRITE_CAL });
    return { text: 'Link im Outlook-Termin eingetragen.', kind: 'info' };
  } catch (err) { return { text: 'Link konnte nicht in den Outlook-Termin eingetragen werden: ' + errText(err), kind: 'error' }; }
}
// Öffnet eine vorhandene Terminnotiz und trägt den Link im Outlook-Termin nach, falls er dort (noch oder wieder) fehlt.
async function openEventNote(e, link) {
  await resolveLink(link); openOneNote(link);
  if (!state.account || !e) return;
  // Die Meldungen bleiben stehen (OneNote liegt inzwischen im Vordergrund), bis die nächste Meldung sie ersetzt.
  status('Prüfe den OneNote-Link im Outlook-Termin …'); clearTimeout(statusTimer);
  const late = new Promise(res => setTimeout(() => res({ text: 'Der Outlook-Termin hat nach 30 Sekunden nicht geantwortet – Link nicht eingetragen.', kind: 'error' }), 30000));
  const r = await Promise.race([linkInOutlook(e, link), late]);
  status(r.text || 'Der OneNote-Link steht im Outlook-Termin.', r.kind); clearTimeout(statusTimer);
}
async function weekPage() {
  const k = weekKey(), existing = store.data.links['week:' + k];
  if (existing) { await resolveLink(existing); return openOneNote(existing); }
  const target = sectionByName('Wochenjournal');
  if (!target) return status('Der OneNote-Abschnitt „Wochenjournal“ wurde nicht gefunden.', 'error');
  const m = mondayOf(state.anchor), from = m, to = addDays(m, 7);
  const title = `Wochenjournal – KW ${isoWeek(m)} (${fmtDate(m)} – ${fmtDate(addDays(m, 6))})`;
  const inWeek = state.events.filter(e => evStart(e) < to && evEnd(e) >= from);
  const items = inWeek.map(e => `<li>${esc(e.subject)} – ${esc(e.isAllDay ? fmtDate(evStart(e), { weekday: 'short', day: '2-digit', month: '2-digit' }) + ', ganztägig' : evStart(e).toLocaleString('de-DE', { weekday: 'short', day: '2-digit', month: '2-digit', hour: '2-digit', minute: '2-digit' }))}</li>`).join('');
  const focus = esc($('focus').value).replace(/\n/g, '<br />');
  const html = `<!DOCTYPE html><html><head><title>${esc(title)}</title></head><body><h1>${esc(title)}</h1><p><a href="${esc(backlink({ week: k }))}">Zurück zum Dashboard „Wilfrieds Journal“</a></p><h2>Wochenfokus</h2><p>${focus}</p><h2>Termine</h2><ul>${items || '<li></li>'}</ul><h2>Gedanken und Beobachtungen</h2><p></p><h2>Wochenrückblick</h2><p></p></body></html>`;
  $('weekPageBtn').disabled = true;
  try {
    const link = pageLink(await createPage(target.id, html));
    store.data.links['week:' + k] = link; store.save(); renderFocus();
    status('Wochenjournal erstellt.'); openOneNote(link);
  } catch (e) { status('Wochenjournal konnte nicht erstellt werden: ' + errText(e), 'error'); }
  finally { $('weekPageBtn').disabled = false; }
}

/* ---------- Tagesseite: Tagebuch, Seelenkalender, Tageshoroskop ---------- */
function diarySection() {
  const n = s => (s || '').trim().toLowerCase(), S = state.sections, nb = s => n(s.parentNotebook?.displayName);
  return S.find(s => n(s.displayName) === 'tagebuch' && nb(s).includes('persönlich'))
    || S.find(s => n(s.displayName).includes('tagebuch') && nb(s).includes('persönlich'))
    || S.find(s => /^persönlich(es)? tagebuch$/.test(n(s.displayName)))
    || S.find(s => n(s.displayName) === 'tagebuch') || S.find(s => n(s.displayName).includes('tagebuch'));
}
function renderDiary() {
  const has = store.data.links['diary:' + dayKey(state.anchor)], sec = diarySection();
  $('diaryDay').textContent = fmtDate(state.anchor, { weekday: 'short', day: '2-digit', month: '2-digit' });
  $('diaryBtn').textContent = has ? 'OneNote-Seite öffnen' : 'OneNote-Seite anlegen';
  $('diaryBtn').disabled = !state.account;
  $('diaryTarget').textContent = (sec ? (sec.parentNotebook?.displayName ? sec.parentNotebook.displayName + ' › ' : '') + sec.displayName : 'Persönlich › Tagebuch');
  tbRenderDayCard();
}
async function diaryPage() {
  const d = state.anchor, k = 'diary:' + dayKey(d), existing = store.data.links[k];
  if (existing) { await resolveLink(existing); return openOneNote(existing); }
  const sec = diarySection();
  if (!sec) return status('Der OneNote-Abschnitt „Tagebuch“ (Notizbuch „Persönlich“) wurde nicht gefunden.', 'error');
  const isToday = dayKey(d) === dayKey(new Date()), created = isToday ? new Date() : new Date(d.getFullYear(), d.getMonth(), d.getDate(), 12);
  const title = fmtDate(d, { weekday: 'long', day: 'numeric', month: 'long', year: 'numeric' });
  if (isToday && !state.sky) await loadSky();
  const html = `<!DOCTYPE html><html><head><title>${esc(title)}</title><meta name="created" content="${created.toISOString()}" /></head><body>${riseSetHtml(d)}${isToday ? skyHtml(new Date()) : ''}<p></p></body></html>`;
  $('diaryBtn').disabled = true;
  try {
    const link = pageLink(await createPage(sec.id, html));
    store.data.links[k] = link; store.save(); renderDiary();
    status('Tagebuch-Seite angelegt.'); openOneNote(link);
  } catch (e) { status('Tagebuch-Seite konnte nicht angelegt werden: ' + errText(e), 'error'); }
  finally { renderDiary(); }
}

function todayCache(key) { try { const c = JSON.parse(localStorage.getItem(key) || 'null'); return c && c.day === dayKey(new Date()) ? c : null; } catch { return null; } }
function remember(key, data) { try { localStorage.setItem(key, JSON.stringify({ ...data, day: dayKey(new Date()) })); } catch { } }
let dayCardsFor = null;
function ensureDayCards() { const t = dayKey(new Date()); if (dayCardsFor === t) return; dayCardsFor = t; if (store.remote) { loadSeelen(); loadAstro(); } loadSky(); }   // Seelenkalender und Astro-Uhr gibt es nur mit dem Desktop-Programm

async function loadSeelen() {
  const host = $('seelen'), c = todayCache('mw-seelen2');
  if (c) { state.seelen = c; return renderSeelen(); }
  host.className = 'seelen muted'; host.textContent = 'Wochenspruch wird geladen …';
  try {
    const r = await fetch('/api/seelenkalender', { headers: { 'X-MeineWoche': '1' } });
    if (!r.ok || !r.headers.get('X-Week')) throw new Error('nicht erreichbar');
    const week = r.headers.get('X-Week'), doc = new DOMParser().parseFromString(await r.text(), 'text/html');
    const clean = t => t.replace(/\u00a0/g, ' ').replace(/\s+/g, ' ').trim();
    const tr = doc.querySelector(`a[name="${week}"]`).closest('tr'), p = tr.nextElementSibling.querySelector('p');
    p.querySelectorAll('br').forEach(b => b.replaceWith('|#|'));
    state.seelen = {
      week, title: clean(tr.cells[0].querySelector('h4').textContent).replace(/^_\s*/, '').replace(/^[A-Z]\s+(?=\S)/, ''),
      dates: tr.cells[1] ? clean(tr.cells[1].textContent).replace(/\.-/, '. – ').replace(/\.(?=[A-Za-zÄÖÜ])/, '. ') : '',
      lines: p.textContent.split('|#|').map(clean).filter(Boolean)
    };
    if (!state.seelen.lines.length) throw new Error('leer');
    remember('mw-seelen2', state.seelen); renderSeelen();
  } catch {
    state.seelen = null; dayCardsFor = null; host.className = 'seelen muted';
    host.textContent = store.remote ? 'Der Wochenspruch konnte nicht geladen werden.' : 'Der Wochenspruch ist nur im Desktop-Fenster verfügbar.';
  }
}
function renderSeelen() {
  const s = state.seelen, host = $('seelen'); if (!s) return;
  $('seelenWeek').textContent = s.week + '. Woche';
  host.className = 'seelen';
  host.replaceChildren(h('div', { class: 'seelen-meta' }, [s.title, s.dates].filter(Boolean).join(' · ')),
    h('div', { class: 'verse' }, s.lines.map(l => h('div', {}, l))),
    h('button', { class: 'source', onclick: () => openExternal('https://www.anthroposophie.net/seelenkalender.php') }, 'Rudolf Steiner · anthroposophie.net'));
}

// Astro-Uhr: eigene Zeichnung des Horoskops des Augenblicks (chartSvg), jede Minute aufgefrischt.
let clockTimer = null;
function loadAstro() {
  const host = $('astro'), pl = store.data.prefs.place, box = h('div'); clearTimeout(clockTimer);
  const now = new Date(), asp = aspects(skyNow(now)); box.innerHTML = chartSvg(now, pl, asp); host.className = 'astro';
  const svg = box.firstChild; svg.querySelector('title') || svg.prepend(Object.assign(document.createElementNS('http://www.w3.org/2000/svg', 'title'), { textContent: pl ? 'Horoskop des Augenblicks – Aszendent und Häuser für ' + pl.name : 'Horoskop des Augenblicks' }));
  host.replaceChildren(svg, ...(pl ? [] : [h('p', { class: 'small chart-note' }, 'Für Aszendent und Häuser die Standortfreigabe erlauben oder oben beim Wetter einen Ort wählen.')]));
  aspectHover(svg, asp, now);
  const ph = planetHour(now, pl), hourName = k => k === 'su' ? 'Sonnenstunde' : PLANETS[k][1] + 'stunde';
  $('clockTime').textContent = fmtTime(now);
  $('astroInfo').replaceChildren(
    ph ? h('div', { class: 'ph', title: `Planetenstunde: ${PLANETS[ph.k][1]} – ${ph.n}. ${ph.night ? 'Nacht' : 'Tages'}stunde` },
      h('span', { class: 'ph-g' }, PLANETS[ph.k][0] + '\uFE0E'),
      h('span', {}, h('b', {}, hourName(ph.k)), h('small', {}, `${fmtTime(ph.from)} – ${fmtTime(ph.to)}`))) : '');
  renderSky(now);                                                          // Sternenstand im selben Augenblick: gleiche Stände, gleiche Häuser
  clockTimer = setTimeout(() => { if (state.view === 'day' && !document.hidden) loadAstro(); else dayCardsFor = null; }, 60000);
}
// Planetenstunde: Tag und Nacht (Sonnenaufgang bis -untergang und umgekehrt) in je 12 gleiche Stunden,
// Herrscher in chaldäischer Folge, die erste Tagesstunde gehört dem Planeten des Wochentags.
const CHALDEAN = ['sa', 'ju', 'ma', 'su', 've', 'me', 'mo'], DAY_RULER = ['su', 'mo', 'ma', 'me', 'ju', 've', 'sa'];
function planetHour(now, pl) {
  if (!pl) return null;
  const today = startOfDay(now), s = riseSet.sun(today, pl.lat, pl.lon); if (!s.rise || !s.set) return null;
  let start, end, night = true, base = today;
  if (now >= s.rise && now < s.set) { start = s.rise; end = s.set; night = false; }
  else if (now < s.rise) { const y = riseSet.sun(addDays(today, -1), pl.lat, pl.lon); start = y.set; end = s.rise; base = addDays(today, -1); }
  else { const t = riseSet.sun(addDays(today, 1), pl.lat, pl.lon); start = s.set; end = t.rise; }
  if (!start || !end) return null;
  const len = (end - start) / 12, i = Math.max(0, Math.min(11, Math.floor((now - start) / len)));
  const k = CHALDEAN[(CHALDEAN.indexOf(DAY_RULER[base.getDay()]) + i + (night ? 12 : 0)) % 7];
  return { k, n: i + 1, night, from: new Date(+start + i * len), to: new Date(+start + (i + 1) * len) };
}
// Stände des Augenblicks für Astro-Uhr und Sternenstand: selbst berechnet, Mondknoten und Chiron von astro.com (falls geladen).
const skyNow = now => Object.assign({}, state.sky, skyCalc(now));
// Aszendent und MC (ekliptikale Länge) für Zeitpunkt und Ort.
function axes(now, pl) {
  const R = Math.PI / 180, norm = x => ((x % 360) + 360) % 360, d = now.valueOf() / 864e5 - 10957.5;
  const eps = (23.4393 - 3.563e-7 * d) * R, ram = norm(280.46061837 + 360.98564736629 * d + pl.lon) * R;   // Sternzeit am Ort
  return {
    asc: norm(Math.atan2(Math.cos(ram), -(Math.sin(ram) * Math.cos(eps) + Math.tan(pl.lat * R) * Math.sin(eps))) / R),
    mc: norm(Math.atan2(Math.sin(ram), Math.cos(ram) * Math.cos(eps)) / R)
  };
}
// Haus eines Planeten in den gleich großen Häusern der Astro-Uhr; ohne Ort null.
function houseAt(now) {
  const pl = store.data.prefs.place; if (!pl) return () => null;
  const { asc } = axes(now, pl); return p => Math.floor(((p.lon - asc + 360) % 360) / 30) + 1;
}
// Horoskop des Augenblicks – Tierkreis, Planeten und Aspekte, dazu Aszendent, MC und gleich große Häuser
// für den Wetter-Ort (Aszendent links). Ohne Ort steht 0° Widder links, Achsen und Häuser entfallen.
function chartSvg(now, pl, asp) {
  const R = Math.PI / 180, b = skyNow(now), { asc, mc } = pl ? axes(now, pl) : { asc: 0, mc: 0 };
  const pt = (lon, r) => { const a = (180 + lon - asc) * R; return [(160 + r * Math.cos(a)).toFixed(1), (160 - r * Math.sin(a)).toFixed(1)]; };
  const seg = (p, q, cls) => `<line class="${cls}" x1="${p[0]}" y1="${p[1]}" x2="${q[0]}" y2="${q[1]}"/>`, line = (lon, r1, r2, cls) => seg(pt(lon, r1), pt(lon, r2), cls);
  const text = (lon, r, cls, s, title) => { const p = pt(lon, r); return `<text class="${cls}" x="${p[0]}" y="${p[1]}">${title ? `<title>${title}</title>` : ''}${s}</text>`; };
  let s = '<circle class="c-ring" cx="160" cy="160" r="140"/><circle class="c-inner" cx="160" cy="160" r="118"/>';
  for (let i = 0; i < 12; i++) s += `<path class="c-zod" fill="${ZODIAC_COLORS[i]}" d="M${pt(i * 30, 140)} A140 140 0 0 0 ${pt(i * 30 + 30, 140)} L${pt(i * 30 + 30, 118)} A118 118 0 0 1 ${pt(i * 30, 118)} Z"/>`;
  for (let i = 0; i < 12; i++) s += line(i * 30, 118, 140, 'c-line') + text(i * 30 + 15, 129, 'c-sign e' + i % 4, SIGN_GLYPHS[i] + '︎', SIGN_NAMES[i]);
  for (let g = 0; g < 360; g += 5) if (g % 30) s += line(g, 118, g % 10 ? 115.5 : 113.5, 'c-tick');
  if (pl) {
    for (let i = 0; i < 12; i++) s += line(asc + i * 30, 58, 118, i % 6 ? 'c-house' : 'c-axis') + text(asc + i * 30 + 15, 66, 'c-hnum', i + 1);
    s += line(mc, 58, 118, 'c-axis') + line(mc + 180, 58, 118, 'c-axis') + text(asc, 151, 'c-ax', 'AC', 'Aszendent ' + Math.floor(asc % 30) + '° ' + SIGN_NAMES[Math.floor(asc / 30)])
      + text(mc, 151, 'c-ax', 'MC', 'Himmelsmitte ' + Math.floor(mc % 30) + '° ' + SIGN_NAMES[Math.floor(mc / 30)]);
  }
  for (const a of asp) if (a.cls) s += seg(pt(a.a.lon, 58), pt(a.b.lon, 58), 'c-asp ' + a.cls);      // Konjunktionen ohne Linie, sie stehen beim Planeten
  s += '<circle class="c-line" cx="160" cy="160" r="58"/>';
  const ps = Object.keys(PLANETS).filter(k => b[k]).map(k => ({ p: b[k], at: b[k].lon })).sort((x, y) => x.at - y.at);
  for (let n = 0; n < 80; n++) ps.forEach((x, i) => {                                             // eng stehende Planeten auseinanderrücken
    const y = ps[(i + 1) % ps.length], gap = ((y.at - x.at + 540) % 360) - 180; if (y !== x && gap < 12) { x.at -= (12 - gap) / 2; y.at += (12 - gap) / 2; }
  });
  for (const { p, at } of ps) {
    const name = PLANETS[p.key][1] + ' ' + p.deg + '° ' + SIGN_NAMES[p.sign] + (p.retro ? ', rückläufig' : '')
      + asp.filter(a => !a.cls && (a.a.key === p.key || a.b.key === p.key)).map(a => ` · Konjunktion ${PLANETS[(a.a.key === p.key ? a.b : a.a).key][1]} (${orbText(a.orb)})`).join('');
    s += line(p.lon, 118, 112, 'c-mark') + seg(pt(p.lon, 112), pt(at, 108), 'c-mark') + text(at, 99, 'c-pl', PLANETS[p.key][0] + '︎', name) + text(at, 82, 'c-deg' + (p.retro ? ' rx' : ''), p.deg + '°' + (p.retro ? 'r' : ''));
  }
  return `<svg class="chart" viewBox="0 0 320 320" xmlns="http://www.w3.org/2000/svg" role="img" aria-label="Horoskop des Augenblicks">${s}</svg>`;
}

// Aspekte des Augenblicks: Opposition, Quadrat (rot), Trigon, Sextil (blau); Konjunktionen ohne Linie (cls leer).
const CHART_ASPECTS = [[0, 6, '', '☌', 'Konjunktion'], [180, 6, 'hard', '☍', 'Opposition'], [90, 6, 'hard', '□', 'Quadrat'], [120, 6, 'soft', '△', 'Trigon'], [60, 4, 'soft', '⚹', 'Sextil']];
function aspects(b) {
  const main = ['su', 'mo', 'me', 've', 'ma', 'ju', 'sa', 'ur', 'ne', 'pl'];
  return main.flatMap((k, i) => main.slice(i + 1).map(j => {
    const sep = ((b[k].lon - b[j].lon + 540) % 360) - 180, x = CHART_ASPECTS.find(x => Math.abs(Math.abs(sep) - x[0]) <= x[1]);
    return x && { a: b[k], b: b[j], cls: x[2], g: x[3], name: x[4], orb: Math.abs(Math.abs(sep) - x[0]), angle: sep < 0 ? -x[0] : x[0] };
  })).filter(Boolean);
}
const orbText = o => { const m = Math.round(o * 60); return `${Math.floor(m / 60)}°${String(m % 60).padStart(2, '0')}′`; };
// Nächster genauer Zeitpunkt eines Aspekts, vorwärts (dir 1) oder rückwärts (−1): Mond binnen zwei Tagen, sonst binnen 60; sonst null.
function aspectExact(x, now, dir) {
  const moon = x.a.key === 'mo' || x.b.key === 'mo', step = dir * (moon ? 36e5 : 864e5), n = moon ? 48 : 60;
  const off = t => { const l = skyCalc.lons(new Date(t)); return ((l[x.a.key] - l[x.b.key] - x.angle + 900) % 360) - 180; };
  let t0 = now.valueOf(), o0 = off(t0);
  for (let i = 0; i < n; i++) {
    let t1 = t0 + step; const o1 = off(t1);
    if ((o0 < 0) !== (o1 < 0) && Math.abs(o0 - o1) < 90) {
      for (let k = 0; k < 16; k++) { const m = (t0 + t1) / 2; if ((off(m) < 0) === (o0 < 0)) t0 = m; else t1 = m; }
      return new Date(t1);
    }
    t0 = t1; o0 = o1;
  }
  return null;
}
function aspectNote(x, now) {
  const later = skyCalc.lons(new Date(now.valueOf() + 36e5)), sep = ((later[x.a.key] - later[x.b.key] - x.angle + 900) % 360) - 180;
  const closing = Math.abs(sep) < x.orb, t = aspectExact(x, now, closing ? 1 : -1);
  const moon = x.a.key === 'mo' || x.b.key === 'mo';                       // Uhrzeit nur beim Mond, sonst genügt (und stimmt) der Tag
  const when = t && (dayKey(t) === dayKey(now) ? 'heute' : 'am ' + fmtDate(t, { day: 'numeric', month: 'numeric' })) + (moon ? ` gegen ${fmtTime(t)} Uhr` : '');
  return `${orbText(x.orb)} · ` + (closing ? (when ? 'genau ' + when : 'wird enger') : (when ? 'war genau ' + when : 'löst sich'));
}
// Überfahren (oder Antippen) der Aspektlinien: zeigt den Transit. Die Linien sind dünn, deshalb zählt die nächste im Umkreis;
// liegen mehrere fast aufeinander, werden bis zu drei genannt.
function aspectHover(svg, asp, now) {
  let tip = $('aspTip'); if (!tip) document.body.append(tip = h('div', { id: 'aspTip', class: 'asp-tip hidden', role: 'status' }));
  const lines = [...svg.querySelectorAll('.c-asp')], drawn = asp.filter(a => a.cls), notes = new Map(); let shown = '';
  const hide = () => { tip.classList.add('hidden'); shown = ''; lines.forEach(l => l.classList.remove('on')); };
  const dist = (l, p) => {
    const [x1, y1, x2, y2] = ['x1', 'y1', 'x2', 'y2'].map(k => +l.getAttribute(k)), dx = x2 - x1, dy = y2 - y1;
    const f = Math.max(0, Math.min(1, ((p.x - x1) * dx + (p.y - y1) * dy) / (dx * dx + dy * dy || 1))); return Math.hypot(p.x - x1 - f * dx, p.y - y1 - f * dy);
  };
  const move = e => {
    const p = new DOMPoint(e.clientX, e.clientY).matrixTransform(svg.getScreenCTM().inverse());
    const near = lines.map((l, i) => ({ i, d: dist(l, p) })).filter(x => x.d < 6).sort((x, y) => x.d - y.d), hit = near.filter(x => x.d < near[0].d + 1.5).slice(0, 3).map(x => x.i);
    if (!hit.length) return hide();
    if (hit.join() !== shown) {
      shown = hit.join(); lines.forEach((l, i) => l.classList.toggle('on', hit.includes(i)));
      tip.replaceChildren(...hit.map(i => {
        const x = drawn[i]; if (!notes.has(i)) notes.set(i, aspectNote(x, now));
        return h('div', { class: 'asp-row ' + x.cls }, h('b', {}, h('span', { class: 'asp-g' }, sym(PLANETS[x.a.key][0] + x.g + PLANETS[x.b.key][0])), ` ${PLANETS[x.a.key][1]} ${x.name} ${PLANETS[x.b.key][1]}`), h('small', {}, notes.get(i)));
      }));
      tip.classList.remove('hidden');
    }
    const w = tip.offsetWidth, ht = tip.offsetHeight;
    tip.style.left = Math.max(6, Math.min(innerWidth - w - 6, e.clientX + 14)) + 'px'; tip.style.top = (e.clientY + 18 + ht > innerHeight ? e.clientY - ht - 12 : e.clientY + 18) + 'px';
  };
  hide(); svg.addEventListener('pointermove', move); svg.addEventListener('pointerdown', move); svg.addEventListener('pointerleave', hide);
}

/* ---------- Sternenstand (astro.com) ---------- */
const SIGN_CODES = ['ari', 'tau', 'gem', 'can', 'leo', 'vir', 'lib', 'sco', 'sag', 'cap', 'aqu', 'pis'];
const SIGN_NAMES = ['Widder', 'Stier', 'Zwillinge', 'Krebs', 'Löwe', 'Jungfrau', 'Waage', 'Skorpion', 'Schütze', 'Steinbock', 'Wassermann', 'Fische'];
// Tierkreisfarben wie in der Horoskop-Werkstatt (Farbkreis nach Rudolf Steiner): Widder Karminrot … Fische Pfirsichblüt.
const ZODIAC_COLORS = ['#d5163f', '#e8492b', '#f39a12', '#f3d417', '#bfd730', '#3fa650', '#1fb3a6', '#2b6fd6', '#32308f', '#7b3fb3', '#a5307c', '#f2a0b9'];
const SIGN_GLYPHS = ['♈', '♉', '♊', '♋', '♌', '♍', '♎', '♏', '♐', '♑', '♒', '♓'];
const PLANETS = { su: ['☉', 'Sonne'], mo: ['☽', 'Mond'], me: ['☿', 'Merkur'], ve: ['♀', 'Venus'], ma: ['♂', 'Mars'], ju: ['♃', 'Jupiter'], sa: ['♄', 'Saturn'], ur: ['♅', 'Uranus'], ne: ['♆', 'Neptun'], pl: ['♇', 'Pluto'], tn: ['☊', 'Mondknoten'], ch: ['⚷', 'Chiron'] };
const glyph = (g, title) => h('span', { class: 'gl', title }, g + '\uFE0E');
let skyTimer = null;
async function loadSky() {
  clearTimeout(skyTimer);
  skyTimer = setTimeout(() => { if (state.view === 'day' && !document.hidden) loadSky(); else dayCardsFor = null; }, store.remote ? 20 * 6e4 : 6e4);
  renderSky(new Date()); if (!store.remote) return;                        // Handy/Web: alles selbst berechnet
  try {
    const r = await fetch('/api/planeten', { headers: { 'X-MeineWoche': '1' }, cache: 'no-store' });
    if (!r.ok) throw new Error('nicht erreichbar');
    const doc = new DOMParser().parseFromString(await r.text(), 'text/html'), bodies = {};
    doc.querySelectorAll('tr').forEach(tr => {
      const sym = tr.querySelectorAll('i[class^="sym-"]'); if (sym.length < 2 || tr.cells.length < 5) return;
      const key = sym[0].className.slice(4), sign = SIGN_CODES.indexOf(sym[1].className.slice(4, 7)), min = tr.cells[4].textContent;
      if (!PLANETS[key] || sign < 0) return;
      const deg = parseInt(tr.cells[2].textContent, 10);
      bodies[key] = { key, sign, deg, lon: sign * 30 + deg + (parseInt(min, 10) || 0) / 60, retro: /r\s*$/.test(min.trim()) };
    });
    if (!bodies.su || !bodies.mo) throw new Error('unerwartetes Format');
    state.sky = bodies; renderSky(new Date());
  } catch { }                                                              // ohne astro.com fehlen nur Mondknoten und Chiron
}
// Ohne Desktop-Fenster (Handy, Web) werden die Stände selbst berechnet: Bahnelemente und Störungsglieder nach
// Paul Schlyter („Computing planetary positions“), geozentrisch, Tierkreis des Tages. Ohne Mondknoten und Chiron.
const skyCalc = (() => {
  const R = Math.PI / 180, sin = x => Math.sin(x * R), cos = x => Math.cos(x * R), norm = x => ((x % 360) + 360) % 360;
  // Je Körper: Knoten N, Neigung i, Perihel-Argument w, Halbachse a, Exzentrizität e, mittlere Anomalie M – [Wert, Änderung je Tag]
  const EL = {
    su: [[0, 0], [0, 0], [282.9404, 4.70935e-5], [1, 0], [0.016709, -1.151e-9], [356.0470, 0.9856002585]],
    mo: [[125.1228, -0.0529538083], [5.1454, 0], [318.0634, 0.1643573223], [60.2666, 0], [0.054900, 0], [115.3654, 13.0649929509]],
    me: [[48.3313, 3.24587e-5], [7.0047, 5.00e-8], [29.1241, 1.01444e-5], [0.387098, 0], [0.205635, 5.59e-10], [168.6562, 4.0923344368]],
    ve: [[76.6799, 2.46590e-5], [3.3946, 2.75e-8], [54.8910, 1.38374e-5], [0.723330, 0], [0.006773, -1.302e-9], [48.0052, 1.6021302244]],
    ma: [[49.5574, 2.11081e-5], [1.8497, -1.78e-8], [286.5016, 2.92961e-5], [1.523688, 0], [0.093405, 2.516e-9], [18.6021, 0.5240207766]],
    ju: [[100.4542, 2.76854e-5], [1.3030, -1.557e-7], [273.8777, 1.64505e-5], [5.20256, 0], [0.048498, 4.469e-9], [19.8950, 0.0830853001]],
    sa: [[113.6634, 2.38980e-5], [2.4886, -1.081e-7], [339.3939, 2.97661e-5], [9.55475, 0], [0.055546, -9.499e-9], [316.9670, 0.0334442282]],
    ur: [[74.0005, 1.3978e-5], [0.7733, 1.9e-8], [96.6612, 3.0565e-5], [19.18171, -1.55e-8], [0.047318, 7.45e-9], [142.5905, 0.011725806]],
    ne: [[131.7806, 3.0173e-5], [1.7700, -2.55e-7], [272.8461, -6.027e-6], [30.05826, 3.313e-8], [0.008606, 2.15e-9], [260.2471, 0.005995147]]
  };
  const el = (k, d) => { const [N, i, w, a, e, M] = EL[k].map(v => v[0] + v[1] * d); return { N, i, w, a, e, M: norm(M) }; };
  function orbit(o) {                                                        // Kepler-Bahn → ekliptikale Länge, Breite, Abstand
    let E = o.M + o.e / R * sin(o.M) * (1 + o.e * cos(o.M));
    for (let n = 0; n < 8; n++) E -= (E - o.e / R * sin(E) - o.M) / (1 - o.e * cos(E));
    const xv = o.a * (cos(E) - o.e), yv = o.a * Math.sqrt(1 - o.e * o.e) * sin(E), r = Math.hypot(xv, yv), u = Math.atan2(yv, xv) / R + o.w;
    const x = r * (cos(o.N) * cos(u) - sin(o.N) * sin(u) * cos(o.i)), y = r * (sin(o.N) * cos(u) + cos(o.N) * sin(u) * cos(o.i)), z = r * sin(u) * sin(o.i);
    return { lon: norm(Math.atan2(y, x) / R), lat: Math.atan2(z, Math.hypot(x, y)) / R, r };
  }
  function lons(date) {
    const d = date.valueOf() / 864e5 + 2440587.5 - 2451543.5;                // Tage seit 31.12.1999, 0 Uhr UT
    const S = el('su', d), sun = orbit(S), xs = sun.r * cos(sun.lon), ys = sun.r * sin(sun.lon), out = { su: sun.lon };
    const geo = (lon, lat, r) => norm(Math.atan2(r * sin(lon) * cos(lat) + ys, r * cos(lon) * cos(lat) + xs) / R);
    const Mo = el('mo', d), Ms = S.M, Mm = Mo.M, Lm = Mm + Mo.w + Mo.N, D = Lm - (Ms + S.w), F = Lm - Mo.N;
    out.mo = norm(orbit(Mo).lon - 1.274 * sin(Mm - 2 * D) + 0.658 * sin(2 * D) - 0.186 * sin(Ms) - 0.059 * sin(2 * Mm - 2 * D) - 0.057 * sin(Mm - 2 * D + Ms)
      + 0.053 * sin(Mm + 2 * D) + 0.046 * sin(2 * D - Ms) + 0.041 * sin(Mm - Ms) - 0.035 * sin(D) - 0.031 * sin(Mm + Ms) - 0.015 * sin(2 * F - 2 * D) + 0.011 * sin(Mm - 4 * D));
    const Mj = el('ju', d).M, Mt = el('sa', d).M, Mu = el('ur', d).M;        // gegenseitige Störungen von Jupiter, Saturn, Uranus
    const pert = {
      ju: -0.332 * sin(2 * Mj - 5 * Mt - 67.6) - 0.056 * sin(2 * Mj - 2 * Mt + 21) + 0.042 * sin(3 * Mj - 5 * Mt + 21) - 0.036 * sin(Mj - 2 * Mt) + 0.022 * cos(Mj - Mt) + 0.023 * sin(2 * Mj - 3 * Mt + 52) - 0.016 * sin(Mj - 5 * Mt - 69),
      sa: 0.812 * sin(2 * Mj - 5 * Mt - 67.6) - 0.229 * cos(2 * Mj - 4 * Mt - 2) + 0.119 * sin(Mj - 2 * Mt - 3) + 0.046 * sin(2 * Mj - 6 * Mt - 69) + 0.014 * sin(Mj - 3 * Mt + 32),
      ur: 0.040 * sin(Mt - 2 * Mu + 6) + 0.035 * sin(Mt - 3 * Mu + 33) - 0.015 * sin(Mj - Mu + 20)
    };
    for (const k of ['me', 've', 'ma', 'ju', 'sa', 'ur', 'ne']) { const p = orbit(el(k, d)); out[k] = geo(p.lon + (pert[k] || 0), p.lat, p.r); }
    const P = 238.95 + 0.003968789 * d, Sp = 50.03 + 0.033459652 * d;        // Pluto: Näherungsreihe, gültig etwa 1800–2100
    const pl = 238.9508 + 0.00400703 * d - 19.799 * sin(P) + 19.848 * cos(P) + 0.897 * sin(2 * P) - 4.956 * cos(2 * P) + 0.610 * sin(3 * P) + 1.211 * cos(3 * P)
      - 0.341 * sin(4 * P) - 0.190 * cos(4 * P) + 0.128 * sin(5 * P) - 0.034 * cos(5 * P) - 0.038 * sin(6 * P) + 0.031 * cos(6 * P) + 0.020 * sin(Sp - P) - 0.010 * cos(Sp - P);
    const pb = -3.9082 - 5.453 * sin(P) - 14.975 * cos(P) + 3.527 * sin(2 * P) + 1.673 * cos(2 * P) - 1.051 * sin(3 * P) + 0.328 * cos(3 * P)
      + 0.179 * sin(4 * P) - 0.292 * cos(4 * P) + 0.019 * sin(5 * P) + 0.100 * cos(5 * P) - 0.031 * sin(6 * P) - 0.026 * cos(6 * P) + 0.011 * cos(Sp - P);
    out.pl = geo(pl, pb, 40.72 + 6.68 * sin(P) + 6.90 * cos(P) - 1.18 * sin(2 * P) - 0.03 * cos(2 * P) + 0.15 * sin(3 * P) - 0.14 * cos(3 * P));
    return out;
  }
  const calc = date => {
    const a = lons(date), b = lons(new Date(date.valueOf() + 36e5)), bodies = {};
    for (const key of Object.keys(a)) {
      const lon = a[key], sign = Math.floor(lon / 30);
      bodies[key] = { key, sign, deg: Math.floor(lon - sign * 30), lon, retro: key !== 'su' && key !== 'mo' && ((b[key] - lon + 540) % 360) - 180 < 0 };
    }
    return bodies;
  };
  calc.lons = lons;                                                          // reine Längen, für die Himmelsereignisse
  calc.moonLat = date => {                                                   // ekliptikale Breite des Mondes (Finsternisse)
    const d = date.valueOf() / 864e5 + 2440587.5 - 2451543.5, S = el('su', d), Mo = el('mo', d);
    const Mm = Mo.M, Lm = Mm + Mo.w + Mo.N, D = Lm - (S.M + S.w), F = Lm - Mo.N;
    return orbit(Mo).lat - 0.173 * sin(F - 2 * D) - 0.055 * sin(Mm - F - 2 * D) - 0.046 * sin(Mm + F - 2 * D) + 0.033 * sin(F + 2 * D) + 0.017 * sin(2 * Mm + F);
  };
  return calc;
})();

/* ---------- Himmelsereignisse in Symbolsprache (Tag, Woche, Monat) ---------- */
// Aus skyCalc stündlich abgetastet, je Monat einmal berechnet: Mondphasen (● ◑ ○ ◐, Finsternisse ◉ ◎), Zeichenwechsel
// (→), Stillstände (℞ rückläufig, D rechtläufig) und die Hauptaspekte ☌ □ △ ☍ der langsamen Planeten ♃ ♄ ♅ ♆ ♇ (auch mit ♂; mit ☉ ☿ ♀ nur ☌ ☍).
// Der Mondlauf (☽→) gehört nur in die Tagesansicht (minor). Zeiten gelten für den Rechner (Ortszeit), auf wenige Minuten genau.
const astroEv = (() => {
  const H = 36e5, cache = new Map(), SLOW = ['ju', 'sa', 'ur', 'ne', 'pl'], MOVERS = ['su', 'mo', 'me', 've', 'ma', 'ju', 'sa', 'ur', 'ne', 'pl'];
  // Aspektpaare: die langsamen Planeten untereinander (alle Hauptaspekte), Mars mit ihnen (alle), Sonne, Merkur und Venus mit ihnen (nur ☌ und ☍).
  const PAIRS = [];
  SLOW.forEach((A, p) => SLOW.slice(p + 1).forEach(B => PAIRS.push([A, B, null])));
  SLOW.forEach(B => { PAIRS.push(['ma', B, null]); for (const k of ['su', 'me', 've']) PAIRS.push([k, B, [0, 180]]); });
  const sgn = (x, t) => ((x - t + 540) % 360) - 180;                         // Abstand zum Zielwinkel, −180…180
  const dl = (a, b) => ((b - a + 540) % 360) - 180;                          // kürzeste Strecke a → b
  const PHASES = [[0, '●', 'Neumond'], [90, '◑', 'Halbmond, zunehmend'], [180, '○', 'Vollmond'], [270, '◐', 'Halbmond, abnehmend']];
  const ASPECTS = [[0, '☌', 'Konjunktion'], [90, '□', 'Quadrat'], [270, '□', 'Quadrat'], [120, '△', 'Trigon'], [240, '△', 'Trigon'], [180, '☍', 'Opposition']];
  const CARDINAL = { 0: 'Frühlingsanfang', 3: 'Sommeranfang', 6: 'Herbstanfang', 9: 'Winteranfang' };
  const where = lon => { const s = Math.floor(((lon % 360) + 360) % 360 / 30); return `${Math.floor(lon - s * 30)}° ${SIGN_NAMES[s]}`; };
  function compute(y, m) {
    const t0 = new Date(y, m, 1).valueOf(), t1 = new Date(y, m + 1, 1).valueOf(), n = Math.ceil((t1 - t0) / H) + 3, T = [], L = [], out = [];
    for (let i = 0; i < n; i++) { T.push(t0 + (i - 1) * H); L.push(skyCalc.lons(new Date(T[i]))); }
    const add = (t, e) => { if (t >= t0 && t < t1) out.push(Object.assign({ t: new Date(t) }, e)); };
    const at = (i, f, k) => L[i][k] + f * dl(L[i][k], L[i + 1][k]);          // Länge zwischen zwei Abtastpunkten
    for (let i = 0; i < n - 1; i++) {
      const a = L[i], b = L[i + 1];
      // Mondphasen und Finsternisse
      const e0 = (a.mo - a.su + 360) % 360, e1 = (b.mo - b.su + 360) % 360;
      for (const [tg, g, name] of PHASES) {
        const s0 = sgn(e0, tg), s1 = sgn(e1, tg); if (!(s0 < 0 && s1 >= 0)) continue;
        const f = -s0 / (s1 - s0), t = T[i] + f * H, lon = at(i, f, 'mo'), sg = Math.floor(((lon % 360) + 360) % 360 / 30);
        let glyph = g, title = `${name} in ${SIGN_NAMES[sg]}`, cls = '';
        if (tg === 0 && Math.abs(skyCalc.moonLat(new Date(t))) < 1.5) { glyph = '◉'; title = `Sonnenfinsternis bei ${where(lon)}`; cls = 'ecl'; }
        if (tg === 180 && Math.abs(skyCalc.moonLat(new Date(t))) < 1.04) { glyph = '◎'; title = `Mondfinsternis bei ${where(lon)}`; cls = 'ecl'; }
        add(t, { kind: 'phase', g: glyph + SIGN_GLYPHS[sg], title, label: title, cls });
      }
      // Zeichenwechsel
      for (const k of MOVERS) {
        const s0 = Math.floor(a[k] / 30), s1 = Math.floor(b[k] / 30); if (s0 === s1) continue;
        const d = dl(a[k], b[k]), B = (d > 0 ? s1 : s0) * 30, f = -sgn(a[k], B) / d, back = d < 0 && k !== 'mo';
        let title = `${PLANETS[k][1]} tritt in ${SIGN_NAMES[s1]}${back ? ' (rückläufig)' : ''}`;
        if (k === 'su' && CARDINAL[s1] != null) title += ` – ${CARDINAL[s1]}`;
        add(T[i] + f * H, { kind: 'ingress', g: `${PLANETS[k][0]}→${SIGN_GLYPHS[s1]}`, title, label: title, minor: k === 'mo', cls: back ? 'rx' : (k === 'su' && CARDINAL[s1] != null ? 'major' : '') });
      }
      // Stillstände (aus der Stundenbewegung)
      if (i < n - 2) for (const k of MOVERS.slice(2)) {
        const v0 = dl(a[k], b[k]), v1 = dl(b[k], L[i + 2][k]); if (!((v0 < 0) !== (v1 < 0))) continue;
        const f = v0 / (v0 - v1), t = T[i] + (0.5 + f) * H, retro = v1 < 0, lon = at(i, Math.min(1, 0.5 + f), k);
        const title = `${PLANETS[k][1]} wird ${retro ? 'rückläufig' : 'rechtläufig'} bei ${where(lon)}`;
        add(t, { kind: 'station', g: `${PLANETS[k][0]}${retro ? '℞' : 'D'}`, title, label: title, cls: retro ? 'rx' : '' });
      }
      // Hauptaspekte der langsamen Planeten
      for (const [A, Bk, only] of PAIRS) {
        const D0 = (a[A] - a[Bk] + 360) % 360, D1 = (b[A] - b[Bk] + 360) % 360;
        for (const [tg, g, name] of ASPECTS) {
          if (only && !only.includes(tg)) continue;
          const s0 = sgn(D0, tg), s1 = sgn(D1, tg); if (Math.abs(s0) > 5 || Math.abs(s1) > 5 || (s0 < 0) === (s1 < 0)) continue;
          const f = -s0 / (s1 - s0), title = `${PLANETS[A][1]} ${name} ${PLANETS[Bk][1]} bei ${where(at(i, f, A))}`;
          add(T[i] + f * H, { kind: 'aspect', g: `${PLANETS[A][0]}${g}${PLANETS[Bk][0]}`, title, label: title });
        }
      }
    }
    const days = new Map();
    out.sort((x, y) => x.t - y.t).forEach(e => { const k = dayKey(e.t); if (!days.has(k)) days.set(k, []); days.get(k).push(e); });
    return days;
  }
  return d => {
    const key = d.getFullYear() * 12 + d.getMonth();
    if (!cache.has(key)) cache.set(key, compute(d.getFullYear(), d.getMonth()));
    return cache.get(key).get(dayKey(d)) || [];
  };
})();
// Symbole einfarbig erzwingen (sonst zeigt Windows manche als bunte Emoji).
const sym = s => s.replace(/[←-⯿]/g, c => c + '︎');
function astroChip(e, full) {
  return h('span', { class: `ae ae-${e.kind}${e.cls ? ' ' + e.cls : ''}`, title: `${e.title} · ${fmtTime(e.t)} Uhr` },
    h('span', { class: 'ae-g' }, sym(e.g)), full && h('span', { class: 'ae-t' }, fmtTime(e.t)), full && h('span', { class: 'ae-n' }, e.label));
}
// Zeile mit den Ereignissen eines Tages; full = Tagesansicht (mit Uhrzeit, Klartext und Mondlauf).
function skyLine(d, full) {
  const list = astroEv(d).filter(e => full || !e.minor);
  return list.length ? h('div', { class: 'day-sky' + (full ? ' full' : '') }, list.map(e => astroChip(e, full))) : null;
}
const RETRO_KEYS = ['me', 've', 'ma', 'ju', 'sa', 'ur', 'ne', 'pl', 'ch'];
function moonState(b) {
  const elong = (b.mo.lon - b.su.lon + 360) % 360;
  return {
    lit: Math.round((1 - Math.cos(elong * Math.PI / 180)) * 50),
    phase: elong < 8 || elong > 352 ? 'Neumond' : Math.abs(elong - 180) < 8 ? 'Vollmond' : elong < 180 ? 'zunehmend' : 'abnehmend',
    icon: ['🌑', '🌒', '🌓', '🌔', '🌕', '🌖', '🌗', '🌘'][Math.round(elong / 45) % 8]
  };
}
function renderSky(now) {
  const b = skyNow(now), house = houseAt(now), { lit, phase, icon } = moonState(b);
  const pos = p => [h('b', {}, p.deg + '°'), ' ', glyph(SIGN_GLYPHS[p.sign], SIGN_NAMES[p.sign])];
  const row = (p, extra) => h('div', { class: 'sky-row' }, glyph(PLANETS[p.key][0], PLANETS[p.key][1]),
    h('span', { class: 'sky-pos' }, pos(p), ' ', h('span', { class: 'sky-sign' }, SIGN_NAMES[p.sign])),
    house(p) && h('span', { class: 'sky-house', title: 'Haus wie in der Astro-Uhr, vom Aszendenten des Augenblicks aus' }, house(p) + '. Haus'), extra);
  const retro = RETRO_KEYS.map(k => b[k]).filter(p => p && p.retro);
  const host = $('sky'); host.className = 'sky';
  host.replaceChildren(
    row(b.su),
    row(b.mo, h('span', { class: 'sky-moon', title: `Mond ${phase}, ${lit} % beleuchtet` }, icon + ' ' + phase + ' · ' + lit + ' %')),
    h('div', { class: 'sky-retro' }, h('span', { class: 'sky-label' }, 'Rückläufig'), retro.length
      ? retro.map(p => h('span', { class: 'chip', title: `${PLANETS[p.key][1]} rückläufig, ${p.deg}° ${SIGN_NAMES[p.sign]}${house(p) ? `, ${house(p)}. Haus` : ''}` }, glyph(PLANETS[p.key][0])))
      : h('span', { class: 'muted small' }, 'kein Planet')));
  $('skyTime').textContent = fmtTime(now) + ' Uhr';
}

/* ---------- Auf- und Untergang von Sonne und Mond (Formeln nach SunCalc von V. Agafonkin, BSD-Lizenz) ---------- */
const riseSet = (() => {
  const rad = Math.PI / 180, dayMs = 864e5, J1970 = 2440588, J2000 = 2451545, e = rad * 23.4397, J0 = 0.0009;
  const toDays = d => d.valueOf() / dayMs - 0.5 + J1970 - J2000, fromJulian = j => new Date((j + 0.5 - J1970) * dayMs);
  const ra = (l, b) => Math.atan2(Math.sin(l) * Math.cos(e) - Math.tan(b) * Math.sin(e), Math.cos(l));
  const dec = (l, b) => Math.asin(Math.sin(b) * Math.cos(e) + Math.cos(b) * Math.sin(e) * Math.sin(l));
  const alt = (H, phi, d) => Math.asin(Math.sin(phi) * Math.sin(d) + Math.cos(phi) * Math.cos(d) * Math.cos(H));
  const sidereal = (d, lw) => rad * (280.16 + 360.9856235 * d) - lw;
  function sun(day, lat, lng) {
    const lw = rad * -lng, phi = rad * lat, d = toDays(new Date(day.getFullYear(), day.getMonth(), day.getDate(), 12));
    const n = Math.round(d - J0 - lw / (2 * Math.PI)), ds = J0 + lw / (2 * Math.PI) + n, M = rad * (357.5291 + 0.98560028 * ds);
    const Lz = M + rad * (1.9148 * Math.sin(M) + 0.02 * Math.sin(2 * M) + 0.0003 * Math.sin(3 * M)) + rad * 102.9372 + Math.PI, dc = dec(Lz, 0);
    const transit = x => J2000 + x + 0.0053 * Math.sin(M) - 0.0069 * Math.sin(2 * Lz), noon = transit(ds);
    const cosH = (Math.sin(-0.833 * rad) - Math.sin(phi) * Math.sin(dc)) / (Math.cos(phi) * Math.cos(dc));
    if (Math.abs(cosH) > 1) return { rise: null, set: null };
    const set = transit(J0 + (Math.acos(cosH) + lw) / (2 * Math.PI) + n);
    return { rise: fromJulian(noon - (set - noon)), set: fromJulian(set) };
  }
  function moonAlt(date, lat, lng) {
    const lw = rad * -lng, phi = rad * lat, d = toDays(date);
    const Lm = rad * (218.316 + 13.176396 * d), M = rad * (134.963 + 13.064993 * d), F = rad * (93.272 + 13.229350 * d);
    const l = Lm + rad * 6.289 * Math.sin(M), b = rad * 5.128 * Math.sin(F), H = sidereal(d, lw) - ra(l, b);
    let h = alt(H, phi, dec(l, b)); const hr = Math.max(h, 0);
    return h + 0.0002967 / Math.tan(hr + 0.00312536 / (hr + 0.08901179));
  }
  function moon(day, lat, lng) {
    const t = new Date(day.getFullYear(), day.getMonth(), day.getDate()), at = hrs => new Date(t.valueOf() + hrs * 36e5), hc = 0.133 * rad;
    let h0 = moonAlt(t, lat, lng) - hc, rise = null, set = null;
    for (let i = 1; i <= 24; i += 2) {
      const h1 = moonAlt(at(i), lat, lng) - hc, h2 = moonAlt(at(i + 1), lat, lng) - hc;
      const a = (h0 + h2) / 2 - h1, b = (h2 - h0) / 2, xe = -b / (2 * a), ye = (a * xe + b) * xe + h1, disc = b * b - 4 * a * h1;
      let roots = 0, x1 = 0, x2 = 0;
      if (disc >= 0) { const dx = Math.sqrt(disc) / (Math.abs(a) * 2); x1 = xe - dx; x2 = xe + dx; if (Math.abs(x1) <= 1) roots++; if (Math.abs(x2) <= 1) roots++; if (x1 < -1) x1 = x2; }
      if (roots === 1) { if (h0 < 0) rise = i + x1; else set = i + x1; }
      else if (roots === 2) { rise = i + (ye < 0 ? x2 : x1); set = i + (ye < 0 ? x1 : x2); }
      if (rise != null && set != null) break;
      h0 = h2;
    }
    return { rise: rise != null ? at(rise) : null, set: set != null ? at(set) : null };
  }
  return { sun, moon };
})();
function riseSetHtml(day) {
  const pl = store.data.prefs.place; if (!pl) return '';
  const s = riseSet.sun(day, pl.lat, pl.lon), m = riseSet.moon(day, pl.lat, pl.lon), t = x => x ? fmtTime(x) : '–';
  return `<p><b>Sonne</b> Aufgang ${t(s.rise)} · Untergang ${t(s.set)}<br /><b>Mond</b> Aufgang ${t(m.rise)} · Untergang ${t(m.set)}<br /><span style="color:#777777;font-size:9pt">${esc(pl.name)}</span></p>`;
}
// Sternenstand als Text für die Tagebuch-Seite (gleiche Angaben wie in der Karte).
function skyHtml(now) {
  const b = skyNow(now), house = houseAt(now), { lit, phase, icon } = moonState(b);
  // Symbole wie in der Karte; die Schriftangabe hält sie in OneNote einfarbig (sonst erscheinen sie als bunte Emoji).
  const sym = g => `<span style="font-family:'Segoe UI Symbol'">${g}︎</span>`, pg = p => sym(PLANETS[p.key][0]);
  const pos = p => `<b>${p.deg}°</b> ${sym(SIGN_GLYPHS[p.sign])}`, place = p => `${pg(p)} ${pos(p)} ${SIGN_NAMES[p.sign]}${house(p) ? ` · ${house(p)}. Haus` : ''}`;
  const retro = RETRO_KEYS.map(k => b[k]).filter(p => p && p.retro);
  const lines = [
    place(b.su),
    `${place(b.mo)} · ${icon} ${phase}, ${lit} %`,
    `<b>℞</b> ` + (retro.length ? retro.map(p => `${pg(p)} ${pos(p)}`).join(' · ') : 'kein Planet rückläufig')
  ];
  return `<p>${lines.join('<br />')}</p>`;
}

/* ---------- Wetter (Open-Meteo) ---------- */
function wmo(c) {
  return c === 0 ? ['☀️', 'Klar'] : c <= 2 ? ['🌤️', 'Heiter'] : c === 3 ? ['☁️', 'Bedeckt'] : c <= 48 ? ['🌫️', 'Nebel'] : c <= 57 ? ['🌦️', 'Nieselregen'] : c <= 67 ? ['🌧️', 'Regen']
    : c <= 77 ? ['🌨️', 'Schnee'] : c <= 82 ? ['🌦️', 'Regenschauer'] : c <= 86 ? ['🌨️', 'Schneeschauer'] : ['⛈️', 'Gewitter'];
}
let weatherTimer = null;
async function loadWeather() {
  const el = $('weather'), pl = store.data.prefs.place; clearTimeout(weatherTimer);
  if (!pl) { el.replaceChildren('Wetter: Ort wählen'); el.title = 'Klicken, um den Ort festzulegen (oder Standortfreigabe erlauben)'; return; }
  weatherTimer = setTimeout(loadWeather, 30 * 6e4);
  try {
    const r = await fetch(`https://api.open-meteo.com/v1/forecast?latitude=${pl.lat}&longitude=${pl.lon}&current=temperature_2m,weather_code,wind_speed_10m&daily=temperature_2m_max,temperature_2m_min,precipitation_probability_max&timezone=auto&forecast_days=1`);
    if (!r.ok) throw new Error('nicht erreichbar');
    const j = await r.json(), [icon, text] = wmo(j.current.weather_code), d = j.daily;
    el.replaceChildren(h('span', { class: 'wx-icon' }, icon), h('b', {}, Math.round(j.current.temperature_2m) + '°'),
      h('span', { class: 'wx-range' }, `${Math.round(d.temperature_2m_min[0])}° / ${Math.round(d.temperature_2m_max[0])}°`), h('span', { class: 'wx-place' }, pl.name));
    el.title = `${text} in ${pl.name}\nHeute ${Math.round(d.temperature_2m_min[0])}° bis ${Math.round(d.temperature_2m_max[0])}° · Regenrisiko ${d.precipitation_probability_max[0] ?? '–'} % · Wind ${Math.round(j.current.wind_speed_10m)} km/h\nKlicken, um den Ort zu ändern`;
  } catch { el.replaceChildren('Wetter nicht verfügbar'); el.title = 'Klicken, um den Ort zu ändern'; }
}
async function chooseWeatherPlace() {
  const pr = store.data.prefs, q = prompt('Ort für Wetter und Astro-Uhr.\nLeer lassen = aktueller Standort (GPS).', pr.placeGps === false ? pr.place?.name || '' : '');
  if (q === null) return;
  if (!q.trim()) { pr.placeGps = true; store.save(); if (!await locate(0)) status('Der Standort ist nicht verfügbar – Standortfreigabe prüfen.', 'error'); return; }
  try {
    const j = await (await fetch(`https://geocoding-api.open-meteo.com/v1/search?name=${encodeURIComponent(q.trim())}&count=1&language=de`)).json(), g = j.results && j.results[0];
    if (!g) return status(`Der Ort „${q.trim()}“ wurde nicht gefunden.`, 'error');
    pr.placeGps = false; pr.place = { name: g.name, lat: g.latitude, lon: g.longitude }; store.save(); placeChanged();
  } catch { status('Die Ortssuche ist gerade nicht erreichbar.', 'error'); }
}
// Aktueller Standort per GPS für Wetter, Astro-Uhr und Tagebuch. prefs.placeGps === false heißt: fester Ort gewählt.
// Der Ortsname kommt von BigDataCloud (kostenlose Rückwärtssuche ohne Schlüssel); ohne Antwort „Aktueller Standort“.
function placeChanged() { loadWeather(); if (state.view === 'day') { if (store.remote) loadAstro(); else renderSky(new Date()); } }
function geoPosition(maxAge) {
  return new Promise((res, rej) => {
    if (!navigator.geolocation) return rej(new Error('Kein Standortdienst'));
    navigator.geolocation.getCurrentPosition(p => res(p.coords), rej, { enableHighAccuracy: false, timeout: 15000, maximumAge: maxAge ?? 10 * 6e4 });
  });
}
async function placeName(lat, lon) {
  try {
    const j = await (await fetch(`https://api.bigdatacloud.net/data/reverse-geocode-client?latitude=${lat}&longitude=${lon}&localityLanguage=de`)).json();
    return j.city || j.locality || j.principalSubdivision || '';
  } catch { return ''; }
}
let locating = null;
function locate(maxAge) {   // aktueller Ort oder null (kein GPS, abgelehnt, fester Ort)
  if (store.data.prefs.placeGps === false) return Promise.resolve(null);
  return locating || (locating = (async () => {
    try {
      const c = await geoPosition(maxAge), lat = +c.latitude.toFixed(4), lon = +c.longitude.toFixed(4), old = store.data.prefs.place;
      if (old && old.gps && Math.hypot(lat - old.lat, (lon - old.lon) * Math.cos(lat * Math.PI / 180)) * 111 < 1) return old;   // unter 1 km: alles bleibt
      const name = await placeName(lat, lon) || 'Aktueller Standort';
      store.data.prefs.place = { name, lat, lon, gps: true }; store.save(); placeChanged();
      return store.data.prefs.place;
    } catch { return null; } finally { setTimeout(() => { locating = null; }, 0); }
  })());
}

/* ---------- Demo ---------- */
function demoEvents(start, end) {
  const out = [], utc = d => ({ dateTime: d.toISOString().slice(0, -1), timeZone: 'UTC' });
  const mk = (d, hh, mm, dur, subject, cat, loc) => { const s = new Date(d); s.setHours(hh, mm); out.push({ id: `demo-${dayKey(d)}-${hh}${mm}`, subject, start: utc(s), end: utc(new Date(+s + dur * 6e4)), location: { displayName: loc || '' }, categories: cat ? [cat] : [] }); };
  for (let d = new Date(start); d < end; d = addDays(d, 1)) {
    const wd = (d.getDay() + 6) % 7, wk = isoWeek(d);
    if (wd === 0) mk(d, 9, 0, 45, 'Wochenplanung', 'Planung');
    if (wd === 1) { mk(d, 10, 15, 90, 'Seminar Bildungsphilosophie', 'Seminar', 'Raum 2.14'); mk(d, 14, 0, 60, 'Sprechstunde', null, 'Büro'); }
    if (wd === 2 && wk % 2) mk(d, 16, 0, 120, 'Kolloquium', 'Vortrag', 'Hörsaal B');
    if (wd === 3) { mk(d, 8, 30, 90, 'Vorlesung', 'Seminar', 'Hörsaal A'); mk(d, 11, 0, 30, 'Abstimmung Projekt', 'Planung'); mk(d, 13, 0, 60, 'Mittag mit Kolleg:innen'); mk(d, 15, 0, 90, 'Schreibzeit', 'Schreiben'); }
    if (wd === 4 && wk % 3 === 0) mk(d, 14, 0, 90, 'Vortrag vorbereiten', 'Vortrag');
    if (wd === 5 && wk % 4 === 0) out.push({ id: 'demo-ad-' + dayKey(d), subject: 'Tagung', isAllDay: true, start: { dateTime: dayKey(d) + 'T00:00:00', timeZone: 'UTC' }, end: { dateTime: dayKey(addDays(d, 2)) + 'T00:00:00', timeZone: 'UTC' }, location: { displayName: 'Berlin' }, categories: ['Vortrag'] });
  }
  return out;
}
function demo() {
  state.demo = true; state.cache.clear();
  state.categoryMap = { Seminar: '#0078d7', Vortrag: '#8764b8', Planung: '#038387', Schreiben: '#ca5010' };
  const due = n => ({ dateTime: addDays(startOfDay(new Date()), n).toISOString().slice(0, -1), timeZone: 'UTC' });
  state.lists = [{ id: 'demo', displayName: 'Aufgaben' }];
  state.tasks = [{ id: 'd1', title: 'Literatur sichten', dueDateTime: due(0) }, { id: 'd2', title: 'Folien überarbeiten', dueDateTime: due(2) }, { id: 'd3', title: 'Gutachten abschicken', dueDateTime: due(-1) }, { id: 'd4', title: 'Reisekosten einreichen', dueDateTime: due(9) }, { id: 'd5', title: 'Lektüreliste ergänzen' }].map(t => ({ ...t, listId: 'demo', listName: 'Aufgaben' }));
  $('addTaskBtn').disabled = false;
  tbReset(); tbLoad(false);
  navigate(); status('Demomodus – es werden keine Kontodaten verwendet.'); tbSharePending();
}

/* ---------- Rücksprung aus OneNote (…?eventId=… oder …?week=…) ---------- */
window.mwActivate = async p => {
  try {
    if (p.note) { if (!tb.loaded) await tbLoad(false); if (tb.index.items[p.note]) tbRead(p.note); else status('Die Notiz zur Aufgabe wurde nicht gefunden.', 'error'); }
    if (p.week) { state.anchor = parseDay(p.week); state.view = 'week'; navigate(); }
    if (p.eventId && state.account) {
      const e = await graph(`/me/events/${encodeURIComponent(p.eventId)}?$select=id,subject,start,end,isAllDay,location,categories,type,isOrganizer`);
      state.anchor = startOfDay(evStart(e)); render(); await loadEvents(); selectEvent(e, false);
    }
  } catch (e) { status('Der Termin aus OneNote wurde nicht gefunden.', 'error'); }
};
async function handDeepLinkToWindow(p) {
  // Im Browser geöffnet, während das Desktop-Fenster läuft: dorthin übergeben.
  if (HOST || !store.remote) return false;
  try {
    const r = await fetch('/api/activate', { method: 'POST', headers: { 'X-MeineWoche': '1', 'Content-Type': 'application/json' }, body: JSON.stringify(p) });
    if (!r.ok) return false;
    document.body.replaceChildren(h('div', { class: 'handoff' }, h('h1', {}, 'Wilfrieds Journal'), h('p', {}, 'Im Fenster „Wilfrieds Journal“ geöffnet. Dieser Tab kann geschlossen werden.')));
    window.close(); // Ein frisch von OneNote geöffneter Tab darf sich selbst schließen.
    return true;
  } catch { return false; }
}

/* ---------- Start ---------- */
function bind() {
  $('loginBtn').onclick = login; $('refreshBtn').onclick = refresh; $('demoBtn').onclick = demo;
  $('prevBtn').onclick = () => shift(-1); $('nextBtn').onclick = () => shift(1); $('todayBtn').onclick = goToday;
  $('viewDayBtn').onclick = () => setView('day'); $('diaryBtn').onclick = diaryPage;
  $('weather').onclick = chooseWeatherPlace;
  $('astroOpenBtn').onclick = () => openApp('horoskop');
  $('viewWeekBtn').onclick = () => setView('week'); $('viewMonthBtn').onclick = () => setView('month');
  $('taskForm').addEventListener('submit', addTask);
  $('eventForm').addEventListener('submit', saveEventDialog);
  $('evCancelBtn').onclick = () => $('eventDlg').close();
  $('evDeleteBtn').onclick = () => deleteEvent(dlg.editing);
  $('modeEventBtn').onclick = () => setDlgMode('event'); $('modeTaskBtn').onclick = () => setDlgMode('task');
  $('evAllDay').onchange = () => { $('eventForm').dataset.allday = $('evAllDay').checked; };
  $('evStartDate').onchange = dlgStartChanged; $('evStartTime').onchange = dlgStartChanged;
  $('editEventBtn').onclick = () => { const e = selectedEvent(); if (e) openEventDialog({ event: e }); };
  $('deleteEventBtn').onclick = () => deleteEvent(selectedEvent());
  $('createPageBtn').onclick = createPageForEvent; $('weekPageBtn').onclick = weekPage;
  $('openPageBtn').onclick = async () => { const l = store.data.links[state.selectedId]; if (l) await openEventNote(selectedEvent(), l); };
  $('focus').addEventListener('input', focusChanged);
  $('openOutlookBtn').onclick = () => openApp('outlook'); $('openOneNoteBtn').onclick = () => openApp('onenote');
  $('status').onclick = () => status('');
  tbBind();
  document.addEventListener('keydown', e => {
    if (e.ctrlKey || e.altKey || e.metaKey || $('eventDlg').open || $('jrDlg').open || tb.open || /^(INPUT|TEXTAREA|SELECT)$/.test(e.target.tagName)) return;
    const k = e.key.toLowerCase();
    if (e.key === 'ArrowLeft') shift(-1); else if (e.key === 'ArrowRight') shift(1);
    else if (k === 'h') goToday(); else if (k === 't') setView('day'); else if (k === 'w') setView('week'); else if (k === 'm') setView('month');
    else return;
    e.preventDefault();
  });
  let rt; window.addEventListener('resize', () => { clearTimeout(rt); rt = setTimeout(() => { if (state.view === 'month') render(); }, 120); });
  window.addEventListener('focus', () => { if (state.account && Date.now() - lastRefresh > 15 * 6e4) { lastRefresh = Date.now(); refresh(); } });
  // Tageswechsel: „Heute“-Markierung aktuell halten
  setInterval(() => { if (dayKey(new Date()) !== shownDay) { shownDay = dayKey(new Date()); render(); } }, 6e4);
}
let lastRefresh = Date.now(), shownDay = dayKey(new Date());

async function init() {
  bind();
  await store.init();
  document.body.classList.toggle('web', !store.remote);   // ohne Desktop-Programm (Handy, Web): Astro-Uhr und Seelenkalender ausblenden
  document.body.classList.toggle('phone', MOBILE);        // Handy: nur Tagesansicht als Liste
  document.body.classList.toggle('quick', QUICK);         // Notizfenster: nur der Editor
  // Handy/Web: Oberfläche für den Start ohne Netz bereithalten (sw.js); im Windows-Fenster nicht nötig
  if ('serviceWorker' in navigator && !HOST && location.protocol === 'https:') navigator.serviceWorker.register('sw.js').catch(() => { });
  loadWeather(); locate();
  document.addEventListener('visibilitychange', () => { if (!document.hidden) locate(); });
  const q = new URLSearchParams(location.search), deep = { eventId: q.get('eventId'), week: q.get('week'), note: q.get('note') };
  tbShareTake(q);   // aus anderen Apps geteilter Text (Android „Teilen“) wird zur neuen Notiz
  if ((deep.eventId || deep.week || deep.note) && await handDeepLinkToWindow(deep)) return;
  if (deep.week) { state.anchor = parseDay(deep.week); state.view = 'week'; }
  render();
  if (!C || !C.clientId || C.clientId.includes('HIER-')) return status('Zuerst in config.js die Client-ID eintragen.', 'error');
  if (!window.msal) return status('Die Microsoft-Anmeldebibliothek konnte nicht geladen werden (keine Internetverbindung?).', 'error');
  msalApp = new msal.PublicClientApplication({ auth: { clientId: C.clientId, authority: 'https://login.microsoftonline.com/consumers', redirectUri: C.redirectUri }, cache: { cacheLocation: 'localStorage' } });
  if (MOBILE) { try { await msalApp.handleRedirectPromise(); } catch (e) { status('Anmeldung fehlgeschlagen: ' + errText(e), 'error'); } }
  const cached = msalApp.getAllAccounts();
  if (QUICK) { $('quickBar').append($('status')); if (cached.length) { state.account = cached[0]; setSignedIn(true); tbQuickStart(); } else status('Bitte zuerst im Journal-Fenster mit Microsoft anmelden.', 'busy'); return; }
  if (cached.length) { state.account = cached[0]; setSignedIn(true); tbResume(); tbSharePending(); await refresh(); tbInboxCheck(); if (deep.eventId) window.mwActivate({ eventId: deep.eventId }); if (deep.note) window.mwActivate({ note: deep.note }); }
  else status('Bitte mit Microsoft anmelden.', 'busy');
}
init();
