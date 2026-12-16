'use strict';
/* Wilfrieds Journal – Tagebuch: Einträge, Notizen und Bilder als Einzelobjekte im OneDrive-App-Ordner
   Ablage (OneDrive › Apps › <Name der App> › tagebuch):
     index.json            Verzeichnis aller Objekte (Datum, Titel, Auszug, Tags, Bild-Kennungen) – für die schnelle Zeitleiste
     objekte/<id>.json     ein Objekt mit vollem Text
     bilder/<id>.jpg       Bild (höchstens 2000 px), bilder/<id>-k.jpg Vorschaubild (480 px)
   Wird vor app.js geladen und benutzt dessen Hilfsfunktionen (h, $, esc, token, state, status …) erst zur Laufzeit. */

const TB_SCOPES = ['Files.ReadWrite.AppFolder'];
const TB_BASE = '/me/drive/special/approot:/tagebuch/';
const TB_KIND = { eintrag: 'Eintrag', notiz: 'Notiz' };
const TB_DRAFT = 'mw-tb-draft';

const tb = {
  open: false, jrPushed: false, dlgPushed: false,
  index: { v: 1, items: {} }, etag: null, loaded: false, loadingP: null,
  filter: { kind: '', tag: '', q: '', day: '', period: '' }, layout: 'liste', month: null, shown: 40,
  urls: new Map(), objs: new Map(), ed: null, demo: null, rec: null,
  ft: new Map(), ftQ: '', ftHits: new Map(), ftState: null   // Volltext: Texte, Treffer mit Ausschnitt, Fortschritt
};

/* ---------- Zwischenspeicher im Browser (IndexedDB): Verzeichnis, Objekte, Bilder ---------- */
const tbDb = (() => {
  let p = null;
  const open = () => p || (p = new Promise((res, rej) => {
    const r = indexedDB.open('mw-tagebuch', 1);
    r.onupgradeneeded = () => r.result.createObjectStore('kv');
    r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error);
  }));
  const run = async (mode, fn) => {
    const db = await open();
    return new Promise((res, rej) => { const t = db.transaction('kv', mode), q = fn(t.objectStore('kv')); t.oncomplete = () => res(q.result); t.onerror = () => rej(t.error); });
  };
  return {
    get: k => run('readonly', s => s.get(k)).catch(() => undefined),
    set: (k, v) => run('readwrite', s => s.put(v, k)).catch(() => { }),
    del: k => run('readwrite', s => s.delete(k)).catch(() => { })
  };
})();
const tbKey = k => (state.account ? state.account.homeAccountId : 'x') + '|' + k;

/* ---------- OneDrive (Microsoft Graph, App-Ordner) ---------- */
async function tbFetch(url, opt = {}) {
  const t = await token(TB_SCOPES);
  return fetch(url.startsWith('http') ? url : G + url, { ...opt, headers: { Authorization: 'Bearer ' + t, ...(opt.headers || {}) } });
}
async function tbFail(r) {
  const e = new Error(`${r.status}: ${await r.text()}`);
  e.conflict = r.status === 409 || r.status === 412; return e;
}
const tbDrive = {
  async meta(p) {
    const r = await tbFetch(TB_BASE + p);
    if (r.status === 404) return null;
    if (!r.ok) throw await tbFail(r);
    return r.json();
  },
  async blob(p) {
    const m = await this.meta(p); if (!m) return null;
    const url = m['@microsoft.graph.downloadUrl'];
    let r = url ? await fetch(url).catch(() => null) : null;
    if (!r || !r.ok) r = await tbFetch(TB_BASE + p + ':/content');
    if (!r.ok) throw await tbFail(r);
    return { blob: await r.blob(), etag: m.eTag };
  },
  async put(p, body, type, o = {}) {
    const headers = { 'Content-Type': type }; if (o.etag) headers['If-Match'] = o.etag;
    const r = await tbFetch(TB_BASE + p + ':/content' + (o.create ? '?@microsoft.graph.conflictBehavior=fail' : ''), { method: 'PUT', headers, body });
    if (!r.ok) throw await tbFail(r);
    return (await r.json()).eTag;
  },
  async del(p) {
    const r = await tbFetch(TB_BASE + p, { method: 'DELETE' });   // landet im Papierkorb von OneDrive
    if (!r.ok && r.status !== 404) throw await tbFail(r);
  }
};

/* Speicher: OneDrive oder (im Demomodus) nur im Arbeitsspeicher */
const tbStore = {
  async loadIndex() {
    if (state.demo) return { index: tbDemo().index, etag: null };
    const r = await tbDrive.blob('index.json');
    if (!r) return { index: { v: 1, items: {} }, etag: null };
    let j = null; try { j = JSON.parse(await r.blob.text()); } catch { }
    return { index: { v: 1, items: (j && j.items) || {} }, etag: r.etag };
  },
  async saveIndex(index, etag) {
    if (state.demo) { tbDemo().index = index; return null; }
    return tbDrive.put('index.json', JSON.stringify(index), 'application/json', etag ? { etag } : { create: true });
  },
  async loadObj(id) {
    if (state.demo) return structuredClone(tbDemo().objs[id]);
    const r = await tbDrive.blob(`objekte/${id}.json`);
    if (!r) throw new Error('Das Objekt wurde in OneDrive nicht gefunden.');
    return JSON.parse(await r.blob.text());
  },
  async saveObj(o) {
    if (state.demo) { tbDemo().objs[o.id] = structuredClone(o); return; }
    await tbDrive.put(`objekte/${o.id}.json`, JSON.stringify(o, null, 1), 'application/json');
  },
  async delObj(id) { if (state.demo) { delete tbDemo().objs[id]; return; } await tbDrive.del(`objekte/${id}.json`); },
  async loadImg(name) {
    if (state.demo) return tbDemo().imgs[name.replace('-k.jpg', '.jpg')] || null;
    const r = await tbDrive.blob('bilder/' + name); return r && r.blob;
  },
  async saveImg(name, blob) { if (state.demo) { if (!name.endsWith('-k.jpg')) tbDemo().imgs[name] = Promise.resolve(blob); return; } await tbDrive.put('bilder/' + name, blob, 'image/jpeg'); },
  async delImg(name) { if (state.demo) return; await tbDrive.del('bilder/' + name); }
};

/* ---------- Ohne Netz schreiben: Postausgang auf dem Gerät, wird übertragen, sobald wieder Verbindung besteht ---------- */
const tbOnline = () => navigator.onLine && !tb.forceOffline;
const tbOffline = e => !tbOnline() || (!!e && /no_network|networkerror|network error|failed to fetch|load failed|post_request_failed|endpoints_resolution|timed_out/i.test(String((e && (e.errorCode || e.message)) || e)));
const tbMem = { box: [], imgs: new Map() };   // im Demomodus statt IndexedDB
const tbOut = {
  async get() { return state.demo ? tbMem.box.slice() : (await tbDb.get(tbKey('outbox'))) || []; },
  async set(box) { if (state.demo) tbMem.box = box.slice(); else await tbDb.set(tbKey('outbox'), box); },
  async putImg(name, blob) { if (state.demo) tbMem.imgs.set(name, blob); else await tbDb.set(tbKey('img:' + name), blob); },
  async getImg(name) { return state.demo ? tbMem.imgs.get(name) : tbDb.get(tbKey('img:' + name)); }
};
async function tbQueueSave(obj, ed) {
  const fresh = ed.imgs.filter(i => i.fresh);
  for (const i of fresh) {
    await tbOut.putImg(i.id + '.jpg', i.full); await tbOut.putImg(i.id + '-k.jpg', i.thumb);
    tb.urls.set(i.id + '-k.jpg', Promise.resolve(i.url)); i.fresh = false; i.full = i.thumb = null;
  }
  const box = await tbOut.get(), prev = box.find(x => x.obj.id === obj.id);
  const imgs = [...new Set([...(prev ? prev.imgs : []), ...fresh.map(i => i.id)])].filter(id => obj.images.some(x => x.id === id));
  await tbOut.set([...box.filter(x => x.obj.id !== obj.id), { obj, imgs, removed: [...(prev ? prev.removed : []), ...ed.removed] }]);
  tb.objs.set(obj.id, obj); if (!state.demo) await tbDb.set(tbKey('obj:' + obj.id), obj);
  tb.index.items[obj.id] = { ...tbMeta(obj), pending: true };
  if (!state.demo) tbDb.set(tbKey('index'), { index: tb.index, etag: tb.etag });
}
async function tbAddPending() {   // wartende Objekte im Verzeichnis anzeigen (nach dem Laden aus OneDrive)
  for (const e of await tbOut.get()) tb.index.items[e.obj.id] = { ...tbMeta(e.obj), pending: true };
}
async function tbUploadImgs(ids) {
  for (const id of ids) for (const suf of ['.jpg', '-k.jpg']) { const b = await tbOut.getImg(id + suf); if (b) await tbStore.saveImg(id + suf, b); }
}
let tbFlushing = null;
function tbFlush() {
  if ((!state.account && !state.demo) || !tbOnline()) return Promise.resolve(0);
  return tbFlushing || (tbFlushing = (async () => {
    const box = await tbOut.get(); let n = 0, tasks = 0;
    while (box.length) {
      const e = box[0], o = e.obj;
      try {
        const tk = await tbTasksFromText(o.text, o.date);
        if (tk.n) { o.text = tk.text; tasks += tk.n; await tbOut.set(box); }
        if (tk.err) throw tk.err;
        await tbUploadImgs(e.imgs); e.imgs = []; await tbOut.set(box);
        await tbStore.saveObj(o); tb.objs.set(o.id, o); if (!state.demo) tbDb.set(tbKey('obj:' + o.id), o);
        await tbPushIndex([tbMeta(o)]);
        for (const id of e.removed) { tbStore.delImg(id + '.jpg').catch(() => { }); tbStore.delImg(id + '-k.jpg').catch(() => { }); }
        box.shift(); await tbOut.set(box); n++;
      } catch (err) {
        await tbOut.set(box);
        if (!tbOffline(err)) status('Ohne Netz Geschriebenes konnte nicht übertragen werden: ' + errText(err), 'error');
        break;
      }
    }
    if (n) {
      tbRefreshViews();
      status((n === 1 ? 'Ein ohne Netz geschriebener Eintrag ist jetzt in OneDrive.' : `${n} ohne Netz geschriebene Einträge sind jetzt in OneDrive.`) + (tasks ? ` ${tasks} Aufgabe(n) in To Do angelegt.` : ''));
    }
    return n;
  })().finally(() => { tbFlushing = null; }));
}

/* ---------- Verzeichnis laden und speichern (mit Abgleich, falls ein anderes Gerät gleichzeitig schreibt) ---------- */
function tbMerge(a, b) {
  const items = { ...a.items };
  for (const [id, m] of Object.entries(b.items || {})) if (!items[id] || (m.updated || '') > (items[id].updated || '')) items[id] = m;
  return { v: 1, items };
}
async function tbPushIndex(metas) {
  for (let i = 0; i < 4; i++) {
    const ids = new Set(metas.map(m => m.id)), pend = Object.values(tb.index.items).filter(m => m.pending && !ids.has(m.id));
    const next = { v: 1, items: Object.fromEntries(Object.entries(tb.index.items).filter(([, m]) => !m.pending)) };
    metas.forEach(m => { next.items[m.id] = m; });
    try {
      const et = await tbStore.saveIndex(next, tb.etag);
      tb.index = { v: 1, items: { ...next.items } }; pend.forEach(m => { tb.index.items[m.id] = m; }); tb.etag = et;
      if (!state.demo) tbDb.set(tbKey('index'), { index: tb.index, etag: et });
      return;
    } catch (e) {
      if (!e.conflict) throw e;
      const r = await tbStore.loadIndex();
      tb.index = tbMerge(r.index, tb.index); tb.etag = r.etag; tb.loaded = true;
    }
  }
  throw new Error('Das Verzeichnis wurde gerade auf einem anderen Gerät geändert – bitte noch einmal speichern.');
}
async function tbLoad(interactive) {
  if (state.demo) { if (!tb.loaded) { tb.index = tbDemo().index; tb.loaded = true; } await tbAddPending(); tbRefreshViews(); tbFlush(); return; }
  if (!state.account || !msalApp) return;
  if (tb.loadingP) { await tb.loadingP; if (!interactive || tb.loaded) return; }
  tb.loadingP = (async () => {
    if (!tb.loaded) {
      const c = await tbDb.get(tbKey('index'));
      if (c && !tb.loaded) { tb.index = c.index; tb.etag = c.etag; tbRefreshViews(); }
    }
    if (!interactive) {   // beim Start nicht nach der Berechtigung fragen
      try { await msalApp.acquireTokenSilent({ scopes: TB_SCOPES, account: state.account }); } catch { return; }
    }
    try {
      const r = await tbStore.loadIndex();
      tb.index = r.index; tb.etag = r.etag; tb.loaded = true;
      await tbAddPending();
      tbDb.set(tbKey('index'), { index: tb.index, etag: r.etag });
      tbRefreshViews(); tbFlush();
    } catch (e) { if (interactive) status('Tagebuch konnte nicht geladen werden: ' + errText(e), 'error'); }
  })().finally(() => { tb.loadingP = null; });
  return tb.loadingP;
}
function tbReset() {
  tb.index = { v: 1, items: {} }; tb.etag = null; tb.loaded = false; tb.demo = null; tbMem.box = []; tbMem.imgs.clear(); tb.objs.clear(); tb.ft.clear(); tb.ftHits = new Map(); tbFtRun++;
  tb.urls.forEach(p => p.then(u => u && URL.revokeObjectURL(u), () => { })); tb.urls.clear();
  tbRefreshViews();
}
async function tbGetObj(id) {
  const m = tb.index.items[id];
  let o = tb.objs.get(id) || (state.demo ? null : await tbDb.get(tbKey('obj:' + id)));
  if (!o || !m || o.updated !== m.updated) {
    o = await tbStore.loadObj(id);
    if (!state.demo) tbDb.set(tbKey('obj:' + id), o);
  }
  tb.objs.set(id, o); return o;
}

/* ---------- Bilder ---------- */
const tbQueue = {
  n: 0, q: [],
  run(fn) { return new Promise((res, rej) => { this.q.push([fn, res, rej]); this.next(); }); },
  next() { while (this.n < 4 && this.q.length) { const [fn, res, rej] = this.q.shift(); this.n++; fn().then(res, rej).finally(() => { this.n--; this.next(); }); } }
};
function tbImgUrl(name) {
  if (tb.urls.has(name)) return tb.urls.get(name);
  const p = tbQueue.run(async () => {
    let blob = state.demo ? null : await tbDb.get(tbKey('img:' + name));
    if (!blob) { blob = await tbStore.loadImg(name); if (blob && !state.demo) tbDb.set(tbKey('img:' + name), blob); }
    return blob ? URL.createObjectURL(blob) : '';
  });
  tb.urls.set(name, p); p.catch(() => tb.urls.delete(name));
  return p;
}
function tbFillImages(root) {
  root.querySelectorAll('img[data-img]').forEach(img => {
    const name = img.dataset.img; img.removeAttribute('data-img');
    tbImgUrl(name).then(u => { if (u) img.src = u; else img.classList.add('missing'); }, () => img.classList.add('missing'));
  });
}
async function tbResize(file, max, quality) {
  const url = URL.createObjectURL(file);
  try {
    const img = await new Promise((res, rej) => { const i = new Image(); i.onload = () => res(i); i.onerror = () => rej(new Error(`„${file.name}“ ist kein lesbares Bild.`)); i.src = url; });
    const s = Math.min(1, max / Math.max(img.naturalWidth, img.naturalHeight));
    const w = Math.max(1, Math.round(img.naturalWidth * s)), hh = Math.max(1, Math.round(img.naturalHeight * s));
    const c = document.createElement('canvas'); c.width = w; c.height = hh;
    const g = c.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, w, hh); g.drawImage(img, 0, 0, w, hh);
    const blob = await new Promise(r => c.toBlob(r, 'image/jpeg', quality));
    if (!blob) throw new Error('Das Bild konnte nicht umgerechnet werden.');
    return { blob, w, h: hh };
  } finally { URL.revokeObjectURL(url); }
}

/* ---------- Hilfen ---------- */
const tbId = p => p + Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
const tbTagRe = /(^|[\s(])#([\p{L}\p{N}_-]{2,})/gu;
function tbTagsOf(tags, text) {
  const out = [], seen = new Set();
  const add = t => { t = String(t).trim().replace(/^#/, ''); if (t && !seen.has(t.toLowerCase())) { seen.add(t.toLowerCase()); out.push(t); } };
  (tags || []).forEach(add);
  for (const m of String(text || '').matchAll(tbTagRe)) add(m[2]);
  return out;
}
const tbLinkRe = /\[\[([^\[\]\n]{1,80})\]\]/g;   // [[Titel]] verweist auf ein anderes Objekt
const tbNorm = t => String(t || '').trim().toLowerCase();
const tbRefsOf = text => [...new Set([...String(text || '').matchAll(tbLinkRe)].map(m => tbNorm(m[1])))];
function tbFindByTitle(t) {
  t = tbNorm(t); if (!t) return null;
  return tbLive().filter(m => tbNorm(m.title) === t).sort((a, b) => b.date.localeCompare(a.date))[0] || null;
}
const tbTitleOf = m => m.title || (m.excerpt || '').split('\n')[0] || TB_KIND[m.kind];
const tbExcerpt = t => String(t || '').replace(tbLinkRe, '$1').replace(/\[ \]\s/g, '☐ ').replace(/\[>\]\s/g, '☑ ').replace(/\*\*?/g, '').replace(/\n{2,}/g, '\n').trim().slice(0, 280);
const tbMeta = o => ({ id: o.id, kind: o.kind, date: o.date, time: o.time, title: o.title, excerpt: tbExcerpt(o.text), tags: o.tags, thumbs: o.images.map(i => i.id), weather: o.weather || null, refs: tbRefsOf(o.text), event: o.event ? { id: o.event.id, subject: o.event.subject } : null, updated: o.updated });
const tbLive = () => Object.values(tb.index.items).filter(m => !m.deleted);
function tbShortDate(k) { const d = parseDay(k); return fmtDate(d, d.getFullYear() === new Date().getFullYear() ? { day: 'numeric', month: 'short' } : { day: 'numeric', month: 'short', year: 'numeric' }); }
const tbLongDate = k => fmtDate(parseDay(k), { weekday: 'long', day: 'numeric', month: 'long', year: 'numeric' });
const tbUnesc = s => s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&#39;/g, "'").replace(/&amp;/g, '&');
function tbOpenLink(t) {
  const m = tbFindByTitle(t);
  if (m) return tbRead(m.id);
  if (confirm(`„${t}“ gibt es noch nicht. Als neue Notiz anlegen?`)) tbEdit(null, { kind: 'notiz', title: t.trim() });
}
function tbRich(text) {
  const inline = s => esc(s)
    .replace(/^(\s*(?:[-•*]\s+)?)\[ \]\s+/, '$1<span class="jr-cb" title="Wird beim Speichern zur Aufgabe in Microsoft To Do">☐</span> ')
    .replace(/^(\s*(?:[-•*]\s+)?)\[&gt;\]\s+/, '$1<span class="jr-cb done" title="In Microsoft To Do eingetragen">☑</span> ')
    .replace(/\*\*(.+?)\*\*/g, '<b>$1</b>')
    .replace(/(^|[^*])\*([^*\n]+)\*/g, '$1<i>$2</i>')
    .replace(tbTagRe, '$1<button type="button" class="jr-tag" data-tag="$2">#$2</button>')
    .replace(tbLinkRe, (_, t) => { const raw = tbUnesc(t); return `<button type="button" class="jr-link${tbFindByTitle(raw) ? '' : ' missing'}" data-link="${t}" title="${tbFindByTitle(raw) ? 'Öffnen' : 'Gibt es noch nicht – anlegen'}">${t}</button>`; });
  return String(text || '').split(/\n{2,}/).map(block => {
    const lines = block.split('\n');
    if (lines.every(l => /^\s*[-•*]\s+/.test(l))) return '<ul>' + lines.map(l => '<li>' + inline(l.replace(/^\s*[-•*]\s+/, '')) + '</li>').join('') + '</ul>';
    return '<p>' + lines.map(inline).join('<br>') + '</p>';
  }).join('');
}
async function tbWeatherNow() {   // Wetter am aktuellen Standort (GPS), sonst am eingestellten Ort
  const pl = (await locate(5 * 6e4)) || store.data.prefs.place; if (!pl) return null;
  try {
    const j = await (await fetch(`https://api.open-meteo.com/v1/forecast?latitude=${pl.lat}&longitude=${pl.lon}&current=temperature_2m,weather_code&timezone=auto`)).json();
    const [icon, text] = wmo(j.current.weather_code);
    return { icon, text, temp: Math.round(j.current.temperature_2m), place: pl.name, lat: pl.lat, lon: pl.lon };
  } catch { return null; }
}
const tbWx = w => w ? `${w.icon} ${w.temp}°` : '';
const tbWxTitle = w => w ? `${w.text}${w.temp != null ? ', ' + w.temp + '°' : ''}${w.place ? ' in ' + w.place : ''}` : '';

/* ---------- Ansicht öffnen und schließen (Zurück-Taste des Handys schließt Dialog bzw. Tagebuch) ---------- */
function tbOpenJournal() {
  if (!state.account && !state.demo) return status('Bitte zuerst mit Microsoft anmelden oder „Demo“ wählen.', 'error');
  if (!tb.open) {
    tb.open = true; document.body.classList.add('jr-open');
    try { localStorage.setItem('mw-journal', '1'); } catch { }
    history.pushState({ tb: 'jr' }, ''); tb.jrPushed = true;
  }
  tbRender(); tbLoad(true);
}
function tbHide() {
  tb.open = false; document.body.classList.remove('jr-open');
  try { localStorage.removeItem('mw-journal'); } catch { }
}
function tbCloseJournal() { if (tb.jrPushed) history.back(); else tbHide(); }
function tbResume() { try { if (localStorage.getItem('mw-journal') === '1') tbOpenJournal(); } catch { } }
function tbShowDlg() {
  const d = $('jrDlg');
  if (!d.open) { if (QUICK) d.show(); else { d.showModal(); history.pushState({ tb: 'dlg' }, ''); tb.dlgPushed = true; } }
  d.scrollTop = 0;
}
function tbCloseDlg() {   // true = geschlossen
  const ed = tb.ed;
  if (ed && ed.dirty && !confirm('Ungespeicherte Änderungen verwerfen?')) return false;
  if (ed && ed.dirty) tbDraftClear();
  tbStopDictation(); tb.ed = null; $('jrDlg').close(); return true;
}
function tbLeaveDlg() { if (tb.dlgPushed) history.back(); else tbCloseDlg(); }
function tbPop() {
  if ($('jrDlg').open && tb.dlgPushed) {
    tb.dlgPushed = false;
    if (!tbCloseDlg()) { history.pushState({ tb: 'dlg' }, ''); tb.dlgPushed = true; }
    return;
  }
  if (tb.open && tb.jrPushed) { tb.jrPushed = false; tbHide(); }
}

/* ---------- Kalender und Aufgaben (Outlook, Microsoft To Do) ---------- */
const tbTimeOf = e => e.isAllDay ? 'ganztägig' : `${fmtTime(evStart(e))} – ${fmtTime(evEnd(e))}`;
async function tbEventsOn(day) {   // Termine eines Tages; teilt den Zwischenspeicher der Tagesansicht
  const start = parseDay(day), end = addDays(start, 1), key = 'day' + day;
  if (state.demo) return demoApply(demoEvents(start, end), start, end);
  if (!state.account) return [];
  if (state.cache.has(key)) return state.cache.get(key);
  const list = await graphAll(`/me/calendarView?startDateTime=${encodeURIComponent(start.toISOString())}&endDateTime=${encodeURIComponent(end.toISOString())}&$orderby=start/dateTime&$top=100&$select=id,subject,start,end,isAllDay,location,categories,type,isOrganizer`);
  state.cache.set(key, list); return list;
}
async function tbAddTask(title, day) {   // neue Aufgabe in der gewählten To-Do-Liste, fällig am Tag
  const listId = $('taskList').value;
  if (state.demo) { state.tasks.push({ id: 'demo' + Date.now() + Math.random().toString(36).slice(2, 5), title, listName: 'Aufgaben', dueDateTime: { dateTime: new Date(day + 'T12:00').toISOString().slice(0, -1), timeZone: 'UTC' } }); render(); return; }
  if (!listId) throw new Error('Keine Aufgabenliste gefunden.');
  const t = await graph(`/me/todo/lists/${listId}/tasks`, jsonBody('POST', { title, dueDateTime: { dateTime: day + 'T00:00:00', timeZone: TZ } }));
  state.tasks.push({ ...t, listId, listName: (state.lists.find(l => l.id === listId) || {}).displayName }); render();
}
// „[ ] Text“-Zeilen werden beim Speichern zu To-Do-Aufgaben und danach als „[>] Text“ markiert
async function tbTasksFromText(text, day) {
  const re = /^(\s*(?:[-•*]\s+)?)\[ \]\s+(.+)$/gm, found = [...text.matchAll(re)];
  if (!found.length || (!state.account && !state.demo)) return { text, n: 0, err: null };
  let n = 0, err = null;
  for (const m of found) {
    try { await tbAddTask(m[2].trim(), day); n++; text = text.replace(m[0], m[1] + '[>] ' + m[2]); }
    catch (e) { err = e; break; }
  }
  return { text, n, err };
}
// Kleine Tagesübersicht im linken Streifen: Termine (mit Notiz-Knopf) und fällige Aufgaben
function tbDayPanel(day) {
  const host = $('jrDayCard'), today = dayKey(new Date()), d0 = parseDay(day);
  if (!state.account && !state.demo) { host.classList.add('hidden'); return; }
  host.classList.remove('hidden');
  const go = n => { tb.filter.day = dayKey(addDays(d0, n)); tb.shown = 40; tbRender(); };
  const evHost = h('div', { class: 'jr-dp-list' }, h('span', { class: 'muted small' }, 'Termine werden geladen …'));
  const tkHost = h('div', { class: 'jr-dp-list' });
  const fTask = h('input', { placeholder: 'Neue Aufgabe …', 'aria-label': 'Neue Aufgabe für diesen Tag' });
  const addForm = h('form', { class: 'jr-dp-add', autocomplete: 'off', onsubmit: async e => {
    e.preventDefault(); const t = fTask.value.trim(); if (!t) return;
    fTask.disabled = true;
    try { await tbAddTask(t, day); fTask.value = ''; renderTasks(); status('Aufgabe angelegt.'); }
    catch (err) { status('Aufgabe konnte nicht angelegt werden: ' + errText(err), 'error'); }
    finally { fTask.disabled = false; fTask.focus(); }
  } }, fTask, h('button', { class: 'primary add-btn', type: 'submit', title: 'Aufgabe anlegen', 'aria-label': 'Aufgabe anlegen' }, '+'));
  const sum = h('span', { class: 'jr-dp-sum muted small' });
  let nEv = 0, nTk = 0;
  const setSum = () => { sum.textContent = [nEv ? nEv + (nEv === 1 ? ' Termin' : ' Termine') : '', nTk ? nTk + (nTk === 1 ? ' Aufgabe' : ' Aufgaben') : ''].filter(Boolean).join(' · '); };
  const renderTasks = () => {
    const ts = state.tasks.filter(t => { const d = taskDue(t); return d && (+d === +d0 || (day === today && d < d0)); })
      .sort((a, b) => taskDue(a) - taskDue(b) || a.title.localeCompare(b.title, 'de'));
    nTk = ts.length; setSum();
    tkHost.replaceChildren(...ts.map(t => {
      const cb = h('input', { type: 'checkbox', 'aria-label': t.title + ' erledigen' }), over = taskDue(t) < d0;
      const row = h('label', { class: 'jr-dp-task' + (over ? ' over' : ''), title: over ? 'Überfällig seit ' + fmtDate(taskDue(t), { day: '2-digit', month: '2-digit' }) : t.title }, cb, h('span', {}, t.title));
      cb.addEventListener('change', async () => { await completeTask(t, row, cb); setTimeout(renderTasks, 400); });
      return row;
    }));
    if (!ts.length) tkHost.replaceChildren(h('span', { class: 'muted small' }, 'Keine fälligen Aufgaben.'));
  };
  renderTasks();
  tbEventsOn(day).then(list => {
    if (host._day !== day) return;
    const evs = list.filter(e => evDays(e).includes(day)).sort((a, b) => (b.isAllDay ? 1 : 0) - (a.isAllDay ? 1 : 0) || evStart(a) - evStart(b));
    nEv = evs.length; setSum();
    evHost.replaceChildren(...evs.map(e => {
      const notes = tbLive().filter(m => m.event && m.event.id === e.id);
      return h('div', { class: 'jr-dp-ev', style: eventColor(e) ? `--c:${eventColor(e)}` : null, title: [e.subject, tbTimeOf(e), e.location && e.location.displayName].filter(Boolean).join('\n') },
        h('span', { class: 'jr-dp-time' }, e.isAllDay ? '–' : fmtTime(evStart(e))),
        h('span', { class: 'jr-dp-title' }, e.subject || '(Ohne Titel)'),
        notes.length ? h('button', { type: 'button', class: 'jr-dp-icon on', title: 'Notiz zum Termin öffnen', onclick: () => tbRead(notes[0].id) }, '✎') :
          h('button', { type: 'button', class: 'jr-dp-icon', title: 'Notiz zu diesem Termin schreiben', onclick: () => tbEdit(null, { kind: 'notiz', date: day, event: e, title: e.subject || '' }) }, '+'));
    }));
    if (!evs.length) evHost.replaceChildren(h('span', { class: 'muted small' }, 'Keine Termine.'));
  }, err => { if (host._day === day) evHost.replaceChildren(h('span', { class: 'small jr-dp-err' }, 'Termine nicht verfügbar: ' + errText(err))); });
  host._day = day;
  const det = h('details', { class: 'jr-dp' }, h('summary', {},
      h('button', { type: 'button', class: 'icon-btn', title: 'Vortag', 'aria-label': 'Vortag', onclick: e => { e.preventDefault(); go(-1); } }, '‹'),
      h('b', {}, (day === today ? 'Heute, ' : fmtDate(d0, { weekday: 'short' }) + ', ') + fmtDate(d0, { day: 'numeric', month: 'short' })),
      h('button', { type: 'button', class: 'icon-btn', title: 'Folgetag', 'aria-label': 'Folgetag', onclick: e => { e.preventDefault(); go(1); } }, '›'),
      sum),
    h('div', { class: 'jr-dp-sec' }, h('h4', {}, 'Termine', h('button', { type: 'button', class: 'linkish', title: 'Termin im Outlook-Kalender anlegen', onclick: () => openEventDialog({ date: d0 }) }, '+ Termin')), evHost),
    h('div', { class: 'jr-dp-sec' }, h('h4', {}, 'Aufgaben'), tkHost, addForm));
  det.open = !window.matchMedia('(max-width:980px)').matches || !!tb.dpOpen;
  det.addEventListener('toggle', () => { tb.dpOpen = det.open; });
  host.replaceChildren(det);
}

/* ---------- Bilder im Lesefenster: mehrere nebeneinander, immer eines ganz sichtbar, Pfeile und Wischen ---------- */
function tbPhotoStrip(images) {
  const pics = images.map(i => h('img', { 'data-img': i.id + '.jpg', width: i.w, height: i.h, alt: '', onclick: e => e.currentTarget.classList.toggle('zoom') }));
  if (images.length < 2) return h('div', { class: 'jr-photos' }, pics);
  const track = h('div', { class: 'jr-strip-track' }, pics);
  const count = h('span', { class: 'jr-strip-n' }, '1 / ' + images.length);
  const go = dir => track.scrollBy({ left: dir * track.clientWidth, behavior: 'smooth' });
  const prev = h('button', { type: 'button', class: 'jr-strip-btn prev', 'aria-label': 'Vorheriges Bild', onclick: () => go(-1) }, '‹');
  const next = h('button', { type: 'button', class: 'jr-strip-btn next', 'aria-label': 'Nächstes Bild', onclick: () => go(1) }, '›');
  const upd = () => {
    const c = track.scrollLeft + track.clientWidth / 2; let n = 0;
    pics.forEach((p, k) => { if (p.offsetLeft <= c) n = k; });
    count.textContent = (n + 1) + ' / ' + images.length;
    prev.disabled = track.scrollLeft < 4; next.disabled = track.scrollLeft + track.clientWidth > track.scrollWidth - 4;
  };
  track.addEventListener('scroll', upd, { passive: true });
  track.addEventListener('keydown', e => { if (e.key === 'ArrowRight' || e.key === 'ArrowLeft') { e.preventDefault(); go(e.key === 'ArrowRight' ? 1 : -1); } });
  track.tabIndex = 0;
  setTimeout(upd, 0);
  return h('div', { class: 'jr-photos jr-strip' }, track, prev, next, count);
}

/* ---------- Jahre und Monate: Archiv im linken Streifen, Jahresansicht mit Monatskacheln, „An diesem Tag“ ---------- */
const TB_MONTHS = ['Januar', 'Februar', 'März', 'April', 'Mai', 'Juni', 'Juli', 'August', 'September', 'Oktober', 'November', 'Dezember'];
const tbPeriodName = p => p.length === 4 ? 'Jahr ' + p : TB_MONTHS[+p.slice(5, 7) - 1] + ' ' + p.slice(0, 4);
function tbSetPeriod(p) {
  const f = tb.filter; f.period = f.period === p ? '' : p; f.day = ''; tb.shown = 40;
  if (f.period.length === 7) tb.month = new Date(+f.period.slice(0, 4), +f.period.slice(5, 7) - 1, 1);
  if (!tb.open) tbOpenJournal(); else tbRender();
  const l = $('jrList'); if (l) l.scrollTop = 0;
}
function tbRenderArchive() {
  const host = $('jrArchive'); if (!host) return;
  const f = tb.filter, live = tbLive().filter(m => !f.kind || m.kind === f.kind), years = new Map();
  for (const m of live) { const y = m.date.slice(0, 4), mo = +m.date.slice(5, 7) - 1; if (!years.has(y)) years.set(y, new Array(12).fill(0)); years.get(y)[mo]++; }
  if (!years.size) { host.classList.add('hidden'); return; }
  host.classList.remove('hidden');
  const open = f.period ? f.period.slice(0, 4) : tb.archYear || '';
  const rows = [...years.keys()].sort().reverse().map(y => {
    const ms = years.get(y), max = Math.max(...ms, 1), total = ms.reduce((a, b) => a + b, 0);
    return h('div', { class: 'jr-ar-year' + (y === open ? ' open' : '') },
      h('div', { class: 'jr-ar-head' },
        h('button', { type: 'button', class: 'jr-ar-tog', 'aria-label': 'Monate zeigen', onclick: () => { tb.archYear = tb.archYear === y ? '' : y; tbRenderArchive(); } }, y === open ? '▾' : '▸'),
        h('button', { type: 'button', class: 'jr-ar-y' + (f.period === y ? ' sel' : ''), title: 'Jahresansicht ' + y, onclick: () => { tb.archYear = y; tbSetPeriod(y); } }, y),
        h('span', { class: 'jr-ar-bars', 'aria-hidden': 'true' }, ms.map(n => h('i', { style: `height:${n ? 3 + Math.round(13 * n / max) : 1}px` }))),
        h('span', { class: 'muted small' }, String(total))),
      y === open ? h('div', { class: 'jr-ar-months' }, ms.map((n, i) => {
        const p = `${y}-${String(i + 1).padStart(2, '0')}`;
        return h('button', { type: 'button', class: 'jr-ar-m' + (f.period === p ? ' sel' : '') + (n ? '' : ' empty'), disabled: !n, title: `${TB_MONTHS[i]} ${y}: ${n}`, onclick: () => tbSetPeriod(p) }, TB_MONTHS[i].slice(0, 3), n ? h('small', {}, String(n)) : null);
      })) : null);
  });
  // An diesem Tag in früheren Jahren
  const t = new Date(), md = dayKey(t).slice(5), ty = String(t.getFullYear());
  const same = tbLive().filter(m => m.date.slice(5) === md && m.date.slice(0, 4) !== ty).sort((a, b) => b.date.localeCompare(a.date)).slice(0, 6);
  host.replaceChildren(h('details', { class: 'jr-ar', open: !window.matchMedia('(max-width:980px)').matches || !!f.period },
    h('summary', {}, h('h2', {}, 'Archiv'), h('span', { class: 'muted small' }, live.length + ' insgesamt')),
    h('div', { class: 'jr-ar-list' }, rows),
    same.length ? h('div', { class: 'jr-otd' }, h('h4', {}, 'An diesem Tag'), same.map(m => h('button', { type: 'button', class: 'jr-ref', onclick: () => tbRead(m.id) },
      h('b', { class: 'jr-otd-y' }, m.date.slice(0, 4)), m.thumbs && m.thumbs[0] ? h('img', { 'data-img': m.thumbs[0] + '-k.jpg', alt: '' }) : null, h('span', { class: 'jr-ref-title' }, tbTitleOf(m) || 'Bild')))) : null));
  tbFillImages(host);
}
function tbYearView(y, items) {
  const by = Array.from({ length: 12 }, () => []);
  for (const m of items) by[+m.date.slice(5, 7) - 1].push(m);
  return h('div', { class: 'jr-year' }, h('h2', { class: 'jr-month' }, 'Jahr ' + y + ' · ' + items.length + (items.length === 1 ? ' Eintrag' : ' Einträge')),
    h('div', { class: 'jr-year-grid' }, by.map((ms, i) => {
      const p = `${y}-${String(i + 1).padStart(2, '0')}`, pics = ms.filter(m => m.thumbs && m.thumbs.length).slice(-4);
      return h('button', { type: 'button', class: 'jr-ym' + (ms.length ? '' : ' empty'), disabled: !ms.length, onclick: () => tbSetPeriod(p) },
        h('div', { class: 'jr-ym-pics n' + pics.length }, pics.map(m => h('img', { 'data-img': m.thumbs[0] + '-k.jpg', alt: '' }))),
        h('div', { class: 'jr-ym-cap' }, h('b', {}, TB_MONTHS[i]), h('span', { class: 'muted small' }, ms.length ? String(ms.length) : '–')));
    })));
}

/* ---------- Ausgabe nach OneNote (Abschnitt „Tagebuch“ im Notizbuch „Persönlich“) ---------- */
async function tbImgBlob(name) {
  let b = state.demo ? null : await tbDb.get(tbKey('img:' + name));
  if (!b) { b = await tbStore.loadImg(name); if (b && !state.demo) tbDb.set(tbKey('img:' + name), b); }
  return b || null;
}
const tbPlainRich = t => tbRich(t).replace(/<button[^>]*>([\s\S]*?)<\/button>/g, '$1').replace(/<span class="jr-cb[^"]*"[^>]*>(.)<\/span>/g, '$1');
function tbObjHtml(o, imgs) {
  const when = tbLongDate(o.date) + (o.time ? ', ' + o.time + ' Uhr' : '');
  const meta = [TB_KIND[o.kind], when, o.weather ? tbWx(o.weather) + (o.weather.place ? ' ' + o.weather.place : '') : '', o.event ? '📅 ' + o.event.subject : ''].filter(Boolean).map(esc).join(' · ');
  return `<p style="color:#777;font-size:9pt">${meta}</p>${tbPlainRich(o.text)}`
    + imgs.map(i => `<p><img src="name:${i.name}" width="${i.w}" alt="" /></p>`).join('')
    + (o.tags.length ? `<p style="color:#4a6b8a">${o.tags.map(t => '#' + esc(t)).join(' ')}</p>` : '');
}
async function tbPostPage(title, created, body, parts) {
  const sec = diarySection(); if (!sec) throw new Error('Der OneNote-Abschnitt „Tagebuch“ (Notizbuch „Persönlich“) wurde nicht gefunden.');
  const html = `<!DOCTYPE html><html><head><title>${esc(title)}</title><meta name="created" content="${created.toISOString()}" /></head><body>${body}<p style="color:#999;font-size:8pt">Aus dem Tagebuch in Wilfrieds Journal</p></body></html>`;
  if (!parts.length) return createPage(sec.id, html);
  const fd = new FormData();   // Seite mit Bildern: mehrteilige Anfrage, die Bilder werden mit name:… eingebunden
  fd.append('Presentation', new Blob([html], { type: 'text/html' }));
  parts.forEach(p => fd.append(p.name, p.blob, p.name + '.jpg'));
  return graph(`/me/onenote/sections/${sec.id}/pages`, { method: 'POST', body: fd });
}
async function tbPostWithFallback(title, created, html, parts, htmlNoImg) {
  try { return await tbPostPage(title, created, html, parts); }
  catch (e) { if (!parts.length || tbOffline(e)) throw e; return tbPostPage(title, created, htmlNoImg + '<p style="color:#999">(Die Bilder konnten nicht mit übertragen werden.)</p>', []); }
}
function tbCanOneNote() {
  if (state.demo) { status('Im Demomodus gibt es keine Ausgabe nach OneNote.', 'error'); return false; }
  if (!state.account) { status('Bitte zuerst anmelden.', 'error'); return false; }
  if (!navigator.onLine) { status('Für die Ausgabe nach OneNote wird eine Internetverbindung gebraucht.', 'error'); return false; }
  return true;
}
/* ---------- Notiz an das Mindmap Schreibstudio: Datei im Eingang (OneDrive-App-Ordner /schreibstudio/),
   das Schreibstudio zeigt sie in einer Leiste und hängt sie nach Bestätigung an den markierten Zweig ---------- */
async function tbToStudio(o, btn) {
  const item = { v: 1, from: 'journal', id: o.id, title: o.title || tbTitleOf(o) || 'Notiz', text: o.text || '', date: o.date, time: o.time || '', tags: o.tags || [], sent: new Date().toISOString() };
  if (state.demo) { status(`Demo: „${item.title}“ würde jetzt an das Schreibstudio gehen.`); return; }
  if (!tbOnline()) return status('Ohne Netz geht das nicht – bitte später noch einmal.', 'error');
  if (btn) btn.disabled = true;
  try {
    const r = await tbFetch(`/me/drive/special/approot:/schreibstudio/${o.id}-${Date.now().toString(36)}.json:/content`, { method: 'PUT', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(item) });
    if (!r.ok) throw await tbFail(r);
    status(`„${item.title}“ liegt im Eingang des Schreibstudios – dort den Zweig markieren und „Anhängen“ wählen.`);
  } catch (e) { status('Konnte nicht an das Schreibstudio gehen: ' + errText(e), 'error'); }
  finally { if (btn) btn.disabled = false; }
}
async function tbExportObj(o) {
  if (!tbCanOneNote()) return;
  if (o.onenote && !confirm('Neu nach OneNote ausgeben?\nDie bisherige OneNote-Seite wird dabei gelöscht und durch eine neue ersetzt.')) return;
  status('Wird nach OneNote übertragen …', 'busy');
  try {
    const parts = [];
    for (const [n, i] of o.images.entries()) { const b = await tbImgBlob(i.id + '.jpg'); if (b) parts.push({ name: 'bild' + n, blob: b, w: Math.min(i.w || 600, 600) }); }
    const title = o.title || `${TB_KIND[o.kind]} – ${tbLongDate(o.date)}`, created = new Date(o.date + 'T' + (o.time || '12:00'));
    const p = await tbPostWithFallback(title, created, tbObjHtml(o, parts), parts, tbObjHtml(o, []));
    const old = o.onenote, obj = { ...o, onenote: pageLink(p), updated: new Date().toISOString() };
    await tbStore.saveObj(obj); tb.objs.set(obj.id, obj); tbDb.set(tbKey('obj:' + obj.id), obj);
    await tbPushIndex([tbMeta(obj)]);
    if (old && old.pageId) graph(`/me/onenote/pages/${old.pageId}`, { method: 'DELETE' }).catch(() => { });
    status('In OneNote ausgegeben (Persönlich › Tagebuch).');
    if ($('jrDlg').open) tbRead(obj.id);
  } catch (e) { status('Ausgabe nach OneNote fehlgeschlagen: ' + errText(e), 'error'); }
}
function tbRangeTitle(list, month) {
  const f = tb.filter, a = parseDay(list[0].date), b = parseDay(list[list.length - 1].date);
  let t = f.day && !month ? tbLongDate(f.day)
    : list[0].date.slice(0, 7) === list[list.length - 1].date.slice(0, 7) ? fmtDate(a, { month: 'long', year: 'numeric' })
    : `${fmtDate(a, { day: 'numeric', month: 'short' })} – ${fmtDate(b, { day: 'numeric', month: 'short', year: 'numeric' })}`;
  if (f.tag) t += ' · #' + f.tag;
  if (f.kind) t += ' · ' + (f.kind === 'notiz' ? 'Notizen' : 'Einträge');
  return 'Tagebuch – ' + t;
}
async function tbExportRange(items, month) {
  if (!items.length) return status('Nichts zum Ausgeben.', 'error');
  if (!tbCanOneNote()) return;
  const list = items.slice().sort((a, b) => (a.date + (a.time || '')).localeCompare(b.date + (b.time || ''))).slice(0, 60), title = tbRangeTitle(list, month);
  if (!confirm(`${list.length === 1 ? '1 Objekt' : list.length + ' Objekte'} als eine OneNote-Seite ausgeben?\n„${title}“ in Persönlich › Tagebuch` + (items.length > 60 ? '\n(Nur die ersten 60.)' : ''))) return;
  status('Wird nach OneNote übertragen …', 'busy');
  try {
    const parts = []; let html = '', plain = '';
    for (const m of list) {
      const o = await tbGetObj(m.id), imgs = [];
      for (const i of o.images.slice(0, 3)) {
        if (parts.length >= 24) break;
        const b = await tbImgBlob(i.id + '-k.jpg'); if (b) { const pp = { name: 'bild' + parts.length, blob: b, w: 240 }; parts.push(pp); imgs.push(pp); }
      }
      const head = `<h2>${esc(o.title || TB_KIND[o.kind])}</h2>`;
      html += head + tbObjHtml(o, imgs); plain += head + tbObjHtml(o, []);
    }
    const p = await tbPostWithFallback(title, new Date(list[0].date + 'T12:00'), html, parts, plain);
    status(`„${title}“ in OneNote ausgegeben.`); openOneNote(pageLink(p));
  } catch (e) { status('Ausgabe nach OneNote fehlgeschlagen: ' + errText(e), 'error'); }
}

/* ---------- Netz: Tags, die gemeinsam vorkommen; wahlweise mit den Objekten und ihren [[Verknüpfungen]] ---------- */
function tbGraphData(items, withObjs) {
  const nodes = new Map(), edges = new Map(), key = t => 't:' + tbNorm(t);
  const node = (id, o) => nodes.get(id) || (nodes.set(id, { id, n: 0, ...o }), nodes.get(id));
  const edge = (a, b, kind) => { if (a === b) return; const k = a < b ? a + '|' + b : b + '|' + a; const e = edges.get(k) || (edges.set(k, { a: a < b ? a : b, b: a < b ? b : a, w: 0, kind }), edges.get(k)); e.w++; };
  for (const m of items) {
    const ts = [...new Set((m.tags || []).map(tbNorm))];
    ts.forEach(t => node('t:' + t, { type: 'tag', label: (m.tags.find(x => tbNorm(x) === t)) }).n++);
    if (withObjs) {
      node('o:' + m.id, { type: m.kind, label: tbTitleOf(m), m }).n++;
      ts.forEach(t => edge('o:' + m.id, 't:' + t, 'obj'));
    } else for (let i = 0; i < ts.length; i++) for (let j = i + 1; j < ts.length; j++) edge(key(ts[i]), key(ts[j]), 'tag');
  }
  if (withObjs) for (const m of items) for (const ref of m.refs || []) { const t = tbFindByTitle(ref); if (t && nodes.has('o:' + t.id)) edge('o:' + m.id, 'o:' + t.id, 'link'); }
  return { nodes: [...nodes.values()], edges: [...edges.values()] };
}
function tbLayout(nodes, edges, W, H) {
  // einfache Kräfte-Simulation: Abstoßung zwischen allen Knoten, Federn entlang der Kanten, leichter Zug zur Mitte
  const n = nodes.length, idx = new Map(nodes.map((v, i) => [v.id, i])), ga = Math.PI * (3 - Math.sqrt(5));
  nodes.forEach((v, i) => { const r = 18 * Math.sqrt(i + 1); v.x = W / 2 + r * Math.cos(i * ga); v.y = H / 2 + r * Math.sin(i * ga); });
  const E = edges.map(e => [idx.get(e.a), idx.get(e.b), e.w]), L = 64;
  const steps = n > 200 ? 220 : 360;
  for (let s = 0; s < steps; s++) {
    const t = 1 - s / steps, fx = new Float64Array(n), fy = new Float64Array(n);
    for (let i = 0; i < n; i++) for (let j = i + 1; j < n; j++) {
      let dx = nodes[i].x - nodes[j].x, dy = nodes[i].y - nodes[j].y, d2 = dx * dx + dy * dy || 0.01;
      if (d2 > 160000) continue;
      const f = L * L / d2; fx[i] += dx * f * 0.06; fy[i] += dy * f * 0.06; fx[j] -= dx * f * 0.06; fy[j] -= dy * f * 0.06;
    }
    for (const [a, b, w] of E) {
      const dx = nodes[b].x - nodes[a].x, dy = nodes[b].y - nodes[a].y, d = Math.hypot(dx, dy) || 0.01, f = (d - L) / d * 0.04 * Math.min(3, 1 + Math.log(w));
      fx[a] += dx * f; fy[a] += dy * f; fx[b] -= dx * f; fy[b] -= dy * f;
    }
    for (let i = 0; i < n; i++) {
      fx[i] += (W / 2 - nodes[i].x) * 0.025; fy[i] += (H / 2 - nodes[i].y) * 0.04;
      const m = Math.hypot(fx[i], fy[i]), cap = 18 * t + 0.5, k = m > cap ? cap / m : 1;
      nodes[i].x += fx[i] * k; nodes[i].y += fy[i] * k;
    }
  }
}
function tbGraph(items) {
  const NS = 'http://www.w3.org/2000/svg', withObjs = !!tb.netObjs;
  const toggle = h('label', { class: 'jr-net-opt small' }, h('input', { type: 'checkbox', checked: withObjs, onchange: e => { tb.netObjs = e.target.checked; try { localStorage.setItem('mw-tb-netobj', tb.netObjs ? '1' : ''); } catch { } tbRender(); } }), ' Einträge und Notizen zeigen');
  const capped = withObjs ? items.slice(0, 160) : items, { nodes, edges } = tbGraphData(capped, withObjs);
  const head = h('div', { class: 'jr-net-head' }, toggle, h('span', { class: 'muted small' },
    withObjs ? `${capped.length} Objekte${items.length > capped.length ? ' (die neuesten)' : ''} · ${nodes.filter(v => v.type === 'tag').length} Tags` : `${nodes.length} Tags · Linien: gemeinsam verwendet`));
  if (!nodes.length) return h('div', { class: 'jr-net' }, head, h('div', { class: 'jr-empty' }, 'Noch keine Tags. Ein #wort im Text wird zum Tag.'));
  const W = Math.max(360, Math.min(1000, 200 + 110 * Math.sqrt(nodes.length))), H = W * 0.62;
  tbLayout(nodes, edges, W, H);
  const maxN = Math.max(...nodes.filter(v => v.type === 'tag').map(v => v.n), 1), sel = tbNorm(tb.filter.tag);
  const xs = nodes.map(v => v.x), ys = nodes.map(v => v.y), k = Math.max(1, (Math.max(...xs) - Math.min(...xs)) / 700), pad = 40 * k;   // große Netze: Schrift und Punkte mitwachsen lassen
  nodes.forEach(v => { v.r = (v.type === 'tag' ? 5 + 13 * Math.sqrt(v.n / maxN) : 4.5) * k; });
  const x0 = Math.min(...xs) - pad - 20 * k, y0 = Math.min(...ys) - pad, vw = Math.max(...xs) - x0 + pad + 40 * k, vh = Math.max(...ys) - y0 + pad;
  const svg = document.createElementNS(NS, 'svg'); svg.setAttribute('viewBox', `${x0} ${y0} ${vw} ${vh}`); svg.setAttribute('class', 'jr-net-svg'); svg.style.maxWidth = Math.round(vw * 1.5) + 'px';
  svg.setAttribute('role', 'img'); svg.setAttribute('aria-label', 'Netz der Tags');
  const el = (tag, a, parent) => { const e = document.createElementNS(NS, tag); for (const k in a) e.setAttribute(k, a[k]); (parent || svg).append(e); return e; };
  const gE = el('g', { class: 'jr-net-edges' }), gN = el('g', { class: 'jr-net-nodes' }), byId = new Map(nodes.map(v => [v.id, v])), nb = new Map(nodes.map(v => [v.id, new Set([v.id])]));
  const maxW = Math.max(...edges.map(e => e.w), 1);
  for (const e of edges) {
    const a = byId.get(e.a), b = byId.get(e.b); nb.get(e.a).add(e.b); nb.get(e.b).add(e.a);
    e.el = el('line', { x1: a.x, y1: a.y, x2: b.x, y2: b.y, class: 'jr-net-e ' + e.kind, 'stroke-width': (e.kind === 'tag' ? 0.8 + 3.2 * e.w / maxW : e.kind === 'link' ? 1.6 : 0.9) * k }, gE);
    if (e.kind === 'tag') el('title', {}, e.el).textContent = `#${a.label} und #${b.label}: ${e.w}×`;
  }
  const light = id => {
    svg.classList.toggle('focus', !!id);
    const s = id ? nb.get(id) : null;
    nodes.forEach(v => v.g.classList.toggle('hi', !!s && s.has(v.id)));
    edges.forEach(e => e.el.classList.toggle('hi', !!id && (e.a === id || e.b === id)));
  };
  for (const v of [...nodes].sort((a, b) => (a.type === 'tag') - (b.type === 'tag'))) {
    const g = v.g = el('g', { class: 'jr-net-n ' + v.type + (v.type === 'tag' && tbNorm(v.label) === sel ? ' sel' : ''), transform: `translate(${v.x.toFixed(1)},${v.y.toFixed(1)})`, tabindex: '0' }, gN);
    el('circle', { r: v.r }, g);
    if (v.type === 'tag') { const t = el('text', { y: v.r + 12 * k, 'text-anchor': 'middle', 'font-size': (11.5 * k).toFixed(1) }, g); t.textContent = '#' + v.label; }
    el('title', {}, g).textContent = v.type === 'tag' ? `#${v.label} – ${v.n}× · Klicken: filtern` : `${TB_KIND[v.m.kind]}: ${v.label} (${tbShortDate(v.m.date)})`;
    const act = () => v.type === 'tag' ? tbFilterTag(v.label) : tbRead(v.m.id);
    g.addEventListener('click', act); g.addEventListener('keydown', e => { if (e.key === 'Enter') act(); });
    g.addEventListener('mouseenter', () => light(v.id)); g.addEventListener('mouseleave', () => light(null));
    g.addEventListener('focus', () => light(v.id)); g.addEventListener('blur', () => light(null));
  }
  if (sel && byId.has('t:' + sel)) light('t:' + sel);
  const legend = withObjs ? h('div', { class: 'jr-net-legend small muted' }, h('span', { class: 'dot tag' }), 'Tag ', h('span', { class: 'dot eintrag' }), 'Eintrag ', h('span', { class: 'dot notiz' }), 'Notiz ', h('span', { class: 'ln' }), '[[Verknüpfung]]') : null;
  return h('div', { class: 'jr-net' }, head, h('div', { class: 'jr-net-box' }, svg), legend);
}

/* ---------- Volltextsuche: lädt die Objekte einmal (danach aus dem Zwischenspeicher) und durchsucht Titel, Text, Tags ---------- */
let tbFtRun = 0, tbFtTimer = null, tbFtPaint = null;
async function tbFtText(m) {
  const c = tb.ft.get(m.id); if (c && c.u === m.updated) return c;
  const o = await tbGetObj(m.id), t = [o.title, String(o.text || '').replace(tbLinkRe, '$1'), (o.tags || []).map(x => '#' + x).join(' ')].filter(Boolean).join('\n');
  const e = { u: m.updated, t, l: t.toLowerCase() }; tb.ft.set(m.id, e); return e;
}
function tbSearch(q) {
  clearTimeout(tbFtTimer);
  tb.filter.q = q; tb.shown = 40;
  const n = q.trim().toLowerCase(), run = ++tbFtRun;
  tb.ftQ = n; tb.ftHits = new Map(); tb.ftState = null; tbRender();
  if (n.length < 2) return;
  tbFtTimer = setTimeout(async () => {
    const todo = tbLive(), st = tb.ftState = { done: 0, total: todo.length };
    const paint = () => { if (!tbFtPaint) tbFtPaint = setTimeout(() => { tbFtPaint = null; if (run === tbFtRun) tbRender(); }, 250); };
    const worker = async () => {
      while (todo.length && run === tbFtRun) {
        const m = todo.shift();
        try {
          const e = await tbFtText(m), i = e.l.indexOf(n);
          let b = Math.max(0, i - 70); if (b > 0) { const sp = e.t.indexOf(' ', b); if (sp >= 0 && sp < i) b = sp + 1; }
          if (i >= 0) { tb.ftHits.set(m.id, { pre: (b > 0 ? '… ' : '') + e.t.slice(b, i), hit: e.t.slice(i, i + n.length), post: e.t.slice(i + n.length, i + n.length + 140) }); paint(); }
        } catch { }
        st.done++;
      }
    };
    await Promise.all([0, 1, 2, 3].map(worker));
    if (run === tbFtRun) { clearTimeout(tbFtPaint); tbFtPaint = null; tbRender(); }
  }, 300);
}
function tbSnippet(m) {
  const s = tb.filter.q.trim() && tb.ftQ === tb.filter.q.trim().toLowerCase() && tb.ftHits.get(m.id); if (!s) return null;
  return h('p', { class: 'jr-excerpt jr-snip' }, s.pre, h('mark', {}, s.hit), s.post);
}

/* ---------- Zeitleiste ---------- */
function tbItems() {
  const f = tb.filter, q = f.q.trim().toLowerCase(), tag = f.tag.toLowerCase();
  return tbLive().filter(m => (!f.kind || m.kind === f.kind) && (!f.day || m.date === f.day) && (!f.period || m.date.startsWith(f.period))
    && (!tag || (m.tags || []).some(t => t.toLowerCase() === tag))
    && (!q || [m.title, m.excerpt, ...(m.tags || [])].join(' ').toLowerCase().includes(q) || (tb.ftQ === q && tb.ftHits.has(m.id))))
    .sort((a, b) => (b.date + (b.time || '')).localeCompare(a.date + (a.time || '')));
}
function tbTagBtn(t) {
  return h('button', { type: 'button', class: 'jr-tag' + (tb.filter.tag.toLowerCase() === t.toLowerCase() ? ' on' : ''), onclick: e => { e.stopPropagation(); tbFilterTag(t); } }, '#' + t);
}
function tbFilterTag(t) {
  tb.filter.tag = tb.filter.tag.toLowerCase() === t.toLowerCase() ? '' : t; tb.shown = 40;
  if ($('jrDlg').open) tbLeaveDlg();
  if (!tb.open) tbOpenJournal(); else tbRender();
}
function tbCard(m, cover) {
  const imgs = m.thumbs || [];
  const art = (...c) => h('article', { class: 'jr-card ' + m.kind + (cover && imgs[0] ? ' has-img' : ''), tabindex: '0', onclick: () => tbRead(m.id), onkeydown: e => { if (e.key === 'Enter') tbRead(m.id); } }, ...c);
  // Raster: Einträge als breite Karte (Bild links, Text rechts), Notizen quadratisch
  if (cover) return art(imgs[0] ? h('img', { class: 'jr-cover', 'data-img': imgs[0] + '-k.jpg', alt: '' }) : null, h('div', { class: 'jr-card-txt' }, ...tbCardText(m, true)));
  return art(...tbCardText(m, false));
}
const tbPicIcon = () => { const d = document.createElement('span'); d.className = 'jr-picico'; d.innerHTML = '<svg viewBox="0 0 16 16" width="13" height="13" aria-hidden="true"><rect x="1.5" y="2.5" width="13" height="11" rx="2" fill="none" stroke="currentColor" stroke-width="1.4"/><circle cx="5.5" cy="6.3" r="1.3" fill="currentColor"/><path d="M2 12l4-3.6 2.6 2.2 2.2-1.8L14 11.6" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linejoin="round"/></svg>'; return d; };
function tbCardText(m, cover) {
  const imgs = m.thumbs || [];
  return [
    h('div', { class: 'jr-meta' },
      h('span', { class: 'jr-kind' }, TB_KIND[m.kind] || m.kind),
      cover ? h('span', {}, tbShortDate(m.date)) : null,
      m.time ? h('span', {}, m.time) : null,
      m.pending ? h('span', { class: 'jr-pending', title: 'Noch nicht in OneDrive – wird übertragen, sobald wieder Verbindung besteht' }, '⏳') : null,
      imgs.length ? h('span', { class: 'jr-imgcount', title: imgs.length === 1 ? 'Ein Bild' : imgs.length + ' Bilder' }, tbPicIcon(), String(imgs.length)) : null,
      m.weather ? h('span', { title: tbWxTitle(m.weather) }, tbWx(m.weather)) : null,
      m.event ? h('span', { class: 'jr-evtag', title: 'Termin: ' + m.event.subject }, '📅 ' + m.event.subject) : null),
    m.title ? h('h3', {}, m.title) : null,
    tbSnippet(m) || (m.excerpt ? h('p', { class: 'jr-excerpt' }, m.excerpt) : null),
    !cover && imgs.length ? h('div', { class: 'jr-thumbs' }, imgs.slice(0, 4).map(i => h('img', { 'data-img': i + '-k.jpg', alt: '' })), imgs.length > 4 ? h('span', { class: 'jr-more' }, '+' + (imgs.length - 4)) : null) : null,
    m.tags && m.tags.length ? h('div', { class: 'jr-tags' }, m.tags.map(tbTagBtn)) : null];
}
function tbRender() {
  if (!tb.open) return;
  const list = $('jrList'), all = tbItems(), items = all.slice(0, tb.shown), f = tb.filter, today = dayKey(new Date());
  list.className = 'jr-list ' + tb.layout;
  $('jrKind').querySelectorAll('button').forEach(b => b.setAttribute('aria-selected', String(b.dataset.kind === f.kind)));
  $('jrLayout').querySelectorAll('button').forEach(b => b.setAttribute('aria-selected', String(b.dataset.layout === tb.layout)));
  const chips = [];
  if (f.period) chips.push(h('button', { class: 'jr-chip', onclick: () => { f.period = ''; tbRender(); } }, tbPeriodName(f.period) + ' ×'));
  if (f.day) chips.push(h('button', { class: 'jr-chip', onclick: () => { f.day = ''; tbRender(); } }, tbLongDate(f.day) + ' ×'));
  if (f.tag) chips.push(h('button', { class: 'jr-chip', onclick: () => { f.tag = ''; tbRender(); } }, '#' + f.tag + ' ×'));
  if (f.q.trim()) chips.push(h('span', { class: 'jr-chip plain' }, `„${f.q.trim()}“`,
    tb.ftState && tb.ftState.done < tb.ftState.total ? h('span', { class: 'muted small' }, ` · Volltext ${tb.ftState.done} von ${tb.ftState.total} …`) : null));
  const out = [];
  tbDayPanel(f.day || today);
  if (chips.length) out.push(h('div', { class: 'jr-filters' }, chips, h('span', { class: 'muted small' }, all.length === 1 ? '1 Objekt' : all.length + ' Objekte'),
    all.length ? h('button', { class: 'linkish small', title: 'Diese Auswahl als eine OneNote-Seite ausgeben', onclick: () => tbExportRange(all) }, '→ OneNote') : null));
  if (!all.length) {
    out.push(h('div', { class: 'jr-empty' }, !tb.loaded ? 'Das Tagebuch wird geladen …'
      : chips.length || f.kind ? (tb.ftState && tb.ftState.done < tb.ftState.total ? 'Volltext wird durchsucht …' : 'Nichts gefunden.') : h('span', {}, 'Noch keine Einträge. ', h('button', { class: 'primary', onclick: () => tbEdit(null, { kind: 'eintrag' }) }, 'Ersten Eintrag schreiben'))));
  } else if (f.period.length === 4 && !f.day && tb.layout !== 'netz') {
    out.push(tbYearView(f.period, all));
  } else if (tb.layout === 'netz') {
    out.push(tbGraph(all));
  } else if (tb.layout === 'raster') {
    // je Monat ein schmaler Streifen und darunter das Raster dieses Monats
    let month = '', grid = null;
    for (const m of items) {
      const mk = m.date.slice(0, 7);
      if (mk !== month) {
        month = mk;
        out.push(h('div', { class: 'jr-gridmonth' }, h('span', {}, fmtDate(parseDay(m.date), { month: 'long', year: 'numeric' })), h('i', {})));
        out.push(grid = h('div', { class: 'jr-grid' }));
      }
      grid.append(tbCard(m, true));
    }
  } else {
    let month = '', group = null;
    for (const m of items) {
      const mk = m.date.slice(0, 7);
      if (mk !== month) { month = mk; out.push(h('h2', { class: 'jr-month' }, fmtDate(parseDay(m.date), { month: 'long', year: 'numeric' }))); group = null; }
      if (!group || group.date !== m.date) {
        const d = parseDay(m.date), cards = h('div', { class: 'jr-cards' });
        group = { date: m.date, cards };
        out.push(h('section', { class: 'jr-day' },
          h('div', { class: 'jr-date' + (m.date === today ? ' today' : '') }, h('b', {}, String(d.getDate())), h('span', {}, DAY_NAMES[(d.getDay() + 6) % 7])),
          cards));
      }
      group.cards.append(tbCard(m, false));
    }
  }
  if (tb.layout !== 'netz' && all.length > items.length) out.push(h('div', { class: 'jr-moreload' }, h('button', { class: 'ghost', onclick: () => tbMore() }, `Weitere ${Math.min(40, all.length - items.length)} zeigen`)));
  list.replaceChildren(...out);
  tbFillImages(list);
  tbRenderCal(); tbRenderTags(); tbRenderArchive();
  // beim Scrollen von selbst nachladen, sobald das Ende der Liste in Sicht kommt
  if (tbMoreObs) tbMoreObs.disconnect();
  const more = list.querySelector('.jr-moreload');
  if (more && 'IntersectionObserver' in window) (tbMoreObs = new IntersectionObserver(es => { if (es.some(e => e.isIntersecting)) tbMore(); }, { rootMargin: '600px 0px' })).observe(more);
}
let tbMoreObs = null;
function tbMore() {
  const list = $('jrList'), top = list.scrollTop, wtop = window.scrollY;
  if (tbMoreObs) tbMoreObs.disconnect();
  tb.shown += 40; tbRender();
  list.scrollTop = top; window.scrollTo(0, wtop);
}
function tbToday() {   // alle Auswahl aufheben und zum heutigen Tag oben in der Liste
  const f = tb.filter; f.day = ''; f.period = ''; f.tag = ''; tb.shown = 40; tb.month = null; tb.archYear = '';
  if (f.q) { f.q = ''; $('jrSearch').value = ''; tbSearch(''); } else tbRender();
  $('jrList').scrollTop = 0; window.scrollTo(0, 0);
}
function tbRenderCal() {
  const host = $('jrCal'), base = tb.month || startOfDay(new Date());
  const y = base.getFullYear(), mo = base.getMonth(), first = new Date(y, mo, 1), last = new Date(y, mo + 1, 0);
  const has = new Set(tbLive().map(m => m.date)), today = dayKey(new Date());
  const cells = [];
  for (let d = mondayOf(first); d <= last || (d.getDay() + 6) % 7 !== 0; d = addDays(d, 1)) {
    const k = dayKey(d);
    cells.push(h('button', {
      class: 'jr-cal-d' + (d.getMonth() !== mo ? ' other' : '') + (has.has(k) ? ' has' : '') + (k === today ? ' today' : '') + (k === tb.filter.day ? ' sel' : ''),
      title: has.has(k) ? 'Einträge an diesem Tag zeigen' : '',
      onclick: () => { tb.filter.day = tb.filter.day === k ? '' : k; tb.filter.period = ''; tb.shown = 40; tbRender(); }
    }, String(d.getDate())));
  }
  host.replaceChildren(
    h('div', { class: 'jr-cal-head' },
      h('button', { type: 'button', class: 'jr-cal-today', title: 'Zum heutigen Tag springen', onclick: tbToday }, 'Heute'),
      h('span', { class: 'spacer' }),
      h('button', { class: 'icon-btn', 'aria-label': 'Vormonat', onclick: () => { tb.month = new Date(y, mo - 1, 1); tbRenderCal(); } }, '‹'),
      h('button', { type: 'button', class: 'jr-cal-title', title: 'Alle Einträge dieses Monats zeigen', onclick: () => tbSetPeriod(dayKey(first).slice(0, 7)) }, fmtDate(first, { month: 'long', year: 'numeric' })),
      h('button', { class: 'icon-btn', 'aria-label': 'Nächster Monat', onclick: () => { tb.month = new Date(y, mo + 1, 1); tbRenderCal(); } }, '›')),
    h('div', { class: 'jr-cal-grid' }, DAY_NAMES.map(n => h('span', { class: 'jr-cal-n' }, n)), cells));
}
function tbRenderTags() {
  const count = new Map();
  for (const m of tbLive()) for (const t of m.tags || []) { const k = t.toLowerCase(), c = count.get(k); count.set(k, c ? { t: c.t, n: c.n + 1 } : { t, n: 1 }); }
  const tags = [...count.values()].sort((a, b) => b.n - a.n || a.t.localeCompare(b.t, 'de'));
  $('jrTags').replaceChildren(...(tags.length ? tags.map(({ t, n }) => h('button', { type: 'button', class: 'jr-tag' + (tb.filter.tag.toLowerCase() === t.toLowerCase() ? ' on' : ''), onclick: () => tbFilterTag(t) }, '#' + t, h('small', {}, ' ' + n)))
    : [h('span', { class: 'muted small' }, 'Tags entstehen beim Schreiben mit #wort oder im Feld „Tags“.')]));
  const dl = $('jrTagList'); if (dl) dl.replaceChildren(...tags.map(({ t }) => h('option', { value: t })));
}

/* ---------- Karte „Notizen“ in der Tagesansicht von MyWeek ---------- */
function tbRenderDayCard() {
  const host = $('tbDay'); if (!host) return;
  const day = dayKey(state.anchor);
  const items = tbLive().filter(m => m.date === day && m.kind === 'notiz').sort((a, b) => (a.time || '').localeCompare(b.time || ''));
  host.replaceChildren(...items.map(m => h('button', { class: 'tb-day-item', onclick: () => tbRead(m.id) },
    h('span', { class: 'tb-day-time' }, m.time || '–'),
    h('span', { class: 'tb-day-title' }, tbTitleOf(m)),
    m.thumbs && m.thumbs.length ? h('span', { class: 'tb-day-img', title: m.thumbs.length + ' Bild(er)' }, '▣') : null)));
  const can = !!(state.account || state.demo);
  $('tbWriteBtn').disabled = !can; $('tbOpenBtn').disabled = !can;
}
function tbRefreshViews() { tbRender(); tbRenderDayCard(); renderSelection(); }
// In der Karte „Termin und OneNote“: Tagebuch-Notizen zum gewählten Termin
function tbEventNotes(e) {
  if (!state.account && !state.demo) return null;
  const notes = tbLive().filter(m => m.event && m.event.id === e.id);
  return h('div', { class: 'tb-evnotes' }, notes.map(m => h('button', { class: 'tb-day-item', onclick: () => tbRead(m.id) }, h('span', { class: 'tb-day-title' }, '✎ ' + tbTitleOf(m)))),
    h('button', { class: 'ghost', onclick: () => tbEdit(null, { kind: 'notiz', date: dayKey(evStart(e)), event: e, title: e.subject || '' }) }, '✎ Notiz im Tagebuch'));
}

/* ---------- Einzelansicht ---------- */
async function tbRead(id) {
  const m = tb.index.items[id]; if (!m || m.deleted) return;
  const d = $('jrDlg');
  d.className = 'dlg jr-dlg read';
  d.replaceChildren(h('div', { class: 'jr-read' }, h('p', { class: 'muted' }, 'Wird geladen …')));
  tbShowDlg();
  try {
    const o = await tbGetObj(id);
    const body = h('div', { class: 'jr-text' }); body.innerHTML = tbRich(o.text);
    const photos = tbPhotoStrip(o.images);
    d.replaceChildren(h('div', { class: 'jr-read' },
      h('div', { class: 'jr-read-head' },
        h('div', { class: 'jr-meta' }, h('span', { class: 'jr-kind' }, TB_KIND[o.kind]), h('span', {}, tbLongDate(o.date) + (o.time ? ', ' + o.time + ' Uhr' : '')),
          o.weather ? h('span', { title: tbWxTitle(o.weather) }, tbWx(o.weather) + (o.weather.place ? ' · ' + o.weather.place : '')) : null,
          o.event ? h('span', { class: 'jr-evtag' }, '📅 ' + o.event.subject + (o.event.when ? ' · ' + o.event.when : '')) : null),
        h('span', { class: 'spacer' }),
        o.onenote ? h('button', { class: 'ghost', title: 'Die ausgegebene Seite in OneNote öffnen', onclick: async () => { await resolveLink(o.onenote); openOneNote(o.onenote); } }, 'In OneNote') : null,
        h('button', { class: 'ghost', title: o.onenote ? 'Neu nach OneNote ausgeben (ersetzt die bisherige Seite)' : 'Als Seite in OneNote ausgeben (Persönlich › Tagebuch)', onclick: () => tbExportObj(o) }, o.onenote ? '↻' : '→ OneNote'),
        o.kind === 'notiz' ? h('button', { class: 'ghost', title: 'An den markierten Zweig im Mindmap Schreibstudio schicken (dort bestätigen)', onclick: e => tbToStudio(o, e.currentTarget) }, '→ Schreibstudio') : null,
        h('button', { class: 'ghost', onclick: () => tbEdit(o) }, 'Bearbeiten'),
        h('button', { class: 'icon-btn', 'aria-label': 'Schließen', title: 'Schließen (Esc)', onclick: tbLeaveDlg }, '×')),
      o.title ? h('h2', { class: 'jr-read-title' }, o.title) : null,
      body, photos,
      o.tags.length ? h('div', { class: 'jr-tags' }, o.tags.map(tbTagBtn)) : null,
      ...tbRelated(o)));
    tbFillImages(d);
  } catch (e) {
    d.replaceChildren(h('div', { class: 'jr-read' }, h('p', { class: 'dlg-hint error' }, 'Konnte nicht geladen werden: ' + errText(e)), h('div', { class: 'dlg-actions' }, h('span', { class: 'spacer' }), h('button', { class: 'ghost', onclick: tbLeaveDlg }, 'Schließen'))));
  }
}

// Unter dem Text: wer auf dieses Objekt verweist ([[Titel]]) und was die meisten Tags teilt
function tbRelated(o) {
  const me = tbNorm(o.title), live = tbLive().filter(x => x.id !== o.id);
  const back = me ? live.filter(x => (x.refs || []).includes(me)) : [];
  const out = tbRefsOf(o.text).map(tbFindByTitle).filter(x => x && x.id !== o.id && !back.includes(x));
  const lc = new Set(o.tags.map(tbNorm)), seen = new Set([...back, ...out]);
  const rel = lc.size ? live.filter(x => !seen.has(x)).map(x => [x, (x.tags || []).filter(t => lc.has(tbNorm(t))).length]).filter(([, n]) => n)
    .sort((a, b) => b[1] - a[1] || b[0].date.localeCompare(a[0].date)).slice(0, 5).map(([x]) => x) : [];
  const list = (label, arr) => arr.length ? h('section', { class: 'jr-refs' }, h('h4', {}, label), arr.map(x => h('button', { type: 'button', class: 'jr-ref', onclick: () => tbRead(x.id) },
    h('span', { class: 'jr-kind ' + x.kind }, TB_KIND[x.kind]), h('span', { class: 'jr-ref-title' }, tbTitleOf(x)), h('span', { class: 'muted small' }, tbShortDate(x.date))))) : null;
  return [list('Verweist auf', out), list('Erwähnt in', back), list('Ähnlich (gleiche Tags)', rel)];
}

/* ---------- Schreiben und Bearbeiten ---------- */
/* ---------- Teilen aus anderen Apps (Android, installierte Web-App: share_target im Manifest) ---------- */
const TB_SHARE = 'mw-share';
function tbShareTake(q) {
  if (!q.has('text') && !q.has('title') && !q.has('url')) return;
  const title = (q.get('title') || '').trim(), text = (q.get('text') || '').trim(), url = (q.get('url') || '').trim();
  const body = [text || title, url && !text.includes(url) ? url : ''].filter(Boolean).join('\n');
  if (body) sessionStorage.setItem(TB_SHARE, JSON.stringify({ title: text && title && title !== text && !/^letterly$/i.test(title) ? title : '', text: body }));
  history.replaceState(null, '', location.pathname);
}
function tbSharePending() {
  let s = null; try { s = JSON.parse(sessionStorage.getItem(TB_SHARE) || 'null'); } catch { }
  if (!s || (!state.account && !state.demo)) return;
  sessionStorage.removeItem(TB_SHARE);
  if (!tb.open) tbOpenJournal();
  tbEdit(null, { kind: 'notiz', title: s.title, text: s.text });
  status('Geteilter Text ist als neue Notiz geöffnet – prüfen und speichern.');
}
/* ---------- Notizfenster (Desktop): nur der Editor, nach dem Speichern gleich die nächste leere Notiz ---------- */
async function tbQuickStart() {
  $('quickBar').append($('status'));
  const pin = $('quickPin'); let on = false;
  const setPin = v => {
    on = v; pin.setAttribute('aria-pressed', String(v));
    pin.title = v ? 'Bleibt im Vordergrund – zum Ausschalten klicken' : 'Immer im Vordergrund halten';
    try { localStorage.setItem('mw-notiz-oben', v ? '1' : '0'); } catch { }
    if (HOST) HOST.postMessage('notiz:oben:' + (v ? 1 : 0));
  };
  pin.onclick = () => setPin(!on);
  try { setPin(localStorage.getItem('mw-notiz-oben') !== '0'); } catch { setPin(true); }
  $('quickJournal').onclick = () => { if (HOST) HOST.postMessage('app:journal'); };
  $('jrDlg').addEventListener('close', () => setTimeout(tbQuickNew, 0));
  if (!state.demo) {
    status('Tagebuch wird geladen …', 'busy');
    await tbLoad(true);
    if (!tb.loaded) return status('Das Tagebuch konnte nicht geladen werden – bitte im Journal-Fenster anmelden und das Notizfenster neu öffnen.', 'error');
    status('');
  }
  tbQuickNew();
}
function tbQuickNew() { if (!$('jrDlg').open && (state.account || state.demo)) tbEdit(null, { kind: 'notiz' }); }

function tbDraftGet(o) {
  if (state.demo) return null;
  try {
    const d = JSON.parse(localStorage.getItem(TB_DRAFT) || 'null');
    if (d && d.base === (o ? o.id : null) && (!o || d.baseUpdated === o.updated)) return d;
  } catch { }
  return null;
}
function tbDraftClear() { try { localStorage.removeItem(TB_DRAFT); } catch { } }
let tbDraftTimer = null;
function tbDirty() {
  const ed = tb.ed; if (!ed) return;
  ed.dirty = true; clearTimeout(tbDraftTimer);
  if (state.demo) return;
  tbDraftTimer = setTimeout(() => {
    if (tb.ed !== ed) return;
    try { localStorage.setItem(TB_DRAFT, JSON.stringify({ base: ed.o ? ed.o.id : null, baseUpdated: ed.o ? ed.o.updated : null, at: Date.now(), ...ed.read() })); } catch { }
  }, 500);
}
function tbGrow(ta) { ta.style.height = 'auto'; ta.style.height = Math.min(ta.scrollHeight + 2, window.innerHeight * 0.62) + 'px'; }

function tbEdit(o, opts = {}) {
  if (!state.account && !state.demo) return status('Bitte zuerst mit Microsoft anmelden oder „Demo“ wählen.', 'error');
  const now = new Date(), today = dayKey(now), draft = tbDraftGet(o), src = draft || o || {};
  const ed = tb.ed = {
    o, kind: src.kind || opts.kind || 'eintrag', tags: [...(src.tags || [])], weather: o ? o.weather || null : null, dirty: !!draft,
    event: o ? o.event || null : opts.event ? { id: opts.event.id, subject: opts.event.subject || '', when: tbTimeOf(opts.event) } : null,
    imgs: o ? o.images.map(i => ({ ...i })) : [], removed: []
  };
  if (opts.text) ed.dirty = true;
  const date = src.date || opts.date || today;
  const time = src.time != null ? src.time : (date === today ? hhmm(now) : '');
  const hint = h('p', { class: 'dlg-hint' });
  const say = (text, kind) => { hint.className = 'dlg-hint' + (kind ? ' ' + kind : ''); hint.replaceChildren(...[].concat(text || [])); };

  const kindSeg = h('div', { class: 'segmented' }, Object.entries(TB_KIND).map(([k, label]) => h('button', {
    type: 'button', 'aria-selected': String(ed.kind === k),
    onclick: e => { ed.kind = k; kindSeg.querySelectorAll('button').forEach(b => b.setAttribute('aria-selected', String(b === e.currentTarget))); tbDirty(); }
  }, label)));
  const fDate = h('input', { type: 'date', value: date, required: true, 'aria-label': 'Datum', oninput: () => { tbDirty(); loadEvSel(); } });
  /* Termin des Tages (Outlook) */
  const fEvent = h('select', { class: 'jr-evsel', 'aria-label': 'Termin', title: 'Mit einem Termin dieses Tages verknüpfen', onchange: () => {
    const v = fEvent.value, e = (fEvent._list || []).find(x => x.id === v);
    ed.event = e ? { id: e.id, subject: e.subject || '', when: tbTimeOf(e) } : v && ed.event && ed.event.id === v ? ed.event : null; tbDirty();
  } });
  const loadEvSel = () => {
    const day = fDate.value, keep = ed.event;
    const fill = list => {
      const evs = list.filter(e => evDays(e).includes(day)).sort((a, b) => evStart(a) - evStart(b)); fEvent._list = evs;
      const opts2 = [h('option', { value: '' }, evs.length ? '📅 Kein Termin' : '📅 Keine Termine an diesem Tag'), ...evs.map(e => h('option', { value: e.id }, (e.isAllDay ? '' : fmtTime(evStart(e)) + ' ') + (e.subject || '(Ohne Titel)')))];
      if (keep && !evs.some(e => e.id === keep.id)) opts2.push(h('option', { value: keep.id }, '📅 ' + keep.subject));
      fEvent.replaceChildren(...opts2); fEvent.value = keep ? keep.id : '';
    };
    if (!day || (!state.account && !state.demo)) { fEvent.classList.add('hidden'); return; }
    fEvent.classList.remove('hidden'); fill([]);
    tbEventsOn(day).then(list => { if (fDate.value === day && tb.ed === ed) fill(list); }, () => { });
  };
  const fTime = h('input', { type: 'time', value: time, 'aria-label': 'Uhrzeit', oninput: tbDirty });
  const fTitle = h('input', { class: 'jr-title-in', placeholder: 'Überschrift (optional)', 'aria-label': 'Überschrift', value: src.title || opts.title || '', oninput: tbDirty });
  const fText = h('textarea', { class: 'jr-text-in', rows: '8', placeholder: 'Was war heute? …  (#tag, [[Titel]] verknüpft, [ ] Aufgabe → To Do, **fett**, - Liste)', 'aria-label': 'Text', oninput: () => { tbGrow(fText); tbDirty(); renderSug(); } });
  fText.value = [src.text, opts.text].filter(Boolean).join('\n\n');
  /* Verknüpfen: nach „[[“ erscheinen passende Titel */
  const sug = h('div', { class: 'jr-suggest hidden', role: 'listbox' });
  const linkCtx = () => { const pos = fText.selectionStart, m = fText.value.slice(0, pos).match(/\[\[([^\[\]\n]{0,60})$/); return m ? { q: m[1], start: pos - m[1].length } : null; };
  const pickLink = title => {
    const c = linkCtx(); if (!c) return;
    const after = fText.value.slice(fText.selectionStart).replace(/^\]\]/, '');
    fText.value = fText.value.slice(0, c.start) + title + ']]' + after;
    const p = c.start + title.length + 2; fText.setSelectionRange(p, p); fText.focus();
    sug.classList.add('hidden'); tbDirty();
  };
  const renderSug = () => {
    const c = linkCtx(); if (!c) { sug.classList.add('hidden'); return; }
    const q = tbNorm(c.q), hits = tbLive().filter(m => m.title && (!o || m.id !== o.id) && tbNorm(m.title).includes(q)).sort((a, b) => b.date.localeCompare(a.date)).slice(0, 6);
    const items = hits.map(m => h('button', { type: 'button', class: 'jr-sug', onmousedown: e => { e.preventDefault(); pickLink(m.title); } },
      h('span', { class: 'jr-kind ' + m.kind }, TB_KIND[m.kind]), h('span', { class: 'jr-ref-title' }, m.title), h('span', { class: 'muted small' }, tbShortDate(m.date))));
    if (q && !hits.some(m => tbNorm(m.title) === q)) items.push(h('button', { type: 'button', class: 'jr-sug new', onmousedown: e => { e.preventDefault(); pickLink(c.q.trim()); } }, `Neu verknüpfen: „${c.q.trim()}“`));
    if (!items.length) items.push(h('span', { class: 'muted small jr-sug-hint' }, 'Titel tippen …'));
    sug.replaceChildren(...items); sug.classList.remove('hidden');
  };
  fText.addEventListener('keydown', e => {
    if (sug.classList.contains('hidden')) return;
    if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); sug.classList.add('hidden'); }
    else if ((e.key === 'Enter' || e.key === 'Tab') && !e.ctrlKey) { const b = sug.querySelector('button'); if (b) { e.preventDefault(); b.dispatchEvent(new MouseEvent('mousedown')); } }
  });
  fText.addEventListener('click', renderSug);
  fText.addEventListener('blur', () => setTimeout(() => sug.classList.add('hidden'), 150));
  const linkBtn = h('button', { type: 'button', class: 'ghost', title: 'Mit einer Notiz oder einem Eintrag verknüpfen ([[Titel]])', onmousedown: e => e.preventDefault(), onclick: () => {
    const a = fText.selectionStart, b = fText.selectionEnd, sel = fText.value.slice(a, b);
    fText.setRangeText('[[' + sel + (sel ? ']]' : ''), a, b, 'end'); fText.focus(); tbDirty();
    if (!sel) renderSug();
  } }, '🔗 Verknüpfen');

  const taskBtn = h('button', { type: 'button', class: 'ghost', title: 'Zeile „[ ] …“ wird beim Speichern zur Aufgabe in Microsoft To Do (fällig am Datum oben)', onmousedown: e => e.preventDefault(), onclick: () => {
    const a = fText.selectionStart, v = fText.value, ls = v.lastIndexOf('\n', a - 1) + 1, line = v.slice(ls, a);
    fText.setRangeText(line.trim() ? '\n[ ] ' : '[ ] ', a, fText.selectionEnd, 'end'); fText.focus(); tbGrow(fText); tbDirty();
  } }, '☐ Aufgabe');
  // Notizfenster: kein Datum zum Wählen – neue Notizen bekommen immer den Augenblick des Speicherns
  const quickNow = QUICK && !o;
  if (quickNow) { fDate.hidden = true; fTime.hidden = true; }
  ed.read = () => { const n = new Date(); return { kind: ed.kind, date: quickNow ? dayKey(n) : fDate.value, time: quickNow ? hhmm(n) : fTime.value, title: fTitle.value, text: fText.value, tags: [...ed.tags] }; };

  /* Bilder */
  const strip = h('div', { class: 'jr-strip' });
  const renderStrip = () => {
    strip.replaceChildren(...ed.imgs.map(i => h('figure', {},
      h('img', i.url ? { src: i.url, alt: '' } : { 'data-img': i.id + '-k.jpg', alt: '' }),
      h('button', { type: 'button', class: 'jr-x', title: 'Bild entfernen', 'aria-label': 'Bild entfernen', onclick: () => { ed.imgs = ed.imgs.filter(x => x !== i); if (!i.fresh) ed.removed.push(i.id); renderStrip(); tbDirty(); } }, '×'))));
    tbFillImages(strip);
  };
  const addFiles = async input => {
    const files = [...input.files]; input.value = ''; if (!files.length) return;
    say(files.length === 1 ? 'Bild wird vorbereitet …' : `${files.length} Bilder werden vorbereitet …`);
    const errs = [];
    for (const f of files) {
      try {
        const big = await tbResize(f, 2000, 0.85), small = await tbResize(f, 480, 0.8);
        ed.imgs.push({ id: tbId('b'), w: big.w, h: big.h, fresh: true, full: big.blob, thumb: small.blob, url: URL.createObjectURL(small.blob) });
      } catch (e) { errs.push(errText(e)); }
    }
    renderStrip(); tbDirty(); say(errs.join(' '), errs.length ? 'error' : '');
  };
  const fFiles = h('input', { type: 'file', accept: 'image/*', multiple: true, class: 'hidden', onchange: e => addFiles(e.target) });
  const fCam = h('input', { type: 'file', accept: 'image/*', capture: 'environment', class: 'hidden', onchange: e => addFiles(e.target) });

  /* Tags */
  const tagBox = h('div', { class: 'jr-tagedit' });
  const fTag = h('input', { placeholder: ed.tags.length ? 'Tag …' : 'Tags, z. B. natur, familie …', list: 'jrTagList', 'aria-label': 'Tag hinzufügen' });
  const addTag = () => { const v = fTag.value.replace(/,/g, ' ').trim(); fTag.value = ''; if (!v) return; ed.tags = tbTagsOf([...ed.tags, ...v.split(/\s+/)], ''); renderTags(); tbDirty(); };
  fTag.addEventListener('keydown', e => {
    if (e.key === 'Enter' || e.key === ',' || e.key === ' ') { e.preventDefault(); addTag(); }
    else if (e.key === 'Backspace' && !fTag.value && ed.tags.length) { ed.tags.pop(); renderTags(); tbDirty(); }
  });
  fTag.addEventListener('blur', addTag);
  const renderTags = () => tagBox.replaceChildren(...ed.tags.map(t => h('span', { class: 'jr-tag on' }, '#' + t, h('button', { type: 'button', class: 'jr-tag-x', 'aria-label': 'Tag entfernen', onclick: () => { ed.tags = ed.tags.filter(x => x !== t); renderTags(); tbDirty(); } }, '×'))), fTag);

  /* Wetter (nur bei neuen Einträgen von heute, Ort aus der Wetteranzeige) */
  const wxBox = h('span', { class: 'jr-wx' });
  const renderWx = () => wxBox.replaceChildren(...(ed.weather ? [h('span', { title: tbWxTitle(ed.weather) }, tbWx(ed.weather) + (ed.weather.place ? ' ' + ed.weather.place : '')), h('button', { type: 'button', class: 'jr-tag-x', title: 'Wetter nicht speichern', onclick: () => { ed.weather = null; renderWx(); tbDirty(); } }, '×')] : []));
  if (!o && date === today) tbWeatherNow().then(w => { if (w && tb.ed === ed) { ed.weather = w; renderWx(); } });

  /* Diktieren */
  let mic = null;
  if (tbCanDictate()) mic = h('button', { type: 'button', class: 'ghost jr-mic', title: 'Diktieren (Sprache → Text)', onclick: () => tbDictate(fText, mic, say) }, '🎤 Diktieren');
  const micHint = !mic && HOST ? h('span', { class: 'muted small', title: 'Windows-Spracheingabe' }, 'Diktieren: Windows-Taste + H') : null;

  const form = h('form', { class: 'jr-form', autocomplete: 'off', onsubmit: e => { e.preventDefault(); tbSave(say); } },
    h('div', { class: 'dlg-head' }, h('h2', {}, o ? 'Bearbeiten' : 'Neu'), kindSeg),
    h('div', { class: 'jr-when' }, fDate, fTime, fEvent, wxBox),
    fTitle, fText, sug,
    h('div', { class: 'jr-tools' },
      MOBILE ? h('button', { type: 'button', class: 'ghost', onclick: () => fCam.click() }, '📷 Foto') : null,
      h('button', { type: 'button', class: 'ghost', onclick: () => fFiles.click() }, MOBILE ? '🖼 Bilder' : '🖼 Bilder hinzufügen'),
      linkBtn, taskBtn, mic, micHint, fFiles, fCam),
    strip,
    h('label', { class: 'jr-taglabel' }, 'Tags', tagBox),
    hint,
    h('div', { class: 'dlg-actions' },
      o ? h('button', { type: 'button', class: 'ghost danger-text', onclick: () => tbDelete(o, say) }, 'Löschen') : null,
      h('span', { class: 'spacer' }),
      h('button', { type: 'button', class: 'ghost', onclick: tbLeaveDlg }, 'Abbrechen'),
      h('button', { type: 'submit', class: 'primary jr-save' }, 'Speichern')));
  form.addEventListener('keydown', e => { if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) { e.preventDefault(); tbSave(say); } });

  const d = $('jrDlg');
  d.className = 'dlg jr-dlg edit';
  d.replaceChildren(form);
  renderStrip(); renderTags(); renderWx(); loadEvSel();
  tbShowDlg();
  tbGrow(fText);
  if (draft) say(['Entwurf vom ' + new Date(draft.at || Date.now()).toLocaleString('de-DE', { dateStyle: 'short', timeStyle: 'short' }) + ' wiederhergestellt. ',
    h('button', { type: 'button', class: 'linkish', onclick: () => { tbDraftClear(); ed.dirty = false; tbEdit(o, opts); } }, 'Verwerfen')]);
  if (!MOBILE) fText.focus();
}

async function tbSave(say) {
  const ed = tb.ed; if (!ed) return;
  const f = ed.read(), title = f.title.trim(); let text = f.text.replace(/\s+$/, '');
  if (!f.date) return say('Bitte ein Datum angeben.', 'error');
  if (!text && !title && !ed.imgs.length) return say('Bitte etwas schreiben oder ein Bild hinzufügen.', 'error');
  const now = new Date().toISOString(), o = ed.o;
  const obj = {
    v: 1, ...(o || {}), id: o ? o.id : tbId(f.kind === 'notiz' ? 'n' : 'e'), kind: f.kind, date: f.date, time: f.time, title, text,
    event: ed.event || null, tags: tbTagsOf(f.tags, text), images: ed.imgs.map(i => ({ id: i.id, w: i.w, h: i.h })),
    weather: !o && f.date !== dayKey(new Date()) ? null : ed.weather, created: o ? o.created : now, updated: now
  };
  const btn = $('jrDlg').querySelector('.jr-save'); btn.disabled = true;
  const queued = async () => {   // ohne Netz: auf dem Gerät behalten und später übertragen
    await tbQueueSave(obj, ed);
    tbDraftClear(); clearTimeout(tbDraftTimer); ed.dirty = false;
    tbLeaveDlg(); tbRefreshViews();
    status('Ohne Netz gespeichert – wird übertragen, sobald wieder Verbindung besteht.');
  };
  try {
    if (!tbOnline()) return await queued();
    const wait = (await tbOut.get()).find(x => x.obj.id === obj.id);   // war schon ohne Netz gespeichert: dessen Bilder mitnehmen
    if (wait && wait.imgs.length) { say('Bilder werden nachgeladen …'); await tbUploadImgs(wait.imgs.filter(id => obj.images.some(x => x.id === id))); }
    const fresh = ed.imgs.filter(i => i.fresh);
    for (let n = 0; n < fresh.length; n++) {
      const i = fresh[n];
      say(fresh.length > 1 ? `Bild ${n + 1} von ${fresh.length} wird hochgeladen …` : 'Bild wird hochgeladen …');
      await tbStore.saveImg(i.id + '.jpg', i.full);
      await tbStore.saveImg(i.id + '-k.jpg', i.thumb);
      if (!state.demo) { tbDb.set(tbKey('img:' + i.id + '.jpg'), i.full); tbDb.set(tbKey('img:' + i.id + '-k.jpg'), i.thumb); }
      tb.urls.set(i.id + '-k.jpg', Promise.resolve(i.url));
      i.fresh = false; i.full = i.thumb = null;
    }
    const tk = await tbTasksFromText(text, f.date);
    if (tk.n) { obj.text = text = tk.text; $('jrDlg').querySelector('.jr-text-in').value = text; }
    if (tk.err) throw new Error('Aufgabe konnte nicht angelegt werden: ' + errText(tk.err));
    say('Wird gespeichert …');
    await tbStore.saveObj(obj);
    tb.objs.set(obj.id, obj); if (!state.demo) tbDb.set(tbKey('obj:' + obj.id), obj);
    await tbPushIndex([tbMeta(obj)]);
    for (const id of [...ed.removed, ...(wait ? wait.removed : [])]) { tbStore.delImg(id + '.jpg').catch(() => { }); tbStore.delImg(id + '-k.jpg').catch(() => { }); }
    if (wait) await tbOut.set((await tbOut.get()).filter(x => x.obj.id !== obj.id));
    tbDraftClear(); clearTimeout(tbDraftTimer); ed.dirty = false;
    tbLeaveDlg(); tbRefreshViews();
    const tkMsg = tk.n ? (tk.n === 1 ? ' 1 Aufgabe in To Do angelegt.' : ` ${tk.n} Aufgaben in To Do angelegt.`) : '';
    status((state.demo ? 'Gespeichert (Demo – nur in diesem Fenster).' : 'Im Tagebuch gespeichert.') + tkMsg);
  } catch (e) {
    if (tbOffline(e)) { try { return await queued(); } catch { } }
    say('Speichern fehlgeschlagen: ' + errText(e) + (state.demo ? '' : ' – der Text bleibt als Entwurf erhalten.'), 'error');
  } finally { btn.disabled = false; }
}

async function tbDelete(o, say) {
  const name = o.title || `${TB_KIND[o.kind]} vom ${tbShortDate(o.date)}`;
  if (!confirm(`„${name}“ löschen?` + (state.demo ? '' : '\nText und Bilder kommen in den Papierkorb von OneDrive und lassen sich dort wiederherstellen.'))) return;
  try {
    say('Wird gelöscht …');
    const box = await tbOut.get();
    if (box.some(x => x.obj.id === o.id)) await tbOut.set(box.filter(x => x.obj.id !== o.id));   // nicht mehr übertragen
    await tbPushIndex([{ id: o.id, deleted: true, updated: new Date().toISOString() }]);
    tb.objs.delete(o.id);
    await tbStore.delObj(o.id).catch(() => { });
    for (const i of o.images) { tbStore.delImg(i.id + '.jpg').catch(() => { }); tbStore.delImg(i.id + '-k.jpg').catch(() => { }); }
    tbDraftClear(); if (tb.ed) tb.ed.dirty = false;
    tbLeaveDlg(); tbRefreshViews(); status('Gelöscht.');
  } catch (e) { say('Löschen fehlgeschlagen: ' + errText(e), 'error'); }
}

/* ---------- Diktieren (Spracherkennung des Browsers; im Windows-Fenster stattdessen Windows-Taste + H) ---------- */
const tbSR = () => window.SpeechRecognition || window.webkitSpeechRecognition;
const tbCanDictate = () => !!tbSR() && !HOST;
function tbStopDictation() { const r = tb.rec; if (r) { r.wanted = false; try { r.stop(); } catch { } } }
function tbSpoken(t) {
  return t.replace(/\s*\bneuer absatz\b\s*/gi, '\n\n').replace(/\s*\bneue zeile\b\s*/gi, '\n');
}
function tbDictate(ta, btn, say) {
  if (tb.rec) { tbStopDictation(); return; }
  const SR = tbSR(), r = new SR();
  r.lang = 'de-DE'; r.interimResults = true; r.continuous = false; r.wanted = true;   // kurze Abschnitte, die sich selbst fortsetzen (auf Android zuverlässiger)
  let before = ta.value.slice(0, ta.selectionEnd ?? ta.value.length), after = ta.value.slice(ta.selectionEnd ?? ta.value.length);
  const join = (a, b) => {
    if (!b.trim()) return a;
    b = b.trim();
    if (!a || /[.!?:\n]\s*$/.test(a)) b = b.charAt(0).toUpperCase() + b.slice(1);
    return a + (!a || /[\s\n]$/.test(a) || /^\n/.test(b) ? '' : ' ') + b;
  };
  const show = interim => { ta.value = before + (interim ? (before && !/\s$/.test(before) ? ' ' : '') + interim : '') + after; tbGrow(ta); };
  r.onresult = e => {
    let interim = '';
    for (let i = e.resultIndex; i < e.results.length; i++) {
      const res = e.results[i];
      if (res.isFinal) { before = join(before, tbSpoken(res[0].transcript)); tbDirty(); }
      else interim += res[0].transcript;
    }
    show(interim);
  };
  r.onerror = e => {
    if (e.error === 'not-allowed' || e.error === 'service-not-allowed') { r.wanted = false; say('Das Mikrofon ist nicht freigegeben. Alternativ das Mikrofon der Handy-Tastatur benutzen.', 'error'); }
    else if (e.error === 'network') { r.wanted = false; say('Die Spracherkennung ist gerade nicht erreichbar.', 'error'); }
  };
  r.onend = () => {
    show('');
    if (r.wanted && tb.rec === r && $('jrDlg').open) { try { r.start(); return; } catch { } }
    tb.rec = null; btn.classList.remove('on'); btn.textContent = '🎤 Diktieren';
  };
  try { r.start(); } catch (e) { return say('Diktieren ließ sich nicht starten: ' + errText(e), 'error'); }
  tb.rec = r; btn.classList.add('on'); btn.textContent = '■ Diktat beenden';
  say('Sprich jetzt – „neuer Absatz“ beginnt einen neuen Absatz.');
}

/* ---------- Demo ---------- */
function tbPaint(seed) {
  const pals = [['#9ec5e8', '#f4e7d3', '#f6d28b', '#6f8f72'], ['#2f3e66', '#d98c6a', '#f3b56a', '#3c4a3e'], ['#cfd9e3', '#eef2f5', '#ffffff', '#93a6a0'], ['#6aa0c8', '#d9ecf5', '#fff1b8', '#4e7a5a']];
  const [a, b, sun, hill] = pals[seed % pals.length], c = document.createElement('canvas'); c.width = 1200; c.height = 900;
  const g = c.getContext('2d'), sky = g.createLinearGradient(0, 0, 0, 900); sky.addColorStop(0, a); sky.addColorStop(1, b);
  g.fillStyle = sky; g.fillRect(0, 0, 1200, 900);
  g.fillStyle = sun; g.beginPath(); g.arc(300 + seed * 170 % 600, 330, 70, 0, 7); g.fill();
  for (let l = 0; l < 3; l++) {
    g.fillStyle = hill; g.globalAlpha = 0.45 + l * 0.25; g.beginPath(); g.moveTo(0, 900);
    for (let x = 0; x <= 1200; x += 20) g.lineTo(x, 560 + l * 90 + Math.sin((x + seed * 97 + l * 300) / (140 + l * 40)) * (50 - l * 10));
    g.lineTo(1200, 900); g.fill();
  }
  g.globalAlpha = 1;
  return new Promise(r => c.toBlob(r, 'image/jpeg', 0.85));
}
function tbDemo() {
  if (tb.demo) return tb.demo;
  const d = tb.demo = { index: { v: 1, items: {} }, objs: {}, imgs: {} }, t = startOfDay(new Date());
  const wx = (code, temp) => { const [icon, text] = wmo(code); return { icon, text, temp, place: 'Freiburg' }; };
  let n = 0;
  const add = (days, time, kind, title, text, tags, pics, weather) => {
    const id = 'demo' + (++n), images = [];
    for (let i = 0; i < pics; i++) { const img = 'demobild' + n + '_' + i; d.imgs[img + '.jpg'] = tbPaint(n * 3 + i); images.push({ id: img, w: 1200, h: 900 }); }
    const at = addDays(t, -days).toISOString();
    const o = { v: 1, id, kind, date: dayKey(addDays(t, -days)), time, title, text, tags: tbTagsOf(tags, text), images, weather: weather || null, created: at, updated: at };
    d.objs[id] = o; d.index.items[id] = tbMeta(o);
  };
  add(0, '07:45', 'eintrag', 'Raureif am Feldrand', 'Früh hinaus, alles weiß überzogen. Die Gräser stehen wie aus Glas.\n\nAuf dem Rückweg kam die Sonne durch – für einen Moment war alles still. #natur #morgen', [], 1, wx(1, -3));
  add(1, '20:30', 'eintrag', 'Seminar und Nachklang', 'Gutes Gespräch über **Aufmerksamkeit** als Übung (siehe [[Gedanke zur Aufmerksamkeit]]).\n- Frage nach dem Verhältnis von Wahrnehmung und Begriff\n- Beispiel aus der Gartenarbeit\n\nNoch lange darüber nachgedacht.', ['seminar', 'bildung'], 0, wx(3, 4));
  add(1, '10:05', 'notiz', 'Gedanke zur Aufmerksamkeit', 'Aufmerksamkeit ist keine Menge, sondern eine Richtung. #idee #bildung', [], 0);
  add(3, '16:20', 'eintrag', 'Adventsmarkt', 'Kerzenduft, Gedränge, warmer Apfelsaft. Zwei Bilder vom Abend. #advent', ['stadt'], 2, wx(61, 6));
  add(5, '09:00', 'notiz', 'Lektüre: Wahrnehmung und Begriff', 'Kapitel 4 noch einmal lesen; Randnotizen übertragen. #lektüre', ['idee'], 0);
  add(8, '15:10', 'eintrag', 'Ruhiger Sonntag', 'Langer Spaziergang am Fluss, danach Tee und Musik. #natur', [], 1, wx(2, 7));
  return d;
}

/* ---------- Bedienelemente verbinden (aus bind() in app.js) ---------- */
function tbBind() {
  try { const l = localStorage.getItem('mw-tb-layout'); tb.layout = l === 'raster' || l === 'netz' ? l : 'liste'; tb.netObjs = localStorage.getItem('mw-tb-netobj') === '1'; } catch { }
  $('journalBtn').onclick = () => { tb.filter.kind = ''; tbOpenJournal(); };
  $('tbOpenBtn').onclick = () => { tb.filter.kind = 'notiz'; tbOpenJournal(); };
  $('jrBack').onclick = tbCloseJournal;
  $('jrNewEntry').onclick = () => tbEdit(null, { kind: 'eintrag', date: tb.filter.day || undefined });
  $('jrFab').onclick = () => tbEdit(null, { kind: 'eintrag', date: tb.filter.day || undefined });
  $('jrToday').onclick = tbToday;
  if (HOST && !QUICK) { $('jrNoteWin').classList.remove('hidden'); $('jrNoteWin').onclick = () => HOST.postMessage('app:notiz'); }
  $('jrNewNote').onclick = () => tbEdit(null, { kind: 'notiz', date: tb.filter.day || undefined });
  $('tbWriteBtn').onclick = () => tbEdit(null, { kind: 'notiz', date: dayKey(state.anchor) });
  $('jrSearch').addEventListener('input', e => tbSearch(e.target.value));
  $('jrKind').querySelectorAll('button').forEach(b => { b.onclick = () => { tb.filter.kind = b.dataset.kind; tb.shown = 40; tbRender(); }; });
  $('jrLayout').querySelectorAll('button').forEach(b => { b.onclick = () => { tb.layout = b.dataset.layout; try { localStorage.setItem('mw-tb-layout', tb.layout); } catch { } tbRender(); }; });
  const dlg = $('jrDlg');
  dlg.addEventListener('cancel', e => { e.preventDefault(); tbLeaveDlg(); });
  dlg.addEventListener('click', e => {
    if (e.target === dlg && dlg.classList.contains('read')) return tbLeaveDlg();   // Klick neben die Einzelansicht schließt sie
    const t = e.target.closest('.jr-text [data-tag]'); if (t) tbFilterTag(t.dataset.tag);
    const l = e.target.closest('.jr-text [data-link]'); if (l) tbOpenLink(l.dataset.link);
  });
  window.addEventListener('popstate', tbPop);
  window.addEventListener('online', () => tbFlush());
  document.addEventListener('visibilitychange', () => { if (!document.hidden) tbFlush(); });
  $('eventDlg').addEventListener('close', () => { if (tb.open) setTimeout(tbRender, 50); });
  window.addEventListener('beforeunload', () => { if (tb.ed && tb.ed.dirty && !state.demo) { try { localStorage.setItem(TB_DRAFT, JSON.stringify({ base: tb.ed.o ? tb.ed.o.id : null, baseUpdated: tb.ed.o ? tb.ed.o.updated : null, at: Date.now(), ...tb.ed.read() })); } catch { } } });
}
