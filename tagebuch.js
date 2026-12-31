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
    const box = await tbOut.get(); let n = 0, tasks = 0, events = 0, evErr = null;
    while (box.length) {
      const e = box[0], o = e.obj;
      try {
        const tk = await tbTasksFromText(o.text, o.date, o);
        if (tk.n) { o.text = tk.text; tasks += tk.n; await tbOut.set(box); }
        if (tk.err) throw tk.err;
        const te = await tbEventSync(o, () => msalApp.acquireTokenSilent({ scopes: WRITE_CAL, account: state.account }));   // im Hintergrund kein Anmeldefenster
        if (te.n) { events++; await tbOut.set(box); }
        if (te.err) { if (tbOffline(te.err)) throw te.err; evErr = te.err; }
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
    if (events && !QUICK) loadEvents();
    if (n) {
      tbRefreshViews();
      status((n === 1 ? 'Ein ohne Netz geschriebener Eintrag ist jetzt in OneDrive.' : `${n} ohne Netz geschriebene Einträge sind jetzt in OneDrive.`) + (tasks ? ` ${tasks} Aufgabe(n) in To Do angelegt.` : '') + (evErr ? ' Der Termin fehlt noch: ' + errText(evErr) : ''), evErr ? 'error' : 'info');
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
/* Farben der Tags: { name: { c: '#rrggbb' oder '' (keine), t: Zeitpunkt } } in store.data.prefs.tagFarben, dazu für PC und Handy
   gemeinsam im OneDrive-App-Ordner als tagfarben.json; je Tag gilt der neuere Stand. Im Demomodus nur im Arbeitsspeicher. */
const TB_COLORS = [['Rot', '#b83a32'], ['Orange', '#b4541a'], ['Hellgelb', '#f7e27a'], ['Zitronengelb', '#f2d21f'], ['Sonnengelb', '#f5b921'], ['Ocker', '#8a6a12'], ['Oliv', '#66752a'], ['Grün', '#2f7d4f'], ['Türkis', '#1f7a7a'], ['Hellblau', '#7cc4ee'], ['Blau', '#2f6fae'], ['Indigo', '#5158b0'], ['Violett', '#7d4da3'], ['Pink', '#b03a72'], ['Braun', '#7a5a45'], ['Grau', '#66706c']];
const TB_COLFILE = '/me/drive/special/approot:/tagfarben.json:/content';
const tbColors = () => state.demo ? (tb.colDemo || (tb.colDemo = {})) : store.data.prefs.tagFarben || {};
function tbTagCol(t) { const x = tbColors()[tbNorm(t)]; return x && /^#[0-9a-f]{6}$/i.test(x.c) ? x.c : ''; }
const tbTagStyle = t => { const c = tbTagCol(t); return c ? '--tc:' + c : null; };
const tbHell = c => parseInt(c.slice(1, 3), 16) * .3 + parseInt(c.slice(3, 5), 16) * .59 + parseInt(c.slice(5, 7), 16) * .11 > 150;   // helle Töne bekommen dunkle Schrift
const tbTagCls = t => { const c = tbTagCol(t); return c ? ' col' + (tbHell(c) ? ' hell' : '') : ''; };
function tbSetCols(ch) {   // { name: '#rrggbb' oder '' }
  const next = { ...tbColors() }, t = new Date().toISOString();
  for (const [k, c] of Object.entries(ch)) next[tbNorm(k)] = { c, t };
  if (state.demo) { tb.colDemo = next; return; }
  store.data.prefs.tagFarben = next; store.save();
  clearTimeout(tb.colTimer); tb.colTimer = setTimeout(tbColSync, 1500);   // mehrere Klicks zusammen übertragen
}
async function tbColSync() {
  if (!state.account || state.demo || !navigator.onLine) return;
  try {
    await msalApp.acquireTokenSilent({ scopes: TB_SCOPES, account: state.account });   // hier nie ein Anmeldefenster öffnen
    const r = await tbFetch(TB_COLFILE, { cache: 'no-store' }); if (!r.ok && r.status !== 404) return;
    const far = r.ok ? await r.json() : {}, near = tbColors(), all = { ...far };
    let push = false, pull = false;
    for (const [k, x] of Object.entries(near)) if (!far[k] || x.t > (far[k].t || '')) { all[k] = x; push = true; }
    for (const [k, x] of Object.entries(far)) if (!near[k] || (x.t || '') > near[k].t) pull = true;
    if (pull) { store.data.prefs.tagFarben = all; store.save(); tbRefreshViews(); }
    if (push) { const w = await tbFetch(TB_COLFILE, { method: 'PUT', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(all, null, 1) }); if (!w.ok) throw await tbFail(w); }
  } catch { }   // nächster Versuch beim nächsten Aktualisieren
}
const tbLinkRe = /\[\[([^\[\]\n]{1,80})\]\]/g;   // [[Titel]] verweist auf ein anderes Objekt
const tbNorm = t => String(t || '').trim().toLowerCase();
const tbRefsOf = text => [...new Set([...String(text || '').matchAll(tbLinkRe)].map(m => tbNorm(m[1])))];
function tbFindByTitle(t) {
  t = tbNorm(t); if (!t) return null;
  const live = tbAll(), ex = live.filter(m => tbNorm(m.title) === t);
  if (ex.length) return ex.sort((a, b) => (tbIsPage(b) ? 1 : 0) - (tbIsPage(a) ? 1 : 0) || b.date.localeCompare(a.date))[0];
  return live.find(m => tbIsPage(m) && tbAliases(m).some(x => tbNorm(x) === t)) || null;   // weiterer Name einer Person usw.
}
const tbTitleOf = m => m.title || (m.excerpt || '').split('\n')[0] || TB_KIND[m.kind];
const tbExcerpt = t => String(t || '').replace(tbLinkRe, '$1').replace(/\[ \]\s/g, '☐ ').replace(/\[>\]\s/g, '☑ ').replace(/\*\*?/g, '').replace(/\n{2,}/g, '\n').trim().slice(0, 280);
const tbMeta = o => ({ id: o.id, kind: o.kind, date: o.date, time: o.time, title: o.title, excerpt: tbExcerpt(o.text), tags: o.tags, thumbs: o.images.map(i => i.id), weather: o.weather || null, refs: tbRefsOf(o.text), event: o.event ? { id: o.event.id, subject: o.event.subject, ...(o.event.auto ? { auto: true } : {}) } : null, ...(o.props ? { props: o.props } : {}), ...(o.hidden ? { hidden: true } : {}), ...(o.src === 'eingang' ? { src: o.src } : {}), ...(o.images.some(i => i.dh) ? { dh: o.images.map(i => i.dh || '') } : {}), updated: o.updated });
// Verborgene Einträge und Notizen (hidden) erscheinen nur, wenn „Verborgene zeigen“ an ist; im Netz nie. Links finden sie trotzdem (tbAll).
const tbAll = () => Object.values(tb.index.items).filter(m => !m.deleted);
const tbLive = () => tb.showHidden ? tbAll() : tbAll().filter(m => !m.hidden);
function tbShortDate(k) { const d = parseDay(k); return fmtDate(d, d.getFullYear() === new Date().getFullYear() ? { day: 'numeric', month: 'short' } : { day: 'numeric', month: 'short', year: 'numeric' }); }
const tbLongDate = k => fmtDate(parseDay(k), { weekday: 'long', day: 'numeric', month: 'long', year: 'numeric' });
const tbUnesc = s => s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&#39;/g, "'").replace(/&amp;/g, '&');
function tbOpenLink(t) {
  const m = tbFindByTitle(t);
  if (m) return tbRead(m.id);
  tbCreateChooser(t);   // als Person, Ort, Projekt oder Notiz anlegen
}
function tbRich(text) {
  const inline = s => esc(s)
    .replace(/^(\s*(?:[-•*]\s+)?)\[ \]\s+/, '$1<span class="jr-cb" title="Wird beim Speichern zur Aufgabe in Microsoft To Do">☐</span> ')
    .replace(/^(\s*(?:[-•*]\s+)?)\[&gt;\]\s+/, '$1<span class="jr-cb done" title="In Microsoft To Do eingetragen">☑</span> ')
    .replace(/\*\*(.+?)\*\*/g, '<b>$1</b>')
    .replace(/(^|[^*])\*([^*\n]+)\*/g, '$1<i>$2</i>')
    .replace(tbTagRe, (m, pre, t) => `${pre}<button type="button" class="jr-tag${tbTagCls(t)}"${tbTagCol(t) ? ` style="${tbTagStyle(t)}"` : ''} data-tag="${t}">#${t}</button>`)
    .replace(tbLinkRe, (_, t) => { const f = tbFindByTitle(tbUnesc(t)); return `<button type="button" class="jr-link${f ? (tbIsPage(f) ? ' k-' + f.kind : '') : ' missing'}" data-link="${t}" title="${f ? 'Öffnen' : 'Gibt es noch nicht – anlegen'}">${t}</button>`; });
  // Absätze; Zeilen mit „- “ oder „1. “ werden zu Listen, eingerückte Zeilen zu Unterpunkten
  const item = /^(\s*)(?:([-•*])|(\d{1,3})[.)])\s+(.*)$/;
  return String(text || '').replace(/\u200b/g, '').replace(/\r\n?/g, '\n')
    // Aus Capacities/Letterly \u00fcbernommene Listen, deren Punkte im Flie\u00dftext stehen (\u201e\u2026:\u2022 A \u2022 B \u25e6 C\u201c): jeder Punkt auf eine eigene Zeile
    .replace(/(\S)[ \t\u00a0]*\u2022[ \t\u00a0]*/g, '$1\n- ').replace(/(\S)[ \t\u00a0]*[\u25e6\u25aa\u2023][ \t\u00a0]*/g, '$1\n    - ')
    .replace(/^[ \t]*\u25e6[ \t]*/gm, '    - ')
    // Leerzeilen zwischen einger\u00fcckten Unterpunkten trennen die Liste nicht
    .replace(/\n{2,}(?=[ \t]+(?:[-\u2022*]|\d{1,3}[.)])[ \t])/g, '\n')
    .split(/\n{2,}/).map(block => {
    let out = '', para = [], stack = [];   // stack: {tag, ind}
    const flushP = () => { if (para.length) { out += '<p>' + para.map(inline).join('<br>') + '</p>'; para = []; } };
    const close = ind => { while (stack.length && stack[stack.length - 1].ind > ind) out += '</li></' + stack.pop().tag + '>'; };
    for (const l of block.split('\n')) {
      const m = l.match(item);
      if (!m) {
        if (stack.length && /^\s+\S/.test(l)) { out += '<br>' + inline(l.trim()); continue; }   // Fortsetzung eines Punkts
        close(-1); para.push(l); continue;
      }
      flushP();
      const ind = m[1].replace(/\t/g, '    ').length, tag = m[2] ? 'ul' : 'ol';
      close(ind);
      const top = stack[stack.length - 1];
      if (!top || ind > top.ind) { out += tag === 'ol' && m[3] !== '1' ? `<ol start="${+m[3]}"><li>` : `<${tag}><li>`; stack.push({ tag, ind }); }
      else if (top.tag !== tag) { out += '</li></' + stack.pop().tag + `><${tag}${tag === 'ol' && m[3] !== '1' ? ` start="${+m[3]}"` : ''}><li>`; stack.push({ tag, ind }); }
      else out += '</li><li>';
      out += inline(m[4]);
    }
    close(-1); flushP();
    return out;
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
const tbWx = w => w ? (w.temp != null ? `${w.icon} ${w.temp}°` : w.icon || '') : '';
const tbWxTitle = w => w ? `${w.text}${w.temp != null ? ', ' + w.temp + '°' : ''}${w.place ? ' in ' + w.place : ''}` : '';

/* ---------- Ansicht öffnen und schließen (Zurück-Taste des Handys schließt Dialog bzw. Tagebuch) ---------- */
function tbOpenJournal() {
  if (!state.account && !state.demo) return status('Bitte zuerst mit Microsoft anmelden oder „Demo“ wählen.', 'error');
  if (!tb.open) {
    tb.open = true; document.body.classList.add('jr-open');
    tb.dpOpen = tb.tagsOpen = tb.pagesOpen = tb.archOpen = false;   // Karten links beim Öffnen zugeklappt
    history.pushState({ tb: 'jr' }, ''); tb.jrPushed = true;
  }
  tbRender(); tbLoad(true);
}
function tbHide() {
  tb.open = false; document.body.classList.remove('jr-open');
  try { localStorage.removeItem('mw-journal'); } catch { }
}
function tbCloseJournal() { if (tb.jrPushed) history.back(); else tbHide(); }
// Beim Start immer der Plan in der Tagesansicht – das Tagebuch öffnet sich nicht mehr von selbst.
function tbResume() { try { localStorage.removeItem('mw-journal'); } catch { } }
function tbShowDlg() {
  const d = $('jrDlg');
  if (!d.open) { if (QUICK) d.show(); else { d.showModal(); history.pushState({ tb: 'dlg' }, ''); tb.dlgPushed = true; } }
  d.scrollTop = 0;
  tbDlgSize(d);
}
function tbDlgSize(d) {   // Größe des Fensters am PC: an der Ecke ziehbar, wird gemerkt; Bildhöhe folgt der Fensterhöhe
  if (!d.dataset.sized) {
    d.dataset.sized = '1';
    try { const s = JSON.parse(localStorage.getItem('mw-tb-dlg') || 'null'); if (s && !MOBILE && !QUICK) { d.style.width = s.w + 'px'; d.style.height = s.h + 'px'; } } catch { }
    let t = 0, first = true;
    new ResizeObserver(() => {
      d.classList.toggle('sized', !!d.style.height); d.style.setProperty('--dlg-h', d.clientHeight + 'px');
      if (first) { first = false; return; }
      clearTimeout(t); t = setTimeout(() => { if (d.open && d.style.width && !MOBILE && !QUICK) try { localStorage.setItem('mw-tb-dlg', JSON.stringify({ w: d.offsetWidth, h: d.offsetHeight })); } catch { } }, 400);
    }).observe(d);
  }
  d.classList.toggle('sized', !!d.style.height);
  d.style.setProperty('--dlg-h', d.clientHeight + 'px');
}
function tbCloseDlg() {   // true = geschlossen
  if (tb.tagBusy) return false;   // Tags werden gerade in allen Einträgen geändert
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
async function tbAddTask(title, day, note) {   // neue Aufgabe in der gewählten To-Do-Liste, fällig am Tag
  const listId = $('taskList').value;
  if (state.demo) { state.tasks.push({ id: 'demo' + Date.now() + Math.random().toString(36).slice(2, 5), title, listName: 'Aufgaben', linkedResources: note ? [tbTaskRes(note)] : [], dueDateTime: { dateTime: new Date(day + 'T12:00').toISOString().slice(0, -1), timeZone: 'UTC' } }); render(); return; }
  if (!listId) throw new Error('Keine Aufgabenliste gefunden.');
  const t = await graph(`/me/todo/lists/${listId}/tasks`, jsonBody('POST', { title, dueDateTime: { dateTime: day + 'T00:00:00', timeZone: TZ }, ...(note ? { linkedResources: [tbTaskRes(note)] } : {}) }));
  state.tasks.push({ ...t, listId, listName: (state.lists.find(l => l.id === listId) || {}).displayName }); render();
}
// Verweis von einer To-Do-Aufgabe auf eine Tagebuch-Notiz (Graph: linkedResource). Der Link öffnet die Notiz im Journal.
const TB_APP = 'Wilfrieds Journal';
const tbTaskRes = note => ({ webUrl: backlink({ note: note.id }), applicationName: TB_APP, displayName: note.title || tbTitleOf(note) || 'Notiz', externalId: note.id });
const tbTaskNote = t => ((t.linkedResources || []).find(l => l.applicationName === TB_APP && l.externalId) || {}).externalId || null;
// Nach dem Speichern: eine aus einer Aufgabe heraus geschriebene Notiz mit dieser Aufgabe verknüpfen.
async function tbLinkTask(obj) {
  const k = obj.task; if (!k || k.linked) return;
  const t = state.tasks.find(x => x.id === k.id), res = tbTaskRes(obj);
  if (!state.demo) await graph(`/me/todo/lists/${k.listId}/tasks/${k.id}/linkedResources`, jsonBody('POST', res));
  if (t) t.linkedResources = [...(t.linkedResources || []), res];
  k.linked = true; renderTasks();
}
// „[ ] Text“-Zeilen werden beim Speichern zu To-Do-Aufgaben und danach als „[>] Text“ markiert
async function tbTasksFromText(text, day, note) {
  const re = /^(\s*(?:[-•*]\s+)?)\[ \]\s+(.+)$/gm, found = [...text.matchAll(re)];
  if (!found.length || (!state.account && !state.demo)) return { text, n: 0, err: null };
  let n = 0, err = null;
  for (const m of found) {
    try { await tbAddTask(m[2].trim(), day, note); n++; text = text.replace(m[0], m[1] + '[>] ' + m[2]); }
    catch (e) { err = e; break; }
  }
  return { text, n, err };
}
/* Neuer Eintrag → Termin in Outlook (nur Überschrift, sonst der erste Satz; ohne Text und Bild).
   termin: 'neu' am Objekt heißt: der Termin steht noch aus. Danach event: { id, subject, when, auto: true, at } – at = Tag und Uhrzeit des Eintrags. */
function tbEventTitle(o) {
  const cut = t => { if (t.length <= 70) return t; const c = t.slice(0, 68), i = c.lastIndexOf(' '); return (i > 30 ? c.slice(0, i) : c).replace(/[\s,;:–-]+$/, '') + ' …'; };
  if ((o.title || '').trim()) return o.title.trim().slice(0, 250);
  const line = tbExcerpt(o.text).split('\n').filter(l => l.replace(tbTagRe, '').trim())
    .map(l => l.replace(tbTagRe, '$1$2').replace(/^\s*(?:[-•*]\s+)?(?:[☐☑]\s*)?/, '').trim()).find(Boolean) || '';
  // Satzende: . ! ? … vor einem Leerzeichen und Großbuchstaben – nicht nach Zahlen („3. Januar“) und Abkürzungen („z. B.“, „Dr.“)
  for (const m of line.matchAll(/[.!?…]+["“”»«)]*(?=\s+["„“»(]?\p{Lu})/gu)) {
    if (m[0][0] === '.' && /(?:^|[\s.(])(?:\d+|\p{L}|Dr|Prof|Hr|Fr|St|Nr|ca|bzw|vgl|usw|evtl|ggf|inkl|Str|Tel|Abs|Bd|Kap|Mio|Mrd)$/iu.test(line.slice(0, m.index))) continue;
    return cut(line.slice(0, m.index + m[0].length).replace(/\.$/, ''));
  }
  return cut(line.replace(/([^.])\.$/, '$1'));
}
function tbEventTimes(o, zone) {   // 30 Minuten ab der Uhrzeit des Eintrags (höchstens bis Tagesende); ohne Uhrzeit ganztägig
  if (!o.time) return { isAllDay: true, start: { dateTime: o.date + 'T00:00:00', timeZone: zone }, end: { dateTime: dayKey(addDays(parseDay(o.date), 1)) + 'T00:00:00', timeZone: zone } };
  const s = new Date(o.date + 'T' + o.time), e = new Date(Math.min(+s + 30 * 6e4, +addDays(parseDay(o.date), 1))), utc = d => ({ dateTime: d.toISOString().slice(0, 19), timeZone: 'UTC' });
  return { isAllDay: false, start: utc(s), end: utc(e) };
}
// Legt den ausstehenden Termin an oder zieht geänderte Überschrift und Zeit nach; ändert o. Rückgabe: { n, err }
async function tbEventSync(o, prepare) {
  const ev = o.event, subject = tbEventTitle(o), at = o.date + 'T' + (o.time || ''), neu = o.termin === 'neu' && !ev && o.kind === 'eintrag';
  if (!subject || !(neu || (ev && ev.auto && (ev.subject !== subject || ev.at !== at)))) return { n: 0, err: null };
  const body = zone => ({ ...(neu || ev.subject !== subject ? { subject } : {}), ...(neu || ev.at !== at ? tbEventTimes(o, zone) : {}) });
  try {
    let e;
    if (state.demo) {
      if (neu) demoEdits.added.push(e = { id: 'demo-tb-' + o.id, ...body('UTC'), location: { displayName: '' }, categories: [] });
      else { e = demoEdits.added.find(x => x.id === ev.id); if (e) Object.assign(e, body('UTC')); }
    } else {
      if (prepare) await prepare();
      // transactionId: ein wiederholter Versuch legt keinen zweiten Termin an
      const send = zone => graph(neu ? '/me/events' : `/me/events/${encodeURIComponent(ev.id)}`, { ...jsonBody(neu ? 'POST' : 'PATCH', { ...body(zone), ...(neu ? { showAs: 'free', isReminderOn: false, transactionId: 'wj-' + o.id } : {}) }), scopes: WRITE_CAL });
      try { e = await send(TZ); }
      catch (err) {
        if (!neu && /^404/.test(String(err.message))) return { n: 0, err: null };   // in Outlook gelöscht: so lassen
        if (!o.time && /^400/.test(String(err.message))) e = await send('UTC'); else throw err;
      }
    }
    if (!e) return { n: 0, err: null };
    o.event = { id: e.id, subject, when: tbTimeOf(e), auto: true, at }; delete o.termin;
    state.cache.clear();
    return { n: 1, err: null };
  } catch (err) { return { n: 0, err }; }
}
// Nachtragen: Einträge der letzten zwei Monate, die noch keinen Termin haben (ohne verborgene und solche ganz ohne Text)
function tbEventMissing() {
  const t = new Date(), today = dayKey(t), from = dayKey(new Date(t.getFullYear(), t.getMonth() - 2, t.getDate()));
  return tbAll().filter(m => m.kind === 'eintrag' && !m.hidden && !m.event && !m.pending && m.date >= from && m.date <= today && tbEventTitle({ title: m.title, text: m.excerpt }))
    .sort((a, b) => (a.date + (a.time || '')).localeCompare(b.date + (b.time || '')));
}
async function tbEventBackfill(btn) {
  btn.disabled = true;
  let n = 0, fail = null;
  try {
    await tbTagFresh();
    const list = tbEventMissing(); if (!list.length) return status('Alle Einträge der letzten zwei Monate haben schon einen Termin.');
    const lines = list.slice(0, 15).map(m => `${tbShortDate(m.date)}${m.time ? ', ' + m.time : ''}: ${tbEventTitle({ title: m.title, text: m.excerpt })}`);
    if (!confirm(`${list.length === 1 ? 'Diesen Termin' : `Diese ${list.length} Termine`} in Outlook anlegen?\n\n${lines.join('\n')}${list.length > 15 ? `\n… und ${list.length - 15} weitere` : ''}`)) return;
    if (!state.demo) await token(WRITE_CAL);   // Zustimmung einmal vorab
    for (const m of list) {
      status(`Termine werden nachgetragen … ${n + 1} von ${list.length}`);
      const o = structuredClone(await tbStore.loadObj(m.id));   // immer der Stand aus OneDrive
      if (o.event) continue;
      o.termin = 'neu';
      const r = await tbEventSync(o); if (r.err) throw r.err;
      if (!r.n) continue;
      n++; o.updated = new Date().toISOString();
      try { await tbStore.saveObj(o); tb.objs.set(o.id, o); if (!state.demo) tbDb.set(tbKey('obj:' + o.id), o); await tbPushIndex([tbMeta(o)]); }
      catch (e) { await tbQueueSave(o, { imgs: [], removed: [] }); throw e; }   // Verweis auf den Termin später übertragen
    }
  } catch (e) { fail = e; }
  finally {
    btn.disabled = false;
    if (n) { tbRefreshViews(); if (!QUICK) loadEvents(); }
    const done = n === 1 ? '1 Termin nachgetragen.' : `${n} Termine nachgetragen.`;
    if (fail) status((n ? done + ' ' : '') + 'Nachtragen abgebrochen: ' + errText(fail) + ' – einfach noch einmal starten.', 'error'); else if (n) status(done);
  }
}
async function tbEventDrop(o) {   // Eintrag gelöscht: den dazu angelegten Termin mitnehmen
  if (state.demo) demoEdits.removed.add(o.event.id);
  else await graph(`/me/events/${encodeURIComponent(o.event.id)}`, { method: 'DELETE', scopes: WRITE_CAL }).catch(e => { if (!/^404/.test(String(e.message))) throw e; });
  state.cache.clear();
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
  det.open = !!tb.dpOpen;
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
  const f = tb.filter, live = tbEntries().filter(m => !f.kind || m.kind === f.kind), years = new Map();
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
  const miss = tbEventMissing().length;
  // An diesem Tag in früheren Jahren
  const t = new Date(), md = dayKey(t).slice(5), ty = String(t.getFullYear());
  const same = tbEntries().filter(m => m.date.slice(5) === md && m.date.slice(0, 4) !== ty).sort((a, b) => b.date.localeCompare(a.date)).slice(0, 6);
  const det = h('details', { class: 'jr-ar', open: !!tb.archOpen || !!f.period },
    h('summary', {}, h('h2', {}, 'Archiv'), h('span', { class: 'muted small' }, live.length + ' insgesamt')),
    h('div', { class: 'jr-ar-list' }, rows),
    miss ? h('button', { type: 'button', class: 'ghost', title: 'Für Einträge der letzten zwei Monate ohne Termin je einen Termin in Outlook anlegen (vorher Rückfrage mit Liste)', onclick: e => tbEventBackfill(e.currentTarget) }, `📅 Termine nachtragen (${miss})`) : null,
    same.length ? h('div', { class: 'jr-otd' }, h('h4', {}, 'An diesem Tag'), same.map(m => h('button', { type: 'button', class: 'jr-ref', onclick: () => tbRead(m.id) },
      h('b', { class: 'jr-otd-y' }, m.date.slice(0, 4)), m.thumbs && m.thumbs[0] ? h('img', { 'data-img': m.thumbs[0] + '-k.jpg', alt: '' }) : null, h('span', { class: 'jr-ref-title' }, tbTitleOf(m) || 'Bild')))) : null);
  det.addEventListener('toggle', () => { tb.archOpen = det.open; });
  host.replaceChildren(det);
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

/* ---------- Ausgabe nach OneNote (Abschnitt „Work“ im Notizbuch „Journal“) ---------- */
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
  const sec = diarySection(); if (!sec) throw new Error(DIARY_MISSING);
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
/* ---------- Notiz nach Obsidian: Markdown in Vault\Zettel (OneDrive\Obsidian\Vault\Zettel), Bilder in Zettel\Anhänge.
   Am PC schreibt das Desktop-Programm direkt (/api/obsidian), am Handy geht es über OneDrive (Files.ReadWrite, erst beim ersten Mal).
   Dieselbe Notiz (journal-id) wird beim erneuten Senden ersetzt, ein fremder Zettel mit gleichem Namen bleibt (dann „Titel (2).md“). ---------- */
const TB_OBS_DIR = '/me/drive/root:/Obsidian/Vault/Zettel', TB_OBS_SCOPES = ['Files.ReadWrite'];
const tbObsName = t => (String(t || '').replace(/[\\/:*?"<>|#^[\]\u0000-\u001f]+/g, ' ').replace(/\s+/g, ' ').trim().replace(/^\.+/, '').slice(0, 120).trim() || 'Notiz');
function tbObsMarkdown(o, imgNames) {
  const y = v => /^[\w .,()äöüÄÖÜß-]*$/.test(v) ? v : JSON.stringify(v);
  const tags = (o.tags || []).map(t => t.replace(/\s+/g, '-'));
  const head = ['---', 'journal-id: ' + o.id, 'datum: ' + o.date, o.time ? 'zeit: "' + o.time + '"' : null,
    tags.length ? 'tags: [' + tags.map(y).join(', ') + ']' : null,
    o.weather && o.weather.place ? 'ort: ' + y(o.weather.place) : null,
    o.event ? 'termin: ' + y(o.event.subject) : null, 'quelle: Wilfrieds Journal', '---', ''].filter(v => v !== null);
  // [ ] und [>] (an To Do übergeben) als Obsidian-Aufgaben; [[Titel]] und #Tags passen schon
  const text = String(o.text || '').replace(/\u200b/g, '').replace(/\r\n?/g, '\n')
    .replace(/^(\s*)(?:[-•*]\s+)?\[ \]\s+/gm, '$1- [ ] ').replace(/^(\s*)(?:[-•*]\s+)?\[>\]\s+/gm, '$1- [>] ');
  return head.join('\n') + '\n' + text.trim() + '\n' + (imgNames.length ? '\n' + imgNames.map(n => `![[${n}]]`).join('\n') + '\n' : '');
}
async function tbToObsidian(o, btn) {
  const title = o.title || tbTitleOf(o) || 'Notiz', base = tbObsName(title);
  if (state.demo) return status(`Demo: „${title}“ würde jetzt als „${base}.md“ nach Obsidian (Zettel) gehen.`);
  if (!store.remote && !tbOnline()) return status('Ohne Netz geht das am Handy nicht – bitte später noch einmal.', 'error');
  if (btn) btn.disabled = true;
  status('Wird nach Obsidian kopiert …', 'busy');
  try {
    const imgs = [];
    for (const i of o.images || []) { const b = await tbImgBlob(i.id + '.jpg'); if (b) imgs.push({ name: i.id + '.jpg', blob: b }); }
    const md = tbObsMarkdown(o, imgs.map(i => i.name));
    let where;
    if (store.remote) {
      const api = (p, body) => fetch('/api/obsidian' + p, { method: 'POST', headers: { 'X-MeineWoche': '1' }, body });
      for (const i of imgs) { const r = await api('/bild?name=' + encodeURIComponent(i.name), i.blob); if (!r.ok) throw new Error('Bild: ' + r.status); }
      const r = await api(`?name=${encodeURIComponent(base + '.md')}&id=${encodeURIComponent(o.id)}`, new Blob([md], { type: 'text/markdown' }));
      if (r.status === 404) throw new Error('Den Obsidian-Vault (OneDrive\\Obsidian\\Vault) gibt es auf diesem Rechner nicht.');
      if (!r.ok) throw new Error(String(r.status));
      where = (await r.json()).datei.split('\\').slice(-2).join(' › ');
    } else {
      const put = (p, body, type) => graph(`${TB_OBS_DIR}/${p.split('/').map(encodeURIComponent).join('/')}:/content`, { method: 'PUT', headers: { 'Content-Type': type }, body, scopes: TB_OBS_SCOPES });
      let name = base + '.md';
      for (let n = 2; n < 30; n++) {   // gleicher Name: nur ersetzen, wenn es dieselbe Notiz ist
        let m = null;
        try { m = await graph(`${TB_OBS_DIR}/${encodeURIComponent(name)}`, { scopes: TB_OBS_SCOPES }); }
        catch (e) { if (!/^404/.test(e.message)) throw e; }
        if (!m) break;
        const old = await (await fetch(m['@microsoft.graph.downloadUrl'])).text();
        if (old.includes('journal-id: ' + o.id)) break;
        name = `${base} (${n}).md`;
      }
      for (const i of imgs) await put('Anhänge/' + i.name, i.blob, 'image/jpeg');
      await put(name, md, 'text/markdown');
      where = 'Zettel › ' + name;
    }
    status(`In Obsidian abgelegt: ${where}`);
  } catch (e) { status('Konnte nicht nach Obsidian kopieren: ' + errText(e), 'error'); }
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
    status('In OneNote ausgegeben (Journal › Work).');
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
  if (!confirm(`${list.length === 1 ? '1 Objekt' : list.length + ' Objekte'} als eine OneNote-Seite ausgeben?\n„${title}“ in Journal › Work` + (items.length > 60 ? '\n(Nur die ersten 60.)' : ''))) return;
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
/* ---------- Wissensnetz: lebendige Kräfte-Simulation (Ziehen, Schieben, Zoomen), Farben nach Themen-Gruppen ---------- */
const TB_NET_COLORS = ['#537997', '#c9a227', '#6f9a58', '#b5654a', '#8764b8', '#3f8f8a', '#b0577f', '#7c8798', '#a07a3c', '#4f7bb8'];
function tbClusters(items) {   // Tag-Gruppen per Label-Ausbreitung über gemeinsam verwendete Tags
  const adj = new Map(), add = (a, b) => { if (!adj.has(a)) adj.set(a, new Map()); adj.get(a).set(b, (adj.get(a).get(b) || 0) + 1); };
  for (const m of items) { const ts = [...new Set((m.tags || []).map(tbNorm))]; ts.forEach(t => adj.has(t) || adj.set(t, new Map())); for (let i = 0; i < ts.length; i++) for (let j = 0; j < ts.length; j++) if (i !== j) add(ts[i], ts[j]); }
  const lab = new Map([...adj.keys()].map(t => [t, t])), order = [...adj.keys()];
  for (let it = 0; it < 12; it++) for (const t of order) {
    const score = new Map(); for (const [u, w] of adj.get(t)) score.set(lab.get(u), (score.get(lab.get(u)) || 0) + w);
    let best = lab.get(t), bw = -1; for (const [l, w] of score) if (w > bw || (w === bw && l < best)) { best = l; bw = w; }
    lab.set(t, best);
  }
  const size = new Map(); for (const l of lab.values()) size.set(l, (size.get(l) || 0) + 1);
  const rank = [...size.entries()].sort((a, b) => b[1] - a[1]).map(([l]) => l);
  return t => TB_NET_COLORS[Math.max(0, rank.indexOf(lab.get(tbNorm(t)))) % TB_NET_COLORS.length];
}
function tbGraph(items) {
  const NS = 'http://www.w3.org/2000/svg', withObjs = !!tb.netObjs;
  const live = tb.netLive !== false;
  const store = (k, v) => { try { localStorage.setItem(k, v); } catch { } };
  const capped = withObjs ? items.slice(0, 240) : items, { nodes, edges } = tbGraphData(capped, withObjs);
  const toggle = h('label', { class: 'jr-net-opt small' }, h('input', { type: 'checkbox', checked: withObjs, onchange: e => { tb.netObjs = e.target.checked; store('mw-tb-netobj', tb.netObjs ? '1' : ''); tbRender(); } }), ' Einträge und Notizen zeigen');
  const info = h('span', { class: 'muted small' }, withObjs ? `${capped.length} Objekte${items.length > capped.length ? ' (die neuesten)' : ''} · ${nodes.filter(v => v.type === 'tag').length} Tags` : `${nodes.length} Tags · Linien: gemeinsam verwendet`);
  if (!nodes.length) return h('div', { class: 'jr-net' }, h('div', { class: 'jr-net-head' }, toggle, info), h('div', { class: 'jr-empty' }, 'Noch keine Tags. Ein #wort im Text wird zum Tag.'));

  const color = tbClusters(tbLive().filter(m => !m.hidden)), pos = tb.netPos || (tb.netPos = new Map());
  const view = tb.netView || (tb.netView = { x: 0, y: 0, k: 1, fit: true });
  const maxN = Math.max(...nodes.filter(v => v.type === 'tag').map(v => v.n), 1), L = withObjs ? 44 : 78;
  const byId = new Map(nodes.map(v => [v.id, v])), nb = new Map(nodes.map(v => [v.id, new Set([v.id])]));
  for (const e of edges) { nb.get(e.a).add(e.b); nb.get(e.b).add(e.a); }
  const ga = Math.PI * (3 - Math.sqrt(5));
  nodes.forEach((v, i) => {
    v.r = v.type === 'tag' ? 6 + 16 * Math.sqrt(v.n / maxN) : 5;
    const vt = v.type === 'tag' ? v.label : (v.m.tags || [])[0]; v.c = vt ? tbTagCol(vt) || color(vt) : '#9aa5a0';
    const p = pos.get(v.id), near = !p && [...nb.get(v.id)].map(id => pos.get(id)).find(Boolean);
    if (p) { v.x = p.x; v.y = p.y; }
    else if (near) { v.x = near.x + (Math.random() - .5) * 40; v.y = near.y + (Math.random() - .5) * 40; }
    else { const r = 22 * Math.sqrt(i + 1); v.x = r * Math.cos(i * ga); v.y = r * Math.sin(i * ga); }
    v.vx = v.vy = 0; v.ph = Math.random() * 6.283;
  });
  const E = edges.map(e => ({ e, a: byId.get(e.a), b: byId.get(e.b) })), maxW = Math.max(...edges.map(e => e.w), 1);

  const svg = document.createElementNS(NS, 'svg'); svg.setAttribute('class', 'jr-net-svg'); svg.setAttribute('role', 'img'); svg.setAttribute('aria-label', 'Wissensnetz der Tags');
  const el = (tag, a, parent) => { const e = document.createElementNS(NS, tag); for (const k in a) e.setAttribute(k, a[k]); (parent || svg).append(e); return e; };
  const world = el('g', {}), gE = el('g', { class: 'jr-net-edges' }, world), gN = el('g', { class: 'jr-net-nodes' }, world);
  for (const x of E) {
    x.el = el('line', { class: 'jr-net-e ' + x.e.kind, 'stroke-width': x.e.kind === 'tag' ? (0.8 + 3.4 * x.e.w / maxW).toFixed(2) : x.e.kind === 'link' ? 1.8 : 0.9 }, gE);
    if (x.e.kind === 'tag') el('title', {}, x.el).textContent = `#${x.a.label} und #${x.b.label}: ${x.e.w}× gemeinsam`;
  }
  for (const v of [...nodes].sort((a, b) => (a.type === 'tag') - (b.type === 'tag'))) {
    const g = v.g = el('g', { class: 'jr-net-n ' + v.type, tabindex: '0' }, gN); g.dataset.id = v.id;
    el('circle', { r: v.r, fill: v.c }, g);
    const t = el('text', { y: v.r + 13, 'text-anchor': 'middle', class: v.type === 'tag' ? '' : 'ol' }, g);
    t.textContent = v.type === 'tag' ? '#' + v.label : (v.label.length > 34 ? v.label.slice(0, 33) + '…' : v.label);
    el('title', {}, g).textContent = v.type === 'tag' ? `#${v.label} – ${v.n}×` : `${TB_KIND[v.m.kind]}: ${v.label} (${tbShortDate(v.m.date)})`;
  }

  // Auswahl: Nachbarn hervorheben, Seitenleiste mit den Objekten zum Tag
  const panel = h('div', { class: 'jr-net-panel hidden' });
  let hover = null;
  const light = () => {
    const id = hover || tb.netSel, s = id && nb.get(id);
    svg.classList.toggle('focus', !!s);
    nodes.forEach(v => { v.g.classList.toggle('hi', !!s && s.has(v.id)); v.g.classList.toggle('sel', v.id === tb.netSel); });
    E.forEach(x => x.el.classList.toggle('hi', !!s && (x.a.id === id || x.b.id === id)));
  };
  const showPanel = () => {
    const v = tb.netSel && byId.get(tb.netSel);
    if (!v || v.type !== 'tag') { panel.classList.add('hidden'); return; }
    const key = tbNorm(v.label), list = tbLive().filter(m => (m.tags || []).some(t => tbNorm(t) === key)).sort((a, b) => b.date.localeCompare(a.date));
    const rel = [...nb.get(v.id)].filter(id => id !== v.id && byId.get(id).type === 'tag').map(id => byId.get(id)).sort((a, b) => b.n - a.n).slice(0, 8);
    panel.classList.remove('hidden');
    panel.replaceChildren(
      h('div', { class: 'jr-net-ph' }, h('b', { style: `color:${v.c}` }, '#' + v.label), h('span', { class: 'muted small' }, list.length + (list.length === 1 ? ' Objekt' : ' Objekte')),
        h('button', { type: 'button', class: 'icon-btn', 'aria-label': 'Schließen', onclick: () => { tb.netSel = null; light(); showPanel(); } }, '×')),
      h('button', { type: 'button', class: 'ghost small', onclick: () => { tb.layout = 'liste'; store('mw-tb-layout', 'liste'); tb.filter.tag = ''; tbFilterTag(v.label); } }, 'Liste mit diesem Tag zeigen'),
      rel.length ? h('div', { class: 'jr-net-rel' }, rel.map(r => h('button', { type: 'button', class: 'jr-tag' + tbTagCls(r.label), style: tbTagStyle(r.label), onclick: () => select(r.id, true) }, '#' + r.label))) : null,
      h('div', { class: 'jr-net-list' }, list.slice(0, 30).map(m => h('button', { type: 'button', class: 'jr-ref', onclick: () => tbRead(m.id) },
        h('span', { class: 'jr-ref-kind' }, tbShortDate(m.date)), h('span', { class: 'jr-ref-title' }, tbTitleOf(m) || TB_KIND[m.kind])))));
  };
  const select = (id, center) => {
    tb.netSel = tb.netSel === id && !center ? null : id; light(); showPanel();
    const v = byId.get(id); if (center && v) { glide(-v.x * view.k, -v.y * view.k); }
    heat(0.25);
  };

  // Simulation
  let alpha = pos.size && nodes.every(v => pos.has(v.id)) ? 0.12 : 1, raf = 0, last = 0, W = 800, H = 500, drag = null;
  const heat = a => { alpha = Math.max(alpha, a); if (!raf) raf = requestAnimationFrame(frame); };
  const tick = t => {
    const n = nodes.length, rep = L * L * 0.9;
    for (let i = 0; i < n; i++) {
      const a = nodes[i];
      for (let j = i + 1; j < n; j++) {
        const b = nodes[j]; let dx = a.x - b.x, dy = a.y - b.y, d2 = dx * dx + dy * dy;
        if (d2 > 90000) continue; if (d2 < 1) { dx = Math.random() - .5; dy = Math.random() - .5; d2 = 1; }
        const d = Math.sqrt(d2), min = a.r + b.r + 6;
        const f = rep / d2 * alpha * 0.1;
        a.vx += dx * f; a.vy += dy * f; b.vx -= dx * f; b.vy -= dy * f;
        if (d < min) { const p = (min - d) / d * 0.25; a.x += dx * p; a.y += dy * p; b.x -= dx * p; b.y -= dy * p; }   // nicht überlappen
      }
    }
    for (const x of E) {
      const a = x.a, b = x.b, dx = b.x - a.x, dy = b.y - a.y, d = Math.hypot(dx, dy) || 0.01, want = L + (a.r + b.r) * 0.6;
      const f = (d - want) / d * 0.06 * alpha * Math.min(3, 1 + Math.log(x.e.w));
      a.vx += dx * f; a.vy += dy * f; b.vx -= dx * f; b.vy -= dy * f;
    }
    for (const v of nodes) {
      v.vx -= v.x * 0.006 * alpha; v.vy -= v.y * 0.009 * alpha;
      if (live) { v.vx += Math.sin(t * 0.0006 + v.ph) * 0.012; v.vy += Math.cos(t * 0.0005 + v.ph * 1.3) * 0.012; }   // leises Atmen
      if (v === (drag && drag.v)) { v.vx = v.vy = 0; continue; }
      v.vx *= 0.62; v.vy *= 0.62; v.x += v.vx; v.y += v.vy;
    }
  };
  const draw = () => {
    world.setAttribute('transform', `translate(${(W / 2 + view.x).toFixed(1)},${(H / 2 + view.y).toFixed(1)}) scale(${view.k.toFixed(3)})`);
    svg.classList.toggle('near', view.k > 1.35);
    for (const v of nodes) { v.g.setAttribute('transform', `translate(${v.x.toFixed(1)},${v.y.toFixed(1)})`); pos.set(v.id, { x: v.x, y: v.y }); }
    for (const x of E) { x.el.setAttribute('x1', x.a.x.toFixed(1)); x.el.setAttribute('y1', x.a.y.toFixed(1)); x.el.setAttribute('x2', x.b.x.toFixed(1)); x.el.setAttribute('y2', x.b.y.toFixed(1)); }
  };
  const fit = () => {
    const xs = nodes.map(v => v.x), ys = nodes.map(v => v.y), x0 = Math.min(...xs) - 40, x1 = Math.max(...xs) + 40, y0 = Math.min(...ys) - 30, y1 = Math.max(...ys) + 40;
    view.k = Math.max(0.25, Math.min(1.6, W / (x1 - x0), H / (y1 - y0))); view.x = -(x0 + x1) / 2 * view.k; view.y = -(y0 + y1) / 2 * view.k;
  };
  let glideTo = null;
  const glide = (x, y) => { glideTo = { x, y }; heat(0.02); };
  function frame(t) {
    raf = 0;
    if (!svg.isConnected) return;   // Ansicht verlassen: Simulation endet
    const r = svg.getBoundingClientRect(); W = r.width || W; H = r.height || H;
    if (document.hidden) { setTimeout(() => heat(0), 600); return; }
    const steps = alpha > 0.5 ? 3 : 1;
    for (let s = 0; s < steps; s++) tick(t);
    alpha = Math.max(live ? 0.018 : 0, alpha * 0.985);
    if (view.fit && alpha > 0.05) fit();
    if (glideTo) { view.x += (glideTo.x - view.x) * 0.15; view.y += (glideTo.y - view.y) * 0.15; if (Math.abs(glideTo.x - view.x) + Math.abs(glideTo.y - view.y) < 1) glideTo = null; }
    draw();
    if (live || alpha > 0.02 || drag || glideTo) raf = requestAnimationFrame(frame);
    last = t;
  }

  // Bedienung: Punkt ziehen, Hintergrund schieben, Mausrad/zwei Finger zoomen
  const ptrs = new Map(); let pan = null, pinch = null;
  const toWorld = (cx, cy) => { const r = svg.getBoundingClientRect(); return { x: (cx - r.left - W / 2 - view.x) / view.k, y: (cy - r.top - H / 2 - view.y) / view.k }; };
  const zoomAt = (cx, cy, f) => {
    const r = svg.getBoundingClientRect(), k = Math.max(0.2, Math.min(4, view.k * f)), px = cx - r.left - W / 2, py = cy - r.top - H / 2;
    view.x = px - (px - view.x) * k / view.k; view.y = py - (py - view.y) * k / view.k; view.k = k; view.fit = false; glideTo = null; heat(0); draw();
  };
  svg.addEventListener('pointerdown', e => {
    ptrs.set(e.pointerId, { x: e.clientX, y: e.clientY }); svg.setPointerCapture(e.pointerId);
    if (ptrs.size === 2) { const [p, q] = [...ptrs.values()]; pinch = { d: Math.hypot(p.x - q.x, p.y - q.y) }; drag = pan = null; return; }
    const g = e.target.closest('.jr-net-n'), v = g && byId.get(g.dataset.id);
    if (v) { drag = { v, sx: e.clientX, sy: e.clientY, moved: false }; heat(0.3); }
    else pan = { sx: e.clientX, sy: e.clientY, x: view.x, y: view.y, moved: false };
  });
  svg.addEventListener('pointermove', e => {
    if (!ptrs.has(e.pointerId)) { const g = e.target.closest && e.target.closest('.jr-net-n'); const id = g ? g.dataset.id : null; if (id !== hover) { hover = id; light(); } return; }
    ptrs.set(e.pointerId, { x: e.clientX, y: e.clientY });
    if (pinch && ptrs.size === 2) { const [p, q] = [...ptrs.values()], d = Math.hypot(p.x - q.x, p.y - q.y); zoomAt((p.x + q.x) / 2, (p.y + q.y) / 2, d / pinch.d); pinch.d = d; return; }
    if (drag) {
      if (Math.hypot(e.clientX - drag.sx, e.clientY - drag.sy) > 4) drag.moved = true;
      const w = toWorld(e.clientX, e.clientY); drag.v.x = w.x; drag.v.y = w.y; heat(0.25);
    } else if (pan) {
      if (Math.hypot(e.clientX - pan.sx, e.clientY - pan.sy) > 4) pan.moved = true;
      view.x = pan.x + e.clientX - pan.sx; view.y = pan.y + e.clientY - pan.sy; view.fit = false; glideTo = null; draw();
    }
  });
  const up = e => {
    ptrs.delete(e.pointerId); if (ptrs.size < 2) pinch = null;
    if (drag && !drag.moved) { const v = drag.v; v.type === 'tag' ? select(v.id) : tbRead(v.m.id); }
    else if (pan && !pan.moved && tb.netSel) { tb.netSel = null; light(); showPanel(); }
    drag = pan = null;
  };
  svg.addEventListener('pointerup', up); svg.addEventListener('pointercancel', up);
  svg.addEventListener('pointerleave', () => { if (hover) { hover = null; light(); } });
  svg.addEventListener('wheel', e => { e.preventDefault(); zoomAt(e.clientX, e.clientY, Math.exp(-e.deltaY * 0.0015)); }, { passive: false });
  svg.addEventListener('keydown', e => {
    const g = e.target.closest('.jr-net-n'), v = g && byId.get(g.dataset.id); if (!v || e.key !== 'Enter') return;
    v.type === 'tag' ? select(v.id, true) : tbRead(v.m.id);
  });

  const btn = (label, title, fn) => h('button', { type: 'button', class: 'jr-net-btn', title, 'aria-label': title, onclick: fn }, label);
  const tools = h('div', { class: 'jr-net-tools' },
    btn('+', 'Näher', () => { const r = svg.getBoundingClientRect(); zoomAt(r.left + r.width / 2, r.top + r.height / 2, 1.3); }),
    btn('−', 'Weiter weg', () => { const r = svg.getBoundingClientRect(); zoomAt(r.left + r.width / 2, r.top + r.height / 2, 1 / 1.3); }),
    btn('⤢', 'Ganzes Netz zeigen', () => { view.fit = true; fit(); heat(0.06); }),
    btn('↻', 'Neu anordnen', () => { tb.netPos = new Map(); view.fit = true; tbRender(); }),
    btn(live ? '❚❚' : '▶', live ? 'Bewegung anhalten' : 'Bewegung einschalten', () => { tb.netLive = !live; store('mw-tb-netlive', tb.netLive ? '1' : '0'); tbRender(); }));
  const legend = h('div', { class: 'jr-net-legend small muted' }, 'Farben: deine Tag-Farben, sonst Themen-Gruppen (Tags, die oft zusammen vorkommen) · Punkt ziehen, Hintergrund schieben, Mausrad oder zwei Finger zoomen · Klick auf einen Tag zeigt seine Notizen',
    withObjs ? h('span', {}, ' · ', h('span', { class: 'ln' }), ' [[Verknüpfung]]') : null);
  const box = h('div', { class: 'jr-net-box' }, svg, tools, panel);
  requestAnimationFrame(() => { const r = svg.getBoundingClientRect(); W = r.width; H = r.height; if (view.fit) fit(); draw(); light(); showPanel(); heat(alpha); });
  return h('div', { class: 'jr-net' }, h('div', { class: 'jr-net-head' }, toggle, info), box, legend);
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
  return tbLive().filter(m => (q || !tbIsPage(m)) && (!f.kind || m.kind === f.kind) && (!f.day || m.date === f.day) && (!f.period || m.date.startsWith(f.period))
    && (!tag || (m.tags || []).some(t => t.toLowerCase() === tag))
    && (!q || [m.title, m.excerpt, ...(m.tags || [])].join(' ').toLowerCase().includes(q) || (tb.ftQ === q && tb.ftHits.has(m.id))))
    .sort((a, b) => (b.date + (b.time || '')).localeCompare(a.date + (a.time || '')));
}
function tbTagBtn(t) {
  return h('button', { type: 'button', class: 'jr-tag' + tbTagCls(t) + (tb.filter.tag.toLowerCase() === t.toLowerCase() ? ' on' : ''), style: tbTagStyle(t), onclick: e => { e.stopPropagation(); tbFilterTag(t); } }, '#' + t);
}
function tbFilterTag(t) {
  tb.filter.tag = tb.filter.tag.toLowerCase() === t.toLowerCase() ? '' : t; tb.shown = 40;
  if ($('jrDlg').open) tbLeaveDlg();
  if (!tb.open) tbOpenJournal(); else tbRender();
}
function tbCard(m, cover) {
  const imgs = m.thumbs || [];
  const art = (...c) => h('article', { class: 'jr-card ' + m.kind + (m.hidden ? ' is-hidden' : '') + (cover && imgs[0] ? ' has-img' : ''), tabindex: '0', onclick: () => tbRead(m.id), onkeydown: e => { if (e.key === 'Enter') tbRead(m.id); } }, ...c);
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
      m.hidden ? h('span', { class: 'jr-hidtag', title: 'Verborgen' }, '🙈 verborgen') : null,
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
  tbHiddenSync();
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
    out.push(tbGraph(all.filter(m => !m.hidden)));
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
  tbRenderCal(); tbRenderTags(); tbRenderPages(); tbRenderArchive();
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
  const has = new Set(tbEntries().map(m => m.date)), today = dayKey(new Date());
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
  $('jrTags').replaceChildren(...(tags.length ? [h('button', { type: 'button', class: 'jr-tags-edit', title: 'Tags färben, umbenennen oder löschen', onclick: () => tbTagsDlg() }, '✎ Bearbeiten')] : []), ...(tags.length ? tags.map(({ t, n }) => h('button', { type: 'button', class: 'jr-tag' + tbTagCls(t) + (tb.filter.tag.toLowerCase() === t.toLowerCase() ? ' on' : ''), style: tbTagStyle(t), onclick: () => tbFilterTag(t) }, '#' + t, h('small', {}, ' ' + n)))
    : [h('span', { class: 'muted small' }, 'Tags entstehen beim Schreiben mit #wort oder im Feld „Tags“.')]));
  const dl = $('jrTagList'); if (dl) dl.replaceChildren(...tags.map(({ t }) => h('option', { value: t })));
  // Ein- und Ausklappen (am PC); zugeklappt zeigt der Kopf die Zahl der Tags und einen gewählten Tag.
  // Beim Öffnen des Journals zugeklappt (tbOpenJournal setzt tb.tagsOpen zurück).
  const zu = !tb.tagsOpen;
  const card = $('jrTagCard'), head = $('jrTagsHead');
  if (card && head) {
    card.classList.toggle('zu', zu); head.setAttribute('aria-expanded', String(!zu));
    $('jrTagsInfo').textContent = zu ? (tb.filter.tag ? '#' + tb.filter.tag + ' · ' : '') + tags.length : '';
    head.onclick = () => { tb.tagsOpen = zu; tbRenderTags(); };
  }
}

/* ---------- Tags in allen Einträgen umbenennen oder löschen (Knopf „Bearbeiten“ in der Karte „Tags“) ---------- */
const tbTagHas = (m, t) => (m.tags || []).some(x => tbNorm(x) === tbNorm(t));
function tbTagSwap(o, from, to) {   // to = '' löscht; im Text wird #alt zu #neu, beim Löschen fällt nur das # weg
  const k = tbNorm(from);
  const text = String(o.text || '').replace(tbTagRe, (all, pre, t) => tbNorm(t) === k ? pre + (to ? '#' + to : t) : all);
  const tags = (o.tags || []).flatMap(t => tbNorm(t) === k ? (to ? [to] : []) : [t]);
  return { ...o, text, tags: tbTagsOf(tags, text) };
}
async function tbTagFresh() {   // Verzeichnis neu holen, damit auch Einträge von anderen Geräten dabei sind
  if (!tbOnline()) throw new Error('Ohne Netz geht das nicht – bitte später noch einmal.');
  if ((await tbOut.get()).length) await tbFlush();
  if ((await tbOut.get()).length) throw new Error('Ohne Netz geschriebene Einträge sind noch nicht übertragen – bitte später noch einmal.');
  if (state.demo) return;
  const r = await tbStore.loadIndex();
  tb.index = tbMerge(r.index, tb.index); tb.etag = r.etag; tb.loaded = true;
}
async function tbTagRun(ids, from, to, progress) {   // ändert die Objekte; ein erneuter Lauf holt Fehlgeschlagenes nach
  const todo = [...ids], fails = []; let metas = [], done = 0, pushing = Promise.resolve();
  const push = () => { const part = metas; metas = []; return pushing = pushing.then(() => part.length ? tbPushIndex(part) : null); };
  const worker = async () => {
    while (todo.length) {
      const id = todo.shift();
      try {
        const obj = { ...tbTagSwap(await tbStore.loadObj(id), from, to), updated: new Date().toISOString() };   // immer der Stand aus OneDrive, nicht der Zwischenspeicher
        await tbStore.saveObj(obj);
        tb.objs.set(id, obj); if (!state.demo) tbDb.set(tbKey('obj:' + id), obj);
        metas.push(tbMeta(obj));
        if (metas.length >= 50) await push();
      } catch (e) { fails.push(e); if (tbOffline(e)) todo.length = 0; }
      progress(++done);
    }
  };
  await Promise.all([0, 1, 2, 3].map(worker));
  await push();
  return fails;
}
function tbTagsDlg() {
  const d = $('jrDlg'), hint = h('p', { class: 'dlg-hint', role: 'status' });
  const say = (t, cls) => { hint.textContent = t || ''; hint.className = 'dlg-hint' + (cls ? ' ' + cls : ''); };
  const n = c => c === 1 ? '1 Eintrag' : c + ' Einträgen';
  const all = () => { const c = new Map(); for (const m of tbLive()) for (const t of m.tags || []) { const k = tbNorm(t), x = c.get(k); c.set(k, { t: x ? x.t : t, n: x ? x.n + 1 : 1 }); } return [...c.values()].sort((a, b) => a.t.localeCompare(b.t, 'de')); };
  const box = h('div', { class: 'jr-tagdlg' }); let q = '', open = '';
  const btn = (label, onclick, cls = 'ghost') => h('button', { type: 'button', class: cls, onclick }, label);
  const list = () => {
    const rows = h('div', { class: 'jr-tagrows' });
    const paint = () => {
      const hits = all().filter(x => !q || tbNorm(x.t).includes(tbNorm(q).replace(/^#/, '')));
      rows.replaceChildren(...(hits.length ? hits.map(x => h('div', { class: 'jr-tagrow' },
        h('button', { type: 'button', class: 'jr-sw' + (tbTagCol(x.t) ? '' : ' none'), style: tbTagStyle(x.t), title: 'Farbe wählen', 'aria-label': 'Farbe für #' + x.t, 'aria-expanded': String(open === x.t), onclick: () => { open = open === x.t ? '' : x.t; paint(); } }),
        h('span', { class: 'jr-tagname' }, h('span', { class: 'jr-tag' + tbTagCls(x.t), style: tbTagStyle(x.t) }, '#' + x.t), h('small', {}, ' ' + x.n)),
        btn('Umbenennen', () => rename(x.t)), btn('Löschen', () => ask(x.t, ''), 'ghost danger-text'),
        open === x.t ? h('div', { class: 'jr-swatches', role: 'group', 'aria-label': 'Farbe für #' + x.t }, [['Keine Farbe', ''], ...TB_COLORS].map(([name, c]) =>
          h('button', { type: 'button', class: 'jr-sw' + (c ? '' : ' none'), style: c ? '--tc:' + c : null, title: name, 'aria-label': name, 'aria-pressed': String(tbTagCol(x.t) === c), onclick: () => { tbSetCols({ [x.t]: c }); open = ''; paint(); tbRefreshViews(); } }))) : null)) : [h('p', { class: 'muted' }, 'Kein Tag gefunden.')]));
    };
    box.replaceChildren(h('input', { type: 'search', placeholder: 'Tag suchen …', 'aria-label': 'Tag suchen', value: q, oninput: e => { q = e.target.value; paint(); } }), h('p', { class: 'muted small' }, 'Der Kreis vor dem Tag wählt seine Farbe.'), rows);
    paint();
  };
  const rename = (from, value = from) => {
    say('');
    const f = h('input', { value, 'aria-label': 'Neuer Name', autocomplete: 'off', maxlength: '60' });
    box.replaceChildren(h('form', { class: 'jr-tagask', onsubmit: e => {
      e.preventDefault();
      let to = f.value.trim().replace(/^#/, '').replace(/\s+/g, '-');
      if (!/^[\p{L}\p{N}_-]{2,}$/u.test(to)) return say('Bitte mindestens zwei Zeichen, nur Buchstaben, Ziffern, - und _.', 'error');
      if (to === from) return say('Das ist der bisherige Name.', 'error');
      const same = tbNorm(to) !== tbNorm(from) && tbAll().flatMap(m => m.tags || []).find(t => tbNorm(t) === tbNorm(to));
      ask(from, same || to);
    } }, h('label', {}, `#${from} umbenennen in`, f), h('div', { class: 'dlg-actions' }, h('span', { class: 'spacer' }), btn('Zurück', () => { say(''); list(); }), h('button', { type: 'submit', class: 'primary' }, 'Weiter'))));
    f.focus(); f.select();
  };
  const ask = async (from, to) => {
    box.replaceChildren(); say('Betroffene Einträge werden gezählt …');
    try { await tbTagFresh(); } catch (e) { list(); return say(errText(e), 'error'); }
    if (!box.isConnected) return;
    say('');
    const hit = tbAll().filter(m => tbTagHas(m, from)), hid = hit.filter(m => m.hidden).length;
    if (!hit.length) { list(); return say(`#${from} kommt in keinem Eintrag mehr vor.`); }
    const merge = to && tbNorm(to) !== tbNorm(from) && tbAll().some(m => tbTagHas(m, to));
    box.replaceChildren(h('div', { class: 'jr-tagask' },
      h('p', {}, h('b', {}, to ? `#${from} in ${n(hit.length)} in #${to} umbenennen?` : `#${from} aus ${n(hit.length)} löschen?`)),
      hid && !tb.showHidden ? h('p', {}, hid === 1 ? 'Davon ist 1 verborgen.' : `Davon sind ${hid} verborgen.`) : null,
      merge ? h('p', {}, `#${to} gibt es schon. Beide Tags werden zusammengelegt und lassen sich danach nicht mehr trennen.`) : null,
      to ? null : h('p', {}, 'Die Einträge bleiben erhalten. Steht der Tag im Text, bleibt das Wort ohne # stehen. Das Löschen lässt sich nicht rückgängig machen.'),
      h('div', { class: 'dlg-actions' }, h('span', { class: 'spacer' }), btn('Abbrechen', list), btn(to ? 'Umbenennen' : 'Löschen', () => run(from, to, hit.map(m => m.id)), to ? 'primary' : 'ghost danger-text'))));
  };
  const run = async (from, to, ids) => {
    tb.tagBusy = true; box.replaceChildren();
    const progress = i => say(`${i} von ${ids.length} geändert …`); progress(0);
    let fails = [];
    try { fails = await tbTagRun(ids, from, to, progress); } catch (e) { fails = [e]; } finally { tb.tagBusy = false; }
    if (!fails.length && tbNorm(from) !== tbNorm(to) && tbTagCol(from)) tbSetCols({ [from]: '', ...(to && !tbTagCol(to) ? { [to]: tbTagCol(from) } : {}) });   // die Farbe zieht mit um
    if (!fails.length && tbNorm(tb.filter.tag) === tbNorm(from)) tb.filter.tag = to;
    tbRefreshViews(); list();
    if (fails.length) say(`Nicht alles konnte geändert werden (${errText(fails[0])}). Bitte noch einmal ausführen, dann wird der Rest nachgeholt.`, 'error');
    else say(to ? `#${from} heißt jetzt #${to} (in ${n(ids.length)}).` : `#${from} wurde aus ${n(ids.length)} gelöscht.`);
  };
  d.className = 'dlg jr-dlg';
  d.replaceChildren(h('div', { class: 'jr-tagwrap' }, h('div', { class: 'dlg-head' }, h('h2', {}, 'Tags bearbeiten'), h('button', { type: 'button', class: 'icon-btn', 'aria-label': 'Schließen', title: 'Schließen (Esc)', onclick: tbLeaveDlg }, '×')), hint, box));
  list(); tbShowDlg();
}

/* ---------- Karte „Notizen“ in der Tagesansicht von MyWeek ---------- */
function tbRenderDayCard() {
  const host = $('tbDay'); if (!host) return;
  const day = dayKey(state.anchor);
  const items = tbLive().filter(m => m.date === day && m.kind === 'notiz').sort((a, b) => (a.time || '').localeCompare(b.time || ''));
  // In der Tagesansicht stehen die Notizen im Plan – hier keine zweite Liste.
  if (tbDayView()) host.replaceChildren(...(dayNotes(day).length ? [h('span', { class: 'muted small' }, 'Einträge und Notizen des Tages stehen im Plan – zum Lesen oder Ergänzen anklicken.')] : []));
  else host.replaceChildren(...items.map(m => h('button', { class: 'tb-day-item', onclick: () => tbRead(m.id) },
    h('span', { class: 'tb-day-time' }, m.time || '–'),
    h('span', { class: 'tb-day-title' }, tbTitleOf(m)),
    m.thumbs && m.thumbs.length ? h('span', { class: 'tb-day-img', title: m.thumbs.length + ' Bild(er)' }, '▣') : null)));
  const can = !!(state.account || state.demo);
  $('tbWriteBtn').disabled = !can; $('tbOpenBtn').disabled = !can;
}
// Nach Änderungen im Tagebuch auch den Plan neu zeichnen, damit die Notizen in der Tagesansicht stimmen (nicht im Notizfenster).
function tbRefreshViews() { tbRender(); if (QUICK) { tbRenderDayCard(); renderSelection(); } else render(); }
const tbDayView = () => MOBILE || state.view === 'day';
// In der Karte „Termin“: Tagebuch-Notizen zum gewählten Termin. In der Tagesansicht stehen sie schon im Plan und werden hier nicht wiederholt.
function tbEventNotes(e, write) {
  if (!state.account && !state.demo) return null;
  const notes = tbLive().filter(m => m.event && m.event.id === e.id);
  if (!write && !notes.length) return null;
  return h('div', { class: 'tb-evnotes' }, tbDayView() ? null : notes.map(m => h('button', { class: 'tb-day-item', onclick: () => tbRead(m.id) }, h('span', { class: 'tb-day-title' }, '✎ ' + tbTitleOf(m)))),
    write && h('button', { class: 'ghost', onclick: () => tbEdit(null, { kind: 'eintrag', date: dayKey(evStart(e)), event: e, title: e.subject || '' }) }, notes.length ? '✎ Weiterer Eintrag im Tagebuch' : '✎ Eintrag im Tagebuch'));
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
        h('div', { class: 'jr-meta' }, tbIsPage(o) ? h('span', { class: 'jr-kind ' + o.kind }, TB_KIND[o.kind]) : tbKindSwitch(o), tbIsPage(o) ? null : h('span', {}, tbLongDate(o.date) + (o.time ? ', ' + o.time + ' Uhr' : '')),
          o.weather ? h('span', { title: tbWxTitle(o.weather) }, tbWx(o.weather) + (o.weather.place ? ' · ' + o.weather.place : '')) : null,
          o.event ? h('span', { class: 'jr-evtag' }, '📅 ' + o.event.subject + (o.event.when ? ' · ' + o.event.when : '')) : null,
          o.task ? h('span', { class: 'jr-evtag', title: 'Notiz zu dieser Aufgabe in Microsoft To Do' }, '☐ ' + o.task.title) : null, tbPlaceChip(o)),
        h('span', { class: 'spacer' }),
        o.onenote ? h('button', { class: 'ghost', title: 'Die ausgegebene Seite in OneNote öffnen', onclick: async () => { await resolveLink(o.onenote); openOneNote(o.onenote); } }, 'In OneNote') : null,
        h('button', { class: 'ghost', title: o.onenote ? 'Neu nach OneNote ausgeben (ersetzt die bisherige Seite)' : 'Als Seite in OneNote ausgeben (Journal › Work)', onclick: () => tbExportObj(o) }, o.onenote ? '↻' : '→ OneNote'),
        o.kind === 'notiz' ? h('button', { class: 'ghost', title: 'An den markierten Zweig im Mindmap Schreibstudio schicken (dort bestätigen)', onclick: e => tbToStudio(o, e.currentTarget) }, '→ Schreibstudio') : null,
        o.kind === 'notiz' ? h('button', { class: 'ghost', title: 'Als Markdown-Zettel in den Obsidian-Vault kopieren (Vault › Zettel; erneut senden ersetzt ihn)', onclick: e => tbToObsidian(o, e.currentTarget) }, '→ Obsidian') : null,
        tbIsPage(o) ? null : tbHideBtn(o),
        h('button', { class: 'ghost', onclick: () => tbEdit(o) }, 'Bearbeiten'),
        h('button', { class: 'icon-btn', 'aria-label': 'Schließen', title: 'Schließen (Esc)', onclick: tbLeaveDlg }, '×')),
      o.title ? h('h2', { class: 'jr-read-title' }, (tbIsPage(o) ? TB_PAGES[o.kind].icon + ' ' : '') + o.title) : null,
      tbIsPage(o) ? tbPageHead(o) : null,
      body, photos,
      o.tags.length ? h('div', { class: 'jr-tags' }, o.tags.map(tbTagBtn)) : null,
      ...(tbIsPage(o) ? tbPageSections(o) : tbRelated(o))));
    tbFillImages(d);
  } catch (e) {
    d.replaceChildren(h('div', { class: 'jr-read' }, h('p', { class: 'dlg-hint error' }, 'Konnte nicht geladen werden: ' + errText(e)), h('div', { class: 'dlg-actions' }, h('span', { class: 'spacer' }), h('button', { class: 'ghost', onclick: tbLeaveDlg }, 'Schließen'))));
  }
}

// Umschalter in der Leseansicht: Eintrag in Notiz verwandeln und umgekehrt (sofort gespeichert; Text, Bilder und Datum bleiben)
function tbKindSwitch(o) {
  const box = h('span', { class: 'jr-kswitch', role: 'group', 'aria-label': 'Art' });
  for (const k of ['eintrag', 'notiz']) box.append(h('button', {
    type: 'button', 'aria-pressed': String(o.kind === k),
    title: o.kind === k ? 'Ist ein' + (k === 'notiz' ? 'e ' : ' ') + TB_KIND[k] : 'In ' + (k === 'notiz' ? 'eine Notiz' : 'einen Eintrag') + ' umwandeln',
    onclick: () => { if (o.kind !== k) tbPatchObj(o, { kind: k }, box, k === 'notiz' ? 'In eine Notiz umgewandelt.' : 'In einen Eintrag umgewandelt.'); }
  }, TB_KIND[k]));
  return box;
}
// Kleine Änderung ohne Editor (Art, verborgen) sofort speichern und die Leseansicht neu zeigen
async function tbPatchObj(o, patch, box, msg) {
  if (!tbOnline()) return status('Ohne Netz geht das nicht – bitte später noch einmal.', 'error');
  const btns = box.tagName === 'BUTTON' ? [box] : [...box.querySelectorAll('button')];
  btns.forEach(b => b.disabled = true);
  const obj = { ...o, ...patch, updated: new Date().toISOString() };
  if (!obj.hidden) delete obj.hidden;
  try {
    await tbStore.saveObj(obj);
    tb.objs.set(obj.id, obj); if (!state.demo) tbDb.set(tbKey('obj:' + obj.id), obj);
    await tbPushIndex([tbMeta(obj)]);
    tbRefreshViews();
    status(msg);
    tbRead(obj.id);
  } catch (e) {
    btns.forEach(b => b.disabled = false);
    status('Speichern fehlgeschlagen: ' + errText(e), 'error');
  }
}
function tbHideBtn(o) {
  return h('button', {
    class: 'ghost', title: o.hidden ? 'Wieder in Listen, Kalender und Netz zeigen' : 'Aus Listen, Kalender und Netz ausblenden (bleibt gespeichert; über „Verborgene“ oben wieder sichtbar)',
    onclick: e => tbPatchObj(o, { hidden: !o.hidden }, e.currentTarget, o.hidden ? 'Wird wieder angezeigt.' : 'Verborgen – erscheint nur noch, wenn „Verborgene“ oben eingeschaltet ist.')
  }, o.hidden ? '👁 Zeigen' : '🙈 Verbergen');
}
function tbHiddenSync() {   // Schalter oben: nur sichtbar, wenn es Verborgene gibt
  const b = $('jrHidden'); if (!b) return;
  const n = tbAll().filter(m => m.hidden).length;
  b.classList.toggle('hidden', !n && !tb.showHidden);
  b.setAttribute('aria-pressed', String(!!tb.showHidden));
  b.textContent = (tb.showHidden ? '👁 Verborgene ' : '🙈 Verborgene ') + n;
  b.title = tb.showHidden ? 'Verborgene werden gezeigt – klicken zum Ausblenden' : n + (n === 1 ? ' verborgenes Objekt' : ' verborgene Objekte') + ' – klicken, um sie zu zeigen';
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
  if (q.has('geteilt')) { sessionStorage.setItem(TB_SHARE + '-sw', '1'); history.replaceState(null, '', location.pathname); return; }   // Bilder oder Text über sw.js
  if (!q.has('text') && !q.has('title') && !q.has('url')) return;
  const title = (q.get('title') || '').trim(), text = (q.get('text') || '').trim(), url = (q.get('url') || '').trim();
  const body = [text || title, url && !text.includes(url) ? url : ''].filter(Boolean).join('\n');
  if (body) sessionStorage.setItem(TB_SHARE, JSON.stringify({ title: text && title && title !== text && !/^letterly$/i.test(title) ? title : '', text: body }));
  history.replaceState(null, '', location.pathname);
}
function tbSharePending() {
  if (sessionStorage.getItem(TB_SHARE + '-sw') && (state.account || state.demo)) { sessionStorage.removeItem(TB_SHARE + '-sw'); tbShareFromWorker(); return; }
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
  window.mwNotizVorlage();
}
function tbQuickNew() { if (!$('jrDlg').open && (state.account || state.demo)) tbEdit(null, { kind: 'notiz' }); }
// Vorlage von außen (Horoskop-Werkstatt, Astrosophie): die Notiz mit Titel und Text vorbelegt öffnen; gespeichert wird erst auf Knopfdruck.
window.mwNotizVorlage = async () => {
  if (!QUICK || !HOST || !(state.account || state.demo) || (!state.demo && !tb.loaded)) return;
  let v = null;
  try { v = await (await fetch('/api/vorlage', { headers: { 'X-MeineWoche': '1' }, cache: 'no-store' })).json(); } catch { }
  if (!v || (!v.titel && !v.text)) return;
  const dirty = $('jrDlg').open && tb.ed && tb.ed.dirty;
  tbEdit(null, { kind: 'notiz', title: v.titel || '', text: v.text || '' });
  status(dirty ? 'Die Vorlage wurde an die noch offene Notiz angehängt – prüfen und speichern.' : `„${v.titel || 'Notiz'}“ ist vorbereitet – prüfen, ergänzen und speichern.`);
};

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
    o, kind: src.kind || opts.kind || 'eintrag', tags: [...(src.tags || [])], weather: o ? o.weather || null : opts.weather || null, dirty: !!draft,
    wxKeep: !o && !!opts.weather,   // Ort und Wetter eines geteilten Bildes auch für frühere Tage behalten
    event: o ? o.event || null : opts.event ? { id: opts.event.id, subject: opts.event.subject || '', when: tbTimeOf(opts.event) } : null,
    task: o ? o.task || null : opts.task ? { id: opts.task.id, listId: opts.task.listId, title: opts.task.title } : null,
    imgs: o ? o.images.map(i => ({ ...i })) : [], removed: [],
    props: { ...(src.props || opts.props || {}) }   // Angaben von Personen, Orten, Projekten
  };
  const page = tbIsPage(ed);
  if (ed.kind === 'projekt' && !ed.props.status) ed.props.status = 'aktiv';
  if (opts.text || (opts.files && opts.files.length)) ed.dirty = true;
  const date = src.date || opts.date || today;
  const time = src.time != null ? src.time : opts.time != null ? opts.time : (date === today ? hhmm(now) : '');
  const hint = h('p', { class: 'dlg-hint' });
  const say = (text, kind) => { hint.className = 'dlg-hint' + (kind ? ' ' + kind : ''); hint.replaceChildren(...[].concat(text || [])); };

  const kindSeg = page ? h('span', { class: 'jr-kind ' + ed.kind }, TB_PAGES[ed.kind].icon + ' ' + TB_KIND[ed.kind]) : h('div', { class: 'segmented' }, Object.entries(TB_KIND).filter(([k]) => !TB_PAGES[k]).map(([k, label]) => h('button', {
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
  const fTitle = h('input', { class: 'jr-title-in', placeholder: page ? 'Name' : 'Überschrift (optional)', 'aria-label': page ? 'Name' : 'Überschrift', required: page, value: src.title || opts.title || '', oninput: tbDirty });
  const fText = h('textarea', { class: 'jr-text-in', rows: '8', placeholder: page ? 'Notizen …  (#tag, [[Titel]] verknüpft, **fett**, - Liste)' : 'Was war heute? …  (#tag, [[Titel]] verknüpft, [ ] Aufgabe → To Do, **fett**, - Liste)', 'aria-label': 'Text', oninput: () => { tbGrow(fText); tbDirty(); renderSug(); } });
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
    const q = tbNorm(c.q), hits = tbAll().filter(m => m.title && (!o || m.id !== o.id) && tbNorm(m.title).includes(q)).sort((a, b) => b.date.localeCompare(a.date)).slice(0, 6);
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
  ed.read = () => { const n = new Date(); return { kind: ed.kind, date: quickNow ? dayKey(n) : fDate.value, time: quickNow ? hhmm(n) : fTime.value, title: fTitle.value, text: fText.value, tags: [...ed.tags], ...(page ? { props: { ...ed.props } } : {}) }; };

  /* Bilder */
  const strip = h('div', { class: 'jr-strip' });
  const renderStrip = () => {
    strip.replaceChildren(...ed.imgs.map(i => h('figure', {},
      h('img', i.url ? { src: i.url, alt: '' } : { 'data-img': i.id + '-k.jpg', alt: '' }),
      h('button', { type: 'button', class: 'jr-x', title: 'Bild entfernen', 'aria-label': 'Bild entfernen', onclick: () => { ed.imgs = ed.imgs.filter(x => x !== i); if (!i.fresh) ed.removed.push(i.id); renderStrip(); tbDirty(); } }, '×'))));
    tbFillImages(strip);
  };
  const addFiles = async (files, cam) => {
    if (!files.length) return;
    say(files.length === 1 ? 'Bild wird vorbereitet …' : `${files.length} Bilder werden vorbereitet …`);
    const errs = [];
    // Doppelte Bilder (Fingerabdruck des Vorschaubilds) nicht noch einmal einfügen: weder aus diesem Eintrag noch aus einem anderen
    const prep = [], here = [], elsewhere = [];
    for (const f of files) {
      try {
        const small = await tbResize(f, 480, 0.8), dh = await tbHashBlob(small.blob);
        if (dh && [...ed.imgs, ...prep].some(i => i.dh && tbHashDist(i.dh, dh) <= TB_DUP)) { here.push(f); continue; }
        const m = dh && tbFindDup(dh, o && o.id);
        if (m) { elsewhere.push({ f, m, dh }); continue; }
        prep.push({ f, small, dh });
      } catch (e) { errs.push(errText(e)); }
    }
    if (!page && prep.length) photoPlace(prep.map(p => p.f), cam);   // Ort (und Wetter zur Aufnahmezeit) aus dem Bild, parallel zum Verkleinern
    for (const p of prep) {
      try {
        const big = await tbResize(p.f, 2000, 0.85);
        ed.imgs.push({ id: tbId('b'), w: big.w, h: big.h, ...(p.dh ? { dh: p.dh } : {}), fresh: true, full: big.blob, thumb: p.small.blob, url: URL.createObjectURL(p.small.blob) });
      } catch (e) { errs.push(errText(e)); }
    }
    const notes = [];
    if (here.length) notes.push(here.length === 1 ? 'Das Bild ist schon in diesem Eintrag.' : `${here.length} Bilder sind schon in diesem Eintrag.`);
    if (elsewhere.length) {
      const days = [...new Set(elsewhere.map(x => tbShortDate(x.m.date)))].join(', ');
      notes.push((elsewhere.length === 1 ? 'Das Bild ist schon im Tagebuch' : `${elsewhere.length} Bilder sind schon im Tagebuch`) + ` (Eintrag vom ${days}) – nicht noch einmal eingefügt.`);
      // Doppeltes Bild mit Ort: dem vorhandenen Eintrag den Ort geben, wenn er noch keinen hat
      (async () => { let n = 0; for (const x of elsewhere) if (await tbDupPlace(x.m.id, x.f, x.dh).catch(() => false)) n++; if (n) status(n === 1 ? 'Beim vorhandenen Eintrag jetzt das Bild mit Ort, dazu Ort und Wetter.' : `Bei ${n} vorhandenen Einträgen jetzt die Bilder mit Ort, dazu Ort und Wetter.`); })();
    }
    renderStrip(); if (prep.length) tbDirty(); say([...errs, ...notes].join(' '), errs.length ? 'error' : '');
  };
  // Ort eines Bildes: GPS aus EXIF (Ortsseite im Umkreis, sonst Ortsname); ohne GPS bei frischen Fotos der aktuelle Standort.
  // Bei neuen Einträgen ersetzt er den automatisch ermittelten Standort, bei vorhandenen nur, wenn noch kein Ort gesetzt ist.
  const photoPlace = (files, cam) => photoPlace1(files, cam).catch(() => { if (tb.ed === ed && !ed.wxKeep) openPlace(); });
  const photoPlace1 = async (files, cam) => {
    if (ed.wxKeep || (ed.weather && o && ed.weather.place)) return;   // Ort schon aus einem Bild (auch beim Teilen) oder vorhandener Eintrag mit Ort
    let geo = null, when = null;
    for (const f of files) { const ex = await tbExif(f); if (ex && ex.gps && !geo) geo = ex.gps; if (!when) { const w = tbPhotoDate(f, ex); if (w && w.how !== 'datei') when = w; } if (geo && when) break; }
    let wx = null;
    if (geo) {
      const ort = tbPlaceFor(geo), place = ort ? ort.title : (await placeName(geo.lat, geo.lon)) || geo.lat.toFixed(3) + ', ' + geo.lon.toFixed(3);
      const w = when ? await tbWeatherAt(when.day, when.time, geo.lat, geo.lon) : null;
      wx = { ...(w || { icon: '📍', text: '', temp: null }), place, lat: geo.lat, lon: geo.lon };
    } else {
      const fresh = cam || (when && when.time && Math.abs(Date.now() - parseDay(when.day) - (+when.time.slice(0, 2) * 60 + +when.time.slice(3, 5)) * 6e4) < 6 * 36e5);
      if (!fresh) { if (tb.ed === ed) { say('Im Bild ist kein Ort gespeichert (Android entfernt ihn oft) – bitte den Ort wählen.'); openPlace(); } return; }
      wx = await tbWeatherNow();
      if (wx) { const ort = tbPlaceFor({ lat: wx.lat, lon: wx.lon }); if (ort) wx.place = ort.title; }
      if (!wx || wx.lat == null) { if (tb.ed === ed) { say('Der Standort ist nicht verfügbar – bitte den Ort wählen.'); openPlace(); } return; }
    }
    if (!wx || tb.ed !== ed) return;
    ed.weather = { ...wx, src: 'bild' }; ed.wxKeep = true; renderWx(); tbDirty();
    say('Ort aus dem Bild übernommen: ' + (wx.place || '–'));
  };
  const takeInput = (input, cam) => { const fs = [...input.files]; input.value = ''; addFiles(fs, cam); };
  const fFiles = h('input', { type: 'file', accept: 'image/*', multiple: true, class: 'hidden', onchange: e => takeInput(e.target) });
  const fCam = h('input', { type: 'file', accept: 'image/*', capture: 'environment', class: 'hidden', onchange: e => takeInput(e.target, true) });

  /* Tags */
  const tagBox = h('div', { class: 'jr-tagedit' });
  const fTag = h('input', { placeholder: ed.tags.length ? 'Tag …' : 'Tags, z. B. natur, familie …', list: 'jrTagList', 'aria-label': 'Tag hinzufügen' });
  const addTag = () => { const v = fTag.value.replace(/,/g, ' ').trim(); fTag.value = ''; if (!v) return; ed.tags = tbTagsOf([...ed.tags, ...v.split(/\s+/)], ''); renderTags(); tbDirty(); };
  fTag.addEventListener('keydown', e => {
    if (e.key === 'Enter' || e.key === ',' || e.key === ' ') { e.preventDefault(); addTag(); }
    else if (e.key === 'Backspace' && !fTag.value && ed.tags.length) { ed.tags.pop(); renderTags(); tbDirty(); }
  });
  fTag.addEventListener('blur', addTag);
  const renderTags = () => tagBox.replaceChildren(...ed.tags.map(t => h('span', { class: 'jr-tag on' + tbTagCls(t), style: tbTagStyle(t) }, '#' + t, h('button', { type: 'button', class: 'jr-tag-x', 'aria-label': 'Tag entfernen', onclick: () => { ed.tags = ed.tags.filter(x => x !== t); renderTags(); tbDirty(); } }, '×'))), fTag);

  /* Wetter (nur bei neuen Einträgen von heute, Ort aus der Wetteranzeige) */
  const wxBox = h('span', { class: 'jr-wx' });
  const placeHost = h('div', {});
  const openPlace = () => placeHost.replaceChildren(tbPlacePicker(async (lat, lon, name) => {
    placeHost.replaceChildren(h('span', { class: 'muted small' }, 'Wetter wird geholt …'));
    const f = ed.read(), d = f.date || dayKey(new Date()), w = await tbWeatherAt(d, f.time || '12:00', lat, lon);
    if (tb.ed !== ed) return;
    ed.weather = { ...(w || { icon: '📍', text: '', temp: null }), place: name, lat: +(+lat).toFixed(4), lon: +(+lon).toFixed(4), src: 'hand' };
    ed.wxKeep = true; placeHost.replaceChildren(); renderWx(); tbDirty();
  }, () => placeHost.replaceChildren()));
  const renderWx = () => wxBox.replaceChildren(...(ed.weather ? [h('span', { title: tbWxTitle(ed.weather) }, tbWx(ed.weather) + (ed.weather.place ? ' ' + ed.weather.place : '')), h('button', { type: 'button', class: 'jr-tag-x', title: 'Wetter nicht speichern', onclick: () => { ed.weather = null; renderWx(); tbDirty(); } }, '×')] : []),
    h('button', { type: 'button', class: 'linkish small', title: 'Ort von Hand wählen', onclick: openPlace }, ed.weather && ed.weather.place ? 'ändern' : '📍 Ort'));
  if (!o && !page && !opts.weather && date === today) tbWeatherNow().then(w => { if (w && tb.ed === ed && !ed.weather) { ed.weather = w; renderWx(); } });   // ein Ort aus einem Bild hat Vorrang

  /* Diktieren */
  let mic = null;
  if (tbCanDictate()) mic = h('button', { type: 'button', class: 'ghost jr-mic', title: 'Diktieren (Sprache → Text)', onclick: () => tbDictate(fText, mic, say) }, '🎤 Diktieren');
  const micHint = !mic && HOST ? h('span', { class: 'muted small', title: 'Windows-Spracheingabe' }, 'Diktieren: Windows-Taste + H') : null;

  const form = h('form', { class: 'jr-form', autocomplete: 'off', onsubmit: e => { e.preventDefault(); tbSave(say); } },
    h('div', { class: 'dlg-head' }, h('h2', {}, o ? 'Bearbeiten' : 'Neu'), kindSeg),
    h('div', { class: 'jr-when' + (page ? ' hidden' : '') }, fDate, fTime, fEvent, wxBox),
    page ? null : placeHost,
    fTitle, page ? tbPropsEditor(ed, fTitle) : null, fText, sug,
    h('div', { class: 'jr-tools' },
      MOBILE ? h('button', { type: 'button', class: 'ghost', onclick: () => fCam.click() }, '📷 Foto') : null,
      h('button', { type: 'button', class: 'ghost', onclick: () => fFiles.click() }, MOBILE ? '🖼 Bilder' : '🖼 Bilder hinzufügen'),
      linkBtn, page ? null : taskBtn, mic, micHint, fFiles, fCam),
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
  renderStrip(); renderTags(); renderWx(); if (!page) loadEvSel();
  if (opts.files && opts.files.length) addFiles([...opts.files]);   // aus der Galerie geteilte Bilder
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
  const page = tbIsPage(f);
  if (page && !title) return say('Bitte einen Namen angeben.', 'error');
  if (!text && !title && !ed.imgs.length) return say('Bitte etwas schreiben oder ein Bild hinzufügen.', 'error');
  const now = new Date().toISOString(), o = ed.o;
  const obj = {
    v: 1, ...(o || {}), id: o ? o.id : tbId(page ? 'p' : f.kind === 'notiz' ? 'n' : 'e'), kind: f.kind, date: f.date, time: page ? '' : f.time, title, text,
    props: page ? tbCleanProps(f.props) : undefined,
    event: ed.event || null, task: ed.task || null, tags: tbTagsOf(f.tags, text), images: ed.imgs.map(i => ({ id: i.id, w: i.w, h: i.h, ...(i.dh ? { dh: i.dh } : {}) })),
    weather: page ? null : !o && f.date !== dayKey(new Date()) && !ed.wxKeep ? null : ed.weather, created: o ? o.created : now, updated: now
  };
  if (o && o.event && o.event.auto && obj.event && obj.event.id === o.event.id) obj.event = o.event;   // derselbe Termin noch einmal gewählt
  if (obj.event) delete obj.termin; else if (!o && obj.kind === 'eintrag') obj.termin = 'neu';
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
    const tk = await tbTasksFromText(text, f.date, obj);
    if (tk.n) { obj.text = text = tk.text; $('jrDlg').querySelector('.jr-text-in').value = text; }
    if (tk.err) throw new Error('Aufgabe konnte nicht angelegt werden: ' + errText(tk.err));
    say('Wird gespeichert …');
    await tbStore.saveObj(obj);
    tb.objs.set(obj.id, obj); if (!state.demo) tbDb.set(tbKey('obj:' + obj.id), obj);
    await tbPushIndex([tbMeta(obj)]);
    if (obj.task && !obj.task.linked) { try { await tbLinkTask(obj); await tbStore.saveObj(obj); tb.objs.set(obj.id, obj); } catch (err) { status('Gespeichert, aber nicht mit der Aufgabe verknüpft: ' + errText(err), 'error'); } }
    for (const id of [...ed.removed, ...(wait ? wait.removed : [])]) { tbStore.delImg(id + '.jpg').catch(() => { }); tbStore.delImg(id + '-k.jpg').catch(() => { }); }
    if (wait) await tbOut.set((await tbOut.get()).filter(x => x.obj.id !== obj.id));
    tbDraftClear(); clearTimeout(tbDraftTimer); ed.dirty = false;
    const isNew = !obj.event, te = await tbEventSync(obj, async () => {
      say('Termin wird eingetragen …');
      // Fehlt am Handy noch die Zustimmung, wechselt die Seite zur Anmeldung: vorher in den Postausgang, danach geht es dort weiter
      try { await msalApp.acquireTokenSilent({ scopes: WRITE_CAL, account: state.account }); }
      catch (err) { if (MOBILE && err instanceof msal.InteractionRequiredAuthError) await tbQueueSave(obj, { imgs: [], removed: [] }); }
    });
    if (te.n) {
      try { await tbStore.saveObj(obj); tb.objs.set(obj.id, obj); if (!state.demo) tbDb.set(tbKey('obj:' + obj.id), obj); await tbPushIndex([tbMeta(obj)]); }
      catch { await tbQueueSave(obj, { imgs: [], removed: [] }); }   // Verweis auf den Termin später übertragen
      if (!QUICK) loadEvents();
    } else if (te.err && tbOffline(te.err)) await tbQueueSave(obj, { imgs: [], removed: [] });
    tbLeaveDlg(); tbRefreshViews();
    const tkMsg = tk.n ? (tk.n === 1 ? ' 1 Aufgabe in To Do angelegt.' : ` ${tk.n} Aufgaben in To Do angelegt.`) : '';
    status((state.demo ? 'Gespeichert (Demo – nur in diesem Fenster).' : 'Im Tagebuch gespeichert.') + tkMsg + (te.n ? (isNew ? ' Termin angelegt.' : ' Termin angepasst.') : te.err ? ' Der Termin konnte nicht eingetragen werden: ' + errText(te.err) : ''), te.err ? 'error' : 'info');
  } catch (e) {
    if (tbOffline(e)) { try { return await queued(); } catch { } }
    say('Speichern fehlgeschlagen: ' + errText(e) + (state.demo ? '' : ' – der Text bleibt als Entwurf erhalten.'), 'error');
  } finally { btn.disabled = false; }
}

async function tbDelete(o, say) {
  const name = o.title || `${TB_KIND[o.kind]} vom ${tbShortDate(o.date)}`;
  const auto = o.event && o.event.auto;
  if (!confirm(`„${name}“ löschen?` + (auto ? '\nDer dazu angelegte Termin in Outlook wird mitgelöscht.' : '') + (state.demo ? '' : '\nText und Bilder kommen in den Papierkorb von OneDrive und lassen sich dort wiederherstellen.'))) return;
  try {
    say('Wird gelöscht …');
    const box = await tbOut.get();
    if (box.some(x => x.obj.id === o.id)) await tbOut.set(box.filter(x => x.obj.id !== o.id));   // nicht mehr übertragen
    await tbPushIndex([{ id: o.id, deleted: true, updated: new Date().toISOString() }]);
    tb.objs.delete(o.id);
    await tbStore.delObj(o.id).catch(() => { });
    for (const i of o.images) { tbStore.delImg(i.id + '.jpg').catch(() => { }); tbStore.delImg(i.id + '-k.jpg').catch(() => { }); }
    tbDraftClear(); if (tb.ed) tb.ed.dirty = false;
    let evErr = null; if (auto) await tbEventDrop(o).then(() => { if (!QUICK) loadEvents(); }, e => { evErr = e; });
    tbLeaveDlg(); tbRefreshViews();
    if (evErr) status('Eintrag gelöscht, der Termin in Outlook aber nicht: ' + errText(evErr), 'error'); else status('Gelöscht.');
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
  const wx = (code, temp) => { const [icon, text] = wmo(code); return { icon, text, temp, place: 'Freiburg', lat: 47.9959, lon: 7.8494 }; };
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
  add(1, '10:05', 'notiz', 'Gedanke zur Aufmerksamkeit', 'Aufmerksamkeit ist keine Menge, sondern eine Richtung. Anna meinte dazu, das sei eine Übung. #idee #bildung', [], 0);
  add(3, '16:20', 'eintrag', 'Adventsmarkt', 'Kerzenduft, Gedränge, warmer Apfelsaft. Zwei Bilder vom Abend. #advent', ['stadt'], 2, wx(61, 6));
  add(5, '09:00', 'notiz', 'Lektüre: Wahrnehmung und Begriff', 'Kapitel 4 noch einmal lesen; Randnotizen übertragen. #lektüre', ['idee'], 0);
  add(8, '15:10', 'eintrag', 'Ruhiger Sonntag', 'Langer Spaziergang am Fluss mit [[Anna]], danach Tee und Musik. #natur', [], 1, wx(2, 7));
  const page = (kind, title, text, props) => { add(20, '', kind, title, text, [], 0); const o = d.objs['demo' + n]; o.props = props; d.index.items[o.id] = tbMeta(o); };
  page('person', 'Anna Berger', 'Kennengelernt im Seminar. Liest gerade [[Lektüre: Wahrnehmung und Begriff]].', { rolle: 'Kollegin', alias: 'Anna', email: 'anna@example.org', geburtstag: '1978-05-14' });
  page('ort', 'Freiburg', 'Wohnort.', { adresse: 'Freiburg im Breisgau', lat: 47.9959, lon: 7.8494, radius: 3 });
  page('projekt', 'Seminarreihe Aufmerksamkeit', 'Vier Abende im Winter, mit [[Anna Berger]].', { status: 'aktiv', von: dayKey(addDays(t, -30)) });
  return d;
}

/* ---------- Bedienelemente verbinden (aus bind() in app.js) ---------- */
function tbBind() {
  try { const l = localStorage.getItem('mw-tb-layout'); tb.layout = l === 'raster' || l === 'netz' ? l : 'liste'; tb.netObjs = localStorage.getItem('mw-tb-netobj') === '1'; tb.netLive = localStorage.getItem('mw-tb-netlive') !== '0'; } catch { }
  $('journalBtn').onclick = () => { tb.filter.kind = 'eintrag'; tb.layout = 'raster'; tbOpenJournal(); };   // Tagebuch beginnt immer mit „Einträge“ im Raster
  $('tbOpenBtn').onclick = () => { tb.filter.kind = 'notiz'; tbOpenJournal(); };
  $('jrBack').onclick = tbCloseJournal;
  $('jrNewEntry').onclick = () => tbEdit(null, { kind: 'eintrag', date: tb.filter.day || undefined });
  $('jrFab').onclick = () => tbEdit(null, { kind: 'eintrag', date: tb.filter.day || undefined });
  $('jrToday').onclick = tbToday;
  if (HOST && !QUICK) { $('jrNoteWin').classList.remove('hidden'); $('jrNoteWin').onclick = () => HOST.postMessage('app:notiz'); }
  $('jrNewNote').onclick = () => tbEdit(null, { kind: 'notiz', date: tb.filter.day || undefined });
  $('jrPhotos').onclick = tbPickPhotos;
  if (HOST && !QUICK) { $('jrInbox').classList.remove('hidden'); $('jrInbox').onclick = () => HOST.postMessage('app:eingang'); }
  tbBindPhotoDrop();
  $('tbWriteBtn').onclick = () => tbEdit(null, { kind: 'notiz', date: dayKey(state.anchor) });
  $('jrSearch').addEventListener('input', e => tbSearch(e.target.value));
  $('jrHidden').onclick = () => { tb.showHidden = !tb.showHidden; tb.shown = 40; tbRender(); };
  $('jrKind').querySelectorAll('button').forEach(b => { b.onclick =() => { tb.filter.kind = b.dataset.kind; tb.shown = 40; tbRender(); }; });
  $('jrLayout').querySelectorAll('button').forEach(b => { b.onclick = () => { tb.layout = b.dataset.layout; try { localStorage.setItem('mw-tb-layout', tb.layout); } catch { } tbRender(); }; });
  const dlg = $('jrDlg');
  dlg.addEventListener('cancel', e => { e.preventDefault(); tbLeaveDlg(); });
  dlg.addEventListener('click', e => {
    if (e.target === dlg && dlg.classList.contains('read')) return tbLeaveDlg();   // Klick neben die Einzelansicht schließt sie
    const t = e.target.closest('.jr-text [data-tag]'); if (t) tbFilterTag(t.dataset.tag);
    const l = e.target.closest('.jr-text [data-link]'); if (l) tbOpenLink(l.dataset.link);
  });
  window.addEventListener('popstate', tbPop);
  window.addEventListener('online', () => { tbFlush(); tbInboxCheck(); });
  document.addEventListener('visibilitychange', () => { if (!document.hidden) { tbFlush(); tbInboxCheck(); } });
  $('eventDlg').addEventListener('close', () => { if (tb.open) setTimeout(tbRender, 50); });
  window.addEventListener('beforeunload', () => { if (tb.ed && tb.ed.dirty && !state.demo) { try { localStorage.setItem(TB_DRAFT, JSON.stringify({ base: tb.ed.o ? tb.ed.o.id : null, baseUpdated: tb.ed.o ? tb.ed.o.updated : null, at: Date.now(), ...tb.ed.read() })); } catch { } } });
}
