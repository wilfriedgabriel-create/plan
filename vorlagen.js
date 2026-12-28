'use strict';
/* Wilfrieds Journal – Vorlagen für neue OneNote-Seiten (Terminnotiz, Wochenjournal, Tagesseite).
   Einfacher Text: „# “ und „## “ Überschriften, „- “ Aufzählung, **fett**, {Platzhalter}. Wird vor app.js geladen.
   Ablage: store.data.prefs.vorlagen ({ t, termin?, woche?, tag? }; fehlt ein Text, gilt der Standard),
   dazu für PC und Handy gemeinsam im OneDrive-App-Ordner als vorlagen.json – der neuere Stand (t) gilt. */
const VL_FILE = '/me/drive/special/approot:/vorlagen.json:/content';
const VORLAGEN = {
  termin: {
    name: 'Terminnotiz', title: 'Betreff und Datum',
    fields: { Betreff: 'Titel des Termins', Datum: 'Tag des Termins', Uhrzeit: 'Beginn oder „ganztägig“', Ort: 'Ort des Termins', Link: 'Link zurück ins Journal' },
    text: '# {Betreff}\n**Datum:** {Datum}, {Uhrzeit}\n**Ort:** {Ort}\n{Link}\n## Vorbereitung\nLeitfrage:\nLiteratur und Materialien:\n## Notizen\n\n## Aufgaben und Nachbereitung\n'
  },
  woche: {
    name: 'Wochenjournal', title: 'Kalenderwoche und Zeitraum',
    fields: { Woche: 'Nummer der Kalenderwoche', Von: 'Montag', Bis: 'Sonntag', Wochenfokus: 'Text aus der Karte „Wochenfokus“', Termine: 'Liste aller Termine der Woche', Link: 'Link zurück ins Journal' },
    text: '# Wochenjournal – KW {Woche} ({Von} – {Bis})\n{Link}\n## Wochenfokus\n{Wochenfokus}\n## Termine\n{Termine}\n## Gedanken und Beobachtungen\n\n## Wochenrückblick\n'
  },
  tag: { name: 'Tagesseite', title: 'Datum', fields: { Datum: 'Tag der Seite' }, text: '' }
};
const vlStored = () => store.data.prefs.vorlagen || {};
const vlText = kind => typeof vlStored()[kind] === 'string' ? vlStored()[kind] : VORLAGEN[kind].text;
const vlLink = params => `<a href="${esc(backlink(params))}">Zurück zum Dashboard „Wilfrieds Journal“</a>`;

/* Text → HTML. vals enthält fertiges (maskiertes) HTML, eine Liste als Array; unbekannte Platzhalter bleiben stehen. */
function vlHtml(text, vals) {
  const byName = new Map(Object.entries(vals).map(([k, v]) => [k.toLowerCase(), v]));
  const inline = s => esc(s).replace(/\*\*(.+?)\*\*/g, '<b>$1</b>').replace(/\{([^{}]+)\}/g, (m, k) => {
    const v = byName.get(k.trim().toLowerCase()); return v === undefined ? m : Array.isArray(v) ? v.join('<br />') : v;
  });
  const out = []; let list = null;
  const flush = () => { if (list) { out.push(`<ul>${list.map(x => `<li>${x}</li>`).join('')}</ul>`); list = null; } };
  for (const line of String(text).replace(/\r\n?/g, '\n').split('\n')) {
    const only = /^\s*\{([^{}]+)\}\s*$/.exec(line), v = only && byName.get(only[1].trim().toLowerCase()), li = /^\s*[-•]\s+(.*)$/.exec(line), hd = /^(#{1,3})\s+(.*)$/.exec(line);
    if (Array.isArray(v)) { flush(); list = v.length ? v : ['']; flush(); }
    else if (li) (list = list || []).push(inline(li[1]));
    else { flush(); out.push(hd ? `<h${hd[1].length}>${inline(hd[2])}</h${hd[1].length}>` : `<p>${inline(line)}</p>`); }
  }
  flush(); return out.join('');
}

/* ---------- Abgleich über OneDrive ---------- */
async function vlPush() {
  const r = await tbFetch(VL_FILE, { method: 'PUT', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(vlStored(), null, 1) });
  if (!r.ok) throw await tbFail(r);
}
async function vlSync() {
  if (!state.account || state.demo || !navigator.onLine) return;
  try {
    await msalApp.acquireTokenSilent({ scopes: TB_SCOPES, account: state.account });   // hier nie ein Anmeldefenster öffnen
    const r = await tbFetch(VL_FILE, { cache: 'no-store' }); if (!r.ok && r.status !== 404) return;
    const far = r.ok ? await r.json() : {}, a = vlStored().t || '', b = far.t || '';
    if (b > a) { store.data.prefs.vorlagen = far; store.save(); } else if (a > b) await vlPush();
  } catch { }
}

/* ---------- Fenster „Vorlagen“ ---------- */
function vlSample(kind) {
  const d = new Date(), m = mondayOf(d), link = vlLink({});
  if (kind === 'termin') return { Betreff: 'Seminar Bildungsphilosophie', Datum: fmtDate(d, { dateStyle: 'full' }), Uhrzeit: '10:15 Uhr', Ort: 'Raum 2.14', Link: link };
  if (kind === 'woche') return { Woche: String(isoWeek(m)), Von: fmtDate(m), Bis: fmtDate(addDays(m, 6)), Wochenfokus: esc($('focus').value.trim() || 'Drei Schwerpunkte dieser Woche').replace(/\n/g, '<br />'), Termine: ['Wochenplanung – Mo., 09:00', 'Seminar – Di., 10:15'], Link: link };
  return { Datum: fmtDate(d, { dateStyle: 'full' }) };
}
function openVorlagen(kind) {
  const dlg = $('vlDlg'), draft = Object.fromEntries(Object.keys(VORLAGEN).map(k => [k, vlText(k)])), start = JSON.stringify(draft);
  const ta = h('textarea', { class: 'vl-text', rows: 14, spellcheck: 'true', 'aria-label': 'Text der Vorlage' }), view = h('div', { class: 'vl-view' });
  const chips = h('div', { class: 'vl-chips' }), title = h('p', { class: 'dlg-hint' }), tabs = h('div', { class: 'segmented', role: 'group', 'aria-label': 'Vorlage' });
  const close = () => { if (JSON.stringify(draft) === start || confirm('Änderungen an den Vorlagen verwerfen?')) dlg.close(); };
  const preview = () => { view.innerHTML = vlHtml(ta.value, vlSample(kind)); };
  const changed = () => { draft[kind] = ta.value; preview(); };
  const show = k => {
    kind = k; ta.value = draft[k];
    tabs.replaceChildren(...Object.entries(VORLAGEN).map(([id, v]) => h('button', { type: 'button', 'aria-selected': String(id === k), onclick: () => show(id) }, v.name)));
    chips.replaceChildren(h('span', { class: 'muted small' }, 'Einfügen:'), ...Object.entries(VORLAGEN[k].fields).map(([f, tip]) => h('button', {
      type: 'button', class: 'ghost', title: tip,
      onclick: () => { ta.setRangeText(`{${f}}`, ta.selectionStart, ta.selectionEnd, 'end'); ta.focus(); changed(); }
    }, `{${f}}`)));
    title.textContent = `Seitentitel in OneNote ist immer: ${VORLAGEN[k].title}. Die Vorlage gilt für neue Seiten.`;
    preview();
  };
  const save = async () => {
    const v = { t: new Date().toISOString() };
    for (const k of Object.keys(VORLAGEN)) if (draft[k] !== VORLAGEN[k].text) v[k] = draft[k];
    store.data.prefs.vorlagen = v; store.save(); dlg.close();
    if (!state.account || state.demo) return status('Vorlagen auf diesem Gerät gespeichert.');
    try { await vlPush(); status('Vorlagen gespeichert.'); }
    catch { status('Vorlagen auf diesem Gerät gespeichert. Die Übertragung zu den anderen Geräten folgt beim nächsten Aktualisieren.'); }
  };
  ta.addEventListener('input', changed);
  dlg.oncancel = e => { e.preventDefault(); close(); };
  dlg.replaceChildren(h('div', { class: 'vl-box' },
    h('div', { class: 'dlg-head' }, h('h2', {}, 'Vorlagen für OneNote'), h('button', { type: 'button', class: 'icon-btn', 'aria-label': 'Schließen', onclick: close }, '×')),
    tabs, title, chips,
    h('div', { class: 'vl-cols' }, h('div', {}, h('div', { class: 'vl-cap' }, 'Vorlage'), ta), h('div', {}, h('div', { class: 'vl-cap' }, 'Vorschau mit Beispiel'), view)),
    h('p', { class: 'dlg-hint' }, '# große Überschrift · ## Überschrift · - Aufzählung · **fett** · leere Zeile = Platz zum Schreiben'),
    h('div', { class: 'dlg-actions' }, h('button', { type: 'button', class: 'ghost', onclick: () => { ta.value = VORLAGEN[kind].text; changed(); } }, 'Standard einsetzen'),
      h('span', { class: 'spacer' }), h('button', { type: 'button', class: 'ghost', onclick: close }, 'Abbrechen'), h('button', { type: 'button', class: 'primary', onclick: save }, 'Speichern'))));
  show(kind); dlg.showModal(); ta.focus(); ta.setSelectionRange(0, 0);
}
