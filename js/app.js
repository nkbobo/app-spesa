import { Workbook } from './xlsx.js';
import { Dropbox, ConflictError, startAuth, finishAuth } from './dropbox.js';
import { recognize, parseReceipt, toNumber } from './ocr.js';

const MONTHS = ['gennaio', 'febbraio', 'marzo', 'aprile', 'maggio', 'giugno', 'luglio', 'agosto', 'settembre', 'ottobre', 'novembre', 'dicembre'];
const NAMES = { N: 'Nico', C: 'Claudia' };
const DEFAULT_PATTERN = '{anno} - Spese Casa.xlsx';
const CFG_KEY = 'spesa_cfg';

const $ = s => document.querySelector(s);
const eur = n => '€ ' + (n || 0).toLocaleString('it-IT', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const cap = s => s.charAt(0).toUpperCase() + s.slice(1);
const redirectUri = () => location.origin + location.pathname;

let cfg = JSON.parse(localStorage.getItem(CFG_KEY) || 'null');
let dbx = cfg ? new Dropbox(cfg) : null;
const today = new Date();
let view = { year: today.getFullYear(), month: today.getMonth() + 1 };
let loadSeq = 0;

// ---- Configurazione -----------------------------------------------------

function saveCfg(c) {
  cfg = c;
  localStorage.setItem(CFG_KEY, JSON.stringify(c));
  dbx = new Dropbox(c);
}

function filePath(year) {
  const folder = (cfg.folder || '').trim().replace(/\/+$/, '');
  const name = (cfg.pattern || DEFAULT_PATTERN).replace('{anno}', year);
  return (folder.startsWith('/') || !folder ? folder : '/' + folder) + '/' + name;
}

function encodeCode(c) {
  const json = JSON.stringify({ k: c.appKey, t: c.refreshToken, f: c.folder, p: c.pattern });
  return btoa(unescape(encodeURIComponent(json))).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
}

function decodeCode(text) {
  const raw = text.trim().replace(/^.*#setup=/, '');
  const b64 = raw.replace(/-/g, '+').replace(/_/g, '/');
  const j = JSON.parse(decodeURIComponent(escape(atob(b64))));
  if (!j.k || !j.t) throw new Error('Codice non valido');
  return { appKey: j.k, refreshToken: j.t, folder: j.f || '', pattern: j.p || DEFAULT_PATTERN };
}

const shareLink = () => redirectUri() + '#setup=' + encodeCode(cfg);

// ---- UI di base -------------------------------------------------------------

let toastTimer;
function toast(msg, kind = '') {
  const t = $('#toast');
  t.textContent = msg;
  t.className = 'toast ' + kind;
  t.hidden = false;
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => { t.hidden = true; }, kind === 'err' ? 7000 : 3500);
}

const TITLES = { main: 'Spesa casa', stats: 'Riepilogo', settings: 'Impostazioni' };

function show(name) {
  $('#view-main').hidden = name !== 'main';
  $('#view-stats').hidden = name !== 'stats';
  $('#view-settings').hidden = name !== 'settings';
  $('#top-actions').hidden = name !== 'main';
  $('#btn-back').hidden = name === 'main' || !cfg;
  $('#page-title').textContent = TITLES[name];
  window.scrollTo(0, 0);
  if (name === 'settings') renderSettings();
  if (name === 'stats') loadYear();
}

function renderSettings() {
  const ok = !!cfg;
  $('#settings-unconfigured').hidden = ok;
  $('#settings-configured').hidden = !ok;
  if (ok) {
    $('#c-folder').value = cfg.folder || '';
    $('#c-pattern').value = cfg.pattern || DEFAULT_PATTERN;
  } else {
    const p = JSON.parse(localStorage.getItem('pending_cfg') || '{}');
    $('#s-appkey').value = p.appKey || '';
    $('#s-folder').value = p.folder || '';
    $('#s-pattern').value = p.pattern || DEFAULT_PATTERN;
  }
}

// ---- Vista mese -------------------------------------------------------------

async function loadMonth() {
  const seq = ++loadSeq;
  const { year, month } = view;
  $('#month-title').textContent = `${cap(MONTHS[month - 1])} ${year}`;
  $('#month-status').textContent = 'Carico da Dropbox…';
  $('#entries').innerHTML = '';
  $('#month-totals').hidden = true;
  $('#btn-details').hidden = true;
  try {
    const file = await dbx.download(filePath(year));
    if (seq !== loadSeq) return;
    if (!file) {
      $('#month-status').textContent = await missingFileMessage(year);
      return;
    }
    const wb = await Workbook.open(file.data);
    renderEntries(await wb.foodEntries(month));
  } catch (e) {
    if (seq === loadSeq) $('#month-status').textContent = e.message;
  }
}

// Quando il file dell'anno manca, dice cosa vede davvero l'app nella cartella.
async function missingFileMessage(year) {
  const path = filePath(year);
  const folder = path.slice(0, path.lastIndexOf('/')) || '';
  try {
    const names = await dbx.listFolder(folder);
    if (names === null) {
      const root = (await dbx.listFolder('')) || [];
      const shown = root.slice(0, 20);
      return `Non trovo la cartella "${folder}" su Dropbox. ` +
        (shown.length
          ? `Nella cartella principale l'app vede: ${shown.join(' · ')}`
          : 'L\'app vede la cartella principale vuota: probabilmente l\'app Dropbox è di tipo "App folder" invece di "Full Dropbox".');
    }
    if (names.some(n => /\.xlsx$/i.test(n) && n.includes(String(year - 1)))) {
      return `Il file del ${year} non c'è ancora: lo creo al primo scontrino.`;
    }
    const shown = names.filter(n => /\.xlsx$/i.test(n) || n.endsWith('/')).slice(0, 15);
    return `Non trovo "${path.slice(folder.length + 1)}" in "${folder || '/'}". ` +
      (shown.length ? `Lì vedo: ${shown.join(' · ')}` : 'La cartella è vuota.');
  } catch (e) {
    return `Non trovo "${path}". (${e.message})`;
  }
}

function renderEntries(entries, highlightRow = null) {
  const ul = $('#entries');
  ul.innerHTML = '';
  $('#month-status').textContent = entries.length ? '' : 'Nessuna spesa in questo mese.';
  let tot = 0, n = 0, c = 0, t = 0;
  for (const e of entries) {
    const eff = e.spesa - e.ticket;
    tot += eff;
    t += e.ticket;
    if (e.who === 'N') n += eff;
    if (e.who === 'C') c += eff;
    const li = document.createElement('li');
    if (e.row === highlightRow) li.className = 'new';
    li.innerHTML = `
      <span class="slot">${e.slot}</span>
      <span class="amt">${eur(e.spesa)}${e.ticket ? `<small> − ticket ${eur(e.ticket)}</small>` : ''}</span>
      <span class="who who-${e.who || 'x'}">${NAMES[e.who] || e.who || '—'}</span>
      <span class="go" aria-hidden="true">›</span>`;
    li.setAttribute('role', 'button');
    li.setAttribute('aria-label', `Modifica ${e.slot}`);
    const entry = { ...e, year: view.year, month: view.month };
    li.onclick = () => openEntry({ withPhoto: false, entry });
    ul.appendChild(li);
  }
  if (entries.length) {
    $('#tot-all').textContent = eur(tot);
    $('#tot-n').textContent = eur(n);
    $('#tot-c').textContent = eur(c);
    $('#tot-t').textContent = eur(t);
    $('#month-totals').hidden = false;
  }
  $('#btn-details').hidden = !entries.length;
  $('#details-label').textContent = `Dettaglio spese (${entries.length})`;
  setDetails(detailsOpen || highlightRow !== null);
}

let detailsOpen = false;
function setDetails(open) {
  detailsOpen = open;
  $('#btn-details').setAttribute('aria-expanded', String(open));
  $('#entries').hidden = !open || !$('#entries').children.length;
}

// ---- Riepilogo anno -----------------------------------------------------------

const MONTH_SHORT = ['gen', 'feb', 'mar', 'apr', 'mag', 'giu', 'lug', 'ago', 'set', 'ott', 'nov', 'dic'];
const eur0 = n => '€ ' + Math.round(n || 0).toLocaleString('it-IT');
let statsYear = today.getFullYear();
let yearSeq = 0;

async function loadYear() {
  const seq = ++yearSeq;
  const year = statsYear;
  $('#year-title').textContent = String(year);
  $('#year-status').textContent = 'Carico da Dropbox…';
  $('#year-body').hidden = true;
  $('#next-year').disabled = year >= today.getFullYear();
  try {
    const file = await dbx.download(filePath(year));
    if (seq !== yearSeq) return;
    if (!file) {
      $('#year-status').textContent = `Nessun file per il ${year}.`;
      return;
    }
    const wb = await Workbook.open(file.data);
    renderYear(year, await wb.yearSummary());
    $('#year-status').textContent = '';
    $('#year-body').hidden = false;
  } catch (e) {
    if (seq === yearSeq) $('#year-status').textContent = e.message;
  }
}

function renderYear(year, summary) {
  const max = Math.max(1, ...summary.map(s => s.n + s.c + s.ticket));
  const ul = $('#months');
  ul.innerHTML = '';
  for (const s of summary) {
    const gross = s.n + s.c + s.ticket;
    const li = document.createElement('li');
    li.className = (s.count ? '' : 'empty ') + (s.month === view.month && year === view.year ? 'current' : '');
    li.title = s.count
      ? `${cap(MONTHS[s.month - 1])}: Nico ${eur(s.n)} · Claudia ${eur(s.c)} · Ticket ${eur(s.ticket)} (${s.count} scontrini)`
      : `${cap(MONTHS[s.month - 1])}: nessuna spesa`;
    const segs = [['n', s.n], ['c', s.c], ['t', s.ticket]]
      .filter(([, v]) => v > 0)
      .map(([k, v]) => `<div class="seg-${k}" style="width:${(v / max) * 100}%"></div>`)
      .join('');
    li.innerHTML = `
      <span class="m">${MONTH_SHORT[s.month - 1]}</span>
      ${segs ? `<div class="bar">${segs}</div>` : '<div class="bar-empty"></div>'}
      <span class="v">${s.count ? eur0(gross) : '—'}</span>`;
    li.onclick = () => {
      view = { year, month: s.month };
      show('main');
      loadMonth();
    };
    ul.appendChild(li);
  }

  const tot = summary.reduce((a, s) => ({ n: a.n + s.n, c: a.c + s.c, t: a.t + s.ticket }), { n: 0, c: 0, t: 0 });
  const done = summary.filter(s => s.count);
  const avg = k => done.length ? done.reduce((a, s) => a + s[k], 0) / done.length : 0;
  $('#year-rows').innerHTML = `
    <tr class="tot"><td>Totale</td><td>${eur0(tot.n)}</td><td>${eur0(tot.c)}</td><td>${eur0(tot.t)}</td></tr>
    <tr><td>Media al mese</td><td>${eur0(avg('n'))}</td><td>${eur0(avg('c'))}</td><td>${eur0(avg('ticket'))}</td></tr>`;
}

function shiftMonth(delta) {
  let m = view.month + delta, y = view.year;
  if (m < 1) { m = 12; y--; }
  if (m > 12) { m = 1; y++; }
  view = { year: y, month: m };
  loadMonth();
}

// ---- Nuova spesa ------------------------------------------------------------

function isoDate(d) {
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
}

const fmt = n => (n ? n.toFixed(2).replace('.', ',') : '');

// La spesa che si sta modificando ({year, month, row, spesa, ticket, who}), o null per una nuova.
let editing = null;
const saveLabel = () => (editing ? 'Salva modifiche' : 'Aggiungi al foglio');

function openEntry({ withPhoto, entry = null }) {
  editing = entry;
  $('#entry-form').reset();
  $('#f-date').classList.remove('check');
  $('#entry-error').hidden = true;
  $('#ocr-box').hidden = !withPhoto;
  $('#ocr-text-box').hidden = true;
  $('#entry-title').textContent = entry ? `Modifica spesa ${entry.slot}` : 'Nuova spesa';
  // Nel foglio c'è solo il mese, non il giorno: in modifica si sceglie il mese.
  $('#f-date-label').textContent = entry ? 'Mese' : 'Data';
  $('#f-date').type = entry ? 'month' : 'date';
  if (entry) {
    $('#f-date').value = `${entry.year}-${String(entry.month).padStart(2, '0')}`;
    $('#f-total').value = fmt(entry.spesa);
    $('#f-ticket').value = fmt(entry.ticket);
    const radio = document.querySelector(`input[name=who][value="${entry.who}"]`);
    if (radio) radio.checked = true;
  } else {
    const isCurrent = view.year === today.getFullYear() && view.month === today.getMonth() + 1;
    $('#f-date').value = isCurrent ? isoDate(today) : `${view.year}-${String(view.month).padStart(2, '0')}-01`;
  }
  $('#btn-delete').hidden = !entry;
  $('#btn-delete').disabled = false;
  $('#btn-save').textContent = saveLabel();
  $('#btn-save').disabled = false;
  $('#view-entry').hidden = false;
  document.body.classList.add('sheet-open');
  updatePreview();
}

function closeEntry() {
  editing = null;
  $('#view-entry').hidden = true;
  document.body.classList.remove('sheet-open');
}

function readForm() {
  const v = $('#f-date').value;
  const date = v ? new Date((v.length === 7 ? v + '-01' : v) + 'T12:00:00') : null;
  const total = toNumber($('#f-total').value || '0');
  const ticket = toNumber($('#f-ticket').value || '0');
  const who = document.querySelector('input[name=who]:checked')?.value;
  return { date, total, ticket, who };
}

function updatePreview() {
  const { date, total, ticket } = readForm();
  $('#f-effective').textContent = eur(Math.max(0, total - ticket));
  const problem = ticketProblem(total, ticket);
  $('#f-ticket').classList.toggle('check', !!problem);
  $('#ticket-warn').textContent = problem;
  $('#ticket-warn').hidden = !problem;
  $('#f-target').textContent = date ? `${MONTHS[date.getMonth()]} ${date.getFullYear()}` : '';
}

// I ticket sono sempre importi interi e non possono superare il totale.
function ticketProblem(total, ticket) {
  if (ticket < 0) return 'Il ticket non può essere negativo.';
  if (Math.round(ticket * 100) % 100 !== 0) return 'I ticket sono sempre in euro interi (es. 8,00): controlla i centesimi.';
  if (ticket > total) return 'Il ticket supera il totale dello scontrino: controlla i valori.';
  return '';
}

// Mentre si scrive: solo cifre e una virgola, al massimo due decimali.
function sanitizeAmount(input) {
  let v = input.value.replace(/\./g, ',').replace(/[^\d,]/g, '');
  const i = v.indexOf(',');
  if (i >= 0) v = v.slice(0, i + 1) + v.slice(i + 1).replace(/,/g, '').slice(0, 2);
  if (v !== input.value) input.value = v;
}

async function handlePhoto(file) {
  openEntry({ withPhoto: true });
  const url = URL.createObjectURL(file);
  $('#photo-preview').src = url;
  $('#ocr-label').textContent = 'Leggo lo scontrino…';
  $('#ocr-bar').style.width = '0%';
  $('#ocr-box').classList.remove('done');
  try {
    const text = await recognize(file, p => { $('#ocr-bar').style.width = Math.round(p * 100) + '%'; });
    const r = parseReceipt(text);
    $('#ocr-text').textContent = text;
    $('#ocr-text-box').hidden = false;
    // Non sovrascrivere quello che l'utente ha già scritto nel frattempo.
    if (r.total && !$('#f-total').value) $('#f-total').value = fmt(r.total);
    if (r.ticket && !$('#f-ticket').value) $('#f-ticket').value = fmt(r.ticket);
    if (r.date) $('#f-date').value = isoDate(r.date);
    $('#f-date').classList.toggle('check', !r.date);
    $('#ocr-label').textContent = !r.total
      ? 'Non ho trovato il totale: inseriscilo a mano.'
      : r.date
        ? 'Ho letto lo scontrino: controlla i valori.'
        : 'Non sono riuscito a leggere la data: controllala.';
  } catch (e) {
    $('#ocr-label').textContent = 'Lettura non riuscita: inserisci i valori a mano.';
    console.error(e);
  }
  $('#ocr-bar').style.width = '100%';
  $('#ocr-box').classList.add('done');
  updatePreview();
}

async function saveEntry(ev) {
  ev.preventDefault();
  const { date, total, ticket, who } = readForm();
  const err = $('#entry-error');
  err.hidden = true;
  if (!date || !total || total <= 0) return showErr('Inserisci data e totale.');
  const problem = ticketProblem(total, ticket);
  if (problem) return showErr(problem);
  if (!who) return showErr('Scegli chi ha pagato.');

  const btn = $('#btn-save');
  btn.disabled = true;
  btn.textContent = 'Salvo su Dropbox…';
  try {
    const year = date.getFullYear(), month = date.getMonth() + 1;
    if (editing) {
      const res = await updateEntry(editing, { year, month, spesa: total, ticket, who });
      closeEntry();
      view = { year, month };
      $('#month-title').textContent = `${cap(MONTHS[month - 1])} ${year}`;
      renderEntries(res.entries, res.row);
      toast('Spesa modificata ✓', 'ok');
      return;
    }
    const res = await addEntry(year, month, { spesa: total, ticket, who });
    closeEntry();
    view = { year, month };
    $('#month-title').textContent = `${cap(MONTHS[month - 1])} ${year}`;
    renderEntries(res.entries, res.row);
    toast(`${res.created ? `Creato il file ${year}. ` : ''}Aggiunta in ${res.slot} di ${MONTHS[month - 1]} ✓`, 'ok');
  } catch (e) {
    entryFailed(e);
  } finally {
    btn.disabled = false;
    btn.textContent = saveLabel();
  }

  function showErr(msg) {
    err.textContent = msg;
    err.hidden = false;
  }
}

function entryFailed(e) {
  if (e instanceof StaleError) {
    // Il foglio è cambiato sotto di noi: mostro la versione aggiornata.
    closeEntry();
    loadMonth();
    toast(e.message, 'err');
    return;
  }
  $('#entry-error').textContent = e.message;
  $('#entry-error').hidden = false;
}

async function deleteEntry() {
  const orig = editing;
  if (!orig) return;
  const desc = `${orig.slot} di ${MONTHS[orig.month - 1]}: ${eur(orig.spesa)}${orig.ticket ? ` − ticket ${eur(orig.ticket)}` : ''}, ${NAMES[orig.who] || orig.who || '—'}`;
  if (!confirm(`Elimino questa spesa dal foglio?\n${desc}`)) return;
  const btn = $('#btn-delete');
  btn.disabled = true;
  btn.textContent = 'Elimino…';
  try {
    const res = await updateEntry(orig, null);
    closeEntry();
    view = { year: orig.year, month: orig.month };
    renderEntries(res.entries);
    toast('Spesa eliminata ✓', 'ok');
  } catch (e) {
    entryFailed(e);
  } finally {
    btn.disabled = false;
    btn.textContent = 'Elimina spesa';
  }
}

class StaleError extends Error {}

const sameEntry = (a, b) =>
  Math.abs(a.spesa - b.spesa) < 0.005 && Math.abs(a.ticket - b.ticket) < 0.005 && a.who === b.who;

// Modifica (next) o elimina (next = null) una spesa già nel foglio.
// Prima controlla che la riga contenga ancora quello che l'utente ha visto.
async function updateEntry(orig, next) {
  const otherYear = next && next.year !== orig.year;
  // Spostata in un altro anno: prima la scrivo nel file nuovo, poi la tolgo dal vecchio.
  const added = otherYear ? await addEntry(next.year, next.month, next) : null;
  const path = filePath(orig.year);
  for (let attempt = 0; attempt < 4; attempt++) {
    const file = await dbx.download(path);
    if (!file) throw new Error(`Non trovo ${path}.`);
    const wb = await Workbook.open(file.data);
    const cur = await wb.foodEntryAt(orig.month, orig.row);
    if (!cur || !sameEntry(cur, orig)) {
      throw new StaleError(`${orig.slot} di ${MONTHS[orig.month - 1]} è stata cambiata da qualcun altro nel frattempo: ricontrolla e riprova.`);
    }
    let row = null;
    if (next && !otherYear && next.month === orig.month) {
      await wb.setFoodEntry(orig.month, orig.row, next);
      row = orig.row;
    } else {
      await wb.clearFoodEntry(orig.month, orig.row);
      if (next && !otherYear) ({ row } = await wb.addFoodEntry(next.month, next));
    }
    const entries = added ? added.entries : await wb.foodEntries(next ? next.month : orig.month);
    try {
      await dbx.upload(path, await wb.toBlob(), file.rev);
      return added ? { row: added.row, entries } : { row, entries };
    } catch (e) {
      if (!(e instanceof ConflictError)) throw e;
    }
  }
  throw new Error('Il file è stato modificato più volte nel frattempo: riprova.');
}

async function addEntry(year, month, entry) {
  const path = filePath(year);
  for (let attempt = 0; attempt < 4; attempt++) {
    let file = await dbx.download(path);
    let wb, created = false;
    if (file) {
      wb = await Workbook.open(file.data);
    } else {
      const prev = await dbx.download(filePath(year - 1));
      if (!prev) throw new Error(`Non trovo né ${filePath(year)} né il file dell'anno prima. Controlla cartella e nome file nelle impostazioni.`);
      if (!confirm(`Il file del ${year} non esiste ancora.\nLo creo vuoto, uguale a quello del ${year - 1}?`)) throw new Error('Annullato.');
      wb = await Workbook.open(prev.data);
      await wb.resetForYear(year);
      created = true;
    }
    const { row, slot } = await wb.addFoodEntry(month, entry);
    const entries = await wb.foodEntries(month);
    try {
      await dbx.upload(path, await wb.toBlob(), file?.rev);
      return { row, slot, created, entries };
    } catch (e) {
      if (!(e instanceof ConflictError)) throw e;
      // Qualcun altro ha appena salvato: ricarico e riprovo.
    }
  }
  throw new Error('Il file è stato modificato più volte nel frattempo: riprova.');
}

// ---- Collegamento -----------------------------------------------------------

async function handleRedirects() {
  if (location.hash.startsWith('#setup=')) {
    try {
      saveCfg(decodeCode(location.hash));
      toast('Telefono collegato ✓', 'ok');
    } catch {
      toast('Link di accesso non valido', 'err');
    }
    history.replaceState(null, '', redirectUri());
  }
  const params = new URLSearchParams(location.search);
  if (params.get('code')) {
    const pending = JSON.parse(localStorage.getItem('pending_cfg') || '{}');
    history.replaceState(null, '', redirectUri());
    try {
      const refreshToken = await finishAuth(pending.appKey, params.get('code'), redirectUri());
      saveCfg({ ...pending, refreshToken });
      localStorage.removeItem('pending_cfg');
      toast('Dropbox collegato ✓', 'ok');
      return 'settings';
    } catch (e) {
      toast(e.message, 'err');
    }
  } else if (params.get('error')) {
    history.replaceState(null, '', redirectUri());
    toast('Collegamento annullato', 'err');
  }
  return null;
}

function bind() {
  $('#btn-settings').onclick = () => show('settings');
  $('#btn-stats').onclick = () => { statsYear = today.getFullYear(); show('stats'); };
  $('#btn-back').onclick = () => { show('main'); loadMonth(); };
  $('#prev-year').onclick = () => { statsYear--; loadYear(); };
  $('#next-year').onclick = () => { statsYear++; loadYear(); };
  $('#btn-details').onclick = () => setDetails(!detailsOpen);
  $('#prev-month').onclick = () => shiftMonth(-1);
  $('#next-month').onclick = () => shiftMonth(1);
  $('#photo').onchange = e => {
    const f = e.target.files[0];
    e.target.value = '';
    if (f) handlePhoto(f);
  };
  $('#btn-manual').onclick = () => openEntry({ withPhoto: false });
  $('#entry-close').onclick = closeEntry;
  $('#btn-delete').onclick = deleteEntry;
  $('#entry-form').onsubmit = saveEntry;
  $('#entry-form').oninput = updatePreview;
  for (const id of ['#f-total', '#f-ticket']) $(id).addEventListener('input', e => sanitizeAmount(e.target));

  $('#btn-import').onclick = () => {
    try {
      saveCfg(decodeCode($('#s-code').value));
      toast('Telefono collegato ✓', 'ok');
      show('main');
      loadMonth();
    } catch {
      toast('Codice non valido', 'err');
    }
  };
  $('#btn-connect').onclick = () => {
    const pending = {
      appKey: $('#s-appkey').value.trim(),
      folder: $('#s-folder').value.trim(),
      pattern: $('#s-pattern').value.trim() || DEFAULT_PATTERN,
    };
    if (!pending.appKey) return toast('Inserisci la App key', 'err');
    // La App key è corta (circa 15 caratteri); un testo lungo è di solito il token generato o l'App secret.
    if (!/^[a-z0-9]{8,30}$/i.test(pending.appKey)) {
      return toast('Questa non sembra la App key: copia il campo "App key" nella scheda Settings di Dropbox, non il token generato.', 'err');
    }
    localStorage.setItem('pending_cfg', JSON.stringify(pending));
    startAuth(pending.appKey, redirectUri());
  };
  $('#btn-save-settings').onclick = () => {
    saveCfg({ ...cfg, folder: $('#c-folder').value.trim(), pattern: $('#c-pattern').value.trim() || DEFAULT_PATTERN });
    toast('Salvato ✓', 'ok');
  };
  $('#btn-share').onclick = async () => {
    const url = shareLink();
    if (navigator.share) {
      try { await navigator.share({ title: 'Spesa casa', url }); } catch { /* annullato */ }
    } else {
      await navigator.clipboard.writeText(url);
      toast('Link copiato', 'ok');
    }
  };
  $('#btn-copy-code').onclick = async () => {
    await navigator.clipboard.writeText(encodeCode(cfg));
    toast('Codice copiato', 'ok');
  };
  $('#btn-disconnect').onclick = () => {
    if (!confirm('Scollegare questo telefono da Dropbox?')) return;
    localStorage.removeItem(CFG_KEY);
    cfg = null;
    dbx = null;
    show('settings');
  };
}

async function main() {
  bind();
  const goto = await handleRedirects();
  if (!cfg) return show('settings');
  show(goto || 'main');
  if (!goto) loadMonth();
}

if ('serviceWorker' in navigator && location.protocol === 'https:') {
  navigator.serviceWorker.register('sw.js');
}

main();
