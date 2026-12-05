// OCR sul telefono con Tesseract.js e lettura di totale, data e ticket.

const TESSERACT_URL = 'https://cdn.jsdelivr.net/npm/tesseract.js@5.1.1/dist/tesseract.min.js';
let workerPromise = null;
let progressCb = () => {};

function loadScript(src) {
  return new Promise((resolve, reject) => {
    const s = document.createElement('script');
    s.src = src;
    s.onload = resolve;
    s.onerror = () => reject(new Error('Non riesco a caricare il motore OCR (sei offline?)'));
    document.head.appendChild(s);
  });
}

async function getWorker() {
  if (!workerPromise) {
    workerPromise = (async () => {
      if (!window.Tesseract) await loadScript(TESSERACT_URL);
      return Tesseract.createWorker('ita', 1, {
        logger: m => { if (m.status === 'recognizing text') progressCb(m.progress); },
      });
    })();
    workerPromise.catch(() => { workerPromise = null; });
  }
  return workerPromise;
}

// Ridimensiona e porta in scala di grigi con contrasto aumentato.
async function preprocess(file) {
  const bmp = await createImageBitmap(file, { imageOrientation: 'from-image' });
  const scale = Math.min(1, 2000 / Math.max(bmp.width, bmp.height));
  const w = Math.round(bmp.width * scale), h = Math.round(bmp.height * scale);
  const canvas = document.createElement('canvas');
  canvas.width = w;
  canvas.height = h;
  const ctx = canvas.getContext('2d');
  ctx.drawImage(bmp, 0, 0, w, h);
  const img = ctx.getImageData(0, 0, w, h);
  const d = img.data;
  let min = 255, max = 0;
  const gray = new Uint8ClampedArray(w * h);
  for (let i = 0, j = 0; i < d.length; i += 4, j++) {
    const g = 0.299 * d[i] + 0.587 * d[i + 1] + 0.114 * d[i + 2];
    gray[j] = g;
    if (g < min) min = g;
    if (g > max) max = g;
  }
  const range = Math.max(1, max - min);
  for (let i = 0, j = 0; i < d.length; i += 4, j++) {
    const g = ((gray[j] - min) / range) * 255;
    d[i] = d[i + 1] = d[i + 2] = g;
  }
  ctx.putImageData(img, 0, 0);
  return canvas;
}

export async function recognize(file, onProgress = () => {}) {
  progressCb = onProgress;
  const [worker, canvas] = await Promise.all([getWorker(), preprocess(file)]);
  const { data } = await worker.recognize(canvas);
  return data.text;
}

// ---- Interpretazione del testo -------------------------------------------

const AMOUNT = /(?<![\d,.])(\d{1,4}(?:\.\d{3})*\s?[,.]\s?\d{2})(?![\d])/g;

export function toNumber(s) {
  const clean = String(s).replace(/\s/g, '');
  const m = clean.match(/^(.*)[,.](\d{1,2})$/);
  if (!m) return parseFloat(clean.replace(/[^\d]/g, '')) || 0;
  return parseFloat(m[1].replace(/[^\d]/g, '') + '.' + m[2].padEnd(2, '0'));
}

function amounts(line) {
  return Array.from(line.matchAll(AMOUNT), m => toNumber(m[1]));
}

// Importo sulla riga i, oppure sulla successiva (a volte il totale va a capo).
function amountNear(lines, i) {
  const here = amounts(lines[i]);
  if (here.length) return here[here.length - 1];
  const next = lines[i + 1] ? amounts(lines[i + 1]) : [];
  return next.length ? next[0] : null;
}

// Solo l'importo sulla stessa riga.
function amountOn(line) {
  const a = amounts(line);
  return a.length ? a[a.length - 1] : null;
}

const round2 = n => Math.round(n * 100) / 100;
const cents = n => Math.round(n * 100) % 100;
const TICKET_RE = /BUON[OI]\s*PAST[OI]|TICKET|EDENRED|PLUXEE|SODEXO|DAY\s*RISTO|UP\s*DAY|BUON[OI]\s*ELETTRONIC|WELFARE/;
const PAYMENT_RE = /PA[GS]AMENT/;

function isTicketLine(l) {
  return TICKET_RE.test(l) && !/SCONT|TOT/.test(l);
}

// Ticket: importi sulle righe dei buoni pasto, senza contare due volte lo stesso
// importo (molti scontrini ripetono i pagamenti nel riepilogo e nel dettaglio).
function findTicket(lines) {
  const seen = new Set();
  const mentionsTicket = lines.some(l => TICKET_RE.test(l));
  for (const l of lines) {
    const isTicket = isTicketLine(l) || (mentionsTicket && /NON\s*RISCOSS/.test(l));
    const a = isTicket ? amountOn(l) : null;
    if (a) seen.add(a);
  }
  return round2([...seen].reduce((s, a) => s + a, 0));
}

// Somma delle righe "PAGAMENTO ... importo", meno l'eventuale resto.
function findPayments(lines, ticket) {
  let sum = 0, found = false, ticketCounted = false;
  for (const l of lines) {
    if (PAYMENT_RE.test(l)) {
      const a = amountOn(l);
      if (a) {
        sum += a;
        found = true;
        if (TICKET_RE.test(l) || /NON\s*RISCOSS/.test(l)) ticketCounted = true;
      }
    } else if (/^RESTO\b/.test(l)) {
      const a = amountOn(l);
      if (a) sum -= a;
    }
  }
  if (!found) return null;
  if (!ticketCounted && ticket) sum += ticket;
  return round2(sum);
}

// Il totale stampato in grande è la riga che l'OCR sbaglia più spesso, quindi
// raccogliamo tutti gli indizi (totale, subtotale, totale articoli, pagamenti)
// e scegliamo il valore su cui concordano di più.
function findTotal(lines, ticket) {
  const votes = new Map();
  const vote = (v, w, src) => {
    if (!v || v <= 0) return;
    const k = round2(v);
    const cur = votes.get(k) || { w: 0, src: new Set() };
    cur.w += w;
    cur.src.add(src);
    votes.set(k, cur);
  };
  let main = null;
  for (let i = 0; i < lines.length; i++) {
    const l = lines[i];
    if (/TOTALE/.test(l) && !/SUB|IVA|IMPONIBILE|SCONT|RISPARM|PEZZI|PUNTI|NON\s*RISCOSS/.test(l)) {
      const a = amountNear(lines, i);
      if (a && main === null) main = a;
      vote(a, 2, 'totale');
    } else if (/SUB\s*TOTALE/.test(l)) {
      vote(amountOn(l), 1, 'subtotale');
    } else if (/TOT\.?\s*ART/.test(l)) {
      vote(amountOn(l), 1, 'articoli');
    } else if (/IMPORTO\s*PAGATO/.test(l) && ticket) {
      const a = amountOn(l);
      if (a) vote(a + ticket, 1, 'pagato');
    }
  }
  const paid = findPayments(lines, ticket);
  // Un pagamento contato due volte raddoppia la somma: in quel caso non vota.
  if (paid && !(main && Math.abs(paid - 2 * main) < 0.01)) vote(paid, 2, 'pagamenti');

  if (!votes.size) {
    const all = lines.filter(l => !/CONTANT|RESTO|CONTO|CARTA\s*N/.test(l)).flatMap(amounts);
    return all.length ? Math.max(...all) : null;
  }
  const ranked = [...votes.entries()].sort((a, b) => b[1].w - a[1].w || b[1].src.size - a[1].src.size);
  const [best, info] = ranked[0];
  // Parità tra "totale" e "pagamenti": se hanno gli stessi centesimi, il totale è
  // probabilmente letto troncato (38,94 -> 0,94) e vincono i pagamenti.
  if (ranked[1] && ranked[1][1].w === info.w && paid && main && cents(paid) === cents(main)) return round2(paid);
  return best;
}

function findDate(text, today = new Date()) {
  const re = /\b(\d{1,2})\s?[/.\-]\s?(\d{1,2})\s?[/.\-]\s?(\d{4}|\d{2})\b/g;
  const limit = new Date(today.getTime() + 86400000);
  for (const m of text.matchAll(re)) {
    const d = +m[1], mo = +m[2];
    let y = +m[3];
    if (y < 100) y += 2000;
    if (mo < 1 || mo > 12 || d < 1 || d > 31 || y < 2000) continue;
    const date = new Date(y, mo - 1, d);
    if (date.getMonth() !== mo - 1 || date > limit) continue;
    if (today - date > 400 * 86400000) continue;
    return date;
  }
  return null;
}

export function parseReceipt(text, today = new Date()) {
  const lines = text.toUpperCase().split(/\r?\n/).map(l => l.replace(/\s+/g, ' ').trim()).filter(Boolean);
  let ticket = findTicket(lines);
  const total = findTotal(lines, ticket);
  if (total && ticket > total + 0.01) ticket = 0;
  return { total, ticket, date: findDate(text, today) };
}
