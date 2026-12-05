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

function findTotal(lines) {
  const rules = [
    l => /TOTALE\s*COMPLESSIVO/.test(l),
    l => /\bTOTALE\b/.test(l) && !/SUB|IVA|IMPONIBILE|SCONT|RISPARM|PEZZI|ARTICOL|PUNTI|NON\s*RISCOSSO/.test(l),
    l => /IMPORTO\s*PAGATO|PAGAMENTO\s*(ELETTRONICO|CONTANTE|CARTA)|TOT\.?\s*EUR/.test(l),
  ];
  for (const rule of rules) {
    for (let i = 0; i < lines.length; i++) {
      if (rule(lines[i])) {
        const a = amountNear(lines, i);
        if (a !== null && a > 0) return a;
      }
    }
  }
  const all = lines.filter(l => !/CONTANT|RESTO|CONTO|CARTA\s*N/.test(l)).flatMap(amounts);
  return all.length ? Math.max(...all) : null;
}

const TICKET_RE = /BUON[OI]\s*PAST[OI]|TICKET|EDENRED|PLUXEE|SODEXO|DAY\s*RISTO|UP\s*DAY|BUON[OI]\s*ELETTRONIC|WELFARE/;
const round2 = n => Math.round(n * 100) / 100;

function isTicketLine(l) {
  return TICKET_RE.test(l) && !/SCONT/.test(l);
}

// Righe dei pagamenti ("PAGAMENTO CARTA 6,94", "PAGAMENTO BUONO PASTO 32,00", ...):
// la loro somma, tolto l'eventuale resto, è il totale pagato.
function findPayments(lines) {
  let sum = 0, found = false;
  for (let i = 0; i < lines.length; i++) {
    const l = lines[i];
    if (/^PAGAMENT/.test(l) || isTicketLine(l)) {
      const a = amountNear(lines, i);
      if (a) { sum += a; found = true; }
    } else if (/^RESTO\b/.test(l)) {
      const a = amountNear(lines, i);
      if (a) sum -= a;
    }
  }
  return found ? round2(sum) : null;
}

function findTicket(lines, total) {
  let sum = 0;
  for (let i = 0; i < lines.length; i++) {
    if (isTicketLine(lines[i])) {
      const a = amountNear(lines, i);
      if (a) sum += a;
    }
  }
  sum = round2(sum);
  if (total && sum > total + 0.01) return 0;
  return sum;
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
  let total = findTotal(lines);
  // Il totale è spesso stampato in grande e l'OCR lo sbaglia (es. "38,94" letto "0,94"):
  // se la somma dei pagamenti ha gli stessi centesimi ma cifre diverse, ci fidiamo dei pagamenti.
  const paid = findPayments(lines);
  const cents = n => Math.round(n * 100) % 100;
  if (paid && paid > 0) {
    if (!total) total = paid;
    else if (Math.abs(paid - total) > 0.01 && cents(paid) === cents(total) && Math.abs(paid - 2 * total) > 0.01) total = paid;
  }
  return {
    total,
    ticket: findTicket(lines, total),
    date: findDate(text, today),
  };
}
