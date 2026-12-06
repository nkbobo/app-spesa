// Modifica "chirurgica" dell'xlsx: tocca solo i valori delle celle, lascia
// intatti stili, celle unite, formule e tutto il resto del file.
// Richiede JSZip globale (caricato da index.html).

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const RNS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

export const FOOD_SHEET = 'Spese Cibo e altro';
export const FIRST_ROW = 3;
export const LAST_ROW = 26;

// Celle compilate a mano negli altri fogli, svuotate quando si crea il file dell'anno nuovo.
const OTHER_INPUTS = {
  'Spese Condominio Casa': ['B2:F3'],
  'Bollette Luce e Gas': ['B2:G4'],
  'TARI': ['B2:G2'],
  'Bilancio': ['A2:D24'],
};

export function colName(n) {
  let s = '';
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

function colIndex(ref) {
  let n = 0;
  for (const ch of ref.match(/^[A-Z]+/)[0]) n = n * 26 + ch.charCodeAt(0) - 64;
  return n;
}

function rowIndex(ref) {
  return parseInt(ref.match(/\d+$/)[0], 10);
}

// Colonne del blocco di un mese (1-12) nel foglio spese.
export function monthCols(month) {
  const start = 1 + 7 * (month - 1);
  return { label: start, spesa: start + 1, ticket: start + 2, who: start + 4 };
}

export function excelSerial(year, month, day = 1) {
  return (Date.UTC(year, month - 1, day) - Date.UTC(1899, 11, 30)) / 86400000;
}

function* rangeRefs(range) {
  const [a, b] = range.split(':');
  for (let r = rowIndex(a); r <= rowIndex(b); r++)
    for (let c = colIndex(a); c <= colIndex(b); c++) yield colName(c) + r;
}

export class Workbook {
  static async open(data) {
    const wb = new Workbook();
    wb.zip = await JSZip.loadAsync(data);
    await wb._init();
    return wb;
  }

  async _xml(path) {
    const file = this.zip.file(path);
    if (!file) return null;
    return new DOMParser().parseFromString(await file.async('string'), 'application/xml');
  }

  async _init() {
    this.docs = {};
    this.workbookDoc = await this._xml('xl/workbook.xml');
    const rels = await this._xml('xl/_rels/workbook.xml.rels');
    const relMap = {};
    for (const r of rels.getElementsByTagName('Relationship')) relMap[r.getAttribute('Id')] = r.getAttribute('Target');
    this.sheets = [];
    for (const s of this.workbookDoc.getElementsByTagNameNS(NS, 'sheet')) {
      const target = relMap[s.getAttributeNS(RNS, 'id')];
      const path = target.startsWith('/') ? target.slice(1) : 'xl/' + target;
      this.sheets.push({ name: s.getAttribute('name'), path });
    }
    this.shared = [];
    const ss = await this._xml('xl/sharedStrings.xml');
    if (ss) {
      for (const si of ss.getElementsByTagNameNS(NS, 'si')) {
        this.shared.push(Array.from(si.getElementsByTagNameNS(NS, 't')).map(t => t.textContent).join(''));
      }
    }
  }

  hasSheet(name) {
    return this.sheets.some(s => s.name === name);
  }

  async _sheet(name) {
    const info = this.sheets.find(s => s.name === name);
    if (!info) throw new Error(`Nel file manca il foglio "${name}"`);
    if (!this.docs[info.path]) this.docs[info.path] = await this._xml(info.path);
    return this.docs[info.path];
  }

  // Trova (o crea, rispettando l'ordine) la cella <c r="ref">.
  _cell(doc, ref, create = true) {
    const sheetData = doc.getElementsByTagNameNS(NS, 'sheetData')[0];
    const r = rowIndex(ref);
    let row = null;
    for (const el of sheetData.children) {
      const n = parseInt(el.getAttribute('r'), 10);
      if (n === r) { row = el; break; }
      if (n > r) {
        if (!create) return null;
        row = doc.createElementNS(NS, 'row');
        row.setAttribute('r', String(r));
        sheetData.insertBefore(row, el);
        break;
      }
    }
    if (!row) {
      if (!create) return null;
      row = doc.createElementNS(NS, 'row');
      row.setAttribute('r', String(r));
      sheetData.appendChild(row);
    }
    const c = colIndex(ref);
    for (const el of row.children) {
      const n = colIndex(el.getAttribute('r'));
      if (n === c) return el;
      if (n > c) {
        if (!create) return null;
        const cell = doc.createElementNS(NS, 'c');
        cell.setAttribute('r', ref);
        row.insertBefore(cell, el);
        return cell;
      }
    }
    if (!create) return null;
    const cell = doc.createElementNS(NS, 'c');
    cell.setAttribute('r', ref);
    row.appendChild(cell);
    return cell;
  }

  _value(cell) {
    if (!cell) return null;
    const t = cell.getAttribute('t');
    const v = cell.getElementsByTagNameNS(NS, 'v')[0];
    if (t === 'inlineStr') {
      return Array.from(cell.getElementsByTagNameNS(NS, 't')).map(x => x.textContent).join('');
    }
    if (!v) return null;
    if (t === 's') return this.shared[parseInt(v.textContent, 10)] ?? '';
    if (t === 'str' || t === 'e') return v.textContent;
    if (t === 'b') return v.textContent === '1';
    const n = parseFloat(v.textContent);
    return Number.isNaN(n) ? v.textContent : n;
  }

  _clear(cell) {
    if (cell.getElementsByTagNameNS(NS, 'f').length) return; // mai toccare le formule
    while (cell.firstChild) cell.removeChild(cell.firstChild);
    cell.removeAttribute('t');
  }

  _setNumber(doc, cell, num) {
    this._clear(cell);
    const v = doc.createElementNS(NS, 'v');
    v.textContent = String(Math.round(num * 100) / 100);
    cell.appendChild(v);
  }

  _setString(doc, cell, str) {
    this._clear(cell);
    cell.setAttribute('t', 'inlineStr');
    const is = doc.createElementNS(NS, 'is');
    const t = doc.createElementNS(NS, 't');
    t.textContent = str;
    is.appendChild(t);
    cell.appendChild(is);
  }

  async getValue(sheetName, ref) {
    const doc = await this._sheet(sheetName);
    return this._value(this._cell(doc, ref, false));
  }

  // Righe compilate di un mese: [{row, slot, spesa, ticket, who}]
  async foodEntries(month) {
    const doc = await this._sheet(FOOD_SHEET);
    const cols = monthCols(month);
    const out = [];
    for (let r = FIRST_ROW; r <= LAST_ROW; r++) {
      const spesa = this._value(this._cell(doc, colName(cols.spesa) + r, false));
      const ticket = this._value(this._cell(doc, colName(cols.ticket) + r, false));
      const who = this._value(this._cell(doc, colName(cols.who) + r, false));
      if (spesa === null && ticket === null && (who === null || who === '')) continue;
      out.push({
        row: r,
        slot: `S${r - FIRST_ROW + 1}`,
        spesa: typeof spesa === 'number' ? spesa : 0,
        ticket: typeof ticket === 'number' ? ticket : 0,
        who: typeof who === 'string' ? who.trim().toUpperCase() : '',
      });
    }
    return out;
  }

  // Per ogni mese: spesa effettiva di Nico e Claudia, ticket, numero di scontrini.
  async yearSummary() {
    const out = [];
    for (let m = 1; m <= 12; m++) {
      const s = { month: m, n: 0, c: 0, ticket: 0, count: 0 };
      for (const e of await this.foodEntries(m)) {
        const eff = e.spesa - e.ticket;
        if (e.who === 'N') s.n += eff;
        else if (e.who === 'C') s.c += eff;
        s.ticket += e.ticket;
        s.count++;
      }
      out.push(s);
    }
    return out;
  }

  // Scrive la spesa nella prima riga libera del mese. Restituisce la riga usata.
  async addFoodEntry(month, { spesa, ticket, who }) {
    const doc = await this._sheet(FOOD_SHEET);
    const cols = monthCols(month);
    const used = new Set((await this.foodEntries(month)).map(e => e.row));
    let row = null;
    for (let r = FIRST_ROW; r <= LAST_ROW; r++) if (!used.has(r)) { row = r; break; }
    if (row === null) throw new Error(`Il mese è pieno: tutte le ${LAST_ROW - FIRST_ROW + 1} righe sono già usate`);
    await this.setFoodEntry(month, row, { spesa, ticket, who });
    return { row, slot: `S${row - FIRST_ROW + 1}` };
  }

  // La spesa scritta in una riga del mese, o null se la riga è vuota.
  async foodEntryAt(month, row) {
    return (await this.foodEntries(month)).find(e => e.row === row) || null;
  }

  // Sovrascrive i valori di una riga del mese.
  async setFoodEntry(month, row, { spesa, ticket, who }) {
    const doc = await this._sheet(FOOD_SHEET);
    const cols = monthCols(month);
    this._setNumber(doc, this._cell(doc, colName(cols.spesa) + row), spesa);
    const ticketCell = this._cell(doc, colName(cols.ticket) + row);
    if (ticket > 0) this._setNumber(doc, ticketCell, ticket); else this._clear(ticketCell);
    this._setString(doc, this._cell(doc, colName(cols.who) + row), who);
  }

  // Svuota una riga del mese (le formule restano intatte).
  async clearFoodEntry(month, row) {
    const doc = await this._sheet(FOOD_SHEET);
    const cols = monthCols(month);
    for (const c of [cols.spesa, cols.ticket, cols.who]) {
      const cell = this._cell(doc, colName(c) + row, false);
      if (cell) this._clear(cell);
    }
  }

  // Trasforma il file di un anno nel file vuoto dell'anno indicato.
  async resetForYear(year) {
    const doc = await this._sheet(FOOD_SHEET);
    for (let m = 1; m <= 12; m++) {
      const cols = monthCols(m);
      for (let r = FIRST_ROW; r <= LAST_ROW; r++) {
        for (const c of [cols.spesa, cols.ticket, cols.who]) {
          const cell = this._cell(doc, colName(c) + r, false);
          if (cell) this._clear(cell);
        }
      }
      this._setNumber(doc, this._cell(doc, colName(cols.label) + 1), excelSerial(year, m, 1));
    }
    for (const [name, ranges] of Object.entries(OTHER_INPUTS)) {
      if (!this.hasSheet(name)) continue;
      const d = await this._sheet(name);
      for (const range of ranges) {
        for (const ref of rangeRefs(range)) {
          const cell = this._cell(d, ref, false);
          if (cell) this._clear(cell);
        }
      }
    }
    if (this.hasSheet('TARI')) {
      const d = await this._sheet('TARI');
      const cell = this._cell(d, 'B1', false);
      if (cell && typeof this._value(cell) === 'number') this._setNumber(d, cell, year);
    }
  }

  async toBlob() {
    // I valori calcolati salvati nel file non sono più validi: li togliamo
    // e chiediamo a Excel di ricalcolare tutto all'apertura.
    for (const s of this.sheets) {
      if (!this.docs[s.path]) this.docs[s.path] = await this._xml(s.path);
      const doc = this.docs[s.path];
      for (const f of Array.from(doc.getElementsByTagNameNS(NS, 'f'))) {
        const cell = f.parentNode;
        for (const v of Array.from(cell.getElementsByTagNameNS(NS, 'v'))) cell.removeChild(v);
        cell.removeAttribute('t');
      }
    }
    let calcPr = this.workbookDoc.getElementsByTagNameNS(NS, 'calcPr')[0];
    if (!calcPr) {
      calcPr = this.workbookDoc.createElementNS(NS, 'calcPr');
      const sheets = this.workbookDoc.getElementsByTagNameNS(NS, 'sheets')[0];
      sheets.parentNode.insertBefore(calcPr, sheets.nextSibling);
    }
    calcPr.setAttribute('fullCalcOnLoad', '1');

    const ser = new XMLSerializer();
    const write = (path, doc) => {
      const xml = ser.serializeToString(doc).replace(/^<\?xml[^>]*\?>\s*/, '');
      this.zip.file(path, XML_DECL + xml);
    };
    write('xl/workbook.xml', this.workbookDoc);
    for (const [path, doc] of Object.entries(this.docs)) write(path, doc);
    return this.zip.generateAsync({
      type: 'blob',
      compression: 'DEFLATE',
      mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
  }
}
