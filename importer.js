// Liest .xlsx, .xls und .csv (sowie HTML-/XML-Tabellen, die als .xls gespeichert wurden) komplett im Browser,
// ohne Bibliothek und ohne Netzwerk: Klassenlisten verlassen den Rechner nicht.
// Aus dem Projekt „Kreide“ übernommen (xls.js + importer.js) und als einfaches Skript zusammengefasst.
// Stellt window.Importer bereit: readSpreadsheet, parseCsv, guessColumns, guessClassName, columnLetter.
(function () {
'use strict';

// ===== xls.js =====
// Dependency-free reader for legacy Excel .xls files (BIFF8 / Excel 97–2003, and BIFF5 / Excel 95).
// An .xls file is a "compound file" (a tiny FAT file system) containing a "Workbook" stream
// made of BIFF records. Only cell values are read; formatting is ignored.

const END_OF_CHAIN = 0xfffffffe;
const FREE_SECT = 0xffffffff;

// ---------- Compound file (CFB) ----------

function readCompoundFile(buffer) {
  const bytes = new Uint8Array(buffer);
  const view = new DataView(buffer);
  const sectorSize = 1 << view.getUint16(0x1e, true);
  const miniSectorSize = 1 << view.getUint16(0x20, true);
  const miniCutoff = view.getUint32(0x38, true);
  const sectorOffset = (n) => (n + 1) * sectorSize;
  const entriesPerSector = sectorSize / 4;

  // Locate the FAT sectors: 109 in the header, the rest in the DIFAT chain.
  const fatSectors = [];
  for (let i = 0; i < 109; i++) fatSectors.push(view.getUint32(0x4c + i * 4, true));
  let difat = view.getUint32(0x44, true);
  for (let n = view.getUint32(0x48, true); n > 0 && difat < END_OF_CHAIN; n--) {
    const o = sectorOffset(difat);
    for (let i = 0; i < entriesPerSector - 1; i++) fatSectors.push(view.getUint32(o + i * 4, true));
    difat = view.getUint32(o + (entriesPerSector - 1) * 4, true);
  }

  const fat = [];
  for (const s of fatSectors) {
    if (s >= END_OF_CHAIN || sectorOffset(s) + sectorSize > bytes.length) continue;
    const o = sectorOffset(s);
    for (let i = 0; i < entriesPerSector; i++) fat.push(view.getUint32(o + i * 4, true));
  }

  const chain = (start, table) => {
    const out = [];
    for (let s = start; s < END_OF_CHAIN && out.length <= table.length; s = table[s] ?? END_OF_CHAIN) out.push(s);
    return out;
  };

  const readChain = (start, size) => {
    const out = new Uint8Array(size);
    let written = 0;
    for (const s of chain(start, fat)) {
      if (written >= size) break;
      const part = bytes.subarray(sectorOffset(s), sectorOffset(s) + Math.min(sectorSize, size - written));
      out.set(part, written);
      written += part.length;
    }
    return out;
  };

  // Directory entries (128 bytes each).
  const dirStart = view.getUint32(0x30, true);
  const dirSectors = chain(dirStart, fat);
  const dir = readChain(dirStart, dirSectors.length * sectorSize);
  const dirView = new DataView(dir.buffer);
  const entries = [];
  for (let o = 0; o + 128 <= dir.length; o += 128) {
    const nameLength = dirView.getUint16(o + 0x40, true);
    const type = dir[o + 0x42];
    if (!type || nameLength < 2) continue;
    entries.push({
      name: String.fromCharCode(...new Uint16Array(dir.slice(o, o + nameLength - 2).buffer)),
      type,
      start: dirView.getUint32(o + 0x74, true),
      size: dirView.getUint32(o + 0x78, true),
    });
  }

  const root = entries.find((e) => e.type === 5);
  let miniStream = null;
  let miniFat = null;

  return function stream(name) {
    const entry = entries.find((e) => e.type === 2 && e.name.toLowerCase() === name.toLowerCase());
    if (!entry) return null;
    if (entry.size >= miniCutoff) return readChain(entry.start, entry.size);

    // Small streams live in the mini stream, addressed by the mini FAT.
    miniStream ??= readChain(root.start, root.size);
    if (!miniFat) {
      const raw = readChain(view.getUint32(0x3c, true), view.getUint32(0x40, true) * sectorSize);
      miniFat = Array.from({ length: raw.length / 4 }, (_, i) => new DataView(raw.buffer).getUint32(i * 4, true));
    }
    const out = new Uint8Array(entry.size);
    let written = 0;
    for (const s of chain(entry.start, miniFat)) {
      if (written >= entry.size) break;
      const part = miniStream.subarray(s * miniSectorSize, s * miniSectorSize + Math.min(miniSectorSize, entry.size - written));
      out.set(part, written);
      written += part.length;
    }
    return out;
  };
}

// ---------- BIFF records ----------

const RECORD = {
  BOF: 0x0809,
  EOF: 0x000a,
  FILEPASS: 0x002f,
  CONTINUE: 0x003c,
  BOUNDSHEET: 0x0085,
  SST: 0x00fc,
  LABELSST: 0x00fd,
  LABEL: 0x0204,
  RSTRING: 0x00d6,
  NUMBER: 0x0203,
  RK: 0x027e,
  MULRK: 0x00bd,
  FORMULA: 0x0006,
  STRING: 0x0207,
  BOOLERR: 0x0205,
};

function* records(data, start = 0) {
  const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
  for (let p = start; p + 4 <= data.length; ) {
    const type = view.getUint16(p, true);
    const length = view.getUint16(p + 2, true);
    yield { type, offset: p, body: data.subarray(p + 4, p + 4 + length) };
    p += 4 + length;
  }
}

const dv = (body) => new DataView(body.buffer, body.byteOffset, body.byteLength);
const cp1252 = new TextDecoder('windows-1252');

// Strings: BIFF8 uses a flags byte (bit 0 = UTF-16, otherwise Latin-1); BIFF5 uses the code page.
function readString(body, pos, lengthBytes, biff8) {
  const view = dv(body);
  const length = lengthBytes === 1 ? body[pos] : view.getUint16(pos, true);
  pos += lengthBytes;
  if (!biff8) return cp1252.decode(body.subarray(pos, pos + length));
  const wide = body[pos] & 1;
  pos += 1;
  let s = '';
  for (let i = 0; i < length; i++) s += String.fromCharCode(wide ? view.getUint16(pos + i * 2, true) : body[pos + i]);
  return s;
}

// The shared string table may be split over CONTINUE records; when a string's characters are
// split, the continuation starts with a fresh flags byte.
function readSst(parts) {
  const data = new Uint8Array(parts.reduce((n, p) => n + p.length, 0));
  const boundaries = new Set();
  let offset = 0;
  for (const p of parts) {
    if (offset) boundaries.add(offset);
    data.set(p, offset);
    offset += p.length;
  }
  const view = dv(data);
  const count = view.getUint32(4, true);
  const strings = [];
  let pos = 8;
  for (let i = 0; i < count && pos + 3 <= data.length; i++) {
    const length = view.getUint16(pos, true);
    const flags = data[pos + 2];
    pos += 3;
    let runs = 0;
    let extra = 0;
    if (flags & 0x08) (runs = view.getUint16(pos, true)), (pos += 2);
    if (flags & 0x04) (extra = view.getUint32(pos, true)), (pos += 4);
    let wide = flags & 1;
    let s = '';
    for (let c = 0; c < length && pos < data.length; c++) {
      if (boundaries.has(pos)) wide = data[pos++] & 1;
      if (wide) (s += String.fromCharCode(view.getUint16(pos, true))), (pos += 2);
      else s += String.fromCharCode(data[pos++]);
    }
    pos += runs * 4 + extra;
    strings.push(s);
  }
  return strings;
}

function rkNumber(rk) {
  let n;
  if (rk & 2) n = rk >> 2;
  else {
    const v = new DataView(new ArrayBuffer(8));
    v.setUint32(4, rk & 0xfffffffc, true);
    n = v.getFloat64(0, true);
  }
  return rk & 1 ? n / 100 : n;
}

const formatNumber = (n) => (Number.isInteger(n) ? String(n) : String(Math.round(n * 1e10) / 1e10));

function readSheetRecords(data, start, biff8, sst) {
  const rows = [];
  const set = (row, col, value) => ((rows[row] ??= [])[col] = String(value).trim());
  let pendingFormula = null;

  for (const { type, body } of records(data, start)) {
    if (type === RECORD.EOF) break;
    const view = body.length >= 6 ? dv(body) : null;
    const row = view?.getUint16(0, true);
    const col = view?.getUint16(2, true);

    switch (type) {
      case RECORD.LABELSST:
        set(row, col, sst[view.getUint32(6, true)] ?? '');
        break;
      case RECORD.LABEL:
      case RECORD.RSTRING:
        set(row, col, readString(body, 6, 2, biff8));
        break;
      case RECORD.NUMBER:
        set(row, col, formatNumber(view.getFloat64(6, true)));
        break;
      case RECORD.RK:
        set(row, col, formatNumber(rkNumber(view.getUint32(6, true))));
        break;
      case RECORD.MULRK:
        for (let p = 4, c = col; p + 6 <= body.length - 2; p += 6, c++) set(row, c, formatNumber(rkNumber(view.getUint32(p + 2, true))));
        break;
      case RECORD.FORMULA:
        // A string result is stored in the following STRING record.
        if (body[6] === 0 && view.getUint16(12, true) === 0xffff) pendingFormula = { row, col };
        else if (view.getUint16(12, true) !== 0xffff) set(row, col, formatNumber(view.getFloat64(6, true)));
        break;
      case RECORD.STRING:
        if (pendingFormula) set(pendingFormula.row, pendingFormula.col, readString(body, 0, 2, biff8));
        pendingFormula = null;
        break;
    }
  }
  return rows;
}

function readXls(buffer) {
  const stream = readCompoundFile(buffer);
  const data = stream('Workbook') ?? stream('Book');
  if (!data) {
    if (stream('EncryptedPackage')) throw new Error('Diese Datei ist passwortgeschützt. Entferne das Passwort in Excel und versuche es erneut.');
    throw new Error('Diese .xls-Datei konnte nicht gelesen werden. Speichere sie in Excel als „Excel-Arbeitsmappe (.xlsx)“.');
  }

  const sheets = [];
  const sstParts = [];
  let biff8 = true;
  let inSst = false;

  for (const { type, body } of records(data)) {
    if (type === RECORD.BOF) biff8 = dv(body).getUint16(0, true) === 0x0600;
    else if (type === RECORD.FILEPASS) throw new Error('Diese Datei ist passwortgeschützt. Entferne das Passwort in Excel und versuche es erneut.');
    else if (type === RECORD.BOUNDSHEET) {
      const view = dv(body);
      if (body[5] === 0) sheets.push({ offset: view.getUint32(0, true), name: readString(body, 6, 1, biff8) }); // worksheets only
    } else if (type === RECORD.SST) {
      sstParts.push(body);
      inSst = true;
      continue;
    } else if (type === RECORD.CONTINUE && inSst) {
      sstParts.push(body);
      continue;
    } else if (type === RECORD.EOF) break;
    inSst = false;
  }

  const sst = sstParts.length ? readSst(sstParts) : [];
  return sheets.map((s) => ({ name: s.name, rows: readSheetRecords(data, s.offset, biff8, sst) }));
}

const isCompoundFile = (bytes) => bytes[0] === 0xd0 && bytes[1] === 0xcf && bytes[2] === 0x11 && bytes[3] === 0xe0;


// ===== importer.js =====
// Dependency-free reader for .xlsx, .xls and .csv files. Runs entirely in the browser,
// so student lists never leave this computer.


const UNSUPPORTED = 'Diese Datei konnte nicht gelesen werden. Speichere sie in Excel über „Speichern unter“ als „Excel-Arbeitsmappe (.xlsx)“ oder „CSV“.';

// The format is detected from the content, not the extension: school software often
// saves HTML or XML tables (or CSV) under an .xls name.
async function readSpreadsheet(file) {
  const buffer = await file.arrayBuffer();
  const bytes = new Uint8Array(buffer);
  const baseName = file.name.replace(/\.[^.]+$/, '');
  let sheets;

  if (bytes[0] === 0x50 && bytes[1] === 0x4b) sheets = await readXlsx(buffer);
  else if (isCompoundFile(bytes)) sheets = readXls(buffer);
  else {
    const text = decodeText(bytes);
    if (text.slice(0, 2000).includes('\0')) throw new Error(UNSUPPORTED);
    sheets = /^\s*</.test(text) ? readMarkup(text, baseName) : [{ name: baseName, rows: parseCsv(text) }];
  }
  return sheets.map((s) => ({ name: s.name, rows: trimRows(denseRows(s.rows)) }));
}

// UTF-8 if valid, otherwise Windows-1252 (common for German exports with umlauts).
function decodeText(bytes) {
  try {
    return new TextDecoder('utf-8', { fatal: true }).decode(bytes);
  } catch {
    return new TextDecoder('windows-1252').decode(bytes);
  }
}

const denseRows = (rows) => Array.from(rows, (r) => Array.from(r ?? [], (v) => String(v ?? '').trim()));

// ---------- HTML tables and "XML Spreadsheet 2003" ----------

function readMarkup(text, baseName) {
  if (/urn:schemas-microsoft-com:office:spreadsheet/.test(text.slice(0, 5000))) return readSpreadsheetXml(text);

  const doc = new DOMParser().parseFromString(text, 'text/html');
  const tables = [...doc.querySelectorAll('table')].filter((t) => !t.querySelector('table'));
  if (!tables.length) throw new Error(UNSUPPORTED);
  return tables.map((table, i) => ({
    name: tables.length > 1 ? `${baseName} ${i + 1}` : baseName,
    rows: [...table.rows].map((tr) => [...tr.cells].flatMap((td) => [td.textContent.replace(/\s+/g, ' ')].concat(Array(Math.max(0, td.colSpan - 1)).fill('')))),
  }));
}

function readSpreadsheetXml(text) {
  const doc = parseXml(text);
  const ssAttr = (node, name) => [...node.attributes].find((a) => a.localName === name)?.value;
  return byTag(doc, 'Worksheet').map((ws, i) => {
    const rows = [];
    let r = 0;
    for (const rowNode of byTag(ws, 'Row')) {
      if (ssAttr(rowNode, 'Index')) r = Number(ssAttr(rowNode, 'Index')) - 1;
      const row = (rows[r] = []);
      let c = 0;
      for (const cell of byTag(rowNode, 'Cell')) {
        if (ssAttr(cell, 'Index')) c = Number(ssAttr(cell, 'Index')) - 1;
        row[c] = byTag(cell, 'Data')[0]?.textContent ?? '';
        c += 1 + Number(ssAttr(cell, 'MergeAcross') ?? 0);
      }
      r++;
    }
    return { name: ssAttr(ws, 'Name') ?? `Blatt ${i + 1}`, rows };
  });
}

// ---------- ZIP ----------

async function unzip(buffer) {
  const bytes = new Uint8Array(buffer);
  const view = new DataView(buffer);
  let eocd = -1;
  for (let i = bytes.length - 22; i >= Math.max(0, bytes.length - 65557); i--) {
    if (view.getUint32(i, true) === 0x06054b50) {
      eocd = i;
      break;
    }
  }
  if (eocd < 0) throw new Error('Das ist keine gültige .xlsx-Datei.');

  const decoder = new TextDecoder();
  const entries = new Map();
  const count = view.getUint16(eocd + 10, true);
  let p = view.getUint32(eocd + 16, true);
  for (let i = 0; i < count; i++) {
    if (view.getUint32(p, true) !== 0x02014b50) throw new Error('Die .xlsx-Datei scheint beschädigt zu sein.');
    const nameLen = view.getUint16(p + 28, true);
    entries.set(decoder.decode(bytes.subarray(p + 46, p + 46 + nameLen)), {
      method: view.getUint16(p + 10, true),
      size: view.getUint32(p + 20, true),
      offset: view.getUint32(p + 42, true),
    });
    p += 46 + nameLen + view.getUint16(p + 30, true) + view.getUint16(p + 32, true);
  }

  return async function readText(path) {
    const entry = entries.get(path);
    if (!entry) return null;
    const o = entry.offset;
    const start = o + 30 + view.getUint16(o + 26, true) + view.getUint16(o + 28, true);
    const data = bytes.subarray(start, start + entry.size);
    if (entry.method === 0) return decoder.decode(data);
    if (entry.method !== 8) throw new Error('Nicht unterstützte Komprimierung in der .xlsx-Datei.');
    const stream = new Blob([data]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
    return new Response(stream).text();
  };
}

// ---------- XLSX ----------

const parseXml = (text) => new DOMParser().parseFromString(text, 'application/xml');
const byTag = (node, tag) => [...node.getElementsByTagNameNS('*', tag)];

function columnIndex(ref) {
  const letters = /^[A-Z]+/i.exec(ref ?? '')?.[0];
  if (!letters) return -1;
  let n = 0;
  for (const ch of letters.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}

// Text of an <si> or <is> node, skipping phonetic hints (<rPh>).
const richText = (node) =>
  byTag(node, 't')
    .filter((t) => t.parentNode.localName !== 'rPh')
    .map((t) => t.textContent)
    .join('');

function resolveTarget(target) {
  if (target.startsWith('/')) return target.slice(1);
  const parts = ('xl/' + target).split('/');
  const out = [];
  for (const part of parts) part === '..' ? out.pop() : out.push(part);
  return out.join('/');
}

async function readXlsx(buffer) {
  const read = await unzip(buffer);
  const workbookXml = await read('xl/workbook.xml');
  if (!workbookXml) throw new Error('Das ist keine Excel-Arbeitsmappe.');

  const sharedXml = await read('xl/sharedStrings.xml');
  const shared = sharedXml ? byTag(parseXml(sharedXml), 'si').map(richText) : [];

  const rels = new Map();
  const relsXml = await read('xl/_rels/workbook.xml.rels');
  if (relsXml) {
    for (const r of byTag(parseXml(relsXml), 'Relationship')) rels.set(r.getAttribute('Id'), r.getAttribute('Target'));
  }

  const sheets = [];
  const sheetNodes = byTag(parseXml(workbookXml), 'sheet');
  for (const [i, node] of sheetNodes.entries()) {
    const relId = [...node.attributes].find((a) => a.localName === 'id')?.value;
    const path = rels.has(relId) ? resolveTarget(rels.get(relId)) : `xl/worksheets/sheet${i + 1}.xml`;
    const xml = await read(path);
    if (xml) sheets.push({ name: node.getAttribute('name') ?? `Blatt ${i + 1}`, rows: readSheet(parseXml(xml), shared) });
  }
  if (!sheets.length) throw new Error('In dieser Datei wurden keine Tabellenblätter gefunden.');
  return sheets;
}

function readSheet(doc, shared) {
  const rows = [];
  for (const rowNode of byTag(doc, 'row')) {
    const rowIndex = Number(rowNode.getAttribute('r') ?? rows.length + 1) - 1;
    const row = [];
    let col = 0;
    for (const c of byTag(rowNode, 'c')) {
      const ref = columnIndex(c.getAttribute('r'));
      if (ref >= 0) col = ref;
      const type = c.getAttribute('t');
      const v = byTag(c, 'v')[0]?.textContent ?? '';
      let value;
      if (type === 's') value = shared[Number(v)] ?? '';
      else if (type === 'inlineStr') value = byTag(c, 'is')[0] ? richText(byTag(c, 'is')[0]) : '';
      else if (type === 'b') value = v === '1' ? 'TRUE' : 'FALSE';
      else value = v;
      row[col++] = value.trim();
    }
    rows[rowIndex] = Array.from(row, (v) => v ?? '');
  }
  return trimRows(Array.from(rows, (r) => r ?? []));
}

// ---------- CSV ----------

function parseCsv(text) {
  text = text.replace(/^﻿/, '');
  const firstLine = text.split(/\r?\n/, 1)[0];
  const delimiter = [';', '\t', ','].reduce((best, d) =>
    firstLine.split(d).length > firstLine.split(best).length ? d : best,
  ',');

  const rows = [];
  let row = [];
  let field = '';
  let quoted = false;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (quoted) {
      if (ch === '"' && text[i + 1] === '"') (field += '"'), i++;
      else if (ch === '"') quoted = false;
      else field += ch;
    } else if (ch === '"') quoted = true;
    else if (ch === delimiter) row.push(field.trim()), (field = '');
    else if (ch === '\n' || ch === '\r') {
      if (ch === '\r' && text[i + 1] === '\n') i++;
      row.push(field.trim());
      rows.push(row);
      row = [];
      field = '';
    } else field += ch;
  }
  if (field || row.length) rows.push([...row, field.trim()]);
  return trimRows(rows);
}

function trimRows(rows) {
  const isEmpty = (r) => r.every((v) => !v);
  while (rows.length && isEmpty(rows.at(-1))) rows.pop();
  while (rows.length && isEmpty(rows[0])) rows.shift();
  return rows;
}

// ---------- Name detection ----------

// Guesses which columns hold first/last names, based on common German and English headers.
function guessColumns(rows) {
  const header = (rows[0] ?? []).map((v) => String(v).toLowerCase().trim());
  const find = (re, skip = []) => header.findIndex((h, i) => re.test(h) && !skip.includes(i));

  const first = find(/vorname|first ?name|given|rufname|prénom/);
  let last = find(/nachname|langname|last ?name|surname|familienname|family/);
  if (first >= 0 && last < 0) last = find(/^name$/);
  if (first >= 0) return { hasHeader: true, col1: first, col2: last };
  if (last >= 0) return { hasHeader: true, col1: last, col2: -1 };

  const full = find(/^(name|full ?name|schüler|schueler|schülerin|student|kind)/);
  if (full >= 0) return { hasHeader: true, col1: full, col2: -1 };

  // No recognisable header: pick the first column that is mostly text.
  const width = Math.max(0, ...rows.map((r) => r.length));
  for (let c = 0; c < width; c++) {
    const values = rows.map((r) => r[c]).filter(Boolean);
    if (values.length && values.filter((v) => /[a-zäöüß]/i.test(v)).length / values.length > 0.7) {
      return { hasHeader: false, col1: c, col2: -1 };
    }
  }
  return { hasHeader: false, col1: 0, col2: -1 };
}

// If a "Klasse"/class column holds a single value (e.g. "7b"), use it as the class name.
function guessClassName(rows) {
  const header = (rows[0] ?? []).map((v) => String(v).toLowerCase().trim());
  const col = header.findIndex((h) => /^(klasse|class|lerngruppe|kurs|course)$/.test(h));
  if (col < 0) return null;
  const values = new Set(rows.slice(1).map((r) => String(r[col] ?? '').trim()).filter(Boolean));
  return values.size === 1 ? [...values][0] : null;
}

function columnLetter(i) {
  let s = '';
  for (i += 1; i > 0; i = Math.floor((i - 1) / 26)) s = String.fromCharCode(65 + ((i - 1) % 26)) + s;
  return s;
}


window.Importer = { readSpreadsheet, parseCsv, guessColumns, guessClassName, columnLetter };
})();
