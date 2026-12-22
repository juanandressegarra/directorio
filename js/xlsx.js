/*
 * Lector mínimo de archivos .xlsx, sin dependencias externas.
 * Solo lee: nunca modifica el archivo. Usa APIs nativas del navegador
 * (DecompressionStream para el ZIP y DOMParser para el XML).
 */
'use strict';

const XlsxReader = (() => {
  const SIG_EOCD = 0x06054b50;
  const SIG_CENTRAL = 0x02014b50;

  async function inflateRaw(bytes) {
    const stream = new Blob([bytes]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
    return new Uint8Array(await new Response(stream).arrayBuffer());
  }

  function openZip(buffer) {
    const u8 = new Uint8Array(buffer);
    const dv = new DataView(buffer);
    let eocd = -1;
    for (let i = u8.length - 22; i >= Math.max(0, u8.length - 65557); i--) {
      if (dv.getUint32(i, true) === SIG_EOCD) { eocd = i; break; }
    }
    if (eocd < 0) {
      throw new Error('El archivo no es un .xlsx válido (¿está protegido con contraseña o es .xls antiguo?).');
    }
    const count = dv.getUint16(eocd + 10, true);
    let p = dv.getUint32(eocd + 16, true);
    const dec = new TextDecoder();
    const entries = new Map();
    for (let n = 0; n < count; n++) {
      if (dv.getUint32(p, true) !== SIG_CENTRAL) throw new Error('El archivo .xlsx está dañado.');
      const method = dv.getUint16(p + 10, true);
      const csize = dv.getUint32(p + 20, true);
      const nameLen = dv.getUint16(p + 28, true);
      const extraLen = dv.getUint16(p + 30, true);
      const commentLen = dv.getUint16(p + 32, true);
      const localOffset = dv.getUint32(p + 42, true);
      const name = dec.decode(u8.subarray(p + 46, p + 46 + nameLen)).replace(/\\/g, '/');
      entries.set(name, { method, csize, localOffset });
      p += 46 + nameLen + extraLen + commentLen;
    }
    return { u8, dv, entries };
  }

  async function readText(zip, name) {
    const e = zip.entries.get(name.replace(/^\//, ''));
    if (!e) return null;
    const o = e.localOffset;
    const start = o + 30 + zip.dv.getUint16(o + 26, true) + zip.dv.getUint16(o + 28, true);
    const data = zip.u8.subarray(start, start + e.csize);
    let out;
    if (e.method === 0) out = data;
    else if (e.method === 8) out = await inflateRaw(data);
    else throw new Error('Compresión no soportada en el .xlsx (método ' + e.method + ').');
    return new TextDecoder('utf-8').decode(out);
  }

  function parseXml(text) {
    const doc = new DOMParser().parseFromString(text, 'application/xml');
    if (doc.getElementsByTagName('parsererror').length) throw new Error('XML inválido dentro del .xlsx.');
    return doc;
  }

  const byTag = (node, tag) => Array.from(node.getElementsByTagNameNS('*', tag));
  const child = (node, tag) => Array.from(node.childNodes).find((c) => c.localName === tag) || null;

  function resolvePath(base, target) {
    if (target.startsWith('/')) return target.slice(1);
    const parts = base.split('/').slice(0, -1);
    for (const seg of target.split('/')) {
      if (seg === '..') parts.pop();
      else if (seg !== '.') parts.push(seg);
    }
    return parts.join('/');
  }

  function colIndex(ref) {
    const letters = /^[A-Z]+/i.exec(ref);
    if (!letters) return -1;
    let n = 0;
    for (const ch of letters[0].toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
    return n - 1;
  }

  // Convierte un número de Excel a texto sin ".0" ni ruido de coma flotante.
  function numberToText(v) {
    const num = Number(v);
    if (!Number.isFinite(num)) return String(v);
    if (Number.isInteger(num)) return num.toFixed(0);
    return String(parseFloat(num.toPrecision(15)));
  }

  function readSharedStrings(doc) {
    if (!doc) return [];
    return byTag(doc, 'si').map((si) =>
      byTag(si, 't')
        .filter((t) => t.parentNode.localName !== 'rPh') // ignora guías fonéticas
        .map((t) => t.textContent)
        .join('')
    );
  }

  function readSheet(doc, shared) {
    const rows = [];
    for (const rowEl of byTag(doc, 'row')) {
      const r = parseInt(rowEl.getAttribute('r'), 10);
      const rowIdx = Number.isFinite(r) ? r - 1 : rows.length;
      const cells = [];
      let next = 0;
      for (const c of Array.from(rowEl.childNodes).filter((n) => n.localName === 'c')) {
        const ref = c.getAttribute('r');
        const ci = ref ? colIndex(ref) : next;
        next = ci + 1;
        const t = c.getAttribute('t') || 'n';
        const vEl = child(c, 'v');
        const raw = vEl ? vEl.textContent : null;
        let value = '';
        if (t === 's') value = raw !== null ? (shared[parseInt(raw, 10)] ?? '') : '';
        else if (t === 'inlineStr') { const is = child(c, 'is'); value = is ? byTag(is, 't').map((x) => x.textContent).join('') : ''; }
        else if (t === 'b') value = raw === '1' ? 'VERDADERO' : raw === '0' ? 'FALSO' : '';
        else if (t === 'e') value = '';
        else if (t === 'str') value = raw ?? '';
        else value = raw !== null && raw !== '' ? numberToText(raw) : '';
        cells[ci] = value;
      }
      for (let i = 0; i < cells.length; i++) if (cells[i] === undefined) cells[i] = '';
      rows[rowIdx] = cells;
    }
    for (let i = 0; i < rows.length; i++) if (!rows[i]) rows[i] = [];
    return rows;
  }

  /** Lee un .xlsx (ArrayBuffer) y devuelve [{ name, rows: string[][] }]. */
  async function read(buffer) {
    if (typeof DecompressionStream === 'undefined') {
      throw new Error('Este navegador es muy antiguo para leer .xlsx (actualiza Edge, Chrome o iOS 16.4+).');
    }
    const zip = openZip(buffer);
    const wbPath = 'xl/workbook.xml';
    const wbText = await readText(zip, wbPath);
    if (!wbText) throw new Error('No se encontró el libro dentro del .xlsx.');
    const wb = parseXml(wbText);
    const relsText = await readText(zip, 'xl/_rels/workbook.xml.rels');
    const rels = new Map();
    if (relsText) {
      for (const rel of byTag(parseXml(relsText), 'Relationship')) {
        rels.set(rel.getAttribute('Id'), resolvePath(wbPath, rel.getAttribute('Target')));
      }
    }
    const ssText = await readText(zip, 'xl/sharedStrings.xml');
    const shared = readSharedStrings(ssText ? parseXml(ssText) : null);

    const sheets = [];
    for (const s of byTag(wb, 'sheet')) {
      const rid = s.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id') || s.getAttribute('r:id');
      const path = rels.get(rid);
      if (!path) continue;
      const text = await readText(zip, path);
      if (!text) continue;
      sheets.push({ name: s.getAttribute('name'), rows: readSheet(parseXml(text), shared) });
    }
    if (!sheets.length) throw new Error('El .xlsx no tiene hojas legibles.');
    return sheets;
  }

  return { read, numberToText, colIndex };
})();
