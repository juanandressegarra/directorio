/*
 * Convierte las hojas del Excel en registros de funcionarios.
 * Detecta la tabla por sus encabezados (no por posición fija), limpia teléfonos
 * y elimina filas duplicadas exactas.
 */
'use strict';

const Directory = (() => {
  const { norm } = Search;

  // Rol de cada columna según su encabezado (normalizado, sin tildes).
  const ROLE_RULES = [
    ['name', (h) => /\bnombres?\b|funcionario|apellidos?/.test(h)],
    ['cargo', (h) => /\bcargo|puesto/.test(h)],
    ['dept', (h) => /departamento|unidad|\barea\b|dependencia|direccion de|gerencia/.test(h)],
    ['location', (h) => /ubicacion|edificio|oficina/.test(h)],
    ['mobile', (h) => /celular|movil/.test(h)],
    ['ext', (h) => /extension|\bext\b/.test(h)],
    ['phone', (h) => /(telefono|\btelf?\b|convencional|\bfijo\b)/.test(h) && !/actualizad/.test(h)],
    ['email', (h) => /correo|e-?mail|\bmail\b/.test(h)],
    ['mo4', (h) => /paquete|\bmo4\b/.test(h)],
  ];
  const PHONE_ROLES = new Set(['mobile', 'phone', 'ext']);
  // Columnas auxiliares del Excel que no son datos del funcionario.
  const IGNORED = (h) => h.startsWith('_') || /^whatsapp$/.test(h);
  const HEADER_KEYS = ['nombre', 'cargo', 'celular', 'correo', 'departamento', 'telefono', 'extension'];

  const clean = (v) => String(v ?? '').replace(/\s+/g, ' ').trim();

  /** Limpia un valor telefónico. Devuelve [] si está vacío o es relleno ("0", "00"). */
  function cleanPhones(value) {
    const raw = clean(value).replace(/^(\d+)\.0+$/, '$1');
    if (!raw) return [];
    const out = [];
    for (const part of raw.split(/\s*(?:[\/;,|]|\by\b|\bo\b)\s*/i)) {
      let d = part.replace(/\D/g, '');
      if (!d || /^0+$/.test(d)) continue;
      if (d.length === 12 && d.startsWith('593')) d = '0' + d.slice(3);
      else if (d.length === 9 && d[0] === '9') d = '0' + d; // Excel quitó el 0 inicial
      if (!out.includes(d)) out.push(d);
    }
    return out;
  }

  /** Clasifica un número ya limpio para decidir qué acciones ofrecer. */
  function phoneInfo(d) {
    if (/^09\d{8}$/.test(d)) return { digits: d, kind: 'mobile', tel: d, wa: 'https://wa.me/593' + d.slice(1) };
    if (/^0[2-7]\d{7}$/.test(d)) return { digits: d, kind: 'landline', tel: d, wa: null };
    if (/^\d{7}$/.test(d)) return { digits: d, kind: 'local', tel: d, wa: null };
    if (/^\d{2,5}$/.test(d)) return { digits: d, kind: 'ext', tel: null, wa: null };
    return { digits: d, kind: 'incomplete', tel: null, wa: null };
  }

  function findTable(sheets) {
    let best = null;
    for (const sheet of sheets) {
      const limit = Math.min(30, sheet.rows.length);
      for (let r = 0; r < limit; r++) {
        const heads = sheet.rows[r].map((h) => norm(clean(h)));
        const hits = HEADER_KEYS.filter((k) => heads.some((h) => h.includes(k))).length;
        if (hits < 2) continue;
        const dataRows = sheet.rows.slice(r + 1).filter((row) => row.some((c) => clean(c))).length;
        const score = hits * 100000 + (norm(sheet.name) === 'directorio' ? 50000 : 0) + dataRows;
        if (!best || score > best.score) best = { sheet, headerRow: r, score };
      }
    }
    if (!best) throw new Error('No encontré una tabla con encabezados como NOMBRES, CARGO o CELULAR en ninguna hoja.');
    return best;
  }

  /** Construye los registros a partir de las hojas leídas. */
  function build(sheets) {
    const { sheet, headerRow } = findTable(sheets);
    const header = sheet.rows[headerRow];
    const columns = [];
    const usedRoles = new Set();
    header.forEach((label, i) => {
      const text = clean(label);
      const h = norm(text);
      if (!text || IGNORED(h)) return;
      let role = null;
      for (const [r, test] of ROLE_RULES) {
        if (!usedRoles.has(r) && test(h)) { role = r; break; }
      }
      if (role) usedRoles.add(role);
      columns.push({ index: i, label: text, role });
    });
    if (!columns.some((c) => c.role === 'name')) columns[0].role = 'name';

    const records = [];
    const seen = new Set();
    let duplicates = 0;
    let empty = 0;
    for (let r = headerRow + 1; r < sheet.rows.length; r++) {
      const row = sheet.rows[r];
      const fields = [];
      const rec = { order: records.length, row: r + 1, name: '', cargo: '', dept: '', location: '', email: '', mo4: '', phones: [] };
      const texts = [];
      const phoneDigits = [];
      for (const col of columns) {
        let value = clean(row[col.index]);
        if (PHONE_ROLES.has(col.role)) {
          const list = cleanPhones(value);
          list.forEach((d) => { rec.phones.push({ ...phoneInfo(d), role: col.role, label: col.label }); phoneDigits.push(d); });
          value = list.join(' / ');
        } else {
          value = value.replace(/^(\d+)\.0+$/, '$1');
        }
        if (col.role && !PHONE_ROLES.has(col.role) && !rec[col.role]) rec[col.role] = value;
        fields.push({ label: col.label, role: col.role, value });
        if (value) texts.push(value);
      }
      if (!rec.name) { if (texts.length) empty++; continue; }
      const key = norm(fields.map((f) => f.value).join('\u0001'));
      if (seen.has(key)) { duplicates++; continue; }
      seen.add(key);
      rec.fields = fields;
      rec.index = Search.buildIndex(rec.name, texts, phoneDigits);
      records.push(rec);
    }

    // Números compartidos entre varias personas (para avisar en el detalle).
    const byNumber = new Map();
    for (const rec of records) for (const p of rec.phones) {
      if (p.kind === 'ext') continue;
      if (!byNumber.has(p.digits)) byNumber.set(p.digits, []);
      byNumber.get(p.digits).push(rec);
    }
    for (const rec of records) for (const p of rec.phones) {
      p.sharedWith = (byNumber.get(p.digits) || []).filter((o) => o !== rec).map((o) => o.name);
    }

    return {
      records,
      sheetName: sheet.name,
      headerRow: headerRow + 1,
      columns: columns.map(({ label, role }) => ({ label, role })),
      duplicates,
      skippedWithoutName: empty,
    };
  }

  return { build, cleanPhones, phoneInfo };
})();
