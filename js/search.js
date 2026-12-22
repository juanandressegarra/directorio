/*
 * Motor de búsqueda multi-token.
 * - Divide la consulta por espacios; CADA palabra debe aparecer en algún campo (orden libre).
 * - Ignora mayúsculas, tildes y ñ/n.
 * - Consultas numéricas: ignora espacios, guiones, paréntesis y el prefijo +593.
 */
'use strict';

const Search = (() => {
  const DIACRITICS = /[\u0300-\u036f]/g;

  function norm(s) {
    return String(s ?? '').normalize('NFD').replace(DIACRITICS, '').toLowerCase();
  }

  const isPhoneLike = (s) => /\d/.test(s) && /^[+\d\s\-().\/]+$/.test(s);

  function digitToken(raw) {
    const v = raw.replace(/\D/g, '');
    // +593 99 123 4567  ->  099 123 4567
    const alt = v.length > 3 && v.startsWith('593') ? '0' + v.slice(3) : null;
    return { type: 'digits', v, alt };
  }

  /** Convierte el texto escrito en una lista de tokens. */
  function parse(query) {
    const q = String(query ?? '').trim();
    if (!q) return [];
    if (isPhoneLike(q)) {
      const t = digitToken(q);
      return t.v ? [t] : [];
    }
    const tokens = [];
    for (const part of q.split(/\s+/)) {
      if (isPhoneLike(part)) {
        const t = digitToken(part);
        if (t.v) tokens.push(t);
        continue;
      }
      const v = norm(part).replace(/^[^\p{L}\p{N}]+|[^\p{L}\p{N}]+$/gu, '');
      if (v) tokens.push({ type: 'text', v });
    }
    return tokens;
  }

  function wordScore(words, v) {
    let best = 0;
    for (const w of words) {
      if (w === v) return 3;
      if (w.startsWith(v)) best = 2;
    }
    return best;
  }

  /** Devuelve 0 si el registro no coincide; si coincide, un puntaje para ordenar. */
  function scoreRecord(rec, tokens) {
    const ix = rec.index;
    let total = 0;
    for (const t of tokens) {
      let s = 0;
      if (t.type === 'digits') {
        if (ix.digits.includes(t.v) || (t.alt && ix.digits.includes(t.alt))) {
          // número completo > termina en (últimos dígitos) o empieza con > contiene
          const edge = (d) => d && (ix.digits.includes(d + '|') || ix.digits.includes('|' + d));
          s = ix.digits.includes('|' + t.v + '|') || (t.alt && ix.digits.includes('|' + t.alt + '|')) ? 4 : edge(t.v) || edge(t.alt) ? 3 : 2;
        } else if (ix.text.includes(t.v)) s = 1;
      } else if (ix.text.includes(t.v)) {
        const inName = wordScore(ix.nameWords, t.v);
        s = inName ? 3 + inName : Math.max(1, wordScore(ix.words, t.v));
      }
      if (!s) return 0;
      total += s;
    }
    return total;
  }

  /** Busca en la lista de registros; consulta vacía = todos, en el orden del Excel. */
  function run(records, query) {
    const tokens = parse(query);
    if (!tokens.length) return records.slice();
    const hits = [];
    for (const rec of records) {
      const s = scoreRecord(rec, tokens);
      if (s) hits.push({ rec, s });
    }
    hits.sort((a, b) => b.s - a.s || a.rec.order - b.rec.order);
    return hits.map((h) => h.rec);
  }

  /** Construye el índice normalizado de un registro (lo usa data.js). */
  function buildIndex(name, texts, phoneDigits) {
    const text = norm(texts.join(' \u0001 '));
    return {
      text,
      words: text.split(/[^\p{L}\p{N}@.\-_]+/u).filter(Boolean),
      nameWords: norm(name).split(/\s+/).filter(Boolean),
      digits: phoneDigits.length ? '|' + phoneDigits.join('|') + '|' : '',
    };
  }

  const escapeHtml = (s) => String(s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

  /** Resalta (sin importar tildes) los tokens de texto dentro de un valor. Devuelve HTML seguro. */
  function highlight(value, tokens) {
    const text = String(value ?? '');
    const list = (tokens || []).filter((t) => t.v && t.v.length);
    if (!text || !list.length) return escapeHtml(text);
    let n = '';
    const map = [];
    for (let i = 0; i < text.length; i++) {
      for (const ch of norm(text[i])) { n += ch; map.push(i); }
    }
    const ranges = [];
    for (const t of list) {
      const needles = t.type === 'digits' ? [t.v, t.alt].filter(Boolean) : [t.v];
      for (const needle of needles) {
        // en números, compara ignorando separadores del valor mostrado
        if (t.type === 'digits') {
          const dmap = [];
          let d = '';
          for (let i = 0; i < text.length; i++) if (/\d/.test(text[i])) { d += text[i]; dmap.push(i); }
          let k = d.indexOf(needle);
          while (k >= 0 && needle) { ranges.push([dmap[k], dmap[k + needle.length - 1] + 1]); k = d.indexOf(needle, k + 1); }
        } else {
          let k = n.indexOf(needle);
          while (k >= 0) { ranges.push([map[k], map[k + needle.length - 1] + 1]); k = n.indexOf(needle, k + 1); }
        }
      }
    }
    if (!ranges.length) return escapeHtml(text);
    ranges.sort((a, b) => a[0] - b[0]);
    const merged = [ranges[0].slice()];
    for (const [a, b] of ranges.slice(1)) {
      const last = merged[merged.length - 1];
      if (a <= last[1]) last[1] = Math.max(last[1], b); else merged.push([a, b]);
    }
    let out = '';
    let pos = 0;
    for (const [a, b] of merged) {
      out += escapeHtml(text.slice(pos, a)) + '<mark>' + escapeHtml(text.slice(a, b)) + '</mark>';
      pos = b;
    }
    return out + escapeHtml(text.slice(pos));
  }

  return { norm, parse, run, buildIndex, highlight, escapeHtml, scoreRecord };
})();
