/*
 * Interfaz: búsqueda instantánea, tabla, detalle, copiar/llamar/WhatsApp,
 * carga y recarga del Excel, caché local (IndexedDB) y atajos de teclado.
 */
'use strict';

(() => {
  const $ = (id) => document.getElementById(id);
  const el = {
    q: $('q'), clear: $('clear'), count: $('count'), reload: $('reload'), pick: $('pick'), pickBig: $('pick-big'),
    file: $('file'), table: $('table'), tbody: $('tbody'), empty: $('empty-state'), noResults: $('no-results'),
    detail: $('detail'), status: $('status'), toast: $('toast'), drop: $('drop'),
  };
  const { escapeHtml: esc, highlight } = Search;
  const DEBOUNCE_MS = 80;
  const narrow = () => window.matchMedia('(max-width: 820px)').matches;

  const state = { data: null, results: [], tokens: [], selected: -1, fileName: '', loadedAt: null, handle: null };

  /* ---------- Almacenamiento local (solo en este dispositivo) ---------- */
  const Store = (() => {
    let dbp = null;
    const db = () => dbp || (dbp = new Promise((resolve, reject) => {
      const req = indexedDB.open('directorio-funcionarios', 1);
      req.onupgradeneeded = () => req.result.createObjectStore('kv');
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error);
    }));
    const tx = async (mode, fn) => {
      const d = await db();
      return new Promise((resolve, reject) => {
        const t = d.transaction('kv', mode);
        const r = fn(t.objectStore('kv'));
        t.oncomplete = () => resolve(r && r.result);
        t.onerror = () => reject(t.error);
      });
    };
    return {
      get: (k) => tx('readonly', (s) => s.get(k)).catch(() => null),
      set: (k, v) => tx('readwrite', (s) => s.put(v, k)).catch(() => null),
    };
  })();

  /* ---------- Avisos ---------- */
  let toastTimer = 0;
  function toast(msg, kind = 'ok') {
    el.toast.textContent = msg;
    el.toast.className = 'toast show ' + kind;
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => { el.toast.className = 'toast'; }, kind === 'error' ? 4500 : 1600);
  }

  async function copy(text, what) {
    try {
      if (navigator.clipboard && window.isSecureContext) await navigator.clipboard.writeText(text);
      else throw new Error('sin API');
    } catch {
      const ta = document.createElement('textarea');
      ta.value = text; ta.setAttribute('readonly', ''); ta.style.position = 'fixed'; ta.style.opacity = '0';
      document.body.appendChild(ta); ta.select(); document.execCommand('copy'); ta.remove();
    }
    toast('✓ ' + (what ? what + ' copiado: ' : 'Copiado: ') + text);
  }

  /* ---------- Carga del Excel ---------- */
  async function loadBuffer(buffer, meta) {
    const sheets = await XlsxReader.read(buffer);
    const data = Directory.build(sheets);
    if (!data.records.length) throw new Error('La tabla del Excel no tiene funcionarios.');
    state.data = data;
    state.fileName = meta.name;
    state.loadedAt = meta.loadedAt;
    showStatus();
    el.empty.hidden = true;
    search(el.q.value, true);
    return data;
  }

  async function loadFile(file, handle) {
    try {
      const buffer = await file.arrayBuffer();
      const meta = { name: file.name, loadedAt: Date.now(), lastModified: file.lastModified };
      const data = await loadBuffer(buffer, meta);
      await Store.set('file', { ...meta, buffer });
      if (handle) { state.handle = handle; await Store.set('handle', handle); }
      toast(`✓ ${data.records.length} funcionarios cargados`);
    } catch (err) {
      console.error(err);
      toast('No se pudo leer el archivo: ' + err.message, 'error');
    }
    el.q.focus();
  }

  async function pickFile() {
    if (window.showOpenFilePicker) {
      try {
        const [handle] = await window.showOpenFilePicker({
          id: 'directorio-xlsx',
          types: [{ description: 'Excel (.xlsx)', accept: { 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx'] } }],
        });
        await loadFile(await handle.getFile(), handle);
      } catch (err) {
        if (err.name !== 'AbortError') toast('No se pudo abrir: ' + err.message, 'error');
        el.q.focus();
      }
    } else {
      el.file.value = '';
      el.file.click();
    }
  }

  async function reload() {
    const h = state.handle;
    if (!h) { pickFile(); return; } // iPhone / navegadores sin acceso a rutas: volver a elegir
    try {
      let perm = await h.queryPermission({ mode: 'read' });
      if (perm !== 'granted') perm = await h.requestPermission({ mode: 'read' });
      if (perm !== 'granted') { toast('Permiso de lectura denegado.', 'error'); return; }
      await loadFile(await h.getFile(), h);
    } catch (err) {
      if (err.name === 'NotFoundError') {
        toast('No encuentro el Excel en su ubicación anterior. Elige dónde está ahora.', 'error');
        pickFile();
      } else {
        toast('No se pudo recargar (si está abierto en Excel, guárdalo y reintenta): ' + err.message, 'error');
      }
    }
  }

  // Al abrir: muestra la última copia guardada al instante y, si ya hay permiso, relee el archivo.
  async function restore() {
    const [cached, handle] = await Promise.all([Store.get('file'), Store.get('handle')]);
    if (handle) state.handle = handle;
    if (cached && cached.buffer) {
      try { await loadBuffer(cached.buffer, cached); } catch (err) { console.error(err); }
    }
    if (!state.data) { el.empty.hidden = false; showStatus(); }
    if (handle) {
      try {
        if ((await handle.queryPermission({ mode: 'read' })) === 'granted') {
          const f = await handle.getFile();
          if (!cached || f.lastModified !== cached.lastModified) await loadFile(f, handle);
        }
      } catch { /* sin permiso aún: el botón Recargar lo pedirá */ }
    }
  }

  function showStatus() {
    if (!state.data) { el.status.textContent = 'Sin archivo cargado · funciona sin internet'; el.count.textContent = ''; return; }
    const d = state.data;
    const when = state.loadedAt ? new Date(state.loadedAt).toLocaleString('es-EC', { dateStyle: 'short', timeStyle: 'short' }) : '';
    let s = `${state.fileName} · hoja "${d.sheetName}" · ${d.records.length} funcionarios · leído ${when}`;
    if (d.duplicates) s += ` · ${d.duplicates} duplicado(s) omitido(s)`;
    el.status.textContent = s;
  }

  /* ---------- Búsqueda y tabla ---------- */
  function phoneCell(rec) {
    if (!rec.phones.length) return '<span class="muted">Sin número</span>';
    return rec.phones.map((p) => `<span class="ph ${p.kind}">${highlight(p.digits, state.tokens)}</span>`).join(' ');
  }

  function render() {
    const { results } = state;
    const total = state.data ? state.data.records.length : 0;
    el.table.hidden = !total;
    el.count.textContent = total ? (el.q.value.trim() ? `${results.length} de ${total}` : `${total} funcionarios`) : '';
    el.noResults.hidden = !total || results.length > 0;
    if (total && !results.length) el.noResults.textContent = `Sin resultados para «${el.q.value.trim()}».`;
    const t = state.tokens;
    const html = new Array(results.length);
    for (let i = 0; i < results.length; i++) {
      const r = results[i];
      html[i] = `<tr data-i="${i}"${i === state.selected ? ' class="sel" aria-selected="true"' : ''}>` +
        `<td class="c-name">${highlight(r.name, t)}</td>` +
        `<td class="c-cargo">${highlight(r.cargo, t)}</td>` +
        `<td class="c-dept col-dept">${highlight(r.dept, t)}</td>` +
        `<td class="c-phone">${phoneCell(r)}</td>` +
        `<td class="c-mail col-mail">${highlight(r.email, t)}</td></tr>`;
    }
    el.tbody.innerHTML = html.join('');
    el.clear.hidden = !el.q.value;
  }

  function search(query, keepSelection) {
    if (!state.data) return;
    const prev = keepSelection && state.results[state.selected];
    state.tokens = Search.parse(query);
    state.results = Search.run(state.data.records, query);
    let sel = prev ? state.results.indexOf(prev) : -1;
    if (sel < 0) sel = state.results.length && query.trim() ? 0 : -1;
    state.selected = sel;
    render();
    renderDetail(false);
    el.table.parentElement.scrollTop = 0;
  }

  function select(i, { open = false, scroll = true } = {}) {
    if (!state.results.length) return;
    i = Math.max(0, Math.min(state.results.length - 1, i));
    const old = el.tbody.querySelector('tr.sel');
    if (old) { old.classList.remove('sel'); old.removeAttribute('aria-selected'); }
    state.selected = i;
    const row = el.tbody.children[i];
    if (row) { row.classList.add('sel'); row.setAttribute('aria-selected', 'true'); if (scroll) row.scrollIntoView({ block: 'nearest' }); }
    renderDetail(open);
  }

  /* ---------- Detalle ---------- */
  const ACTION_ICONS = {
    copy: '<svg viewBox="0 0 24 24"><path d="M8 7V3h12v14h-4v4H4V7h4zm2 0h6v8h2V5h-8v2zM6 9v10h8V9H6z"/></svg>',
    call: '<svg viewBox="0 0 24 24"><path d="M6.6 10.8a15.1 15.1 0 0 0 6.6 6.6l2.2-2.2c.3-.3.7-.4 1-.2 1.1.4 2.3.6 3.6.6.6 0 1 .4 1 1V20c0 .6-.4 1-1 1A17 17 0 0 1 3 4c0-.6.4-1 1-1h3.5c.6 0 1 .4 1 1 0 1.3.2 2.5.6 3.6.1.3 0 .7-.2 1l-2.3 2.2z"/></svg>',
    wa: '<svg viewBox="0 0 24 24"><path d="M12 2a10 10 0 0 0-8.6 15.1L2 22l5-1.3A10 10 0 1 0 12 2zm0 18.2c-1.5 0-3-.4-4.3-1.2l-.3-.2-3 .8.8-2.9-.2-.3A8.2 8.2 0 1 1 12 20.2zm4.5-6.1c-.2-.1-1.5-.7-1.7-.8-.2-.1-.4-.1-.6.1l-.8 1c-.1.2-.3.2-.5.1a6.7 6.7 0 0 1-3.3-2.9c-.3-.4.3-.4.7-1.4.1-.2 0-.3 0-.4l-.8-1.8c-.2-.5-.4-.4-.6-.4h-.5c-.2 0-.4.1-.7.3-.2.3-.9.9-.9 2.2s.9 2.5 1 2.7c.1.2 1.8 2.8 4.4 3.9 1.6.7 2.3.8 3.1.6.5-.1 1.5-.6 1.7-1.2.2-.6.2-1.1.2-1.2-.1-.2-.3-.3-.5-.4z"/></svg>',
    mail: '<svg viewBox="0 0 24 24"><path d="M3 5h18v14H3V5zm2 2v.5l7 4.4 7-4.4V7H5zm14 2.8-7 4.4-7-4.4V17h14V9.8z"/></svg>',
  };

  const KIND_LABEL = { mobile: 'Celular', landline: 'Teléfono fijo', local: 'Teléfono (sin código de área)', ext: 'Extensión', incomplete: 'Número incompleto' };

  function actionBtn(act, label, value, extra = '') {
    return `<button class="act act-${act}" data-act="${act}" data-v="${esc(value)}" ${extra} title="${esc(label)}">${ACTION_ICONS[act === 'copy' ? 'copy' : act] || ''}<span>${esc(label)}</span></button>`;
  }

  function renderDetail(open) {
    const rec = state.results[state.selected];
    if (!rec) {
      el.detail.innerHTML = '<div class="detail-placeholder">Selecciona un funcionario para ver sus datos.</div>';
      document.body.classList.remove('detail-open');
      return;
    }
    let html = `<div class="detail-head"><button class="icon-btn close-detail" data-act="close" aria-label="Cerrar">&times;</button>` +
      `<h2>${esc(rec.name)}</h2><p class="detail-cargo">${esc(rec.cargo)}</p>` +
      (rec.dept ? `<p class="detail-dept">${esc(rec.dept)}</p>` : '') + `</div>`;

    html += '<div class="contact-list">';
    if (!rec.phones.length) html += '<div class="contact warn">Sin número registrado</div>';
    for (const p of rec.phones) {
      html += `<div class="contact"><div class="contact-label">${esc(p.role === 'mobile' && p.kind !== 'mobile' ? KIND_LABEL[p.kind] + ' (en columna ' + p.label + ')' : KIND_LABEL[p.kind])}</div>` +
        `<div class="contact-value">${esc(p.digits)}</div><div class="contact-actions">` +
        actionBtn('copy', 'Copiar', p.digits) +
        (p.tel ? actionBtn('call', 'Llamar', p.tel) : '') +
        (p.wa ? actionBtn('wa', 'WhatsApp', p.wa) : '') + '</div>' +
        (p.sharedWith && p.sharedWith.length ? `<div class="contact-note">⚠ Este número también figura para: ${esc(p.sharedWith.join(', '))}</div>` : '') +
        '</div>';
    }
    if (rec.email) {
      html += `<div class="contact"><div class="contact-label">Correo</div><div class="contact-value">${esc(rec.email)}</div><div class="contact-actions">` +
        actionBtn('copy', 'Copiar', rec.email) + actionBtn('mail', 'Escribir', 'mailto:' + rec.email) + '</div></div>';
    }
    if (rec.mo4) {
      html += `<div class="contact"><div class="contact-label">Paquete PC (MO4)</div><div class="contact-value">${esc(rec.mo4)}</div><div class="contact-actions">` +
        actionBtn('copy', 'Copiar', rec.mo4) + '</div></div>';
    }
    html += '</div><dl class="fields">';
    for (const f of rec.fields) {
      html += `<dt>${esc(f.label)}</dt><dd>${f.value ? esc(f.value) : '<span class="muted">—</span>'}</dd>`;
    }
    html += `</dl><p class="muted small">Fila ${rec.row} de la hoja "${esc(state.data.sheetName)}"</p>`;
    el.detail.innerHTML = html;
    el.detail.scrollTop = 0;
    if (open && narrow()) document.body.classList.add('detail-open');
  }

  function closeDetail() { document.body.classList.remove('detail-open'); }

  el.detail.addEventListener('click', (e) => {
    const b = e.target.closest('[data-act]');
    if (!b) return;
    const v = b.dataset.v;
    switch (b.dataset.act) {
      case 'copy': copy(v); break;
      case 'call': window.location.href = 'tel:' + v; break;
      case 'mail': window.location.href = v; break;
      case 'wa': window.open(v, '_blank', 'noopener'); break;
      case 'close': closeDetail(); el.q.focus({ preventScroll: true }); break;
    }
  });

  /* ---------- Eventos ---------- */
  let debounce = 0;
  el.q.addEventListener('input', () => {
    clearTimeout(debounce);
    debounce = setTimeout(() => search(el.q.value), DEBOUNCE_MS);
  });

  function clearSearch() {
    el.q.value = '';
    clearTimeout(debounce);
    search('');
    closeDetail();
    el.q.focus();
  }
  el.clear.addEventListener('click', clearSearch);

  el.tbody.addEventListener('click', (e) => {
    const tr = e.target.closest('tr[data-i]');
    if (tr) select(+tr.dataset.i, { open: true, scroll: false });
  });
  el.tbody.addEventListener('dblclick', (e) => {
    const tr = e.target.closest('tr[data-i]');
    const p = tr && state.results[+tr.dataset.i].phones[0];
    if (p) copy(p.digits, 'Número');
  });

  document.addEventListener('keydown', (e) => {
    const inInput = e.target === el.q;
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'k') { e.preventDefault(); el.q.focus(); el.q.select(); return; }
    if (e.key === 'Escape') {
      e.preventDefault();
      if (document.body.classList.contains('detail-open')) { closeDetail(); el.q.focus(); }
      else clearSearch();
      return;
    }
    if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
      if (!state.results.length || (!inInput && e.target.closest('.detail'))) return;
      e.preventDefault();
      const d = e.key === 'ArrowDown' ? 1 : -1;
      select(state.selected < 0 ? 0 : state.selected + d);
      return;
    }
    if (e.key === 'PageDown' || e.key === 'PageUp') {
      if (!state.results.length) return;
      e.preventDefault();
      select(state.selected + (e.key === 'PageDown' ? 10 : -10));
      return;
    }
    if (e.key === 'Enter' && (inInput || e.target === document.body)) {
      const rec = state.results[state.selected];
      if (!rec) return;
      e.preventDefault();
      if (narrow()) { renderDetail(true); return; }
      const p = rec.phones.find((x) => x.kind === 'mobile') || rec.phones[0];
      if (p) copy(p.digits, 'Celular'); else toast('Este funcionario no tiene número registrado', 'error');
      return;
    }
    // Escribir en cualquier parte lleva el cursor al buscador.
    if (!inInput && e.key.length === 1 && !e.ctrlKey && !e.metaKey && !e.altKey &&
        !(e.target instanceof HTMLInputElement || e.target instanceof HTMLTextAreaElement)) {
      el.q.focus();
    }
  });

  el.reload.addEventListener('click', reload);
  el.pick.addEventListener('click', pickFile);
  el.pickBig.addEventListener('click', pickFile);
  el.file.addEventListener('change', () => { if (el.file.files[0]) loadFile(el.file.files[0], null); });

  // Arrastrar y soltar el Excel sobre la ventana.
  let dragDepth = 0;
  window.addEventListener('dragenter', (e) => { if (e.dataTransfer.types.includes('Files')) { dragDepth++; el.drop.hidden = false; } });
  window.addEventListener('dragleave', () => { if (--dragDepth <= 0) { dragDepth = 0; el.drop.hidden = true; } });
  window.addEventListener('dragover', (e) => e.preventDefault());
  window.addEventListener('drop', async (e) => {
    e.preventDefault();
    dragDepth = 0; el.drop.hidden = true;
    const item = e.dataTransfer.items && e.dataTransfer.items[0];
    let handle = null;
    if (item && item.getAsFileSystemHandle) { try { handle = await item.getAsFileSystemHandle(); } catch { handle = null; } }
    const file = handle && handle.kind === 'file' ? await handle.getFile() : e.dataTransfer.files[0];
    if (file && /\.xlsx$/i.test(file.name)) loadFile(file, handle && handle.kind === 'file' ? handle : null);
    else toast('Suelta un archivo .xlsx', 'error');
  });

  // Tocar el fondo oscuro cierra la hoja de detalle (móvil).
  document.body.addEventListener('click', (e) => { if (e.target === document.body) closeDetail(); });

  window.addEventListener('focus', () => { if (!narrow() && !document.body.classList.contains('detail-open')) el.q.focus({ preventScroll: true }); });

  // Modo sin conexión: solo cuando se sirve por http(s) (iPhone / web instalada).
  if ('serviceWorker' in navigator && /^https?:$/.test(location.protocol)) {
    navigator.serviceWorker.register('sw.js').catch((err) => console.warn('Service worker:', err));
  }

  // API mínima para pruebas automatizadas.
  window.DirectorioApp = { loadBuffer: (buf, name = 'prueba.xlsx') => loadBuffer(buf, { name, loadedAt: Date.now() }), state };

  el.q.focus();
  restore();
})();
