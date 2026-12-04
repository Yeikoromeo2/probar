/* Complemento "Gestión de Clientes" para Excel (Office.js)
 * - Modo panel (taskpane): lee/escribe directamente en la hoja.
 * - Modo ventana grande (?mode=dialog): se comunica con el panel por mensajes.
 * - Modo demo: si se abre fuera de Excel, usa datos de ejemplo.
 */
(function () {
  'use strict';

  // ---------------- Reglas / listas ----------------
  const LISTS = {
    ejecutivo: ['Harold Sovero', 'Cinthya Sandobal', 'Fiorella Viena', 'Lorena Suncion'],
    estado: ['Pendiente', 'Contactado', 'Oportunidad', 'Cerrado'],
    motivo: ['Precio', 'Crédito', 'Stock', 'Sin demanda', 'Compra en otro distribuidor', 'No responde', 'Datos incorrectos', 'Otro'],
    accion: ['Volver a contactar', 'Enviar cotización', 'Gestionar crédito', 'Validar stock o precio', 'Cerrar seguimiento'],
  };
  // Encabezados reconocidos (se comparan sin tildes ni mayúsculas)
  const FIELDS = {
    id: ['customer id', 'customerid', 'id cliente', 'codigo cliente'],
    cliente: ['cliente', 'razon social', 'nombre cliente'],
    venta: ['venta ult. 6 meses', 'venta ult 6 meses', 'venta ultimos 6 meses'],
    meses: ['meses con compra'],
    ultimo: ['ultimo mes con compra'],
    foco: ['foco'],
    ejecutivo: ['ejecutivo bbpe', 'ejecutivo'],
    estado: ['estado de gestion', 'estado'],
    motivo: ['motivo de no compra', 'motivo'],
    accion: ['proxima accion'],
    fecha: ['fecha proxima accion', 'fecha de proxima accion'],
    resultado: ['resultado'],
  };
  const EDITABLE = { ejecutivo: 'list', estado: 'list', motivo: 'list', accion: 'list', fecha: 'date', resultado: 'text' };
  const PAGE = 300;

  const MODE = new URLSearchParams(location.search).get('mode') === 'dialog' ? 'dialog' : 'pane';

  // ---------------- Utilidades ----------------
  const $ = (s) => document.querySelector(s);
  const norm = (s) => String(s == null ? '' : s).normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().replace(/\s+/g, ' ').trim();
  const esc = (s) => String(s == null ? '' : s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const store = {
    get(k, d) { try { const v = localStorage.getItem('gc.' + k); return v == null ? d : JSON.parse(v); } catch (e) { return d; } },
    set(k, v) { try { localStorage.setItem('gc.' + k, JSON.stringify(v)); } catch (e) { /* sin almacenamiento */ } },
  };
  let toastT;
  function toast(msg, err) {
    const t = $('#toast');
    t.textContent = msg; t.className = 'toast show' + (err ? ' err' : '');
    clearTimeout(toastT); toastT = setTimeout(() => { t.className = 'toast'; }, err ? 4000 : 1600);
  }
  // Fechas: serial de Excel <-> yyyy-mm-dd
  const EPOCH = Date.UTC(1899, 11, 30);
  function serialToISO(v) {
    if (v === '' || v == null) return '';
    if (typeof v === 'number') return new Date(EPOCH + Math.round(v) * 86400000).toISOString().slice(0, 10);
    const s = String(v).trim();
    let m = s.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{4})$/);
    if (m) return `${m[3]}-${m[2].padStart(2, '0')}-${m[1].padStart(2, '0')}`;
    m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
    return m ? `${m[1]}-${m[2]}-${m[3]}` : '';
  }
  function isoToSerial(iso) {
    const [y, m, d] = iso.split('-').map(Number);
    return Math.round((Date.UTC(y, m - 1, d) - EPOCH) / 86400000);
  }
  function todayISO(add) {
    const d = new Date(); d.setDate(d.getDate() + (add || 0));
    return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
  }
  const fmtNum = (v) => typeof v === 'number' ? v.toLocaleString('es-PE', { maximumFractionDigits: 2 }) : esc(v);
  function fmtCell(field, v) {
    if (field === 'ultimo' && typeof v === 'number' && v > 20000 && v < 80000) {
      const d = new Date(EPOCH + v * 86400000);
      return d.toLocaleDateString('es-PE', { month: 'short', year: 'numeric', timeZone: 'UTC' });
    }
    return fmtNum(v);
  }
  // Busca la opción de la lista que coincide sin importar tildes
  function canon(field, v) {
    if (!LISTS[field] || v === '' || v == null) return v == null ? '' : v;
    const n = norm(v);
    return LISTS[field].find((o) => norm(o) === n) || v;
  }

  function copyText(text) {
    let ok = false;
    try {
      const ta = document.createElement('textarea');
      ta.value = text; ta.setAttribute('readonly', ''); ta.style.position = 'fixed'; ta.style.opacity = '0';
      document.body.appendChild(ta); ta.select(); ok = document.execCommand('copy'); ta.remove();
    } catch (e) { ok = false; }
    if (!ok && navigator.clipboard) navigator.clipboard.writeText(text).then(() => toast('Copiado: ' + text), () => toast('No se pudo copiar', true));
    else toast(ok ? 'Copiado: ' + text : 'No se pudo copiar', !ok);
  }

  // ---------------- Estado ----------------
  const S = {
    data: null,          // {sheet, headerRow, firstCol, headers, cols, rows:[{r,v,key}]}
    byKey: new Map(),
    viewKeys: null,      // lista "congelada": no cambia al marcar, solo al cambiar filtros
    seen: new Set(),
    view: store.get('view', 'tabla'),
    f: store.get('filters', { q: '', eje: '', est: '', fecha: '' }),
    qKey: null,
    shown: PAGE,
    pendingRender: false,
  };

  const colOf = (field) => S.data && S.data.cols[field];
  function val(row, field) { const c = colOf(field); return c == null ? '' : row.v[c - S.data.firstCol]; }
  function setVal(row, field, v) { const c = colOf(field); if (c != null) row.v[c - S.data.firstCol] = v; }

  // Construye el modelo a partir de los valores de la hoja
  function buildData(sheet, values, rowIndex, colIndex) {
    let hr = -1, cols = {};
    for (let i = 0; i < Math.min(values.length, 15) && hr < 0; i++) {
      const hs = values[i].map(norm);
      if (hs.some((h) => FIELDS.id.includes(h))) {
        hr = i;
        for (const f in FIELDS) {
          const j = hs.findIndex((h) => FIELDS[f].includes(h));
          if (j >= 0) cols[f] = colIndex + j;
        }
      }
    }
    if (hr < 0) return null;
    const headers = values[hr].map((h) => String(h));
    const rows = [];
    const counts = {};
    for (let i = hr + 1; i < values.length; i++) {
      const v = values[i];
      if (v.every((x) => x === '' || x == null)) continue;
      const id = String(v[cols.id - colIndex]);
      counts[id] = (counts[id] || 0) + 1;
      rows.push({ r: rowIndex + i + 1, v, key: id ? id + '#' + counts[id] : 'fila' + (rowIndex + i + 1) });
    }
    return { sheet, headerRow: rowIndex + hr + 1, firstCol: colIndex, headers, cols, rows };
  }

  // ---------------- Backends ----------------
  const ExcelBackend = {
    registered: null,
    async load() {
      return Excel.run(async (ctx) => {
        const wss = ctx.workbook.worksheets; wss.load('items/name');
        const act = wss.getActiveWorksheet(); act.load('name');
        await ctx.sync();
        const pref = store.get('sheet', null);
        const names = [act.name, pref, ...wss.items.map((w) => w.name)].filter((n, i, a) => n && a.indexOf(n) === i && wss.items.some((w) => w.name === n));
        for (const name of names) {
          const ws = wss.getItem(name);
          const ur = ws.getUsedRangeOrNullObject(true);
          ur.load('values,rowIndex,columnIndex');
          await ctx.sync();
          if (ur.isNullObject) continue;
          const d = buildData(name, ur.values, ur.rowIndex, ur.columnIndex);
          if (d) {
            store.set('sheet', name);
            if (!this.wbEvents) {
              wss.onActivated.add(onSheetChanged);
              this.wbEvents = true;
            }
            if (this.registered !== name) {
              ws.onChanged.add(onSheetChanged);
              await ctx.sync();
              this.registered = name;
            }
            return d;
          }
        }
        throw new Error('No encontré una hoja con la columna "Customer ID".');
      });
    },
    async write(row, col, value, isDate, expectedId) {
      return Excel.run(async (ctx) => {
        const ws = ctx.workbook.worksheets.getItem(S.data.sheet);
        const idc = ws.getCell(row - 1, S.data.cols.id); idc.load('values');
        await ctx.sync();
        if (String(idc.values[0][0]) !== String(expectedId)) return { ok: false, moved: true };
        const c = ws.getCell(row - 1, col);
        if (isDate && value !== '') c.numberFormat = [['dd/mm/yyyy']];
        c.values = [[value]];
        await ctx.sync();
        return { ok: true };
      });
    },
    async applyValidation() {
      return Excel.run(async (ctx) => {
        const ws = ctx.workbook.worksheets.getItem(S.data.sheet);
        const start = S.data.headerRow; // fila siguiente al encabezado (0-based)
        const n = Math.max(5000, S.data.rows.length + 2000);
        for (const f of ['ejecutivo', 'estado', 'motivo', 'accion']) {
          if (colOf(f) == null) continue;
          const rg = ws.getRangeByIndexes(start, colOf(f), n, 1);
          rg.dataValidation.clear();
          rg.dataValidation.rule = { list: { inCellDropDown: true, source: LISTS[f].join(',') } };
          rg.dataValidation.errorAlert = { showAlert: true, style: 'Stop', title: 'Valor no válido', message: 'Elige un valor de la lista.' };
        }
        if (colOf('fecha') != null) {
          const rg = ws.getRangeByIndexes(start, colOf('fecha'), n, 1);
          rg.numberFormat = Array.from({ length: n }, () => ['dd/mm/yyyy']);
        }
        await ctx.sync();
      });
    },
  };

  // Ventana grande: no tiene acceso a Excel, habla con el panel
  const DialogBackend = {
    waiters: new Map(), seq: 0, chunks: null, dataWaiters: [],
    init() {
      Office.context.ui.addHandlerAsync(Office.EventType.DialogParentMessageReceived, (arg) => this.onMsg(arg.message));
    },
    send(o) { Office.context.ui.messageParent(JSON.stringify(o)); },
    onMsg(raw) {
      const m = JSON.parse(raw);
      if (m.type === 'chunk') {
        if (m.i === 0) this.chunks = [];
        this.chunks[m.i] = m.part;
        if (this.chunks.filter((x) => x != null).length === m.n) {
          const d = JSON.parse(this.chunks.join('')); this.chunks = null;
          const w = this.dataWaiters; this.dataWaiters = [];
          if (w.length) w.forEach((fn) => fn(d)); else applyData(d);
        }
      } else if (m.type === 'ack') {
        const fn = this.waiters.get(m.id); if (fn) { this.waiters.delete(m.id); fn(m); }
      } else if (m.type === 'error') toast(m.message, true);
    },
    load() { return new Promise((res) => { this.dataWaiters.push(res); this.send({ type: 'refresh' }); }); },
    write(row, col, value, isDate, expectedId) {
      const id = ++this.seq;
      return new Promise((res) => { this.waiters.set(id, res); this.send({ type: 'write', id, row, col, value, isDate, expectedId }); });
    },
    applyValidation() { this.send({ type: 'validation' }); return Promise.resolve(); },
  };

  // Demo fuera de Excel
  const DemoBackend = {
    sheet: null,
    load() {
      if (!this.sheet) {
        const H = ['Customer ID', 'Cliente', 'Venta ult. 6 meses', 'Meses con compra', 'Ultimo mes con compra', 'Foco', 'Ejecutivo BBPE', 'Estado de gestion', 'Motivo de no compra', 'Proxima accion', 'Fecha proxima accion', 'Resultado'];
        const names = ['Ferretería San Martín', 'Distribuidora Los Andes', 'Comercial Rímac', 'Bodega El Sol', 'Inversiones Norte', 'Minimarket La Esquina', 'Constructora Pacífico', 'Agro Sur SAC'];
        const rows = [H];
        for (let i = 0; i < 60; i++) {
          rows.push([String(100230 + i * 7), names[i % 8] + ' ' + (i + 1), Math.round(Math.random() * 90000) / 1, (i % 6) + 1, 45900 + (i % 6) * 30, i % 3 ? 'Recuperar' : 'Crecer', LISTS.ejecutivo[i % 4], i % 5 === 0 ? 'Contactado' : '', '', '', '', '']);
        }
        this.sheet = rows;
      }
      return Promise.resolve(buildData('Hoja1 (demo)', JSON.parse(JSON.stringify(this.sheet)), 0, 0));
    },
    write(row, col, value) { this.sheet[row - 1][col] = value; return Promise.resolve({ ok: true }); },
    applyValidation() { toast('En Excel esto agrega las listas desplegables'); return Promise.resolve(); },
  };

  let B = DemoBackend;

  // ---------------- Carga / sincronización ----------------
  function matches(row) {
    const f = S.f;
    if (f.eje && norm(val(row, 'ejecutivo')) !== norm(f.eje)) return false;
    if (f.est) {
      const e = norm(val(row, 'estado'));
      if (f.est === '__vacio' ? e !== '' : e !== norm(f.est)) return false;
    }
    if (f.fecha) {
      const d = serialToISO(val(row, 'fecha'));
      if (f.fecha === 'sinfecha' && d) return false;
      if (f.fecha === 'vencidas' && (!d || d > todayISO(0))) return false;
      if (f.fecha === 'semana' && (!d || d < todayISO(0) || d > todayISO(7))) return false;
    }
    if (f.q) {
      const q = norm(f.q);
      if (!norm(val(row, 'id')).includes(q) && !norm(val(row, 'cliente')).includes(q)) return false;
    }
    return true;
  }
  function recomputeView() {
    S.viewKeys = S.data.rows.filter(matches).map((r) => r.key);
    S.shown = PAGE;
    if (!S.viewKeys.includes(S.qKey)) S.qKey = S.viewKeys[0] || null;
  }

  function applyData(d) {
    S.data = d;
    S.byKey = new Map(d.rows.map((r) => [r.key, r]));
    if (!S.viewKeys) { recomputeView(); }
    else {
      // Mantener la lista tal cual (no desaparecen filas ya marcadas) y añadir filas nuevas que cumplan el filtro
      S.viewKeys = S.viewKeys.filter((k) => S.byKey.has(k));
      for (const r of d.rows) if (!S.seen.has(r.key) && matches(r)) S.viewKeys.push(r.key);
    }
    d.rows.forEach((r) => S.seen.add(r.key));
    fillEjecutivos();
    render();
    if (MODE === 'pane') pushToDialog();
  }

  async function reload(manual) {
    try {
      const d = await B.load();
      if (manual) S.viewKeys = null;
      applyData(d);
      if (manual) toast('Datos actualizados');
    } catch (e) {
      $('#main').innerHTML = `<div class="empty">${esc(e.message || e)}</div>`;
    }
  }

  let chT;
  function onSheetChanged() {
    clearTimeout(chT);
    chT = setTimeout(() => reload(false), 500);
    return Promise.resolve();
  }

  async function writeField(key, field, value, retry) {
    const row = S.byKey.get(key); if (!row) return;
    const old = val(row, field);
    const isDate = EDITABLE[field] === 'date';
    const excelVal = isDate ? (value ? isoToSerial(value) : '') : value;
    setVal(row, field, excelVal);
    updateRowUI(key);
    try {
      const res = await B.write(row.r, colOf(field), excelVal, isDate, val(row, 'id'));
      if (res && res.moved && !retry) {
        // La hoja se ordenó o se insertaron filas: releer y reintentar por Customer ID
        const d = await B.load(); applyData(d);
        return writeField(key, field, value, true);
      }
      if (!res || !res.ok) throw new Error(res && res.error ? res.error : 'No se encontró la fila en el Excel');
    } catch (e) {
      setVal(row, field, old); updateRowUI(key);
      toast('No se guardó: ' + (e.message || e), true);
    }
  }

  // ---------------- Ventana grande (desde el panel) ----------------
  let dialog = null;
  function openDialog() {
    if (MODE !== 'pane' || B !== ExcelBackend) { toast('Disponible dentro de Excel'); return; }
    if (dialog) { toast('La ventana grande ya está abierta'); return; }
    if (!Office.context.requirements.isSetSupported('DialogApi', '1.2')) {
      toast('Tu versión de Excel no permite la ventana grande. Arrastra el borde del panel para ampliarlo.', true); return;
    }
    const url = location.origin + location.pathname + '?mode=dialog';
    Office.context.ui.displayDialogAsync(url, { height: 88, width: 88, displayInIframe: false, promptBeforeOpen: false }, (res) => {
      if (res.status !== Office.AsyncResultStatus.Succeeded) { toast('No se pudo abrir: ' + res.error.message, true); return; }
      dialog = res.value;
      dialog.addEventHandler(Office.EventType.DialogMessageReceived, onDialogMessage);
      dialog.addEventHandler(Office.EventType.DialogEventReceived, () => { dialog = null; banner(''); });
      banner('Ventana grande abierta. Lo que marques allí se guarda en el Excel al instante.');
    });
  }
  function pushToDialog() {
    if (!dialog || !S.data) return;
    const str = JSON.stringify(S.data), size = 30000, n = Math.ceil(str.length / size) || 1;
    try { for (let i = 0; i < n; i++) dialog.messageChild(JSON.stringify({ type: 'chunk', i, n, part: str.slice(i * size, (i + 1) * size) })); }
    catch (e) { /* ventana cerrada */ }
  }
  async function onDialogMessage(arg) {
    let m; try { m = JSON.parse(arg.message); } catch (e) { return; }
    if (m.type === 'refresh') { await reload(false); }
    else if (m.type === 'validation') { await doValidation(); }
    else if (m.type === 'write') {
      let res;
      try { res = await ExcelBackend.write(m.row, m.col, m.value, m.isDate, m.expectedId); }
      catch (e) { res = { ok: false, error: e.message }; }
      try { dialog.messageChild(JSON.stringify(Object.assign({ type: 'ack', id: m.id }, res))); } catch (e) { /* */ }
    }
  }
  function banner(t) { const b = $('#banner'); b.textContent = t; b.classList.toggle('hidden', !t); }

  async function doValidation() {
    try { await B.applyValidation(); if (B === ExcelBackend) toast('Listas desplegables aplicadas en el Excel'); }
    catch (e) { toast('No se pudo aplicar: ' + e.message, true); }
  }

  // ---------------- Render ----------------
  function isEditing() {
    const a = document.activeElement;
    return a && $('#main').contains(a) && (a.tagName === 'TEXTAREA' || (a.tagName === 'INPUT' && a.type !== 'button'));
  }
  function render() {
    if (!S.data) return;
    if (isEditing()) { S.pendingRender = true; return; }
    S.pendingRender = false;
    renderStats();
    const main = $('#main'), top = main.scrollTop, left = main.scrollLeft;
    if (S.view === 'tabla') renderTable(); else renderQuick();
    main.scrollTop = top; main.scrollLeft = left;
  }
  function renderStats() {
    const rows = S.viewKeys.map((k) => S.byKey.get(k)).filter(Boolean);
    const c = {}; rows.forEach((r) => { const e = canon('estado', val(r, 'estado')) || 'Sin marcar'; c[e] = (c[e] || 0) + 1; });
    $('#stats').innerHTML = `<span><b>${rows.length}</b> clientes</span>` +
      ['Sin marcar', ...LISTS.estado].filter((e) => c[e]).map((e) => `<span class="pill ${e}">${e}: <b>${c[e]}</b></span>`).join('');
  }
  function optionsHTML(field, cur) {
    const c = canon(field, cur);
    const extra = c && !LISTS[field].includes(c) ? `<option selected>${esc(c)}</option>` : '';
    return `<option value=""></option>${extra}` + LISTS[field].map((o) => `<option${o === c ? ' selected' : ''}>${esc(o)}</option>`).join('');
  }
  function fieldOfCol(abs) { for (const f in S.data.cols) if (S.data.cols[f] === abs) return f; return null; }

  function cellHTML(row, i) {
    const abs = S.data.firstCol + i, f = fieldOfCol(abs), v = row.v[i];
    if (f === 'id') return `<td><button class="copy" data-copy="${esc(v)}" title="Clic para copiar">${esc(v)}</button></td>`;
    if (EDITABLE[f] === 'list') return `<td class="${f === 'estado' ? 'st' : ''}"><select data-f="${f}">${optionsHTML(f, v)}</select></td>`;
    if (EDITABLE[f] === 'date') {
      const iso = serialToISO(v);
      return `<td class="${iso && iso <= todayISO(0) && norm(val(row, 'estado')) !== 'cerrado' ? 'overdue' : ''}"><input type="date" data-f="fecha" value="${iso}"></td>`;
    }
    if (EDITABLE[f] === 'text') return `<td><input class="res" data-f="resultado" value="${esc(v)}" placeholder="—"></td>`;
    return `<td class="${typeof v === 'number' ? 'num' : ''}${f === 'cliente' ? ' cli' : ''}" title="${esc(v)}">${fmtCell(f, v)}</td>`;
  }
  function rowHTML(row) {
    const st = canon('estado', val(row, 'estado'));
    return `<tr data-key="${esc(row.key)}" class="st-${esc(st)}"><td class="rn">${row.r}</td>${row.v.map((_, i) => cellHTML(row, i)).join('')}</tr>`;
  }
  function renderTable() {
    const d = S.data;
    const keys = S.viewKeys.slice(0, S.shown);
    if (!S.viewKeys.length) { $('#main').innerHTML = '<div class="empty">No hay clientes con estos filtros.</div>'; return; }
    const head = `<tr><th class="rn">#</th>${d.headers.map((h, i) => `<th class="${EDITABLE[fieldOfCol(d.firstCol + i)] ? 'ed' : ''}">${esc(h)}</th>`).join('')}</tr>`;
    const body = keys.map((k) => S.byKey.get(k)).filter(Boolean).map(rowHTML).join('');
    const more = S.viewKeys.length > S.shown ? `<button class="more" id="more">Mostrar más (${S.viewKeys.length - S.shown} restantes)</button>` : '';
    $('#main').innerHTML = `<table><thead>${head}</thead><tbody>${body}</tbody></table>${more}`;
  }

  function chipsHTML(field, cur, keys) {
    const c = canon(field, cur);
    return LISTS[field].map((o, i) => `<button class="chip${o === c ? ' on' : ''}" data-f="${field}" data-v="${esc(o)}">${keys ? `<kbd>${i + 1}</kbd>` : ''}${esc(o)}</button>`).join('');
  }
  function renderQuick() {
    const keys = S.viewKeys;
    if (!keys.length) { $('#main').innerHTML = '<div class="empty">No hay clientes con estos filtros.</div>'; return; }
    if (!S.byKey.has(S.qKey) || !keys.includes(S.qKey)) S.qKey = keys[0];
    const row = S.byKey.get(S.qKey), idx = keys.indexOf(S.qKey);
    const kv = ['venta', 'meses', 'ultimo', 'foco']
      .filter((f) => colOf(f) != null)
      .map((f) => `<div><span>${esc(S.data.headers[colOf(f) - S.data.firstCol])}</span>${fmtCell(f, val(row, f))}</div>`).join('');
    const iso = serialToISO(val(row, 'fecha'));
    $('#main').innerHTML = `
      <div class="quick" data-key="${esc(row.key)}">
        <div class="qnav">
          <button data-nav="-1" title="Flecha izquierda">◀ Anterior</button>
          <span class="pos">${idx + 1} de ${keys.length} · fila ${row.r}</span>
          <button data-nav="pend" title="Siguiente sin marcar o pendiente">Sig. pendiente</button>
          <button data-nav="1" class="primary" title="Flecha derecha">Siguiente ▶</button>
        </div>
        <div class="card">
          <button class="copy idbig" data-copy="${esc(val(row, 'id'))}" title="Clic para copiar">${esc(val(row, 'id'))}</button>
          <h2>${esc(val(row, 'cliente'))}</h2>
          <div class="kv">${kv}</div>
        </div>
        <div class="grp"><label>Ejecutivo</label><div class="chips">${chipsHTML('ejecutivo', val(row, 'ejecutivo'))}</div></div>
        <div class="grp"><label>Estado de gestión</label><div class="chips">${chipsHTML('estado', val(row, 'estado'), true)}</div></div>
        <div class="grp"><label>Motivo de no compra</label><div class="chips">${chipsHTML('motivo', val(row, 'motivo'))}</div></div>
        <div class="grp"><label>Próxima acción</label><div class="chips">${chipsHTML('accion', val(row, 'accion'))}</div></div>
        <div class="grp"><label>Fecha de próxima acción</label>
          <div class="datebox">
            <input type="date" data-f="fecha" value="${iso}">
            <button class="chip" data-date="0">Hoy</button><button class="chip" data-date="1">Mañana</button>
            <button class="chip" data-date="3">+3 días</button><button class="chip" data-date="7">+7 días</button>
            <button class="chip" data-date="">Quitar</button>
          </div>
        </div>
        <div class="grp"><label>Resultado</label><textarea data-f="resultado" placeholder="Comentario de la gestión…">${esc(val(row, 'resultado'))}</textarea></div>
        <div class="hint">Atajos: ← → para moverte · 1-4 estado · C copia el Customer ID. Clic de nuevo en una opción marcada la borra.</div>
      </div>`;
  }

  // Actualiza solo la fila afectada (sin redibujar toda la lista)
  function updateRowUI(key) {
    renderStats();
    const row = S.byKey.get(key);
    if (S.view === 'tabla') {
      const tr = [...document.querySelectorAll('tbody tr')].find((t) => t.dataset.key === key);
      if (tr && row) {
        const a = document.activeElement, f = a && tr.contains(a) ? a.dataset.f : null;
        tr.outerHTML = rowHTML(row);
        if (f) { const ntr = [...document.querySelectorAll('tbody tr')].find((t) => t.dataset.key === key); const el = ntr && ntr.querySelector(`[data-f="${f}"]`); if (el) el.focus(); }
      }
    } else if (S.qKey === key && !isEditing()) render();
  }

  function fillEjecutivos() {
    const sel = $('#fEje');
    const names = new Set(LISTS.ejecutivo);
    S.data.rows.forEach((r) => { const e = canon('ejecutivo', val(r, 'ejecutivo')); if (e) names.add(String(e)); });
    const cur = S.f.eje;
    sel.innerHTML = '<option value="">Todos los ejecutivos</option>' + [...names].map((n) => `<option${n === cur ? ' selected' : ''}>${esc(n)}</option>`).join('');
  }

  function nav(dir) {
    const keys = S.viewKeys; let i = keys.indexOf(S.qKey);
    if (dir === 'pend') {
      for (let k = 1; k <= keys.length; k++) {
        const r = S.byKey.get(keys[(i + k) % keys.length]); const e = norm(val(r, 'estado'));
        if (e === '' || e === 'pendiente') { S.qKey = r.key; break; }
      }
    } else { i = Math.min(keys.length - 1, Math.max(0, i + dir)); S.qKey = keys[i]; }
    render(); $('#main').scrollTop = 0;
  }

  // ---------------- Eventos ----------------
  function bind() {
    const main = $('#main');
    main.addEventListener('click', (e) => {
      const t = e.target.closest('button'); if (!t) return;
      if (t.dataset.copy != null) return copyText(t.dataset.copy);
      if (t.id === 'more') { S.shown += PAGE; return render(); }
      if (t.dataset.nav) return nav(t.dataset.nav === 'pend' ? 'pend' : Number(t.dataset.nav));
      const key = S.qKey;
      if (t.dataset.f) {
        const row = S.byKey.get(key);
        const same = canon(t.dataset.f, val(row, t.dataset.f)) === t.dataset.v;
        return writeField(key, t.dataset.f, same ? '' : t.dataset.v);
      }
      if (t.dataset.date != null) return writeField(key, 'fecha', t.dataset.date === '' ? '' : todayISO(Number(t.dataset.date)));
    });
    main.addEventListener('change', (e) => {
      const el = e.target, f = el.dataset.f; if (!f) return;
      const holder = el.closest('[data-key]'); if (!holder) return;
      writeField(holder.dataset.key, f, el.value.trim());
    });
    main.addEventListener('keydown', (e) => {
      if (e.key === 'Enter' && e.target.tagName === 'INPUT' && e.target.dataset.f === 'resultado') e.target.blur();
    });
    main.addEventListener('focusout', () => setTimeout(() => { if (S.pendingRender && !isEditing()) render(); }, 50));

    document.addEventListener('keydown', (e) => {
      if (S.view !== 'rapida' || !S.data) return;
      const tag = (document.activeElement || {}).tagName;
      if (tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT' || e.ctrlKey || e.altKey || e.metaKey) return;
      if (e.key === 'ArrowRight') { e.preventDefault(); nav(1); }
      else if (e.key === 'ArrowLeft') { e.preventDefault(); nav(-1); }
      else if (/^[1-4]$/.test(e.key) && S.qKey) { const o = LISTS.estado[+e.key - 1]; const r = S.byKey.get(S.qKey); writeField(S.qKey, 'estado', canon('estado', val(r, 'estado')) === o ? '' : o); }
      else if ((e.key === 'c' || e.key === 'C') && S.qKey) copyText(String(val(S.byKey.get(S.qKey), 'id')));
    });

    const setView = (v) => { S.view = v; store.set('view', v); $('#vTabla').classList.toggle('on', v === 'tabla'); $('#vRapida').classList.toggle('on', v === 'rapida'); $('#main').scrollTop = 0; render(); };
    $('#vTabla').onclick = () => setView('tabla');
    $('#vRapida').onclick = () => setView('rapida');
    setView(S.view);

    const onFilter = () => {
      S.f = { q: $('#fQ').value, eje: $('#fEje').value, est: $('#fEst').value, fecha: $('#fFecha').value };
      store.set('filters', S.f);
      if (S.data) { recomputeView(); render(); }
    };
    let qT;
    $('#fQ').addEventListener('input', () => { clearTimeout(qT); qT = setTimeout(onFilter, 200); });
    ['#fEje', '#fEst', '#fFecha'].forEach((s) => $(s).addEventListener('change', onFilter));
    $('#fQ').value = S.f.q || '';
    $('#fEst').insertAdjacentHTML('beforeend', LISTS.estado.map((e) => `<option>${e}</option>`).join(''));
    $('#fEst').value = S.f.est || '';
    $('#fFecha').value = S.f.fecha || '';

    $('#btnRefresh').onclick = () => reload(true);
    $('#btnExpand').onclick = openDialog;
    $('#btnValid').onclick = doValidation;
  }

  // ---------------- Inicio ----------------
  function start(inExcel) {
    if (MODE === 'dialog') {
      document.body.classList.add('wide');
      $('#btnExpand').classList.add('hidden');
      if (inExcel) { B = DialogBackend; B.init(); }
    } else if (inExcel) {
      B = ExcelBackend;
    } else {
      banner('Vista de demostración (abierto fuera de Excel). Dentro de Excel trabaja con tu hoja.');
    }
    if (window.innerWidth > 700) document.body.classList.add('wide');
    window.addEventListener('resize', () => document.body.classList.toggle('wide', window.innerWidth > 700));
    bind();
    reload(false);
  }

  if (typeof Office !== 'undefined' && Office.onReady) {
    let done = false;
    // Dentro de Excel nunca se pasa a la demo: se espera a que Excel responda
    const embedded = window.parent !== window || /_host_Info=/i.test(location.search + location.hash);
    Office.onReady((info) => { if (!done) { done = true; start(!!info.host); } });
    if (embedded) {
      setTimeout(() => { if (!done) $('#main').innerHTML = '<div class="empty">Conectando con Excel…</div>'; }, 800);
    } else {
      setTimeout(() => { if (!done) { done = true; start(false); } }, 4000);
    }
  } else {
    document.addEventListener('DOMContentLoaded', () => start(false));
    if (document.readyState !== 'loading') start(false);
  }
})();
