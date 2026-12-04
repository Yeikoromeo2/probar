/* Complemento "Gestión de Clientes" para Excel (Office.js)
 * - Eliges tu nombre (marcador): todo lo que rellenes queda con ese ejecutivo.
 * - Los cambios se acumulan y solo se escriben en el Excel al pulsar "Aplicar".
 * - Los clientes que ya tienen otro ejecutivo no se muestran.
 * - "Tomar N clientes libres": elige al azar un bloque casi continuo de filas libres.
 * - Modo ventana grande (?mode=dialog) y modo demo fuera de Excel.
 */
(function () {
  'use strict';

  const LISTS = {
    ejecutivo: ['Harold Sovero', 'Cinthya Sandobal', 'Fiorella Viena', 'Lorena Suncion'],
    estado: ['Pendiente', 'Contactado', 'Oportunidad', 'Cerrado'],
    motivo: ['Precio', 'Crédito', 'Stock', 'Sin demanda', 'Compra en otro distribuidor', 'No responde', 'Datos incorrectos', 'Otro'],
    accion: ['Volver a contactar', 'Enviar cotización', 'Gestionar crédito', 'Validar stock o precio', 'Cerrar seguimiento'],
  };
  const LABELS = { estado: 'Estado', motivo: 'Motivo', accion: 'Próxima acción' };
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
  const PAGE = 100;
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
    clearTimeout(toastT); toastT = setTimeout(() => { t.className = 'toast'; }, err ? 4500 : 2200);
  }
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
  const isoToSerial = (iso) => { const [y, m, d] = iso.split('-').map(Number); return Math.round((Date.UTC(y, m - 1, d) - EPOCH) / 86400000); };
  const isoToDMY = (iso) => iso ? iso.split('-').reverse().join('/') : '';
  function todayISO(add) {
    const d = new Date(); d.setDate(d.getDate() + (add || 0));
    return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
  }
  // "7" -> día 7 de este mes; "7/1" -> 7 de enero; "7/1/27" o "7/1/2027" completo
  function parseFecha(txt) {
    const t = String(txt || '').trim();
    if (!t) return '';
    const m = t.match(/^(\d{1,2})(?:\s*[\/\-.]\s*(\d{1,2})(?:\s*[\/\-.]\s*(\d{2,4}))?)?$/);
    if (!m) return null;
    const now = new Date();
    const d = +m[1], mo = m[2] ? +m[2] : now.getMonth() + 1;
    let y = m[3] ? +m[3] : now.getFullYear();
    if (y < 100) y += 2000;
    const dt = new Date(y, mo - 1, d);
    if (dt.getFullYear() !== y || dt.getMonth() !== mo - 1 || dt.getDate() !== d) return null;
    return `${y}-${String(mo).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
  }
  const fmtNum = (v) => typeof v === 'number' ? v.toLocaleString('es-PE', { maximumFractionDigits: 2 }) : esc(v);
  function fmtCell(field, v) {
    if (field === 'ultimo' && typeof v === 'number' && v > 20000 && v < 80000) {
      return new Date(EPOCH + v * 86400000).toLocaleDateString('es-PE', { month: 'short', year: 'numeric', timeZone: 'UTC' });
    }
    return fmtNum(v);
  }
  function canon(field, v) {
    if (!LISTS[field] || v === '' || v == null) return v == null ? '' : v;
    const n = norm(v);
    return LISTS[field].find((o) => norm(o) === n) || v;
  }
  // Copia el Customer ID: primero con el portapapeles moderno, si no, con el método clásico.
  // Si el navegador lo bloquea, deja el ID seleccionado para Ctrl+C.
  function copyText(text, btn) {
    const ok = () => {
      toast('Copiado: ' + text);
      if (btn) { const o = btn.textContent; btn.classList.add('copied'); btn.textContent = '✓ ' + o; setTimeout(() => { btn.classList.remove('copied'); btn.textContent = o; }, 900); }
    };
    const legacy = () => {
      let done = false;
      try {
        const ta = document.createElement('textarea');
        ta.value = text; ta.setAttribute('readonly', ''); ta.style.position = 'fixed'; ta.style.top = '0'; ta.style.opacity = '0';
        document.body.appendChild(ta); ta.focus(); ta.select(); ta.setSelectionRange(0, text.length);
        done = document.execCommand('copy'); ta.remove();
      } catch (e) { done = false; }
      if (done) return ok();
      if (btn) { const r = document.createRange(); r.selectNodeContents(btn); const sel = getSelection(); sel.removeAllRanges(); sel.addRange(r); }
      toast('El navegador bloqueó el copiado: el ID quedó seleccionado, pulsa Ctrl+C', true);
    };
    if (navigator.clipboard && window.isSecureContext) navigator.clipboard.writeText(text).then(ok, legacy);
    else legacy();
  }

  // ---------------- Estado ----------------
  const S = {
    data: null, byKey: new Map(), viewKeys: null, seen: new Set(),
    view: store.get('view2', 'lista'),
    f: store.get('filters2', { q: '', est: '', fecha: '' }),
    me: store.get('me', ''),
    pending: new Map(),   // key -> {campo: valor (formato Excel)}
    qKey: null, shown: PAGE, pendingRender: false, applying: false,
    mode: store.get('mode', 'todos'),   // todos | blanco | mios | lote
    lote: new Set(store.get('lote', [])),
  };
  const colOf = (f) => S.data && S.data.cols[f];
  const rawVal = (row, f) => { const c = colOf(f); return c == null ? '' : row.v[c - S.data.firstCol]; };
  const isNew = (row, f) => { const p = S.pending.get(row.key); return !!p && f in p; };
  const val = (row, f) => isNew(row, f) ? S.pending.get(row.key)[f] : rawVal(row, f);
  const ownerOf = (row) => norm(val(row, 'ejecutivo'));
  const isMine = (row) => !!S.me && ownerOf(row) === norm(S.me);
  const isFree = (row) => !norm(rawVal(row, 'ejecutivo')) && !isNew(row, 'ejecutivo');
  // Fila de otro ejecutivo: se ve pero no se puede rellenar
  const isLocked = (row) => { const o = norm(rawVal(row, 'ejecutivo')); return !!o && o !== norm(S.me); };
  const ownerName = (row) => canon('ejecutivo', rawVal(row, 'ejecutivo'));

  function savePending() { if (S.data) store.set('pend.' + S.data.sheet, [...S.pending]); }
  function loadPending() {
    const arr = store.get('pend.' + S.data.sheet, []);
    S.pending = new Map(Array.isArray(arr) ? arr : []);
    for (const k of [...S.pending.keys()]) if (!S.byKey.has(k)) S.pending.delete(k);
  }

  function stage(key, field, value) {
    const row = S.byKey.get(key); if (!row) return;
    const p = Object.assign({}, S.pending.get(key));
    if (value === rawVal(row, field) || (value === '' && (rawVal(row, field) === '' || rawVal(row, field) == null))) delete p[field];
    else p[field] = value;
    // Todo lo que rellenas queda con tu nombre (si la fila está libre)
    if (field !== 'ejecutivo' && S.me && !norm(rawVal(row, 'ejecutivo'))) p.ejecutivo = S.me;
    if (Object.keys(p).length) S.pending.set(key, p); else S.pending.delete(key);
    savePending();
  }

  function buildData(sheet, values, rowIndex, colIndex) {
    let hr = -1; const cols = {};
    for (let i = 0; i < Math.min(values.length, 15) && hr < 0; i++) {
      const hs = values[i].map(norm);
      if (hs.some((h) => FIELDS.id.includes(h))) {
        hr = i;
        for (const f in FIELDS) { const j = hs.findIndex((h) => FIELDS[f].includes(h)); if (j >= 0) cols[f] = colIndex + j; }
      }
    }
    if (hr < 0) return null;
    const rows = [], counts = {};
    for (let i = hr + 1; i < values.length; i++) {
      const v = values[i];
      if (v.every((x) => x === '' || x == null)) continue;
      const id = String(v[cols.id - colIndex]);
      counts[id] = (counts[id] || 0) + 1;
      rows.push({ r: rowIndex + i + 1, v, key: id ? id + '#' + counts[id] : 'fila' + (rowIndex + i + 1) });
    }
    return { sheet, headerRow: rowIndex + hr + 1, firstCol: colIndex, headers: values[hr].map(String), cols, rows };
  }

  // Escribe un lote de cambios sobre datos recién leídos. Devuelve {done, taken, missing}
  function planWrites(d, changes, me) {
    const byKey = new Map(d.rows.map((r) => [r.key, r]));
    const out = { writes: [], done: [], taken: [], missing: [] };
    for (const c of changes) {
      const row = byKey.get(c.key);
      if (!row || String(row.v[d.cols.id - d.firstCol]) !== String(c.id)) { out.missing.push(c.id); continue; }
      const curOwner = d.cols.ejecutivo != null ? norm(row.v[d.cols.ejecutivo - d.firstCol]) : '';
      const wantOwner = c.ch.ejecutivo != null ? norm(c.ch.ejecutivo) : curOwner;
      if (curOwner && wantOwner !== curOwner && c.ch.ejecutivo != null) { out.taken.push(c.id); continue; }
      if (curOwner && me && curOwner !== norm(me) && c.ch.ejecutivo == null) { out.taken.push(c.id); continue; }
      for (const f in c.ch) {
        if (d.cols[f] == null) continue;
        out.writes.push({ r: row.r, c: d.cols[f], v: c.ch[f], date: f === 'fecha' });
      }
      out.done.push(c.key);
    }
    return out;
  }

  // ---------------- Backends ----------------
  const ExcelBackend = {
    registered: null, wbEvents: false,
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
            if (!this.wbEvents) { wss.onActivated.add(onSheetChanged); this.wbEvents = true; }
            if (this.registered !== name) { ws.onChanged.add(onSheetChanged); this.registered = name; }
            await ctx.sync();
            return d;
          }
        }
        throw new Error('No encontré una hoja con la columna "Customer ID". Abre la hoja de clientes y pulsa ⟳.');
      });
    },
    async apply(sheet, changes, me) {
      return Excel.run(async (ctx) => {
        const ws = ctx.workbook.worksheets.getItem(sheet);
        const ur = ws.getUsedRangeOrNullObject(true);
        ur.load('values,rowIndex,columnIndex');
        await ctx.sync();
        if (ur.isNullObject) throw new Error('La hoja está vacía');
        const d = buildData(sheet, ur.values, ur.rowIndex, ur.columnIndex);
        if (!d) throw new Error('No encontré la columna Customer ID');
        const p = planWrites(d, changes, me);
        for (const w of p.writes) {
          const cell = ws.getCell(w.r - 1, w.c);
          if (w.date && w.v !== '') cell.numberFormat = [['dd/mm/yyyy']];
          cell.values = [[w.v]];
        }
        await ctx.sync();
        return { done: p.done, taken: p.taken, missing: p.missing };
      });
    },
  };

  const DialogBackend = {
    waiters: new Map(), seq: 0, chunks: null, dataWaiters: [],
    init() { Office.context.ui.addHandlerAsync(Office.EventType.DialogParentMessageReceived, (arg) => this.onMsg(arg.message)); },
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
      }
    },
    load() { return new Promise((res) => { this.dataWaiters.push(res); this.send({ type: 'refresh' }); }); },
    apply(sheet, changes, me) {
      const id = ++this.seq;
      return new Promise((res, rej) => {
        this.waiters.set(id, (m) => m.error ? rej(new Error(m.error)) : res(m.result));
        this.send({ type: 'apply', id, sheet, changes, me });
      });
    },
  };

  const DemoBackend = {
    sheet: null,
    load() {
      if (!this.sheet) {
        const H = ['Customer ID', 'Cliente', 'Venta ult. 6 meses', 'Meses con compra', 'Ultimo mes con compra', 'Foco', 'Ejecutivo BBPE', 'Estado de gestion', 'Motivo de no compra', 'Proxima accion', 'Fecha proxima accion', 'Resultado'];
        const names = ['Ferretería San Martín', 'Distribuidora Los Andes', 'Comercial Rímac', 'Bodega El Sol', 'Inversiones Norte', 'Minimarket La Esquina', 'Constructora Pacífico', 'Agro Sur SAC'];
        const rows = [H];
        for (let i = 0; i < 150; i++) {
          rows.push([String(100230 + i * 7), names[i % 8] + ' ' + (i + 1), Math.round(Math.random() * 90000), (i % 6) + 1, 45900 + (i % 6) * 30, i % 3 ? 'Recuperar' : 'Crecer', i % 7 === 0 ? LISTS.ejecutivo[(i / 7) % 4] : '', '', '', '', '', '']);
        }
        this.sheet = rows;
      }
      return Promise.resolve(buildData('Hoja1 (demo)', JSON.parse(JSON.stringify(this.sheet)), 0, 0));
    },
    apply(sheet, changes, me) {
      const p = planWrites(buildData('demo', this.sheet, 0, 0), changes, me);
      p.writes.forEach((w) => { this.sheet[w.r - 1][w.c] = w.v; });
      return Promise.resolve({ done: p.done, taken: p.taken, missing: p.missing });
    },
  };
  let B = DemoBackend;

  // ---------------- Vista / filtros ----------------
  function matches(row) {
    if (S.mode === 'blanco' && norm(rawVal(row, 'ejecutivo'))) return false;
    if (S.mode === 'mios' && !isMine(row)) return false;
    if (S.mode === 'lote' && !S.lote.has(row.key)) return false;
    const f = S.f;
    if (f.est) { const e = norm(val(row, 'estado')); if (f.est === '__vacio' ? e !== '' : e !== norm(f.est)) return false; }
    if (f.fecha) {
      const d = serialToISO(val(row, 'fecha'));
      if (f.fecha === 'sinfecha' && d) return false;
      if (f.fecha === 'vencidas' && (!d || d > todayISO(0))) return false;
      if (f.fecha === 'semana' && (!d || d < todayISO(0) || d > todayISO(7))) return false;
    }
    if (f.q) { const q = norm(f.q); if (!norm(rawVal(row, 'id')).includes(q) && !norm(rawVal(row, 'cliente')).includes(q)) return false; }
    return true;
  }
  function recomputeView() {
    S.viewKeys = S.data.rows.filter(matches).map((r) => r.key);
    S.shown = PAGE;
    if (!S.viewKeys.includes(S.qKey)) S.qKey = S.viewKeys[0] || null;
  }
  function applyData(d) {
    const first = !S.data || S.data.sheet !== d.sheet;
    S.data = d;
    S.byKey = new Map(d.rows.map((r) => [r.key, r]));
    if (first) { loadPending(); S.viewKeys = null; S.seen = new Set(); }
    for (const [k, p] of [...S.pending]) {
      // Si otro ejecutivo tomó la fila mientras tanto, se suelta
      const row = S.byKey.get(k);
      if (!row) { S.pending.delete(k); continue; }
      const own = norm(rawVal(row, 'ejecutivo'));
      if (own && p.ejecutivo && own !== norm(p.ejecutivo)) S.pending.delete(k);
    }
    if (!S.viewKeys) recomputeView();
    else {
      S.viewKeys = S.viewKeys.filter((k) => S.byKey.has(k));
      for (const r of d.rows) if (!S.seen.has(r.key) && matches(r)) S.viewKeys.push(r.key);
    }
    d.rows.forEach((r) => S.seen.add(r.key));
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
  function onSheetChanged() { clearTimeout(chT); chT = setTimeout(() => { if (!S.applying) reload(false); }, 600); return Promise.resolve(); }

  // ---------------- Acciones ----------------
  function setMe(name) {
    if (S.pending.size && norm(name) !== norm(S.me)) {
      toast('Rellena o descarta tus cambios antes de cambiar de nombre', true); return;
    }
    S.me = name; store.set('me', name);
    if (S.data) { if (S.mode === 'mios') recomputeView(); render(); }
  }
  function setMode(m) {
    S.mode = m; store.set('mode', m);
    if (S.data) { recomputeView(); render(); $('#main').scrollTop = 0; }
  }
  // Tomar clientes: se escribe tu nombre en el Excel en ese momento (reserva).
  async function assign() {
    if (!S.me) { toast('Primero elige tu nombre arriba', true); return; }
    if (S.applying) return;
    const n = Math.max(1, Math.min(500, parseInt($('#nAsig').value, 10) || 40));
    const free = S.data.rows.filter(isFree);
    if (!free.length) { toast('No quedan clientes libres', true); return; }
    const k = Math.min(n, free.length);
    const start = Math.floor(Math.random() * (free.length - k + 1));
    const pick = free.slice(start, start + k);
    const btn = $('#btnAsig'), label = btn.textContent;
    S.applying = true; btn.disabled = true; btn.textContent = 'Registrando…';
    try {
      const res = await B.apply(S.data.sheet, pick.map((r) => ({ key: r.key, id: rawVal(r, 'id'), ch: { ejecutivo: S.me } })), S.me);
      S.lote = new Set(res.done); store.set('lote', [...S.lote]);
      let msg = `${res.done.length} clientes registrados con ${S.me} (filas ${pick[0].r} a ${pick[k - 1].r}).`;
      if (res.taken.length) msg += ` ${res.taken.length} ya los había tomado otro ejecutivo.`;
      toast(msg, res.taken.length > 0);
    } catch (e) {
      toast('No se pudo registrar: ' + (e.message || e), true);
    } finally {
      S.applying = false; btn.disabled = false; btn.textContent = label;
    }
    const d = await B.load().catch(() => null);
    if (d) applyData(d);
    setMode('lote');
  }
  function release(key) {
    S.pending.delete(key); savePending();
    S.viewKeys = S.viewKeys.filter((k) => k !== key);
    render();
  }
  async function applyAll() {
    if (!S.pending.size || S.applying) return;
    const changes = [...S.pending].map(([key, ch]) => ({ key, id: rawVal(S.byKey.get(key), 'id'), ch }));
    S.applying = true; $('#btnApply').disabled = true; $('#btnApply').textContent = 'Rellenando…';
    try {
      const res = await B.apply(S.data.sheet, changes, S.me);
      res.done.forEach((k) => S.pending.delete(k));
      const lost = new Set([...res.taken, ...res.missing].map(String));
      for (const c of changes) if (lost.has(String(c.id))) S.pending.delete(c.key);
      savePending();
      let msg = `Guardado en el Excel: ${res.done.length} clientes.`;
      if (res.taken.length) msg += ` ${res.taken.length} ya los tenía otro ejecutivo y se omitieron.`;
      if (res.missing.length) msg += ` ${res.missing.length} no se encontraron (¿se borró o movió la fila?).`;
      toast(msg, res.taken.length + res.missing.length > 0);
    } catch (e) {
      toast('No se guardó: ' + (e.message || e), true);
    } finally {
      S.applying = false; $('#btnApply').disabled = false; $('#btnApply').textContent = 'Rellenar';
    }
    const d = await B.load().catch(() => null);
    if (d) applyData(d); else render();
  }
  function discard() {
    if (!S.pending.size) return;
    S.pending.clear(); savePending(); recomputeView(); render();
    toast('Cambios descartados');
  }

  // ---------------- Ventana grande ----------------
  let dialog = null;
  function openDialog() {
    if (MODE !== 'pane' || B !== ExcelBackend) { toast('Disponible dentro de Excel'); return; }
    if (dialog) { toast('La ventana grande ya está abierta'); return; }
    if (!Office.context.requirements.isSetSupported('DialogApi', '1.2')) { toast('Tu Excel no permite la ventana grande. Arrastra el borde del panel.', true); return; }
    Office.context.ui.displayDialogAsync(location.origin + location.pathname + '?mode=dialog', { height: 88, width: 88, displayInIframe: false, promptBeforeOpen: false }, (res) => {
      if (res.status !== Office.AsyncResultStatus.Succeeded) { toast('No se pudo abrir: ' + res.error.message, true); return; }
      dialog = res.value;
      dialog.addEventHandler(Office.EventType.DialogMessageReceived, onDialogMessage);
      dialog.addEventHandler(Office.EventType.DialogEventReceived, () => { dialog = null; banner(''); });
      banner('Ventana grande abierta. Marca allí y pulsa Rellenar en esa ventana.');
    });
  }
  function pushToDialog() {
    if (!dialog || !S.data) return;
    const str = JSON.stringify(S.data), size = 30000, n = Math.ceil(str.length / size) || 1;
    try { for (let i = 0; i < n; i++) dialog.messageChild(JSON.stringify({ type: 'chunk', i, n, part: str.slice(i * size, (i + 1) * size) })); } catch (e) { /* cerrada */ }
  }
  async function onDialogMessage(arg) {
    let m; try { m = JSON.parse(arg.message); } catch (e) { return; }
    if (m.type === 'refresh') await reload(false);
    else if (m.type === 'apply') {
      let out;
      try { out = { result: await ExcelBackend.apply(m.sheet, m.changes, m.me) }; } catch (e) { out = { error: e.message }; }
      try { dialog.messageChild(JSON.stringify(Object.assign({ type: 'ack', id: m.id }, out))); } catch (e) { /* */ }
    }
  }
  function banner(t) { const b = $('#banner'); b.textContent = t; b.classList.toggle('hidden', !t); }

  // ---------------- Render ----------------
  function isEditing() { const a = document.activeElement; return a && $('#main').contains(a) && a.tagName === 'INPUT'; }
  function render() {
    if (!S.data) return;
    renderTop();
    if (isEditing()) { S.pendingRender = true; return; }
    S.pendingRender = false;
    const main = $('#main'), top = main.scrollTop;
    if (S.view === 'lista') renderList(); else renderQuick();
    main.scrollTop = top;
  }
  function renderTop() {
    $('#meChips').innerHTML = LISTS.ejecutivo.map((n) => `<button class="chip${norm(n) === norm(S.me) ? ' on' : ''}" data-me="${esc(n)}">${esc(n)}</button>`).join('');
    const free = S.data.rows.filter(isFree).length;
    $('#libres').textContent = `Libres: ${free} de ${S.data.rows.length}`;
    const total = S.data.rows.length, blanco = S.data.rows.filter((r) => !norm(rawVal(r, 'ejecutivo'))).length, mios = S.me ? S.data.rows.filter(isMine).length : 0;
    const modes = [['todos', `Todos (${total})`], ['blanco', `En blanco (${blanco})`]];
    if (S.me) modes.push(['mios', `Míos (${mios})`]);
    if (S.lote.size) modes.push(['lote', `Lote tomado (${S.lote.size})`]);
    $('#modes').innerHTML = '<span class="lab">Mostrar</span>' + modes.map(([m, t]) => `<button class="chip${S.mode === m ? ' on' : ''}" data-mode="${m}">${t}</button>`).join('');
    $('#stats').innerHTML = S.viewKeys ? `<span>Mostrando <b>${S.viewKeys.length}</b> clientes</span>${S.me ? '' : '<span style="color:var(--warn)">Elige tu nombre para poder rellenar</span>'}` : '';
    const n = S.pending.size;
    $('#applybar').classList.toggle('hidden', !n);
    $('#pendTxt').textContent = `${n} cliente${n === 1 ? '' : 's'} con cambios sin rellenar`;
  }
  function chips(row, field, keys) {
    const cur = canon(field, val(row, field)), nw = isNew(row, field);
    return LISTS[field].map((o, i) => `<button class="chip${o === cur ? ' on' + (nw ? ' new' : '') : ''}" data-f="${field}" data-v="${esc(o)}">${keys ? `<kbd>${i + 1}</kbd>` : ''}${esc(o)}</button>`).join('');
  }
  function cardHTML(row, quick) {
    const dirty = S.pending.has(row.key);
    const fIso = serialToISO(val(row, 'fecha'));
    const meta = ['venta', 'meses', 'ultimo', 'foco'].filter((f) => colOf(f) != null && rawVal(row, f) !== '')
      .map((f) => `${esc(S.data.headers[colOf(f) - S.data.firstCol])}: ${fmtCell(f, rawVal(row, f))}`).join(' · ');
    const canRelease = dirty && !norm(rawVal(row, 'ejecutivo'));
    const locked = isLocked(row);
    const who = norm(val(row, 'ejecutivo')) ? canon('ejecutivo', val(row, 'ejecutivo')) : '';
    return `<div class="rc${locked ? ' locked' : ''}${dirty ? ' dirty' : (norm(rawVal(row, 'estado')) ? ' done' : '')}" data-key="${esc(row.key)}">
      <div class="rh"><button class="copy" data-copy="${esc(rawVal(row, 'id'))}" title="Clic para copiar">${esc(rawVal(row, 'id'))}</button>
        <span class="cli" title="${esc(rawVal(row, 'cliente'))}">${esc(rawVal(row, 'cliente'))}</span>
        <span class="rn">fila ${row.r}</span>${who ? `<span class="who${isNew(row, 'ejecutivo') ? ' new' : ''}">${esc(who)}</span>` : ''}${canRelease ? '<button class="quit" data-release="1" title="Devolver a libres">soltar</button>' : ''}
        ${meta ? `<span class="meta">${meta}</span>` : ''}</div>
      ${['estado', 'motivo', 'accion'].map((f) => colOf(f) == null ? '' : `<div class="f"><span class="lab">${LABELS[f]}</span><div class="chips">${chips(row, f, quick && f === 'estado')}</div></div>`).join('')}
      <div class="f2">
        ${colOf('fecha') != null ? `<input class="fecha${isNew(row, 'fecha') ? ' new' : ''}" data-f="fecha" value="${isoToDMY(fIso)}" placeholder="Fecha (ej. 7)" title="Escribe solo el día (7) o día/mes (7/1)" inputmode="numeric">` : ''}
        ${colOf('resultado') != null ? `<input class="${isNew(row, 'resultado') ? 'new' : ''}" data-f="resultado" value="${esc(val(row, 'resultado'))}" placeholder="Resultado / comentario">` : ''}
      </div>
      ${quick ? `<div class="qdates"><button class="chip" data-date="0">Hoy</button><button class="chip" data-date="1">Mañana</button><button class="chip" data-date="3">+3 días</button><button class="chip" data-date="7">+7 días</button><button class="chip" data-date="">Quitar fecha</button></div>` : ''}
    </div>`;
  }
  function renderList() {
    const keys = S.viewKeys;
    if (!keys.length) {
      $('#main').innerHTML = `<div class="empty">${S.data.rows.length ? 'No hay clientes con estos filtros.' : 'No hay clientes.'}</div>`;
      return;
    }
    const body = keys.slice(0, S.shown).map((k) => S.byKey.get(k)).filter(Boolean).map((r) => cardHTML(r, false)).join('');
    const more = keys.length > S.shown ? `<button class="more" id="more">Mostrar más (${keys.length - S.shown})</button>` : '';
    $('#main').innerHTML = `<div class="list">${body}</div>${more}`;
  }
  function renderQuick() {
    const keys = S.viewKeys;
    if (!keys.length) { renderList(); return; }
    if (!keys.includes(S.qKey)) S.qKey = keys[0];
    const row = S.byKey.get(S.qKey), idx = keys.indexOf(S.qKey);
    $('#main').innerHTML = `<div class="qwrap">
      <div class="qnav"><button data-nav="-1">◀ Anterior</button><span class="pos">${idx + 1} de ${keys.length}</span>
      <button data-nav="pend">Sig. sin marcar</button><button data-nav="1" class="primary">Siguiente ▶</button></div>
      ${cardHTML(row, true)}
      <div class="hint">Atajos: ← → moverse · 1-4 estado · C copia el Customer ID. Clic otra vez en una opción la quita.</div></div>`;
  }
  function updateCard(key) {
    renderTop();
    const el = [...document.querySelectorAll('.rc')].find((x) => x.dataset.key === key);
    const row = S.byKey.get(key);
    if (el && row) el.outerHTML = cardHTML(row, S.view === 'rapida');
  }
  function canEdit(row) {
    if (!S.me) { toast('Primero elige tu nombre arriba', true); return false; }
    if (isLocked(row)) { toast(`Este cliente ya es de ${ownerName(row)}`, true); return false; }
    return true;
  }
  function nav(dir) {
    const keys = S.viewKeys; let i = keys.indexOf(S.qKey);
    if (dir === 'pend') {
      for (let k = 1; k <= keys.length; k++) { const r = S.byKey.get(keys[(i + k) % keys.length]); if (!norm(val(r, 'estado'))) { S.qKey = r.key; break; } }
    } else { S.qKey = keys[Math.min(keys.length - 1, Math.max(0, i + dir))]; }
    render(); $('#main').scrollTop = 0;
  }

  // ---------------- Eventos ----------------
  function bind() {
    const main = $('#main');
    $('#meChips').addEventListener('click', (e) => { const b = e.target.closest('[data-me]'); if (b) setMe(b.dataset.me); });
    main.addEventListener('click', (e) => {
      const t = e.target.closest('button'); if (!t) return;
      if (t.dataset.copy != null) return copyText(t.dataset.copy, t);
      if (t.id === 'more') { S.shown += PAGE; return render(); }
      if (t.dataset.nav) return nav(t.dataset.nav === 'pend' ? 'pend' : Number(t.dataset.nav));
      const card = t.closest('[data-key]'); if (!card) return;
      const key = card.dataset.key, row = S.byKey.get(key);
      if (t.dataset.release) return release(key);
      if ((t.dataset.f || t.dataset.date != null) && !canEdit(row)) return;
      if (t.dataset.f) { stage(key, t.dataset.f, canon(t.dataset.f, val(row, t.dataset.f)) === t.dataset.v ? '' : t.dataset.v); return updateCard(key); }
      if (t.dataset.date != null) { stage(key, 'fecha', t.dataset.date === '' ? '' : isoToSerial(todayISO(Number(t.dataset.date)))); return updateCard(key); }
    });
    main.addEventListener('change', (e) => {
      const el = e.target, f = el.dataset.f; if (!f) return;
      const card = el.closest('[data-key]'); if (!card) return;
      const key = card.dataset.key;
      if (!canEdit(S.byKey.get(key))) { el.value = f === 'fecha' ? isoToDMY(serialToISO(val(S.byKey.get(key), 'fecha'))) : val(S.byKey.get(key), f); return; }
      if (f === 'fecha') {
        const iso = parseFecha(el.value);
        if (iso === null) { toast('Fecha no válida. Escribe el día (7), día/mes (7/1) o día/mes/año.', true); el.value = isoToDMY(serialToISO(val(S.byKey.get(key), 'fecha'))); return; }
        stage(key, 'fecha', iso ? isoToSerial(iso) : '');
      } else stage(key, f, el.value.trim());
      setTimeout(() => { if (!isEditing()) updateCard(key); else renderTop(); }, 0);
    });
    main.addEventListener('keydown', (e) => {
      if (e.key === 'Enter' && e.target.tagName === 'INPUT') {
        const inputs = [...main.querySelectorAll('input[data-f]')];
        const i = inputs.indexOf(e.target);
        e.target.blur();
        // Enter salta a la misma casilla del siguiente cliente
        const same = inputs.slice(i + 1).find((x) => x.dataset.f === e.target.dataset.f);
        if (same && S.view === 'lista') { const k = same.closest('[data-key]').dataset.key; setTimeout(() => { const n = [...main.querySelectorAll('.rc')].find((x) => x.dataset.key === k); const el = n && n.querySelector(`[data-f="${e.target.dataset.f}"]`); if (el) { el.focus(); el.select(); } }, 10); }
      }
    });
    main.addEventListener('focusout', () => setTimeout(() => { if (S.pendingRender && !isEditing()) render(); }, 50));
    document.addEventListener('keydown', (e) => {
      if (S.view !== 'rapida' || !S.data || !S.qKey) return;
      const tag = (document.activeElement || {}).tagName;
      if (tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT' || e.ctrlKey || e.altKey || e.metaKey) return;
      const row = S.byKey.get(S.qKey);
      if (e.key === 'ArrowRight') { e.preventDefault(); nav(1); }
      else if (e.key === 'ArrowLeft') { e.preventDefault(); nav(-1); }
      else if (/^[1-4]$/.test(e.key) && canEdit(row)) { const o = LISTS.estado[+e.key - 1]; stage(S.qKey, 'estado', canon('estado', val(row, 'estado')) === o ? '' : o); updateCard(S.qKey); }
      else if (e.key === 'c' || e.key === 'C') copyText(String(rawVal(row, 'id')), document.querySelector('.rc .copy'));
    });

    const setView = (v) => { S.view = v; store.set('view2', v); $('#vLista').classList.toggle('on', v === 'lista'); $('#vRapida').classList.toggle('on', v === 'rapida'); $('#main').scrollTop = 0; render(); };
    $('#vLista').onclick = () => setView('lista');
    $('#vRapida').onclick = () => setView('rapida');
    setView(S.view === 'rapida' ? 'rapida' : 'lista');

    const onFilter = () => {
      S.f = { q: $('#fQ').value, est: $('#fEst').value, fecha: $('#fFecha').value };
      store.set('filters2', S.f);
      if (S.data) { recomputeView(); render(); }
    };
    let qT;
    $('#fQ').addEventListener('input', () => { clearTimeout(qT); qT = setTimeout(onFilter, 200); });
    ['#fEst', '#fFecha'].forEach((s) => $(s).addEventListener('change', onFilter));
    $('#fEst').insertAdjacentHTML('beforeend', LISTS.estado.map((e) => `<option>${e}</option>`).join(''));
    $('#fQ').value = S.f.q || ''; $('#fEst').value = S.f.est || ''; $('#fFecha').value = S.f.fecha || '';

    $('#btnAsig').onclick = assign;
    $('#modes').addEventListener('click', (e) => { const b = e.target.closest('[data-mode]'); if (b) setMode(b.dataset.mode); });
    $('#btnApply').onclick = applyAll;
    $('#btnDiscard').onclick = discard;
    $('#btnRefresh').onclick = () => reload(true);
    $('#btnExpand').onclick = openDialog;
  }

  // ---------------- Inicio ----------------
  function start(inExcel) {
    if (MODE === 'dialog') {
      $('#btnExpand').classList.add('hidden');
      if (inExcel) { B = DialogBackend; B.init(); }
    } else if (inExcel) B = ExcelBackend;
    else banner('Vista de demostración (abierto fuera de Excel). Dentro de Excel trabaja con tu hoja.');
    const wide = () => document.body.classList.toggle('wide', window.innerWidth > 760);
    wide(); window.addEventListener('resize', wide);
    bind();
    reload(false);
  }
  if (typeof Office !== 'undefined' && Office.onReady) {
    let done = false;
    const embedded = window.parent !== window || /_host_Info=/i.test(location.search + location.hash);
    Office.onReady((info) => { if (!done) { done = true; start(!!info.host); } });
    if (embedded) setTimeout(() => { if (!done) $('#main').innerHTML = '<div class="empty">Conectando con Excel…</div>'; }, 800);
    else setTimeout(() => { if (!done) { done = true; start(false); } }, 4000);
  } else if (document.readyState !== 'loading') start(false);
  else document.addEventListener('DOMContentLoaded', () => start(false));
})();
