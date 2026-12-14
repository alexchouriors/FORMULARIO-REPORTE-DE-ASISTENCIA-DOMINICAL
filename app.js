(function () {
'use strict';
/* ==========================================================================
   REPORTE DE ASISTENCIA GENERAL · Aplicación web (JavaScript vainilla)
   Arquitectura: módulos como objetos literales, scripts clásicos (sin ES modules)
   ========================================================================== */

const CONFIG = {
  STORAGE_KEY: 'reporteAsistencia.v1',
  DASHBOARD_URL: 'https://alexchouriors.github.io/M-tricas-REPORTE-DE-ASISTENCIAS-NUEVA/',
  GH: { owner: 'alexchouriors', repo: 'M-tricas-REPORTE-DE-ASISTENCIAS-NUEVA', folder: 'REPORTES' },
  GEMINI: { key: 'AQ.Ab8RN6KHhCeuUR77WkChqvCmywa_7PEuSijdgcOUwg4Ji7U1PQ', model: 'gemini-2.5-flash', fallbacks: ['gemini-2.0-flash', 'gemini-1.5-flash'], timeoutMs: 15000, batch: 40 },
  MAX_UNDO: 15,
  EX_PAGE_SIZE: 100
};

/* --------------------------------------------------------------------------
   U · utilidades
   -------------------------------------------------------------------------- */
const U = {
  _n: 0,
  esc(s) {
    return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) {
      return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
    });
  },
  up(v) { return String(v == null ? '' : v).trim().toUpperCase(); },
  /* Valores de asistencia: tolera tildes y espacios ("Sí", " si ", "SÍ" => "SI") */
  att(v) { return String(v == null ? '' : v).normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/\s+/g, ' ').trim().toUpperCase(); },
  clean(v) { return String(v == null ? '' : v).replace(/\s+/g, ' ').trim(); },
  key(v) {
    return String(v == null ? '' : v).normalize('NFD').replace(/[̀-ͯ]/g, '')
      .replace(/\s+/g, ' ').trim().toLowerCase();
  },
  uid() { U._n += 1; return 'i' + U._n + Math.random().toString(36).slice(2, 7); },
  p2(n) { return (n < 10 ? '0' : '') + n; },
  today() {
    const d = new Date();
    return d.getFullYear() + '-' + U.p2(d.getMonth() + 1) + '-' + U.p2(d.getDate());
  },
  isoToEs(iso) {
    const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(iso || '');
    return m ? m[3] + '/' + m[2] + '/' + m[1] : (iso || '');
  },
  isoToSerial(iso) {
    const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(iso || '');
    if (!m) return null;
    return Math.round((Date.UTC(+m[1], +m[2] - 1, +m[3]) - Date.UTC(1899, 11, 30)) / 86400000);
  },
  /* Convierte número de serie de Excel, Date o texto (dd/mm/aaaa, aaaa-mm-dd) a ISO */
  toISO(v) {
    if (v == null || v === '') return '';
    if (v instanceof Date) {
      if (isNaN(v.getTime())) return '';
      return v.getFullYear() + '-' + U.p2(v.getMonth() + 1) + '-' + U.p2(v.getDate());
    }
    if (typeof v === 'number') {
      if (v > 20000 && v < 80000) return new Date(Math.round((v - 25569) * 86400000)).toISOString().slice(0, 10);
      return '';
    }
    const s = String(v).trim();
    let m = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(s);
    if (m) return m[1] + '-' + U.p2(+m[2]) + '-' + U.p2(+m[3]);
    m = /^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{4})$/.exec(s);
    if (m) {
      const dd = +m[1], mm = +m[2];
      if (mm < 1 || mm > 12 || dd < 1 || dd > 31) return '';
      return m[3] + '-' + U.p2(mm) + '-' + U.p2(dd);
    }
    return '';
  },
  pct(x, den) { return den > 0 ? (x / den) * 100 : 0; },
  fmtPct(v, dec) {
    const d = dec == null ? 1 : dec;
    return (isFinite(v) ? v : 0).toLocaleString('es', { minimumFractionDigits: d, maximumFractionDigits: d }) + '%';
  },
  fmtInt(n) { return (isFinite(n) ? n : 0).toLocaleString('es'); },
  /* Formato tipo oración para etiquetas: "PEN LAN" -> "Pen lan", "SI" -> "Sí" */
  label(v) {
    const s = String(v == null ? '' : v).trim();
    if (!s) return '—';
    if (s.toUpperCase() === 'SI') return 'Sí';
    const l = s.toLowerCase();
    return l.charAt(0).toUpperCase() + l.slice(1);
  },
  fileSafe(s) { return String(s || '').replace(/[\\/:*?"<>|]+/g, '-').replace(/\s+/g, ' ').trim(); },
  sheetSafe(s) { return String(s || 'Reporte').replace(/[\[\]:*?\/\\]/g, '-').slice(0, 31) || 'Reporte'; },
  $(sel, root) { return (root || document).querySelector(sel); },
  $$(sel, root) { return Array.prototype.slice.call((root || document).querySelectorAll(sel)); },
  debounce(fn, ms) {
    let t = null;
    return function () {
      const args = arguments, self = this;
      clearTimeout(t);
      t = setTimeout(function () { fn.apply(self, args); }, ms);
    };
  }
};

/* --------------------------------------------------------------------------
   Phone · normalización de teléfonos (equivale al evento Worksheet_Change
   de la columna G: formatea +58XXXXXXXXXX y genera enlace de WhatsApp)
   -------------------------------------------------------------------------- */
const Phone = {
  format(raw) {
    let s = raw == null ? '' : String(raw).trim();
    if (s === '') return { text: '', href: '' };
    const d = s.replace(/\D+/g, '');
    if (!d) return { text: s, href: '' };
    let ten = '';
    if (s.charAt(0) === '+' && d.indexOf('58') === 0 && d.length === 12) ten = d.slice(-10);
    else if (s.charAt(0) !== '+' && d.indexOf('58') === 0 && d.length === 12) ten = d.slice(-10);
    else if (d.charAt(0) === '0' && d.length === 11) ten = d.slice(-10);
    else if (d.length === 10) ten = d;
    if (ten.length === 10) return { text: '+58' + ten, href: 'https://wa.me/58' + ten };
    if (d.indexOf('58') !== 0 && d.charAt(0) !== '0' && d.length >= 11 && d.length <= 15) {
      return { text: '+' + d, href: 'https://wa.me/' + d };
    }
    return { text: s, href: '' };
  },
  /* ¿El texto es solo un número telefónico? (clasificación de la casilla de macros) */
  isPhoneToken(t) {
    const x = String(t).replace(/[\s+\-()]/g, '');
    return /^\d{6,}$/.test(x);
  }
};

/* --------------------------------------------------------------------------
   Model · constructores de datos
   -------------------------------------------------------------------------- */
const Model = {
  person(o) {
    o = o || {};
    return {
      id: U.uid(),
      n: typeof o.n === 'number' ? o.n : null,
      nombre: U.clean(o.nombre),
      celula: U.att(o.celula),
      servicio: U.att(o.servicio),
      estado: U.up(o.estado),
      fecha: U.toISO(o.fecha),
      tel: Phone.format(o.tel).text,
      nota: o.nota ? U.clean(o.nota) : ''
    };
  },
  group(o) {
    o = o || {};
    return { id: U.uid(), title: U.clean(o.title) || 'Grupo sin nombre', people: (o.people || []).map(Model.person) };
  },
  /* Formulario nuevo: todas las asistencias en "NO" (con su fecha automática).
     keepFechas = true: conserva la fecha de falta previa de quien ya la traía (cronología de faltas
     y exclusiones); solo se asigna la fecha de hoy a quien no tenía ninguna. */
  blankAttendance(data, keepFechas) {
    data.groups.forEach(function (g) {
      g.people.forEach(function (p) {
        const prev = keepFechas ? U.toISO(p.fecha) : '';
        p.celula = 'NO'; p.servicio = 'NO'; p.fecha = prev;
        Rules.syncFecha(p);
      });
    });
    return data;
  },
  seedData() { return Model.blankAttendance(Model.normalizeData(State.seed)); },
  normalizeData(raw) {
    const d = raw || {};
    return {
      meta: {
        titulo: U.clean(d.meta && d.meta.titulo) || 'REPORTE DE ASISTENCIA GENERAL',
        periodo: U.clean(d.meta && d.meta.periodo),
        tema: String((d.meta && d.meta.tema) || '')
      },
      groups: (d.groups || []).map(Model.group),
      excluidos: (d.excluidos || []).map(Model.group),
      cached: d.cached || null,
      listas: {
        estados: (d.listas && d.listas.estados && d.listas.estados.length ? d.listas.estados : ['CEL', 'ACA', 'DOM', 'PEN LAN', 'LAN', 'NUEVO', 'LIDER', 'NIÑO', 'PASTOR', 'MINISTRO']).map(U.up),
        asistencia: (d.listas && d.listas.asistencia && d.listas.asistencia.length ? d.listas.asistencia : ['SI', 'NO', 'NUEVO']).map(U.up)
      },
      curri: d.curri || [],
      prev: (d.prev && typeof d.prev === 'object') ? d.prev : {},
      origen: d.origen || ''
    };
  }
};

/* --------------------------------------------------------------------------
   Rules · reglas de negocio de una fila
   -------------------------------------------------------------------------- */
const Rules = {
  isDoubleNo(p) { return U.att(p.celula) === 'NO' && U.att(p.servicio) === 'NO'; },
  isDoubleSi(p) { return U.att(p.celula) === 'SI' && U.att(p.servicio) === 'SI'; },
  /* Equivale a la fórmula de la columna F:
     =SI(Y(C="NO";D="NO"); SI(F=""; HOY(); F); "")  */
  syncFecha(p) {
    if (Rules.isDoubleNo(p)) { if (!p.fecha) p.fecha = U.today(); }
    else { p.fecha = ''; }
  },
  setAtt(p, field, value) {
    p[field] = U.att(value);
    Rules.syncFecha(p);
  }
};

/* --------------------------------------------------------------------------
   Calc · métricas (modo "corregido" y modo "excel" que replica las fórmulas
   originales del libro, incluidas sus inconsistencias)
   -------------------------------------------------------------------------- */
const Calc = {
  group(g, idx, mode) {
    const P = g.people;
    const skip = (mode === 'excel' && idx === 0) ? 2 : 0; // C89 = COUNTIF(C25:C87;"SI") omite filas 23-24
    let celSI = 0, celSIraw = 0, celNO = 0, srvSI = 0, srvNO = 0, ambosSI = 0, ambosNO = 0, nuevosEstado = 0, nuevosCelCol = 0;
    P.forEach(function (p, i) {
      const c = U.att(p.celula), s = U.att(p.servicio);
      if (c === 'SI') { celSIraw++; if (i >= skip) celSI++; }
      if (c === 'NO') celNO++;
      if (s === 'SI') srvSI++;
      if (s === 'NO') srvNO++;
      if (c === 'SI' && s === 'SI') ambosSI++;
      if (c === 'NO' && s === 'NO') ambosNO++;
      if (U.up(p.estado) === 'NUEVO') nuevosEstado++;
      if (c === 'NUEVO') nuevosCelCol++;
    });
    const total = P.length;
    let den = total;
    if (mode === 'excel') {
      const last = P[total - 1];
      den = last && typeof last.n === 'number' ? last.n : total; // =C89/A87*100 (A87 = último N°)
    }
    return {
      total: total, den: den, celSI: celSI, celSIraw: celSIraw, celNO: celNO, srvSI: srvSI, srvNO: srvNO,
      ambosSI: ambosSI, ambosNO: ambosNO, nuevosEstado: nuevosEstado, nuevosCelCol: nuevosCelCol,
      soloCel: celSIraw - ambosSI, soloSrv: srvSI - ambosSI,
      ninguno: total - (celSIraw + srvSI - ambosSI),
      p: {
        celSI: U.pct(celSI, den), celNO: U.pct(celNO, den), srvSI: U.pct(srvSI, den), srvNO: U.pct(srvNO, den),
        ambosSI: U.pct(ambosSI, den), ambosNO: U.pct(ambosNO, den)
      }
    };
  },
  /* KPIs del tablero de un grupo (siempre con el conteo real de filas) */
  kpis(g) {
    const s = Calc.group(g, 0, 'corregido');
    let nCel = 0, nSrv = 0;
    g.people.forEach(function (p) { if (U.att(p.celula) === 'NUEVO') nCel++; if (U.att(p.servicio) === 'NUEVO') nSrv++; });
    const t = s.total;
    return {
      total: t, celSI: s.celSI, celNO: s.celNO, srvSI: s.srvSI, srvNO: s.srvNO, ambosSI: s.ambosSI, ambosNO: s.ambosNO,
      nCel: nCel, nSrv: nSrv,
      pGen: U.pct(s.celSI + s.srvSI, t * 2), pCel: U.pct(s.celSI, t), pSrv: U.pct(s.srvSI, t)
    };
  },
  global(data, mode) {
    const gs = data.groups.map(function (g, i) { return Calc.group(g, i, mode); });
    const sum = function (k, accept) {
      return gs.reduce(function (a, x, i) { return a + ((accept && !accept(i)) ? 0 : x[k]); }, 0);
    };
    // C5 original = C89+C269+C357+C455+C508 → omite el 6.º grupo (C557)
    const celSI = sum('celSI', mode === 'excel' ? function (i) { return i < 5; } : null);
    const den = sum('den');
    const out = {
      groups: gs, den: den, registrados: den,
      celSI: celSI, celNO: sum('celNO'), srvSI: sum('srvSI'), srvNO: sum('srvNO'),
      ambosSI: sum('ambosSI'), ambosNO: sum('ambosNO'),
      nuevosCel: sum('nuevosEstado'), nuevosSrv: sum('nuevosCelCol'),
      soloCel: sum('soloCel'), soloSrv: sum('soloSrv'), ninguno: sum('ninguno'), total: sum('total')
    };
    out.p = {
      celSI: U.pct(out.celSI, den), celNO: U.pct(out.celNO, den), srvSI: U.pct(out.srvSI, den), srvNO: U.pct(out.srvNO, den),
      ambosSI: U.pct(out.ambosSI, den), ambosNO: U.pct(out.ambosNO, den),
      nuevosCel: U.pct(out.nuevosCel, den), nuevosSrv: U.pct(out.nuevosSrv, den)
    };
    return out;
  },
  /* Comparación para la pestaña Auditoría */
  audit(data) {
    const ex = Calc.global(data, 'excel'), ok = Calc.global(data, 'corregido');
    const cached = data.cached || {};
    const defs = [
      ['celSI', 'Total asistencia a células (C5)'],
      ['celNO', 'Total inasistencia a células (C6)'],
      ['srvSI', 'Total asistencia a servicio (C8)'],
      ['srvNO', 'Total inasistencia a servicio (C9)'],
      ['ambosSI', 'Asistencia a célula y servicio (C11)'],
      ['ambosNO', 'Inasistencia a célula y servicio (C13)'],
      ['nuevosCel', 'Nuevos por célula (C16)'],
      ['nuevosSrv', 'Nuevos por servicio (C17)'],
      ['registrados', 'Total personas registradas (C19)']
    ];
    return defs.map(function (d) {
      const k = d[0];
      const cv = (cached[k] === undefined || cached[k] === null) ? null : cached[k];
      return { key: k, label: d[1], cached: cv, replicated: ex[k], corrected: ok[k] };
    });
  }
};

/* --------------------------------------------------------------------------
   State · estado global, persistencia local y deshacer
   -------------------------------------------------------------------------- */
const State = {
  data: null,
  seed: null,
  ui: {
    tab: 'grupos', groupId: null, calcMode: 'corregido', theme: '',
    gSearch: '', gEstado: '', gCel: '', gSrv: '', gDouble: false, gSort: 'orden', gListOpen: true,
    exGroup: '', exDate: '', exSearch: '', exPage: 1
  },
  undo: [],

  readSeed() {
    try {
      const el = document.getElementById('seed-data');
      return JSON.parse(el.textContent);
    } catch (e) {
      return { meta: {}, groups: [], excluidos: [] };
    }
  },
  init() {
    State.seed = State.readSeed();
    let loaded = null;
    try {
      const raw = window.localStorage.getItem(CONFIG.STORAGE_KEY);
      if (raw) {
        const o = JSON.parse(raw);
        if (o && o.data && Array.isArray(o.data.groups)) {
          loaded = Model.normalizeData(o.data);
          if (o.ui) {
            if (o.ui.calcMode === 'excel' || o.ui.calcMode === 'corregido') State.ui.calcMode = o.ui.calcMode;
            if (o.ui.theme === 'light' || o.ui.theme === 'dark') State.ui.theme = o.ui.theme;
          }
        }
      }
    } catch (e) { loaded = null; }
    State.data = loaded || Model.seedData();
    State.ensureGroupSelected();
  },
  RESUMEN: '__resumen__',
  isResumen() { return State.ui.groupId === State.RESUMEN; },
  /* Grupo virtual que consolida a las personas de todos los grupos (las mismas referencias: editar aquí edita el grupo real) */
  resumenGroup() {
    const people = [], where = {};
    State.data.groups.forEach(function (g) { g.people.forEach(function (p) { people.push(p); where[p.id] = g.title; }); });
    return { id: State.RESUMEN, title: 'Resumen', people: people, virtual: true, where: where };
  },
  ensureGroupSelected() {
    const ids = State.data.groups.map(function (g) { return g.id; });
    if (State.ui.groupId === State.RESUMEN && ids.length) return;
    if (!State.ui.groupId || ids.indexOf(State.ui.groupId) === -1) State.ui.groupId = ids[0] || null;
  },
  save() {
    try {
      window.localStorage.setItem(CONFIG.STORAGE_KEY, JSON.stringify({
        data: State.data, ui: { calcMode: State.ui.calcMode, theme: State.ui.theme }
      }));
      State.saveFailed = false;
    } catch (e) { State.saveFailed = true; }
  },
  saveSoon: null, // se asigna más abajo (debounce)
  /* Guarda los KPIs actuales como "periodo anterior" antes de reiniciar o reemplazar las asistencias */
  savePrev(groups) {
    const d = State.data;
    if (!d.prev || typeof d.prev !== 'object') d.prev = {};
    (groups || []).forEach(function (g) {
      const hasData = g.people.some(function (p) { return U.att(p.celula) === 'SI' || U.att(p.servicio) === 'SI'; });
      if (hasData) d.prev[U.key(g.title)] = Calc.kpis(g);
    });
  },
  snapshot(label) {
    State.undo.push({ label: label || 'cambio', json: JSON.stringify(State.data) });
    if (State.undo.length > CONFIG.MAX_UNDO) State.undo.shift();
  },
  undoLast() {
    const s = State.undo.pop();
    if (!s) return null;
    // normalizeData regenera ids: se conserva el grupo seleccionado por posición
    let pos = 0;
    const wasRes = State.ui.groupId === State.RESUMEN;
    State.data.groups.forEach(function (g, i) { if (g.id === State.ui.groupId) pos = i; });
    State.data = Model.normalizeData(JSON.parse(s.json));
    State.ui.groupId = wasRes ? State.RESUMEN : (State.data.groups[pos] ? State.data.groups[pos].id : null);
    State.ensureGroupSelected();
    State.save();
    return s.label;
  },
  group(id) {
    if (id === State.RESUMEN) return State.data.groups.length ? State.resumenGroup() : null;
    return State.data.groups.filter(function (g) { return g.id === id; })[0] || null;
  },
  currentGroup() { return State.group(State.ui.groupId); },
  findPerson(pid) {
    for (let i = 0; i < State.data.groups.length; i++) {
      const g = State.data.groups[i];
      for (let j = 0; j < g.people.length; j++) {
        if (g.people[j].id === pid) return { group: g, person: g.people[j], index: j };
      }
    }
    return null;
  }
};
State.saveSoon = U.debounce(function () { State.save(); }, 250);

/* --------------------------------------------------------------------------
   Parser · lectura de archivos Excel (.xlsx / .xlsm / .xls) con SheetJS
   -------------------------------------------------------------------------- */
const Parser = {
  val(ws, r, c) {
    const x = ws[XLSX.utils.encode_cell({ r: r, c: c })];
    return x ? x.v : undefined;
  },
  text(ws, r, c) {
    const v = Parser.val(ws, r, c);
    return v == null ? '' : String(v).trim();
  },
  labelKey(s) {
    return String(s || '').normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/\s+/g, ' ').trim().toUpperCase();
  },
  isHidden(wb, i) {
    const s = wb.Workbook && wb.Workbook.Sheets && wb.Workbook.Sheets[i];
    return !!(s && s.Hidden);
  },
  looksMain(ws) {
    const rg = XLSX.utils.decode_range(ws['!ref']);
    const last = Math.min(rg.e.r, 3000);
    for (let r = rg.s.r; r <= last; r++) {
      if (U.key(Parser.text(ws, r, 1)) === 'nombre') {
        const c = U.key(Parser.text(ws, r, 2));
        if (c.indexOf('celula') === 0 || c.indexOf('servicio') === 0) return true;
      }
    }
    return false;
  },
  parsePerson(ws, r) {
    const a = Parser.val(ws, r, 0);
    return {
      n: typeof a === 'number' ? a : null,
      nombre: Parser.text(ws, r, 1),
      celula: Parser.text(ws, r, 2),
      servicio: Parser.text(ws, r, 3),
      estado: Parser.text(ws, r, 4),
      fecha: U.toISO(Parser.val(ws, r, 5)),
      tel: (function () {
        const v = Parser.val(ws, r, 6);
        if (v == null) return '';
        if (typeof v === 'number') return String(Math.round(v));
        return String(v).trim();
      })()
    };
  },
  parseMain(ws) {
    const rg = XLSX.utils.decode_range(ws['!ref']);
    const titleRows = {};
    (ws['!merges'] || []).forEach(function (m) {
      if (m.s.r === m.e.r && m.s.c === 0 && m.e.c === 4) titleRows[m.s.r] = true;
    });
    const groups = [];
    let cur = null;
    for (let r = rg.s.r; r <= rg.e.r; r++) {
      const a = Parser.val(ws, r, 0);
      const aText = typeof a === 'string' ? a.trim() : '';
      const b = Parser.text(ws, r, 1);
      const isTotal = /^total/i.test(aText);
      const nextHeader = U.key(Parser.text(ws, r + 1, 1)) === 'nombre';
      if (aText && !b && !isTotal && r >= 4 && (titleRows[r] || nextHeader)) {
        cur = { title: aText, people: [] };
        groups.push(cur);
        continue;
      }
      if (!cur) continue;
      if (isTotal) { cur = null; continue; }
      if (U.key(b) === 'nombre') continue;
      if (b) cur.people.push(Parser.parsePerson(ws, r));
    }
    return groups;
  },
  parseExcluidos(ws) {
    const rg = XLSX.utils.decode_range(ws['!ref']);
    const groups = [];
    let cur = null;
    for (let r = rg.s.r; r <= rg.e.r; r++) {
      const cellA = ws[XLSX.utils.encode_cell({ r: r, c: 0 })];
      const a = cellA ? cellA.v : undefined;
      const b = Parser.text(ws, r, 1);
      if (typeof a === 'string' && a.trim() && !b && !cellA.f) {
        cur = { title: a.trim(), people: [] };
        groups.push(cur);
        continue;
      }
      if (b && cur) {
        const p = Parser.parsePerson(ws, r);
        const bc = ws[XLSX.utils.encode_cell({ r: r, c: 1 })];
        if (bc && bc.c && bc.c.length) {
          p.nota = bc.c.map(function (x) { return String(x.t || '').replace(/^[^:\n]*:\s*/, '').trim(); }).filter(Boolean).join(' · ');
        }
        cur.people.push(p);
      }
    }
    return groups;
  },
  cachedTotals(ws) {
    const map = [
      [/^TOTAL ASISTENCIA A CELULAS EN GENERAL/, 'celSI'],
      [/^TOTAL INASISTENCIA A CELULAS EN GENERAL/, 'celNO'],
      [/^TOTAL ASISTENCIA A SERVICIO EN GENERAL/, 'srvSI'],
      [/^TOTAL INASISTENCIA A SERVICIO EN GENERAL/, 'srvNO'],
      [/^TOTAL ASISTENCIA A CELULA Y SERVICIO TOTAL/, 'ambosSI'],
      [/^TOTAL INASISTENCIA A CELULA Y SERVICIO TOTAL/, 'ambosNO'],
      [/^TOTAL NUEVOS POR CELULA/, 'nuevosCel'],
      [/^TOTAL NUEVOS POR SERVICIO/, 'nuevosSrv'],
      [/^TOTAL PERSONAS REGISTRADAS/, 'registrados']
    ];
    const out = {};
    let found = 0;
    for (let r = 0; r < 30; r++) {
      const k = Parser.labelKey(Parser.text(ws, r, 0));
      if (!k) continue;
      for (let i = 0; i < map.length; i++) {
        if (map[i][0].test(k)) {
          const v = Parser.val(ws, r, 2);
          if (typeof v === 'number') { out[map[i][1]] = v; found++; }
        }
      }
    }
    return found ? out : null;
  },
  parseWorkbook(wb, fileName) {
    let main = null, exc = null;
    wb.SheetNames.forEach(function (name, i) {
      const ws = wb.Sheets[name];
      if (!ws || !ws['!ref']) return;
      if (/excluid/i.test(name)) { if (!exc) exc = { name: name, ws: ws }; return; }
      if (Parser.isHidden(wb, i)) return;
      if (!main && Parser.looksMain(ws)) main = { name: name, ws: ws };
    });
    if (!main && !exc) throw new Error('No se encontró ninguna hoja con la estructura del reporte (columnas N°, Nombre, Célula, Servicio…).');
    const out = { fileName: fileName, mainName: main ? main.name : '', excName: exc ? exc.name : '', meta: null, groups: [], excluidos: [], cached: null };
    if (main) {
      out.groups = Parser.parseMain(main.ws);
      const titulo = Parser.text(main.ws, 0, 0), periodo = Parser.text(main.ws, 1, 0), tema = Parser.text(main.ws, 2, 2);
      out.meta = { titulo: titulo, periodo: periodo || main.name, tema: tema };
      out.cached = Parser.cachedTotals(main.ws);
    }
    if (exc) out.excluidos = Parser.parseExcluidos(exc.ws);
    if (main && !out.groups.length) throw new Error('Se encontró la hoja "' + main.name + '" pero no se detectaron grupos (títulos combinados de A a E).');
    return out;
  },
  readFile(file) {
    return file.arrayBuffer().then(function (buf) {
      if (typeof XLSX === 'undefined') throw new Error('La librería SheetJS no se pudo cargar (revisa tu conexión a internet).');
      const wb = XLSX.read(buf, { type: 'array', cellDates: false, cellText: false, cellComments: true });
      return Parser.parseWorkbook(wb, file.name);
    });
  }
};

/* --------------------------------------------------------------------------
   Importer · aplica un archivo leído al estado (reemplazar o fusionar)
   -------------------------------------------------------------------------- */
const Importer = {
  mergeInto(targetGroups, incoming, mkRecord) {
    let added = 0, updated = 0, newGroups = 0;
    incoming.forEach(function (ig) {
      let tg = targetGroups.filter(function (g) { return U.key(g.title) === U.key(ig.title); })[0];
      if (!tg) { tg = Model.group({ title: ig.title, people: [] }); targetGroups.push(tg); newGroups++; }
      ig.people.forEach(function (ip) {
        const k = U.key(ip.nombre);
        const hit = tg.people.filter(function (p) { return U.key(p.nombre) === k && (!mkRecord || p.fecha === ip.fecha); })[0];
        if (hit) {
          if (mkRecord) return; // en Excluidos no se duplican registros idénticos
          if (ip.celula) hit.celula = ip.celula;
          if (ip.servicio) hit.servicio = ip.servicio;
          if (ip.estado) hit.estado = ip.estado;
          hit.fecha = ip.fecha || hit.fecha;
          if (ip.tel) hit.tel = ip.tel;
          updated++;
        } else {
          tg.people.push(Model.person(ip));
          added++;
        }
      });
    });
    return { added: added, updated: updated, newGroups: newGroups };
  },
  apply(parsed, opts) {
    State.snapshot('importar ' + parsed.fileName);
    const d = State.data;
    const res = { mode: opts.mode, groups: 0, people: 0, excluidos: 0, added: 0, updated: 0, newGroups: 0, exAdded: 0 };
    if (parsed.groups.length) {
      if (opts.mode === 'replace') {
        State.savePrev(d.groups);
        d.groups = parsed.groups.map(Model.group);
        res.groups = d.groups.length;
        res.people = d.groups.reduce(function (a, g) { return a + g.people.length; }, 0);
      } else {
        const r = Importer.mergeInto(d.groups, parsed.groups.map(Model.group), false);
        res.added = r.added; res.updated = r.updated; res.newGroups = r.newGroups;
        res.groups = parsed.groups.length;
        res.people = r.added + r.updated;
      }
    }
    if (opts.withExcluidos && parsed.excluidos.length) {
      if (opts.mode === 'replace') {
        d.excluidos = parsed.excluidos.map(Model.group);
        res.excluidos = d.excluidos.reduce(function (a, g) { return a + g.people.length; }, 0);
      } else {
        const r2 = Importer.mergeInto(d.excluidos, parsed.excluidos.map(Model.group), true);
        res.exAdded = r2.added;
        res.excluidos = r2.added;
      }
      d.excluidos.forEach(Macros.renumber);
    }
    if (opts.withMeta && parsed.meta) {
      if (parsed.meta.periodo) d.meta.periodo = parsed.meta.periodo;
      if (parsed.meta.titulo) d.meta.titulo = parsed.meta.titulo;
      if (parsed.meta.tema) d.meta.tema = parsed.meta.tema;
    }
    if (parsed.cached) d.cached = parsed.cached;
    State.ensureGroupSelected();
    State.save();
    return res;
  }
};


/* --------------------------------------------------------------------------
   Matcher · Opción A: coincidencia aproximada local (Levenshtein, sin red)
   -------------------------------------------------------------------------- */
const Matcher = {
  AUTO: 0.88,      // confianza mínima para vincular automáticamente
  SUGGEST: 0.75,   // confianza mínima para preseleccionar una sugerencia
  lev(a, b) {
    if (a === b) return 0;
    if (!a.length) return b.length;
    if (!b.length) return a.length;
    let prev = [], cur = [];
    for (let j = 0; j <= b.length; j++) prev[j] = j;
    for (let i = 1; i <= a.length; i++) {
      cur = [i];
      for (let j = 1; j <= b.length; j++) {
        const cost = a.charCodeAt(i - 1) === b.charCodeAt(j - 1) ? 0 : 1;
        cur[j] = Math.min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + cost);
      }
      prev = cur;
    }
    return prev[b.length];
  },
  tokens(s) { return U.key(s).split(' ').filter(Boolean); },
  ratio(a, b) {
    const m = Math.max(a.length, b.length);
    return m ? 1 - Matcher.lev(a, b) / m : 0;
  },
  /* Similitud 0..1: tolera tildes, mayúsculas, orden de palabras y errores tipográficos */
  sim(a, b) {
    const ka = U.key(a), kb = U.key(b);
    if (!ka || !kb) return 0;
    if (ka === kb) return 1;
    const A = Matcher.tokens(a), B = Matcher.tokens(b);
    const direct = Matcher.ratio(ka, kb);
    const sorted = Matcher.ratio(A.slice().sort().join(' '), B.slice().sort().join(' '));
    const s = A.length <= B.length ? A : B, l = A.length <= B.length ? B : A;
    const subset = (s.length >= 2 && s.every(function (t) { return l.indexOf(t) !== -1; })) ? 0.86 : 0;
    return Math.max(direct, sorted, subset, Matcher.tokenSim(A, B));
  },
  /* Cada palabra del nombre más corto se empareja con su mejor palabra en el otro (errores, tildes, orden, apellidos faltantes) */
  tokenSim(A, B) {
    const s = A.length <= B.length ? A : B, l = A.length <= B.length ? B : A;
    if (!s.length) return 0;
    let tot = 0, ok = 0;
    s.forEach(function (t) {
      let best = 0;
      l.forEach(function (u) { const r = Matcher.ratio(t, u); if (r > best) best = r; });
      if (best >= 0.8) ok++;
      tot += best;
    });
    if (s.length < 2) return 0;
    if (ok < s.length) return 0;
    return 0.82 + 0.11 * Math.max(0, Math.min(1, (tot / s.length - 0.8) / 0.2));
  },
  /* Apodos: algún token es prefijo del otro (>= 3 letras) */
  prefix(a, b) {
    const A = Matcher.tokens(a), B = Matcher.tokens(b);
    return A.some(function (x) {
      return x.length >= 3 && B.some(function (y) { return y.length >= 3 && (y.indexOf(x) === 0 || x.indexOf(y) === 0); });
    });
  }
};

/* --------------------------------------------------------------------------
   Gemini · Opción B: respaldo con IA para nombres sin coincidencia local.
   Carga útil mínima: {"n":[nombres pendientes],"m":[nombres de miembros]}
   -------------------------------------------------------------------------- */
const Gemini = {
  /* Rutas posibles: las claves "AQ." suelen ser de Vertex AI (modo express); las "AIza…" de la API de Gemini.
     Si una ruta rechaza la clave, se prueba la otra antes de dar error. */
  routes() {
    const k = encodeURIComponent(CONFIG.GEMINI.key), vtx = /^AQ\./.test(CONFIG.GEMINI.key);
    const gl = function (m) { return 'https://generativelanguage.googleapis.com/v1beta/models/' + m + ':generateContent?key=' + k; };
    const vx = function (m) { return 'https://aiplatform.googleapis.com/v1/publishers/google/models/' + m + ':generateContent?key=' + k; };
    const fns = vtx ? [vx, gl] : [gl, vx];
    const out = [];
    fns.forEach(function (f) { Gemini.models().forEach(function (m) { out.push(f(encodeURIComponent(m))); }); });
    return out;
  },
  models() { return [CONFIG.GEMINI.model].concat(CONFIG.GEMINI.fallbacks || []); },
  parse(text) {
    let t = String(text || '').trim().replace(/^```(?:json)?/i, '').replace(/```$/, '').trim();
    const a = t.indexOf('{'), b = t.lastIndexOf('}');
    if (a === -1 || b === -1) return {};
    try { const o = JSON.parse(t.slice(a, b + 1)); return (o && typeof o === 'object' && !Array.isArray(o)) ? o : {}; }
    catch (e) { return {}; }
  },
  /* Devuelve { map: {nombre: miembro|null}, error: string|null }. Nunca lanza. */
  match(names, members) {
    const out = { map: {}, error: null };
    if (!names.length || !members.length) return Promise.resolve(out);
    if (!CONFIG.GEMINI.key) { out.error = 'No hay clave de Gemini configurada.'; return Promise.resolve(out); }
    if (typeof navigator !== 'undefined' && navigator.onLine === false) { out.error = 'Sin conexión a internet.'; return Promise.resolve(out); }
    const batches = [];
    for (let i = 0; i < names.length; i += CONFIG.GEMINI.batch) batches.push(names.slice(i, i + CONFIG.GEMINI.batch));
    const run = function (batch) {
      const ctrl = (typeof AbortController !== 'undefined') ? new AbortController() : null;
      const timer = setTimeout(function () { if (ctrl) ctrl.abort(); }, CONFIG.GEMINI.timeoutMs);
      const prompt = 'Empareja cada nombre de "n" con el miembro de "m" que sea la misma persona (apodos, tildes, orden, fonética). ' +
        'Responde solo un JSON plano {"nombre":"miembro exacto de m"|null}. Si hay duda, null.\n' + JSON.stringify({ n: batch, m: members });
      const body = JSON.stringify({ contents: [{ role: 'user', parts: [{ text: prompt }] }], generationConfig: { temperature: 0, maxOutputTokens: 1024, responseMimeType: 'application/json' } });
      const routes = Gemini.routes();
      let lastErr = '';
      const tryRoute = function (i) {
        return fetch(routes[i], {
          method: 'POST', headers: { 'Content-Type': 'application/json' }, signal: ctrl ? ctrl.signal : undefined, body: body
        }).then(function (r) {
          if (r.ok) return r.json();
          return r.text().then(function (t) {
            let msg = '';
            try { const e = JSON.parse(t); msg = e && e.error && e.error.message ? e.error.message : ''; } catch (x) { msg = ''; }
            lastErr = r.status + (msg ? ' · ' + msg.slice(0, 160) : '');
            if (r.status === 429) throw new Error('Límite de uso de la API alcanzado (429).');
            if ([400, 401, 403, 404].indexOf(r.status) !== -1 && i + 1 < routes.length) return tryRoute(i + 1);
            throw new Error((r.status === 401 || r.status === 403 ? 'La clave de la API fue rechazada: ' : 'La API respondió ') + lastErr);
          });
        });
      };
      return tryRoute(0).then(function (j) {
        const parts = j && j.candidates && j.candidates[0] && j.candidates[0].content && j.candidates[0].content.parts;
        const text = parts && parts[0] ? parts[0].text : '';
        const o = Gemini.parse(text);
        Object.keys(o).forEach(function (k) {
          const v = o[k];
          if (batch.indexOf(k) !== -1 && typeof v === 'string' && members.indexOf(v) !== -1) out.map[k] = v;
        });
      }).then(function () { clearTimeout(timer); }, function (err) {
        clearTimeout(timer);
        out.error = (err && err.name === 'AbortError') ? 'La API tardó demasiado en responder.' : (err && err.message ? err.message : 'Error de red.');
      });
    };
    return batches.reduce(function (chain, b) {
      return chain.then(function () { return out.error ? null : run(b); });
    }, Promise.resolve()).then(function () { return out; }, function (err) {
      out.error = err && err.message ? err.message : 'Error inesperado.';
      return out;
    });
  },
  /* Pide a la IA solo los nombres pendientes, con una lista reducida de candidatos */
  resolveMarks(entries) {
    const pend = entries.filter(function (e) { return e.status === 'pending'; });
    if (!pend.length) return Promise.resolve({ error: null, asked: 0, solved: 0 });
    const names = [], members = [];
    pend.forEach(function (e) {
      if (names.indexOf(e.it.name) === -1) names.push(e.it.name);
      e.cands.forEach(function (c) { if (members.indexOf(c.p.nombre) === -1) members.push(c.p.nombre); });
    });
    return Gemini.match(names, members).then(function (r) {
      let solved = 0;
      if (!r.error) {
        pend.forEach(function (e) {
          const m = r.map[e.it.name];
          const hit = m ? e.cands.filter(function (c) { return c.p.nombre === m; })[0] : null;
          if (hit) { e.pick = hit.p.id; e.ai = true; solved++; }
        });
      }
      return { error: r.error, asked: names.length, solved: solved };
    }, function (err) { return { error: err && err.message ? err.message : 'Error inesperado.', asked: names.length, solved: 0 }; });
  }
};

/* --------------------------------------------------------------------------
   Macros · equivalentes de las macros VBA del libro
   -------------------------------------------------------------------------- */
const Macros = {
  renumber(g) { g.people.forEach(function (p, i) { p.n = i + 1; }); },

  /* Divide la casilla en nombres y teléfonos (el número se asocia al último nombre) */
  parseInput(text) {
    const tokens = String(text || '').split(/[,\n\r]+/).map(function (t) { return U.clean(t); }).filter(Boolean);
    const items = [];
    tokens.forEach(function (t) {
      if (Phone.isPhoneToken(t)) {
        if (items.length) items[items.length - 1].tel = t;
      } else {
        items.push({ name: t, key: U.key(t), tel: '', hits: 0 });
      }
    });
    return items;
  },
  scopeGroups(scope) {
    if (scope && scope !== 'all') {
      const g = State.group(scope);
      return g ? [g] : [];
    }
    return State.data.groups;
  },

  /* Bloques de Excluidos incluidos en el alcance de la búsqueda */
  scopeExcluidos(scope) {
    const d = State.data;
    if (scope && scope !== 'all') {
      const g = State.group(scope);
      if (!g) return [];
      return d.excluidos.filter(function (b) { return U.key(b.title) === U.key(g.title); });
    }
    return d.excluidos;
  },
  findExcluded(pid) {
    const ex = State.data.excluidos;
    for (let i = 0; i < ex.length; i++) {
      for (let j = 0; j < ex[i].people.length; j++) {
        if (ex[i].people[j].id === pid) return { block: ex[i], person: ex[i].people[j], index: j };
      }
    }
    return null;
  },
  /* Devuelve una persona de Excluidos a su grupo original (lo crea si no existe) */
  restore(fe) {
    const d = State.data;
    const key = U.key(fe.block.title);
    let g = d.groups.filter(function (x) { return U.key(x.title) === key; })[0];
    if (!g) { g = Model.group({ title: fe.block.title, people: [] }); d.groups.push(g); }
    const p = fe.person;
    fe.block.people.splice(fe.index, 1);
    p.celula = 'NO'; p.servicio = 'NO';
    g.people.push(p);
    Macros.renumber(g);
    Macros.renumber(fe.block);
    return { person: p, group: g };
  },

  /* kind: 'celTel' | 'cel' | 'srv' | 'tel' */
  mark(kind, text, scope) {
    const items = Macros.parseInput(text);
    if (!items.length) return { ok: false, error: 'Escribe al menos un nombre.' };
    const groups = Macros.scopeGroups(scope);
    State.snapshot({ celTel: 'marcar célula y teléfono', cel: 'marcar célula', srv: 'marcar servicio', tel: 'actualizar teléfonos' }[kind]);
    let rows = 0;
    const touched = [];
    groups.forEach(function (g) {
      g.people.forEach(function (p) {
        const k = U.key(p.nombre);
        if (!k) return;
        items.forEach(function (it) {
          if (it.key !== k) return;
          it.hits++;
          let changed = false;
          if (kind === 'celTel' || kind === 'cel') { p.celula = 'SI'; changed = true; }
          if (kind === 'srv') { p.servicio = 'SI'; changed = true; }
          if ((kind === 'celTel' || kind === 'tel') && it.tel) { p.tel = Phone.format(it.tel).text; changed = true; }
          if (changed) { Rules.syncFecha(p); rows++; touched.push(g.title + ' · ' + p.nombre); }
        });
      });
    });
    State.save();
    return {
      ok: true, rows: rows, total: items.length,
      found: items.filter(function (i) { return i.hits > 0; }).map(function (i) { return i.name + (i.hits > 1 ? ' (×' + i.hits + ')' : ''); }),
      notFound: items.filter(function (i) { return i.hits === 0; }).map(function (i) { return i.name; }),
      phonesIgnored: (kind === 'cel' || kind === 'srv') ? items.filter(function (i) { return i.tel; }).length : 0
    };
  },

  /* Marcado inteligente: A) coincidencia local, B) candidatos para la IA */
  markPlan(text, scope) {
    const items = Macros.parseInput(text);
    if (!items.length) return { error: 'Escribe al menos un nombre.' };
    const members = [];
    Macros.scopeGroups(scope).forEach(function (g) {
      g.people.forEach(function (p) { if (p.nombre) members.push({ p: p, g: g, k: U.key(p.nombre), ex: false }); });
    });
    const exMembers = [];
    Macros.scopeExcluidos(scope).forEach(function (g) {
      g.people.forEach(function (p) { if (p.nombre) exMembers.push({ p: p, g: g, k: U.key(p.nombre), ex: true }); });
    });
    const active = members.slice();
    members.push.apply(members, exMembers);
    const used = {};
    const entries = items.map(function (it) {
      let hits = active.filter(function (m) { return m.k === it.key; });
      if (!hits.length) hits = exMembers.filter(function (m) { return m.k === it.key; }).slice(0, 1);
      const e = { it: it, status: 'none', targets: [], cands: [], score: 0, pick: '', ai: false };
      if (hits.length) { e.status = 'exact'; e.targets = hits.map(function (h) { return h.p.id; }); hits.forEach(function (h) { used[h.p.id] = true; }); }
      return e;
    });
    entries.forEach(function (e) {
      if (e.status !== 'none') return;
      const one = Matcher.tokens(e.it.name);
      if (one.length === 1) {
        const same = members.filter(function (m) { return !used[m.p.id] && Matcher.tokens(m.p.nombre).indexOf(one[0]) !== -1; });
        if (same.length === 1) { e.status = 'auto'; e.score = 0.9; e.targets = [same[0].p.id]; e.cands = [same[0]]; used[same[0].p.id] = true; return; }
      }
      const r = members.filter(function (m) { return !used[m.p.id]; }).map(function (m) {
        const s = Matcher.sim(e.it.name, m.p.nombre);
        return { m: m, score: s, rank: Math.max(s, Matcher.prefix(e.it.name, m.p.nombre) ? 0.6 : 0) };
      }).sort(function (x, y) { return (y.rank - x.rank) || ((x.m.ex ? 1 : 0) - (y.m.ex ? 1 : 0)); }).slice(0, 8);
      e.cands = r.map(function (x) { return x.m; });
      if (!r.length) { e.status = 'nomatch'; return; }
      const top = r[0], sec = r[1] ? r[1].score : 0;
      e.score = top.score;
      if (top.score >= Matcher.AUTO && (top.score - sec >= 0.04 || top.score >= 0.97)) {
        e.status = 'auto'; e.targets = [top.m.p.id]; used[top.m.p.id] = true;
      } else {
        e.status = 'pending';
        if (top.score >= Matcher.SUGGEST) e.pick = top.m.p.id;
      }
    });
    return { items: items, entries: entries, members: members, kind: null };
  },
  /* kind: 'celTel' | 'cel' | 'srv' | 'tel'. choose(i) devuelve el id elegido para una entrada pendiente */
  markApply(kind, entries, choose) {
    State.snapshot({ celTel: 'marcar célula y teléfono', cel: 'marcar célula', srv: 'marcar servicio', tel: 'actualizar teléfonos' }[kind]);
    let rows = 0, ignored = 0;
    const found = [], notFound = [], list = [], restored = [];
    entries.forEach(function (e, i) {
      let ids = [];
      if (e.status === 'exact' || e.status === 'auto') ids = e.targets;
      else if (e.status === 'pending') { const v = choose(i); if (v && v !== 'skip') ids = [v]; }
      let did = 0, label = '', shown = '';
      ids.forEach(function (id) {
        let f = State.findPerson(id);
        let back = null;
        if (!f) {
          const fe = Macros.findExcluded(id);
          if (!fe) return;
          back = Macros.restore(fe);
          f = { group: back.group, person: back.person };
        }
        const p = f.person;
        let changed = false;
        if (back) { Rules.syncFecha(p); rows++; restored.push(p.nombre + ' → ' + back.group.title); }
        if (kind === 'celTel' || kind === 'cel') { p.celula = 'SI'; changed = true; }
        if (kind === 'srv') { p.servicio = 'SI'; changed = true; }
        if ((kind === 'celTel' || kind === 'tel') && e.it.tel) { p.tel = Phone.format(e.it.tel).text; changed = true; }
        if (changed) { Rules.syncFecha(p); if (!back) rows++; }
        did++;
        if (!shown) shown = p.nombre;
        if (!label && U.key(p.nombre) !== e.it.key) label = ' → ' + p.nombre;
      });
      if (did) { found.push(e.it.name + label); list.push(shown + (e.it.tel ? ', ' + e.it.tel : '')); } else notFound.push(e.it.name);
      if ((kind === 'cel' || kind === 'srv') && e.it.tel) ignored++;
    });
    State.save();
    return { ok: true, rows: rows, total: entries.length, found: found, notFound: notFound, phonesIgnored: ignored, restored: restored, summary: list.join(', ') };
  },

  /* Fechas disponibles (con conteo) en un grupo */
  datesOf(g) {
    const m = {};
    g.people.forEach(function (p) { if (p.nombre && p.fecha) m[p.fecha] = (m[p.fecha] || 0) + 1; });
    return Object.keys(m).sort().reverse().map(function (k) { return { iso: k, n: m[k] }; });
  },
  exBlockFor(title) {
    const d = State.data;
    let b = d.excluidos.filter(function (g) { return U.key(g.title) === U.key(title); })[0];
    if (!b) { b = Model.group({ title: title, people: [] }); d.excluidos.push(b); }
    return b;
  },

  /* Exclusión automática: personas cuya fecha (doble inasistencia) cumple exactamente 28 días */
  AUTO_DAYS: 28,
  autoDate() {
    const t = U.today().split('-').map(Number);
    const d = new Date(Date.UTC(t[0], t[1] - 1, t[2] - Macros.AUTO_DAYS));
    return d.getUTCFullYear() + '-' + U.p2(d.getUTCMonth() + 1) + '-' + U.p2(d.getUTCDate());
  },
  autoPlan() {
    const iso = Macros.autoDate(), list = [];
    State.data.groups.forEach(function (g) {
      g.people.forEach(function (p) { if (p.nombre && p.fecha === iso) list.push({ g: g, p: p }); });
    });
    return { iso: iso, list: list };
  },
  autoExclude() {
    const plan = Macros.autoPlan();
    if (!plan.list.length) return { ok: true, count: 0, dup: 0, iso: plan.iso };
    State.snapshot('exclusión automática de 28 días');
    let dup = 0;
    const ids = {};
    plan.list.forEach(function (x) {
      const block = Macros.exBlockFor(x.g.title), k = U.key(x.p.nombre);
      const exists = block.people.some(function (e) { return U.key(e.nombre) === k && e.fecha === x.p.fecha; });
      if (exists) dup++;
      else block.people.push(Model.person({ nombre: x.p.nombre, celula: x.p.celula, servicio: x.p.servicio, estado: x.p.estado, fecha: x.p.fecha, tel: x.p.tel, nota: x.p.nota }));
      ids[x.p.id] = true;
    });
    State.data.groups.forEach(function (g) {
      const n = g.people.length;
      g.people = g.people.filter(function (p) { return !ids[p.id]; });
      if (g.people.length !== n) Macros.renumber(g);
    });
    State.data.excluidos.forEach(Macros.renumber);
    State.save();
    return { ok: true, count: plan.list.length, dup: dup, iso: plan.iso };
  },

  /* Añadir fecha: solo a quienes NO están en célula Y NO están en servicio y no tienen fecha (no sobrescribe) */
  addDatePlan() {
    const list = [];
    State.data.groups.forEach(function (g) {
      g.people.forEach(function (p) {
        if (p.nombre && Rules.isDoubleNo(p) && !p.fecha) list.push(p);
      });
    });
    return list;
  },
  addDates() {
    const list = Macros.addDatePlan();
    if (!list.length) return { ok: true, count: 0, iso: U.today() };
    State.snapshot('añadir fecha de falta');
    const iso = U.today();
    list.forEach(function (p) { p.fecha = iso; });
    State.save();
    return { ok: true, count: list.length, iso: iso };
  },

  /* ExcluirYOrganizarAsistencia */
  exclude(groupId, iso) {
    const g = State.group(groupId);
    if (!g) return { ok: false, error: 'Selecciona un grupo.' };
    if (!iso) return { ok: false, error: 'Indica la fecha a excluir.' };
    const moving = g.people.filter(function (p) { return p.nombre && p.fecha === iso; });
    if (!moving.length) return { ok: true, count: 0, group: g.title, iso: iso };
    State.snapshot('excluir ' + g.title + ' · ' + U.isoToEs(iso));
    const block = Macros.exBlockFor(g.title);
    moving.forEach(function (p) {
      block.people.push(Model.person({ nombre: p.nombre, celula: p.celula, servicio: p.servicio, estado: p.estado, fecha: p.fecha, tel: p.tel }));
    });
    const ids = {};
    moving.forEach(function (p) { ids[p.id] = true; });
    g.people = g.people.filter(function (p) { return !ids[p.id]; });
    Macros.renumber(g);
    Macros.renumber(block);
    State.save();
    return { ok: true, count: moving.length, group: g.title, iso: iso };
  },

  /* Busca el nombre entre registrados activos y excluidos: exacto (normalizado) o similitud alta */
  dupCheck(nombre) {
    const k = U.key(nombre);
    if (!k) return null;
    let best = null;
    const scan = function (groups, where) {
      groups.forEach(function (g) {
        g.people.forEach(function (p) {
          if (!p.nombre) return;
          const pk = U.key(p.nombre);
          const exact = pk === k;
          const sc = exact ? 1 : (Math.abs(pk.length - k.length) <= 6 ? Matcher.sim(nombre, p.nombre) : 0);
          if ((exact || sc >= Matcher.AUTO) && (!best || sc > best.score || (sc === best.score && where === 'activo' && best.where !== 'activo'))) {
            best = { exact: exact, score: sc, where: where, name: p.nombre, group: g.title };
          }
        });
      });
    };
    scan(State.data.groups, 'activo');
    scan(State.data.excluidos, 'excluido');
    return best;
  },
  dupText(dc) {
    return (dc.exact ? 'Ya existe' : 'Coincidencia probable (' + Math.round(dc.score * 100) + '%) con') + ' «' + dc.name + '» en ' +
      (dc.where === 'excluido' ? 'Excluidos' : 'registrados activos') + ' · ' + dc.group + '.';
  },
  /* Duplicados dentro de Excluidos (por grupo): conserva el registro más reciente */
  exDupPlan() {
    const out = [];
    State.data.excluidos.forEach(function (b) {
      const list = b.people.filter(function (p) { return p.nombre; }).slice().sort(function (x, y) { return String(y.fecha || '').localeCompare(String(x.fecha || '')); });
      const keep = [];
      list.forEach(function (p) {
        const k = U.key(p.nombre);
        let hit = null;
        for (let i = 0; i < keep.length && !hit; i++) {
          const kk = keep[i].k;
          if (kk === k || (Math.abs(kk.length - k.length) <= 3 && kk.charAt(0) === k.charAt(0) && Matcher.sim(keep[i].p.nombre, p.nombre) >= 0.92)) hit = keep[i];
        }
        if (hit) out.push({ block: b, keep: hit.p, dup: p, exact: hit.k === k });
        else keep.push({ k: k, p: p });
      });
    });
    return out;
  },
  exDupApply(plan) {
    if (!plan.length) return 0;
    State.snapshot('eliminar duplicados de Excluidos');
    const ids = {};
    plan.forEach(function (x) {
      ids[x.dup.id] = true;
      if (!x.keep.tel && x.dup.tel) x.keep.tel = x.dup.tel;
    });
    State.data.excluidos.forEach(function (b) {
      const n = b.people.length;
      b.people = b.people.filter(function (p) { return !ids[p.id]; });
      if (b.people.length !== n) Macros.renumber(b);
    });
    State.save();
    return plan.length;
  },

  addPerson(groupId, o) {
    const g = State.group(groupId);
    if (!g) return { ok: false, error: 'Grupo no válido.' };
    if (!U.clean(o.nombre)) return { ok: false, error: 'El nombre es obligatorio.' };
    const dc = Macros.dupCheck(o.nombre);
    if (dc && (dc.exact || o.force !== U.key(o.nombre))) return { ok: false, dup: dc, error: Macros.dupText(dc) };
    State.snapshot('agregar persona');
    const p = Model.person(o);
    Rules.syncFecha(p);
    g.people.push(p);
    Macros.renumber(g);
    State.save();
    return { ok: true, person: p };
  },
  removePerson(pid) {
    const f = State.findPerson(pid);
    if (!f) return false;
    State.snapshot('eliminar a ' + f.person.nombre);
    f.group.people.splice(f.index, 1);
    Macros.renumber(f.group);
    State.save();
    return true;
  },
  /* Lista de quienes asistieron a célula y servicio (columna I del libro) */
  bothList(g) {
    return g.people.filter(Rules.isDoubleSi).map(function (p) { return p.nombre; });
  }
};

/* --------------------------------------------------------------------------
   Exporter · genera un .xlsx con la misma disposición del reporte original
   (títulos combinados A:E, bloques de totales con fórmulas, hoja Excluidos)
   -------------------------------------------------------------------------- */
const Exporter = {
  col: ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I'],
  build() {
    const d = State.data;
    const ws = {};
    const merges = [];
    const S = function (a, v) { ws[a] = { t: 's', v: String(v == null ? '' : v) }; };
    const N = function (a, v, f, z) { const o = { t: 'n', v: v }; if (f) o.f = f; if (z) o.z = z; ws[a] = o; };
    const M = function (r1, c1, r2, c2) { merges.push({ s: { r: r1 - 1, c: c1 }, e: { r: r2 - 1, c: c2 } }); };
    const C = Exporter.col;

    // Disposición de bloques
    let r = 21;
    const lay = [];
    d.groups.forEach(function (g) {
      const n = g.people.length, t = r, a = t + 2, b = Math.max(a, t + 1 + n), s = t + 3 + n;
      lay.push({ g: g, n: n, t: t, a: a, b: b, s: s });
      r = s + 12;
    });
    const endRow = r;

    // Encabezado
    S('A1', d.meta.titulo || 'REPORTE DE ASISTENCIA GENERAL'); M(1, 0, 1, 6);
    S('A2', d.meta.periodo || ''); M(2, 0, 2, 6);
    S('A3', 'Tema impartido en el Servicio:'); M(3, 0, 4, 1);
    S('C3', d.meta.tema || ''); M(3, 2, 4, 6);

    const G = Calc.global(d, 'corregido');
    const sumRef = function (off) { return lay.length ? lay.map(function (l) { return 'C' + (l.s + off); }).join('+') : '0'; };
    const spans = function (colL) { return lay.map(function (l) { return colL + l.a + ':' + colL + l.b; }); };
    const tot = [
      [5, 'TOTAL ASISTENCIA A CÉLULAS EN GENERAL', G.celSI, 0, 'Promedio asistencia a CELulas (%)'],
      [6, 'TOTAL INASISTENCIA A CÉLULAS EN GENERAL', G.celNO, 1, 'Promedio Inasistencia CELulas (%)'],
      [8, 'TOTAL ASISTENCIA A SERVICIO EN GENERAL', G.srvSI, 3, 'Promedio asistencia a Servicio (%)'],
      [9, 'TOTAL INASISTENCIA A SERVICIO EN GENERAL', G.srvNO, 4, 'Promedio Inasistencia a Servicio (%)']
    ];
    tot.forEach(function (x) {
      S('A' + x[0], x[1]); M(x[0], 0, x[0], 1);
      N('C' + x[0], x[2], sumRef(x[3])); M(x[0], 2, x[0], 3);
      S('E' + x[0], 'Personas');
      N('F' + x[0], U.pct(x[2], G.registrados), 'IFERROR(C' + x[0] + '/C19*100,0)');
      S('G' + x[0], x[4]);
    });
    [[11, 'TOTAL ASISTENCIA A CÉLULA Y SERVICIO TOTAL', G.ambosSI, 6, 'Promedio asistente '],
     [13, 'TOTAL INASISTENCIA A CÉLULA Y SERVICIO  TOTAL', G.ambosNO, 8, 'Promedio Inasistente ']].forEach(function (x) {
      S('A' + x[0], x[1]); M(x[0], 0, x[0] + 1, 1);
      N('C' + x[0], x[2], sumRef(x[3])); M(x[0], 2, x[0] + 1, 2);
      S('D' + x[0], 'Personas'); M(x[0], 3, x[0] + 1, 3);
      N('E' + x[0], U.pct(x[2], G.registrados), 'IFERROR(C' + x[0] + '/C19*100,0)'); M(x[0], 4, x[0] + 1, 4);
      S('F' + x[0], x[4]); M(x[0], 5, x[0] + 1, 6);
    });
    const firstRow = 23, lastRow = Math.max(endRow, 24);
    S('A16', 'TOTAL NUEVOS POR CÉLULA'); M(16, 0, 16, 1);
    N('C16', G.nuevosCel, 'COUNTIF(E' + firstRow + ':E' + lastRow + ',"NUEVO")'); M(16, 2, 16, 3);
    S('E16', 'Personas'); N('F16', U.pct(G.nuevosCel, G.registrados), 'IFERROR(C16/C19*100,0)'); S('G16', 'Promedio de nuevos p/ célula');
    S('A17', 'TOTAL NUEVOS POR SERVICIO'); M(17, 0, 17, 1);
    N('C17', G.nuevosSrv, 'COUNTIF(C' + firstRow + ':C' + lastRow + ',"NUEVO")'); M(17, 2, 17, 3);
    S('E17', 'Personas'); N('F17', U.pct(G.nuevosSrv, G.registrados), 'IFERROR(C17/C19*100,0)'); S('G17', 'Promedio de nuevos p/ servicio');
    S('A19', 'TOTAL PERSONAS REGISTRADAS'); M(19, 0, 19, 1);
    N('C19', G.registrados, lay.length ? lay.map(function (l) { return 'COUNTA(B' + l.a + ':B' + l.b + ')'; }).join('+') : '0'); M(19, 2, 19, 3);
    S('E19', 'Personas');

    // Bloques de grupos
    lay.forEach(function (l) {
      const g = l.g, st = Calc.group(g, 0, 'corregido');
      S('A' + l.t, g.title); M(l.t, 0, l.t, 4);
      ['N°', 'Nombre', 'Célula', 'Servicio', 'Estado', 'Fecha', 'N°Telefónico'].forEach(function (h, i) { S(C[i] + (l.t + 1), h); });
      g.people.forEach(function (p, i) {
        const row = l.a + i;
        N('A' + row, i + 1);
        S('B' + row, p.nombre);
        if (p.celula) S('C' + row, p.celula);
        if (p.servicio) S('D' + row, p.servicio);
        if (p.estado) S('E' + row, p.estado);
        const ser = U.isoToSerial(p.fecha);
        if (ser != null) N('F' + row, ser, null, 'dd/mm/yyyy');
        if (p.tel) {
          S('G' + row, p.tel);
          const ph = Phone.format(p.tel);
          if (ph.href) ws['G' + row].l = { Target: ph.href, Tooltip: 'Abrir WhatsApp' };
        }
      });
      const rc = 'C' + l.a + ':C' + l.b, rs = 'D' + l.a + ':D' + l.b, den = 'COUNTA(B' + l.a + ':B' + l.b + ')';
      const line = function (off, label, val, f, pctVal, lab2, tall) {
        const row = l.s + off;
        S('A' + row, label); M(row, 0, row + (tall ? 1 : 0), 1);
        N('C' + row, val, f); S('D' + row, 'Personas');
        N('E' + row, pctVal, 'IFERROR(C' + row + '/' + den + '*100,0)'); S('F' + row, lab2);
        if (tall) { M(row, 2, row + 1, 2); M(row, 3, row + 1, 3); M(row, 4, row + 1, 4); M(row, 5, row + 1, 5); }
      };
      line(0, 'TOTAL ASISTENCIAS A CÉLULAS ', st.celSI, 'COUNTIF(' + rc + ',"SI")', st.p.celSI, 'Promedio asistente CELulas (%)');
      line(1, 'TOTAL INASISTENCIAS A CÉLULAS ', st.celNO, 'COUNTIF(' + rc + ',"NO")', st.p.celNO, 'Promedio Inasistente CELulas (%)');
      line(3, 'TOTAL ASISTENCIAS A SERVICIO ', st.srvSI, 'COUNTIF(' + rs + ',"SI")', st.p.srvSI, 'Promedio asistente servicio (%)');
      line(4, 'TOTAL INASISTENCIAS A SERVICIO ', st.srvNO, 'COUNTIF(' + rs + ',"NO")', st.p.srvNO, 'Promedio Inasistente servicio (%)');
      line(6, 'TOTAL ASISTENCIA A CÉLULA Y SERVICIO', st.ambosSI, 'COUNTIFS(' + rc + ',"SI",' + rs + ',"SI")', st.p.ambosSI, 'Promedio asistente ', true);
      line(8, 'TOTAL INASISTENCIA A CÉLULA Y SERVICIO', st.ambosNO, 'COUNTIFS(' + rc + ',"NO",' + rs + ',"NO")', st.p.ambosNO, 'Promedio Inasistente ', true);
      // Columna I: lista de quienes asistieron a célula y servicio (equivale al FILTER original)
      S('I' + l.t, g.title);
      Macros.bothList(g).forEach(function (nm, i) { S('I' + (l.a + i), nm); });
    });

    ws['!ref'] = 'A1:I' + Math.max(endRow, 24);
    ws['!merges'] = merges;
    ws['!cols'] = [{ wch: 6 }, { wch: 34 }, { wch: 10 }, { wch: 10 }, { wch: 13 }, { wch: 12 }, { wch: 17 }, { wch: 3 }, { wch: 34 }];

    // Hoja Excluidos
    const ex = {};
    let er = 1, first = true;
    const lastCells = [];
    d.excluidos.forEach(function (g) {
      if (!g.people.length) return;
      if (!first) er += 2;
      first = false;
      ex['A' + er] = { t: 's', v: g.title };
      er++;
      g.people.forEach(function (p, i) {
        ex['A' + er] = { t: 'n', v: i + 1 };
        ex['B' + er] = { t: 's', v: p.nombre };
        if (p.celula) ex['C' + er] = { t: 's', v: p.celula };
        if (p.servicio) ex['D' + er] = { t: 's', v: p.servicio };
        if (p.estado) ex['E' + er] = { t: 's', v: p.estado };
        const ser = U.isoToSerial(p.fecha);
        if (ser != null) ex['F' + er] = { t: 'n', v: ser, z: 'dd/mm/yyyy' };
        if (p.tel) ex['G' + er] = { t: 's', v: p.tel };
        if (p.nota) ex['H' + er] = { t: 's', v: p.nota };
        if (i === g.people.length - 1) lastCells.push('A' + er);
        er++;
      });
    });
    er += 1;
    const totalEx = d.excluidos.reduce(function (a, g) { return a + g.people.length; }, 0);
    ex['A' + er] = { t: 'n', v: totalEx };
    if (lastCells.length) ex['A' + er].f = lastCells.join('+');
    ex['!ref'] = 'A1:H' + er;
    ex['!cols'] = [{ wch: 6 }, { wch: 34 }, { wch: 10 }, { wch: 10 }, { wch: 12 }, { wch: 12 }, { wch: 17 }, { wch: 28 }];

    // Hoja de listas
    const li = {};
    li.A1 = { t: 's', v: 'Lista despegable' }; li.D1 = { t: 's', v: 'Estados' };
    d.listas.asistencia.forEach(function (v, i) { li['A' + (i + 2)] = { t: 's', v: v }; });
    d.listas.estados.forEach(function (v, i) { li['D' + (i + 2)] = { t: 's', v: v }; });
    li['!ref'] = 'A1:D' + (Math.max(d.listas.asistencia.length, d.listas.estados.length) + 1);

    const wb = XLSX.utils.book_new();
    const mainName = U.sheetSafe(d.meta.periodo || 'Reporte');
    XLSX.utils.book_append_sheet(wb, ws, mainName);
    XLSX.utils.book_append_sheet(wb, li, mainName === 'Hoja2' ? 'Listas' : 'Hoja2');
    XLSX.utils.book_append_sheet(wb, ex, mainName === 'Excluidos' ? 'Excluidos 2' : 'Excluidos');
    wb.Workbook = { Sheets: [{ Hidden: 0 }, { Hidden: 1 }, { Hidden: 0 }] };
    return wb;
  },
  fileName() {
    return U.fileSafe('REPORTE DE ASISTENCIA GENERAL ' + (State.data.meta.periodo || U.today())) + '.xlsx';
  },
  toArray() {
    const wb = Exporter.build();
    return XLSX.write(wb, { bookType: 'xlsx', type: 'array', compression: true });
  },
  download(name, blob) {
    const a = document.createElement('a');
    const url = URL.createObjectURL(blob);
    a.href = url; a.download = name;
    document.body.appendChild(a);
    a.click();
    setTimeout(function () { URL.revokeObjectURL(url); a.remove(); }, 1500);
  },
  exportXlsx() {
    const arr = Exporter.toArray();
    const blob = new Blob([arr], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    Exporter.download(Exporter.fileName(), blob);
    return Exporter.fileName();
  },
  exportJson() {
    const blob = new Blob([JSON.stringify({ app: 'reporte-asistencia', version: 1, data: State.data }, null, 1)], { type: 'application/json' });
    const name = U.fileSafe('respaldo asistencia ' + (State.data.meta.periodo || U.today())) + '.json';
    Exporter.download(name, blob);
    return name;
  },
  toBase64(arr) {
    const bytes = new Uint8Array(arr);
    let bin = '';
    const CH = 0x8000;
    for (let i = 0; i < bytes.length; i += CH) bin += String.fromCharCode.apply(null, bytes.subarray(i, i + CH));
    return btoa(bin);
  }
};

/* --------------------------------------------------------------------------
   GitHub · equivalente de la macro SubirYAvisar (sin notificación Telegram).
   El token se pide al usuario y NO se guarda en ningún lugar.
   -------------------------------------------------------------------------- */
const GitHub = {
  upload(o) {
    const folder = String(o.folder || '').split('/').filter(Boolean).map(encodeURIComponent).join('/');
    const url = 'https://api.github.com/repos/' + encodeURIComponent(o.owner) + '/' + encodeURIComponent(o.repo) +
      '/contents/' + (folder ? folder + '/' : '') + encodeURIComponent(o.fileName);
    const headers = { 'Authorization': 'token ' + o.token, 'Accept': 'application/vnd.github.v3+json' };
    const content = Exporter.toBase64(Exporter.toArray());
    return fetch(url, { method: 'GET', headers: headers }).then(function (r) {
      if (r.status === 200) return r.json().then(function (j) { return j.sha || ''; });
      if (r.status === 404) return '';
      return r.text().then(function (t) { throw new Error('GitHub respondió ' + r.status + ': ' + t.slice(0, 200)); });
    }).then(function (sha) {
      const body = { message: 'Subida automática por ' + (o.operator || 'Desconocido'), content: content };
      if (sha) body.sha = sha;
      return fetch(url, { method: 'PUT', headers: { 'Authorization': headers.Authorization, 'Accept': headers.Accept, 'Content-Type': 'application/json' }, body: JSON.stringify(body) });
    }).then(function (r) {
      if (r.status === 200 || r.status === 201) return { ok: true, status: r.status };
      return r.text().then(function (t) { throw new Error('Error ' + r.status + ': ' + t.slice(0, 200)); });
    });
  }
};

/* --------------------------------------------------------------------------
   Toast / Modal / Clipboard
   -------------------------------------------------------------------------- */
const Toast = {
  show(msg, opts) {
    opts = opts || {};
    const root = document.getElementById('toast-root');
    if (!root) return;
    const el = document.createElement('div');
    el.className = 'toast ' + (opts.tone || '');
    el.setAttribute('role', 'status');
    el.innerHTML = '<span>' + U.esc(msg) + '</span>' +
      (opts.undo ? '<button type="button" class="toast-btn" data-act="undo">Deshacer</button>' : '');
    root.appendChild(el);
    while (root.children.length > 4) root.removeChild(root.firstChild);
    setTimeout(function () { el.classList.add('out'); }, opts.ms || 5200);
    setTimeout(function () { if (el.parentNode) el.parentNode.removeChild(el); }, (opts.ms || 5200) + 400);
  }
};

const Clip = {
  copy(text) {
    const fallback = function () {
      const ta = document.createElement('textarea');
      ta.value = text; ta.setAttribute('readonly', '');
      ta.style.position = 'fixed'; ta.style.opacity = '0';
      document.body.appendChild(ta); ta.select();
      let ok = false;
      try { ok = document.execCommand('copy'); } catch (e) { ok = false; }
      document.body.removeChild(ta);
      return ok;
    };
    if (navigator.clipboard && navigator.clipboard.writeText) {
      return navigator.clipboard.writeText(text).then(function () { return true; }, function () { return fallback(); });
    }
    return Promise.resolve(fallback());
  }
};

const Modal = {
  last: null,
  open(opts) {
    Modal.close(true);
    const root = document.getElementById('modal-root');
    Modal.last = document.activeElement;
    root.innerHTML =
      '<div class="modal-backdrop" data-act="modal-backdrop">' +
      '<div class="modal ' + (opts.wide ? 'wide' : '') + '" role="dialog" aria-modal="true" aria-labelledby="modal-title">' +
      '<div class="modal-head"><h2 id="modal-title">' + U.esc(opts.title) + '</h2>' +
      '<button type="button" class="icon-btn" data-act="modal-close" aria-label="Cerrar">✕</button></div>' +
      '<div class="modal-body">' + opts.body + '</div></div></div>';
    document.body.classList.add('modal-open');
    const first = root.querySelector('[autofocus], input:not([type=hidden]):not([type=radio]), textarea, select, button.btn.primary');
    if (first) setTimeout(function () { try { first.focus(); } catch (e) { /* noop */ } }, 30);
  },
  close(silent) {
    const root = document.getElementById('modal-root');
    if (root) root.innerHTML = '';
    document.body.classList.remove('modal-open');
    if (!silent && Modal.last && Modal.last.focus) { try { Modal.last.focus(); } catch (e) { /* noop */ } }
    Modal.last = null;
  },
  isOpen() { return !!document.querySelector('#modal-root .modal'); }
};

/* --------------------------------------------------------------------------
   UI · vistas
   -------------------------------------------------------------------------- */
const TABS = [
  { id: 'resumen', label: 'Resumen' },
  { id: 'grupos', label: 'Grupos y asistencia' },
  { id: 'excluidos', label: 'Excluidos' },
  { id: 'auditoria', label: 'Auditoría y macros' },
  { id: 'auxiliares', label: 'Listas y datos' }
];

const TOOLS = [
  { id: 'celTel', title: 'Marcar célula + teléfono', macro: 'MarcarCelulaYTelefono · botón “ASIS.CÉLULA”', desc: 'Marca “SI” en Célula a las personas indicadas y, si escribes un número después del nombre, lo guarda como teléfono.' },
  { id: 'srv', title: 'Marcar asistencia a servicio', macro: 'MarcarAsistenciaServicio · botón “ASIS.SERVICIO”', desc: 'Marca “SI” en Servicio a las personas cuyos nombres pegues, separados por comas.' },
  { id: 'cel', title: 'Marcar solo célula', macro: 'MarcarCelula (Módulo1)', desc: 'Marca “SI” en Célula sin tocar teléfonos.' },
  { id: 'tel', title: 'Actualizar solo teléfono', macro: 'ActualizarSoloTelefono · botón “MARCAR TELEFONO”', desc: 'Asigna teléfonos sin marcar asistencia: “Nombre, 0424…”. El formato +58 y el enlace de WhatsApp se generan solos.' },
  { id: 'impCel', title: 'IMPORTE MASIVO CELULA', macro: 'Todos los grupos · Célula = Sí', desc: 'Pega una lista de nombres: se marca “SI” en Célula a toda coincidencia en todos los grupos.' },
  { id: 'impSrv', title: 'IMPORTE MASIVO SERVICIO', macro: 'Todos los grupos · Servicio = Sí', desc: 'Pega una lista de nombres: se marca “SI” en Servicio a toda coincidencia en todos los grupos.' },
  { id: 'exclude', title: 'Excluir y organizar por fecha', macro: 'ExcluirYOrganizarAsistencia · botón “EXCLUIR”', desc: 'Mueve a la hoja Excluidos las faltas de un grupo con la fecha elegida y renumera la lista.' },
  { id: 'github', title: 'Enviar a GitHub', macro: 'SubirYAvisar · botón “ENVIAR A GITHUB”', desc: 'Sube el reporte (.xlsx) al repositorio del dashboard mediante la API de GitHub.' },
  { id: 'otros', title: 'Otros', macro: 'Hoja2 · listas desplegables y datos', desc: 'Listas desplegables, respaldo, exportación a Excel y restablecimiento de datos.' },
  { id: 'dashboard', title: 'Abrir dashboard web', macro: 'AbrirDashboardWeb · botón “CARGAR DASHBOARD”', desc: 'Guarda el estado local y abre el dashboard publicado.' }
];

/* --------------------------------------------------------------------------
   Print · informe PDF (Resumen + cada grupo). Se imprime con "Guardar como PDF".
   -------------------------------------------------------------------------- */
const LOGO = (document.querySelector('.logo-img') || {}).src || '';
const Print = {
  prevTheme: null,
  exCount(title) {
    const k = U.key(title);
    return State.data.excluidos.reduce(function (a, b) { return a + (U.key(b.title) === k ? b.people.length : 0); }, 0);
  },
  table(g, withGroup) {
    const where = g.where || {};
    let h = '<table class="pr-tbl"><thead><tr><th class="n">N°</th><th>Nombre</th>' + (withGroup ? '<th>Grupo</th>' : '') + '<th>Célula</th><th>Servicio</th><th>Estado</th><th>Fecha</th><th>Teléfono</th></tr></thead><tbody>';
    g.people.forEach(function (p, i) {
      h += '<tr><td class="n">' + (i + 1) + '</td><td>' + U.esc(p.nombre) + '</td>' + (withGroup ? '<td>' + U.esc(where[p.id] || '') + '</td>' : '') +
        '<td class="a ' + UI.attClass(p.celula) + '">' + U.esc(U.label(p.celula)) + '</td><td class="a ' + UI.attClass(p.servicio) + '">' + U.esc(U.label(p.servicio)) + '</td>' +
        '<td>' + U.esc(U.label(p.estado)) + '</td><td>' + U.esc(U.isoToEs(p.fecha) || '') + '</td><td>' + U.esc(p.tel || '') + '</td></tr>';
    });
    return h + '</tbody></table>';
  },
  build() {
    const d = State.data, now = new Date();
    const stamp = now.toLocaleDateString('es') + ' ' + now.toLocaleTimeString('es', { hour: '2-digit', minute: '2-digit' });
    const head = function (title, sub) {
      return '<header class="pr-head"><div style="display:flex;align-items:center"><img class="pr-logo" src="' + LOGO + '" alt=""><div><div class="pr-t">' + U.esc(d.meta.titulo) + '</div><div class="pr-s">' + U.esc(d.meta.periodo || '') + '</div></div></div><div class="pr-r">Generado ' + stamp + '</div></header>' +
        '<h2 class="pr-h">' + U.esc(title) + '</h2>' + (sub ? '<p class="pr-sub">' + sub + '</p>' : '');
    };
    const rg = State.resumenGroup();
    const exTotal = d.excluidos.reduce(function (a, b) { return a + b.people.length; }, 0);
    let h = '<section class="pr-page">' + head('Resumen', 'Consolidado de ' + d.groups.length + ' grupos ministeriales · ' + U.fmtInt(rg.people.length) + ' personas registradas · ' + U.fmtInt(exTotal) + ' excluidos') +
      '<div class="stats pr-kpis">' + UI.statsHtml(rg) + '</div>' +
      '<h3 class="pr-h3">Desglose por grupo</h3><table class="pr-tbl pr-sum"><thead><tr><th>Grupo</th><th class="r">Registrados</th><th class="r">Célula Sí</th><th class="r">Célula No</th><th class="r">Servicio Sí</th><th class="r">Servicio No</th><th class="r">Ambos</th><th class="r">% Célula</th><th class="r">% Servicio</th><th class="r">Excluidos</th></tr></thead><tbody>';
    d.groups.forEach(function (g) {
      const k = Calc.kpis(g);
      h += '<tr><td>' + U.esc(g.title) + '</td><td class="r">' + U.fmtInt(k.total) + '</td><td class="r">' + k.celSI + '</td><td class="r">' + k.celNO + '</td><td class="r">' + k.srvSI + '</td><td class="r">' + k.srvNO + '</td><td class="r">' + k.ambosSI + '</td><td class="r">' + U.fmtPct(k.pCel) + '</td><td class="r">' + U.fmtPct(k.pSrv) + '</td><td class="r">' + U.fmtInt(Print.exCount(g.title)) + '</td></tr>';
    });
    const K = Calc.kpis(rg);
    h += '<tr class="tot"><td>Total</td><td class="r">' + U.fmtInt(K.total) + '</td><td class="r">' + K.celSI + '</td><td class="r">' + K.celNO + '</td><td class="r">' + K.srvSI + '</td><td class="r">' + K.srvNO + '</td><td class="r">' + K.ambosSI + '</td><td class="r">' + U.fmtPct(K.pCel) + '</td><td class="r">' + U.fmtPct(K.pSrv) + '</td><td class="r">' + U.fmtInt(exTotal) + '</td></tr></tbody></table></section>';
    d.groups.forEach(function (g) {
      h += '<section class="pr-page">' + head(g.title, U.fmtInt(g.people.length) + ' personas registradas · <b>Excluidos: ' + U.fmtInt(Print.exCount(g.title)) + '</b>') +
        '<div class="stats pr-kpis">' + UI.statsHtml(g) + '</div>' + Print.table(g, false) + '</section>';
    });
    return h;
  },
  prepare() {
    const root = document.getElementById('print-root');
    if (!root) return;
    root.innerHTML = Print.build();
    const el = document.documentElement;
    if (Print.prevTheme === null) Print.prevTheme = el.getAttribute('data-theme') || '';
    const theme = State.ui.theme === 'light' ? 'light' : 'dark';
    el.setAttribute('data-theme', theme);
    let st = document.getElementById('print-page-style');
    if (!st) { st = document.createElement('style'); st.id = 'print-page-style'; document.head.appendChild(st); }
    st.textContent = '@page { background: ' + (theme === 'light' ? '#f4f3ee' : '#0b0a10') + '; }';
    document.body.classList.add('is-printing');
  },
  cleanup() {
    const root = document.getElementById('print-root');
    if (root) root.innerHTML = '';
    document.body.classList.remove('is-printing');
    if (Print.prevTheme !== null) {
      if (Print.prevTheme) document.documentElement.setAttribute('data-theme', Print.prevTheme); else document.documentElement.removeAttribute('data-theme');
      Print.prevTheme = null;
    }
  },
  run() {
    if (!State.data.groups.length) { Toast.show('No hay grupos para exportar.', { tone: 'bad' }); return; }
    Modal.close(true);
    try { Print.prepare(); window.print(); }
    catch (err) { Print.cleanup(); Toast.show('No se pudo abrir la impresión: ' + (err && err.message ? err.message : err), { tone: 'bad' }); }
  },
  init() {
    window.addEventListener('beforeprint', function () { try { Print.prepare(); } catch (e) { /* sin bloqueo */ } });
    window.addEventListener('afterprint', function () { Print.cleanup(); });
  }
};

const UI = {
  /* ---------- helpers de presentación ---------- */
  clamp(v) { return Math.max(0, Math.min(100, isFinite(v) ? v : 0)); },
  mode() { return State.ui.calcMode; },
  attClass(v) {
    const u = U.att(v);
    return u === 'SI' ? 'att-si' : (u === 'NO' ? 'att-no' : (u === 'NUEVO' ? 'att-nuevo' : 'att-empty'));
  },
  attSelect(p, field) {
    const list = State.data.listas.asistencia.slice();
    const cur = U.att(p[field]);
    if (cur && list.indexOf(cur) === -1) list.push(cur);
    let h = '<select class="att ' + UI.attClass(cur) + '" data-edit="persona" data-pid="' + p.id + '" data-field="' + field + '" aria-label="' + (field === 'celula' ? 'Célula' : 'Servicio') + ' de ' + U.esc(p.nombre) + '">';
    h += '<option value=""' + (cur === '' ? ' selected' : '') + '>—</option>';
    list.forEach(function (o) { h += '<option value="' + U.esc(o) + '"' + (o === cur ? ' selected' : '') + '>' + U.esc(U.label(o)) + '</option>'; });
    return h + '</select>';
  },
  estadoSelect(p) {
    const list = State.data.listas.estados.slice();
    const cur = U.up(p.estado);
    if (cur && list.indexOf(cur) === -1) list.push(cur);
    let h = '<select class="est" data-edit="persona" data-pid="' + p.id + '" data-field="estado" aria-label="Estado de ' + U.esc(p.nombre) + '">';
    h += '<option value=""' + (cur === '' ? ' selected' : '') + '>—</option>';
    list.forEach(function (o) { h += '<option value="' + U.esc(o) + '"' + (o === cur ? ' selected' : '') + '>' + U.esc(U.label(o)) + '</option>'; });
    return h + '</select>';
  },
  groupOptions(selected, withAll, allLabel) {
    let h = withAll ? '<option value="all"' + (selected === 'all' ? ' selected' : '') + '>' + U.esc(allLabel || 'Todos los grupos') + '</option>' : '';
    State.data.groups.forEach(function (g) {
      h += '<option value="' + g.id + '"' + (g.id === selected ? ' selected' : '') + '>' + U.esc(g.title) + '</option>';
    });
    return h;
  },

  /* ---------- fila de persona ---------- */
  rowHtml(p, idx, gname) {
    const dn = Rules.isDoubleNo(p), ds = Rules.isDoubleSi(p);
    const ph = Phone.format(p.tel);
    return '<tr data-pid="' + p.id + '" class="' + (dn ? 'row-dno' : (ds ? 'row-dsi' : '')) + '">' +
      '<td data-label="N°" class="c-num">' + (idx + 1) + '</td>' +
      '<td data-label="Nombre" class="c-name"><input class="cell-input" type="text" data-edit="persona" data-pid="' + p.id + '" data-field="nombre" value="' + U.esc(p.nombre) + '" aria-label="Nombre"></td>' +
      (gname != null ? '<td data-label="Grupo" class="c-grp">' + U.esc(gname) + '</td>' : '') +
      '<td data-label="Célula">' + UI.attSelect(p, 'celula') + '</td>' +
      '<td data-label="Servicio">' + UI.attSelect(p, 'servicio') + '</td>' +
      '<td data-label="Estado">' + UI.estadoSelect(p) + '</td>' +
      '<td data-label="Fecha" class="c-date"><input class="cell-input date" type="date" data-edit="persona" data-pid="' + p.id + '" data-field="fecha" value="' + U.esc(p.fecha) + '"' + (dn ? '' : ' disabled') + ' aria-label="Fecha de doble inasistencia" title="' + (dn ? 'Fecha de la doble inasistencia' : 'Se registra sola cuando Célula y Servicio son “NO”') + '"></td>' +
      '<td data-label="Teléfono" class="c-tel"><span class="tel-wrap"><input class="cell-input" type="text" inputmode="tel" data-edit="persona" data-pid="' + p.id + '" data-field="tel" value="' + U.esc(p.tel) + '" placeholder="+58…" aria-label="Teléfono">' +
      (ph.href ? '<a class="wa" href="' + U.esc(ph.href) + '" target="_blank" rel="noopener noreferrer" title="Abrir WhatsApp" aria-label="Abrir WhatsApp de ' + U.esc(p.nombre) + '">WA</a>' : '') + '</span></td>' +
      '<td data-label="" class="c-act"><button type="button" class="icon-btn danger" data-act="del-person" data-pid="' + p.id + '" aria-label="Eliminar a ' + U.esc(p.nombre) + '" title="Eliminar">🗑</button></td>' +
      '</tr>';
  },
  filteredRows(g) {
    const u = State.ui, q = U.key(u.gSearch);
    let rows = g.people.map(function (p, i) { return { p: p, i: i }; }).filter(function (x) {
      const p = x.p;
      if (q && U.key(p.nombre).indexOf(q) === -1 && String(p.tel).replace(/\D/g, '').indexOf(q.replace(/\D/g, '') || '\u0000') === -1) return false;
      if (u.gEstado && U.up(p.estado) !== u.gEstado) return false;
      if (u.gCel && U.att(p.celula) !== u.gCel) return false;
      if (u.gSrv && U.att(p.servicio) !== u.gSrv) return false;
      if (u.gDouble && !Rules.isDoubleNo(p)) return false;
      return true;
    });
    if (u.gSort === 'nombre') rows.sort(function (a, b) { return U.key(a.p.nombre).localeCompare(U.key(b.p.nombre), 'es'); });
    else if (u.gSort === 'estado') rows.sort(function (a, b) { return U.up(a.p.estado).localeCompare(U.up(b.p.estado), 'es') || (a.i - b.i); });
    return rows;
  },
  tbodyHtml(g) {
    const rows = UI.filteredRows(g);
    if (!rows.length) return '<tr class="empty-row"><td colspan="9">No hay personas que coincidan con los filtros.</td></tr>';
    return rows.map(function (x) { return UI.rowHtml(x.p, x.i, g.virtual ? g.where[x.p.id] : null); }).join('');
  },

  /* ---------- Resumen ---------- */
  kpiPair(o) {
    return '<article class="card kpi ' + o.cls + '">' +
      '<header><h3>' + o.title + '</h3><span class="ref">' + o.ref + '</span></header>' +
      '<div class="kpi-main"><span class="kpi-num">' + U.fmtInt(o.si) + '</span><span class="kpi-unit">personas asistieron</span><span class="chip ok">' + U.fmtPct(o.pSi) + '</span></div>' +
      '<div class="bar" role="img" aria-label="' + U.fmtPct(o.pSi) + ' asistencia, ' + U.fmtPct(o.pNo) + ' inasistencia"><span class="b-ok" style="width:' + UI.clamp(o.pSi) + '%"></span><span class="b-bad" style="width:' + UI.clamp(o.pNo) + '%"></span></div>' +
      '<footer><span><i class="dot bad"></i>Inasistencia <b>' + U.fmtInt(o.no) + '</b> · ' + U.fmtPct(o.pNo) + '</span></footer></article>';
  },
  kpiSingle(o) {
    return '<article class="card kpi single ' + o.cls + '"><header><h3>' + o.title + '</h3><span class="ref">' + o.ref + '</span></header>' +
      '<div class="kpi-main"><span class="kpi-num">' + U.fmtInt(o.value) + '</span><span class="kpi-unit">' + o.unit + '</span>' + (o.pct != null ? '<span class="chip">' + U.fmtPct(o.pct) + '</span>' : '') + '</div>' +
      (o.note ? '<footer><span>' + o.note + '</span></footer>' : '') + '</article>';
  },
  viewResumen() {
    const d = State.data, G = Calc.global(d, UI.mode());
    const aud = Calc.audit(d);
    const diffs = aud.filter(function (r) { return r.cached !== null && r.cached !== r.corrected; }).length;
    const last = App.lastImport;
    let h = '';
    h += '<section class="hero card"><div class="hero-l"><p class="eyebrow">Control de asistencia dominical</p>' +
      '<h1>' + U.esc(d.meta.titulo) + '</h1>' +
      '<label class="field field-line"><span>Período</span><input type="text" data-meta="periodo" value="' + U.esc(d.meta.periodo) + '" placeholder="26-10-2026 A 01-11-2026"></label></div>' +
      '<div class="hero-r"><div class="seg" role="group" aria-label="Modo de cálculo">' +
      '<button type="button" class="' + (UI.mode() === 'corregido' ? 'on' : '') + '" data-act="calc-mode" data-mode="corregido" aria-pressed="' + (UI.mode() === 'corregido') + '">Fórmulas corregidas</button>' +
      '<button type="button" class="' + (UI.mode() === 'excel' ? 'on' : '') + '" data-act="calc-mode" data-mode="excel" aria-pressed="' + (UI.mode() === 'excel') + '">Igual que Excel</button></div>' +
      '<p class="hint">' + (UI.mode() === 'excel' ? 'Replica las fórmulas originales del libro, con sus inconsistencias.' : 'Cuenta todas las filas reales de todos los grupos.') + '</p></div></section>';

    if (diffs) {
      h += '<div class="notice warn"><b>' + diffs + ' total' + (diffs === 1 ? '' : 'es') + ' del Excel original no coincide' + (diffs === 1 ? '' : 'n') + ' con el conteo real.</b> ' +
        'Hay rangos y denominadores inconsistentes en las fórmulas del libro. <button type="button" class="link" data-act="tab" data-tab="auditoria">Ver auditoría</button></div>';
    }

    h += '<section class="drop card" id="dropzone" tabindex="0" role="button" data-act="open-file" aria-label="Cargar archivo Excel">' +
      '<div class="drop-ic" aria-hidden="true">⇪</div><div class="drop-tx"><h3>Cargar Excel <span class="badge beta">Beta</span></h3>' +
      '<p>Arrastra aquí un <b>.xlsx</b> o <b>.xlsm</b> (o haz clic) para actualizar y sincronizar los datos en tiempo real.' +
      (last ? ' <span class="last">Última carga: <b>' + U.esc(last.name) + '</b> · ' + U.esc(last.summary) + '</span>' : '') + '</p></div></section>';

    h += '<div class="kpi-grid">' +
      UI.kpiPair({ cls: 'k-cel', title: 'Asistencia a células', ref: 'C5 · C6', si: G.celSI, no: G.celNO, pSi: G.p.celSI, pNo: G.p.celNO }) +
      UI.kpiPair({ cls: 'k-srv', title: 'Asistencia a servicio', ref: 'C8 · C9', si: G.srvSI, no: G.srvNO, pSi: G.p.srvSI, pNo: G.p.srvNO }) +
      UI.kpiPair({ cls: 'k-both', title: 'Célula y servicio', ref: 'C11 · C13', si: G.ambosSI, no: G.ambosNO, pSi: G.p.ambosSI, pNo: G.p.ambosNO }) +
      UI.kpiSingle({ cls: 'k-new1', title: 'Nuevos por célula', ref: 'C16', value: G.nuevosCel, unit: 'personas con estado NUEVO', pct: G.p.nuevosCel }) +
      UI.kpiSingle({ cls: 'k-new2', title: 'Nuevos por servicio', ref: 'C17', value: G.nuevosSrv, unit: 'personas con “NUEVO” en Célula', pct: G.p.nuevosSrv }) +
      UI.kpiSingle({ cls: 'k-reg', title: 'Personas registradas', ref: 'C19', value: G.registrados, unit: 'en ' + d.groups.length + ' grupos', pct: null, note: UI.mode() === 'excel' ? 'Suma del último N° de cada grupo' : 'Filas reales de todos los grupos' }) +
      '</div>';

    // Composición
    const tot = G.total || 1;
    const seg = function (cls, label, n) {
      return '<span class="' + cls + '" style="width:' + UI.clamp(U.pct(n, tot)) + '%" title="' + label + ': ' + n + '"></span>';
    };
    h += '<section class="card comp"><header class="card-h"><h2>Composición de la asistencia</h2><p>Cómo se reparten las ' + U.fmtInt(G.total) + ' personas registradas entre célula y servicio.</p></header>' +
      '<div class="stack" role="img" aria-label="Composición de asistencia">' + seg('s-both', 'Ambos', G.ambosSI) + seg('s-cel', 'Solo célula', G.soloCel) + seg('s-srv', 'Solo servicio', G.soloSrv) + seg('s-none', 'Ninguno', G.ninguno) + '</div>' +
      '<ul class="legend">' +
      '<li><i class="dot s-both"></i>Célula y servicio <b>' + U.fmtInt(G.ambosSI) + '</b> <small>' + U.fmtPct(U.pct(G.ambosSI, tot)) + '</small></li>' +
      '<li><i class="dot s-cel"></i>Solo célula <b>' + U.fmtInt(G.soloCel) + '</b> <small>' + U.fmtPct(U.pct(G.soloCel, tot)) + '</small></li>' +
      '<li><i class="dot s-srv"></i>Solo servicio <b>' + U.fmtInt(G.soloSrv) + '</b> <small>' + U.fmtPct(U.pct(G.soloSrv, tot)) + '</small></li>' +
      '<li><i class="dot s-none"></i>Ninguno <b>' + U.fmtInt(G.ninguno) + '</b> <small>' + U.fmtPct(U.pct(G.ninguno, tot)) + '</small></li></ul></section>';

    // Tabla comparativa por grupo
    h += '<section class="card"><header class="card-h row"><div><h2>Resumen por grupo</h2><p>Cada fila equivale al bloque de totales de su grupo en el Excel. Haz clic en un grupo para editarlo.</p></div>' +
      '<button type="button" class="btn ghost" data-act="copy-all-both">Copiar listas de asistentes</button></header>' +
      '<div class="tbl-wrap"><table class="tbl sum"><thead><tr><th>Grupo</th><th class="r">Registrados</th><th colspan="2">Célula asistió</th><th colspan="2">Servicio asistió</th><th class="r">Ambos ✓</th><th class="r">Ambos ✗</th><th class="r">Nuevos</th></tr></thead><tbody>';
    d.groups.forEach(function (g, i) {
      const s = G.groups[i];
      h += '<tr><td data-label="Grupo"><button type="button" class="link strong" data-act="open-group" data-gid="' + g.id + '">' + U.esc(g.title) + '</button></td>' +
        '<td data-label="Registrados" class="r">' + U.fmtInt(s.den) + '</td>' +
        '<td data-label="Célula ✓" class="r">' + U.fmtInt(s.celSI) + '</td><td class="meter"><div class="mini"><span class="b-ok" style="width:' + UI.clamp(s.p.celSI) + '%"></span></div><small>' + U.fmtPct(s.p.celSI) + '</small></td>' +
        '<td data-label="Servicio ✓" class="r">' + U.fmtInt(s.srvSI) + '</td><td class="meter"><div class="mini"><span class="b-ok alt" style="width:' + UI.clamp(s.p.srvSI) + '%"></span></div><small>' + U.fmtPct(s.p.srvSI) + '</small></td>' +
        '<td data-label="Ambos ✓" class="r">' + U.fmtInt(s.ambosSI) + '</td><td data-label="Ambos ✗" class="r">' + U.fmtInt(s.ambosNO) + '</td><td data-label="Nuevos" class="r">' + U.fmtInt(s.nuevosEstado) + '</td></tr>';
    });
    h += '<tr class="total"><td data-label="Total general">Total general</td><td data-label="Registrados" class="r">' + U.fmtInt(G.registrados) + '</td><td data-label="Célula ✓" class="r">' + U.fmtInt(G.celSI) + '</td><td class="meter"><small>' + U.fmtPct(G.p.celSI) + '</small></td><td data-label="Servicio ✓" class="r">' + U.fmtInt(G.srvSI) + '</td><td class="meter"><small>' + U.fmtPct(G.p.srvSI) + '</small></td><td data-label="Ambos ✓" class="r">' + U.fmtInt(G.ambosSI) + '</td><td data-label="Ambos ✗" class="r">' + U.fmtInt(G.ambosNO) + '</td><td data-label="Nuevos" class="r">' + U.fmtInt(G.nuevosCel) + '</td></tr>';
    h += '</tbody></table></div></section>';

    h += '<section class="card"><header class="card-h"><h2>Tema impartido en el servicio</h2></header>' +
      '<textarea class="area" rows="3" data-meta="tema" placeholder="Escribe aquí el tema impartido…">' + U.esc(d.meta.tema) + '</textarea></section>';
    return h;
  },

  /* ---------- Grupos ---------- */
  sideHtml() {
    const d = State.data;
    let h = '<div class="side-h">Grupos ministeriales</div>';
    if (d.groups.length) {
      const rg = State.resumenGroup(), rk = Calc.kpis(rg), on = State.isResumen();
      h += '<button type="button" class="side-item ' + (on ? 'on' : '') + '" data-act="select-group" data-gid="' + State.RESUMEN + '" aria-current="' + on + '">' +
        '<span class="si-t">Resumen</span><span class="si-m">' + U.fmtInt(rk.total) + ' personas · C ' + U.fmtPct(U.pct(rk.celSI, rk.total), 0) + ' · S ' + U.fmtPct(U.pct(rk.srvSI, rk.total), 0) + '</span></button>';
    }
    d.groups.forEach(function (g, i) {
      const s = Calc.group(g, i, UI.mode());
      h += '<button type="button" class="side-item ' + (g.id === State.ui.groupId ? 'on' : '') + '" data-act="select-group" data-gid="' + g.id + '" aria-current="' + (g.id === State.ui.groupId) + '">' +
        '<span class="si-t">' + U.esc(g.title) + '</span><span class="si-m">C ' + U.fmtPct(s.p.celSI, 0) + ' · S ' + U.fmtPct(s.p.srvSI, 0) + '</span></button>';
    });
    h += '<button type="button" class="side-add" data-act="add-group">+ Nuevo grupo</button>';
    return h;
  },
  statsHtml(g) {
    const k = Calc.kpis(g);
    let pv = (State.data.prev || {})[U.key(g.title)] || null;
    if (g.virtual) {
      pv = null;
      const prevs = State.data.prev || {};
      const all = State.data.groups.map(function (x) {
        const t = x.people.length;
        // grupo sin registro previo con asistencias: se toma como periodo en blanco (todo en NO)
        return prevs[U.key(x.title)] || { total: t, celSI: 0, celNO: t, srvSI: 0, srvNO: t, ambosSI: 0, ambosNO: t, nCel: 0, nSrv: 0, blank: true };
      });
      if (all.some(function (x) { return !x.blank; })) {
        pv = {};
        ['total', 'celSI', 'celNO', 'srvSI', 'srvNO', 'ambosSI', 'ambosNO', 'nCel', 'nSrv'].forEach(function (f) { pv[f] = all.reduce(function (a, x) { return a + (x[f] || 0); }, 0); });
      }
    }
    const tot = k.total;
    const cards = [
      { key: 'total', ic: '👥', cls: 'c-amber', num: U.fmtInt(k.total), lbl: 'Total registrados', tip: g.virtual ? 'Personas registradas en todos los grupos ministeriales.' : 'Personas registradas en este grupo.', good: 0 },
      { key: 'celSI', ic: '🏠', cls: 'c-green', num: U.fmtInt(k.celSI), sub: U.fmtPct(U.pct(k.celSI, tot)), lbl: 'Asistencia célula', tip: 'Personas con “SI” en Célula.', good: 1 },
      { key: 'celNO', ic: '🏚', cls: 'c-red', num: U.fmtInt(k.celNO), sub: U.fmtPct(U.pct(k.celNO, tot)), lbl: 'Inasistencia célula', tip: 'Personas con “NO” en Célula.', good: -1 },
      { key: 'srvSI', ic: '🏢', cls: 'c-teal', num: U.fmtInt(k.srvSI), sub: U.fmtPct(U.pct(k.srvSI, tot)), lbl: 'Asistencia servicio', tip: 'Personas con “SI” en Servicio.', good: 1 },
      { key: 'srvNO', ic: '🚫', cls: 'c-orange', num: U.fmtInt(k.srvNO), sub: U.fmtPct(U.pct(k.srvNO, tot)), lbl: 'Inasistencia servicio', tip: 'Personas con “NO” en Servicio.', good: -1 },
      { key: 'ambosSI', ic: '⭐', cls: 'c-violet', num: U.fmtInt(k.ambosSI), sub: U.fmtPct(U.pct(k.ambosSI, tot)), lbl: 'Asistió a ambos', tip: 'Personas con “SI” en Célula y en Servicio.', good: 1 },
      { key: 'ambosNO', ic: '✖', cls: 'c-gray', num: U.fmtInt(k.ambosNO), sub: U.fmtPct(U.pct(k.ambosNO, tot)), lbl: 'Ausente en ambos', tip: 'Personas con “NO” en Célula y en Servicio (doble inasistencia).', good: -1 },
      { key: 'nCel', ic: '➕', cls: 'c-cyan', num: U.fmtInt(k.nCel), lbl: 'Nuevos en célula', tip: 'Personas marcadas “NUEVO” en la columna Célula.', good: 1 },
      { key: 'nSrv', ic: '🆕', cls: 'c-blue', num: U.fmtInt(k.nSrv), lbl: 'Nuevos en servicio', tip: 'Personas marcadas “NUEVO” en la columna Servicio.', good: 1 },
      { key: 'pGen', ic: '📈', cls: 'c-red', num: U.fmtPct(k.pGen), lbl: '% asistencia general', tip: '(Asistencias a célula + asistencias a servicio) ÷ (2 × total registrados).', big: 1 },
      { key: 'pCel', ic: '🥧', cls: 'c-violet', num: U.fmtPct(k.pCel), lbl: '% asistencia célula', tip: 'Asistencia a célula ÷ total registrados.', big: 1 },
      { key: 'pSrv', ic: '📊', cls: 'c-green', num: U.fmtPct(k.pSrv), lbl: '% asistencia servicio', tip: 'Asistencia a servicio ÷ total registrados.', big: 1 }
    ];
    return cards.map(function (c) {
      let delta = '';
      if (!c.big) {
        if (pv && typeof pv[c.key] === 'number') {
          const a = pv[c.key], b = k[c.key];
          const ch = a === 0 ? (b === 0 ? 0 : null) : (b - a) / a * 100;
          const dir = b > a ? 1 : (b < a ? -1 : 0);
          const tone = (dir === 0 || !c.good) ? 'neu' : (dir === c.good ? 'pos' : 'neg');
          const txt = ch === null ? 'nuevo' : (dir > 0 ? '▲ +' : (dir < 0 ? '▼ ' : '▶ ')) + U.fmtPct(ch, 1).replace(/^-/, '-');
          const mx = Math.max(a, b, 1), y1 = 14 - (a / mx) * 12 - 1, y2 = 14 - (b / mx) * 12 - 1;
          delta = '<div class="kd"><span class="kchip ' + tone + '">' + txt + '</span><span class="kprev">antes: ' + U.fmtInt(a) + '</span>' +
            '<svg class="kspark ' + tone + '" viewBox="0 0 44 14" width="44" height="14" aria-hidden="true"><polyline points="2,' + y1.toFixed(1) + ' 42,' + y2.toFixed(1) + '" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"/><circle cx="2" cy="' + y1.toFixed(1) + '" r="2" fill="currentColor"/><circle cx="42" cy="' + y2.toFixed(1) + '" r="2" fill="currentColor"/></svg></div>';
        } else if (c.key !== 'total' || true) {
          delta = '<div class="kd"><span class="kchip neu">—</span><span class="kprev">sin periodo anterior</span></div>';
        }
      }
      return '<article class="kcard ' + c.cls + '"><span class="kic" aria-hidden="true">' + c.ic + '</span>' +
        '<div class="knum">' + c.num + '</div>' + (c.sub ? '<div class="ksub">' + c.sub + '</div>' : '') + delta +
        '<div class="klbl">' + c.lbl + '</div>' +
        '<button type="button" class="khelp" data-act="kpi-help" aria-label="Qué significa ' + c.lbl + '" title="' + U.esc(c.tip) + '">?</button>' +
        '<div class="ktip">' + U.esc(c.tip) + '</div></article>';
    }).join('');
  },
  listHtml(g) {
    const names = Macros.bothList(g);
    return '<summary><span>Asistieron a célula y servicio <b>(' + names.length + ')</b></span>' +
      '<button type="button" class="btn ghost sm" data-act="copy-both" data-gid="' + g.id + '">Copiar lista</button></summary>' +
      (names.length ? '<ol class="names">' + names.map(function (n) { return '<li>' + U.esc(n) + '</li>'; }).join('') + '</ol>' : '<p class="muted pad">Todavía no hay personas con “SI” en célula y servicio.</p>');
  },
  viewGrupos() {
    const d = State.data, g = State.currentGroup(), u = State.ui;
    if (!g) {
      return '<section class="card empty"><h2>No hay grupos</h2><p>Carga un Excel o crea el primer grupo.</p><button type="button" class="btn primary" data-act="add-group">+ Nuevo grupo</button></section>';
    }
    const estados = d.listas.estados;
    let h = '<div class="g-layout"><aside class="g-side card" id="g-side">' + UI.sideHtml() + '</aside><div class="g-main">';
    const R = !!g.virtual;
    h += '<section class="card g-head"><div class="g-title head-row"><label class="sr" for="g-title-in">Nombre del grupo</label>' +
      (R ? '<h2 class="title-in static grow-in" id="g-title-in">Resumen de todos los grupos</h2>'
         : '<input id="g-title-in" class="title-in grow-in" type="text" data-group-title="' + g.id + '" value="' + U.esc(g.title) + '">') +
      '<div class="total-box" title="Total de registrados"><b id="g-head-count">' + U.fmtInt(g.people.length) + '</b><span>Total registrados</span></div></div>' +
      '<div class="g-actions">' +
      (R ? '' : '<button type="button" class="btn primary" data-act="add-person">+ Persona</button>') +
      '<button type="button" class="btn" data-act="tool" data-tool="celTel" data-scope="' + (R ? 'all' : g.id) + '">Asis. célula</button>' +
      '<button type="button" class="btn" data-act="tool" data-tool="srv" data-scope="' + (R ? 'all' : g.id) + '">Asis. servicio</button>' +
      '<button type="button" class="btn" data-act="tool" data-tool="tel" data-scope="' + (R ? 'all' : g.id) + '">Marcar teléfono</button>' +
      (R ? '' : '<button type="button" class="btn" data-act="tool" data-tool="exclude" data-scope="' + g.id + '">Excluir</button>') +
      '<button type="button" class="btn" data-act="copy-names" data-gid="' + g.id + '">Copiar nombres</button>' +
      '<button type="button" class="btn" data-act="txt-names" data-gid="' + g.id + '">Descargar nombres (.txt)</button>' +
      (R ? '<button type="button" class="btn" data-act="blank-all">Limpiar todas las listas</button>'
         : '<button type="button" class="btn" data-act="blank-group" data-gid="' + g.id + '">Limpiar lista</button><button type="button" class="btn ghost danger" data-act="del-group" data-gid="' + g.id + '">Eliminar grupo</button>') + '</div></section>';
    h += '<section class="stats" id="g-stats">' + UI.statsHtml(g) + '</section>';
    h += '<details class="card both" id="g-list" ' + (u.gListOpen ? 'open' : '') + '>' + UI.listHtml(g) + '</details>';
    h += '<section class="card tblcard"><div class="toolbar">' +
      '<label class="field grow"><span class="sr">Buscar</span><input type="search" data-filter="gSearch" value="' + U.esc(u.gSearch) + '" placeholder="Buscar por nombre o teléfono…"></label>' +
      '<label class="field"><span>Estado</span><select data-filter="gEstado"><option value="">Todos</option>' + estados.map(function (e) { return '<option value="' + U.esc(e) + '"' + (u.gEstado === e ? ' selected' : '') + '>' + U.esc(U.label(e)) + '</option>'; }).join('') + '</select></label>' +
      '<label class="field"><span>Célula</span><select data-filter="gCel"><option value="">Todas</option>' + d.listas.asistencia.map(function (e) { return '<option value="' + U.esc(e) + '"' + (u.gCel === e ? ' selected' : '') + '>' + U.esc(U.label(e)) + '</option>'; }).join('') + '</select></label>' +
      '<label class="field"><span>Servicio</span><select data-filter="gSrv"><option value="">Todos</option>' + d.listas.asistencia.map(function (e) { return '<option value="' + U.esc(e) + '"' + (u.gSrv === e ? ' selected' : '') + '>' + U.esc(U.label(e)) + '</option>'; }).join('') + '</select></label>' +
      '<label class="field"><span>Orden</span><select data-filter="gSort"><option value="orden"' + (u.gSort === 'orden' ? ' selected' : '') + '>Lista original</option><option value="nombre"' + (u.gSort === 'nombre' ? ' selected' : '') + '>Nombre A–Z</option><option value="estado"' + (u.gSort === 'estado' ? ' selected' : '') + '>Estado</option></select></label>' +
      '<label class="check"><input type="checkbox" data-filter="gDouble"' + (u.gDouble ? ' checked' : '') + '><span>Solo doble inasistencia</span></label>' +
      '<button type="button" class="btn ghost sm" data-act="clear-filters">Limpiar</button></div>' +
      '<p class="count" id="g-count"></p>' +
      '<div class="tbl-wrap"><table class="tbl edit resp"><thead><tr><th>N°</th><th>Nombre</th>' + (R ? '<th>Grupo</th>' : '') + '<th>Célula</th><th>Servicio</th><th>Estado</th><th>Fecha</th><th>N° telefónico</th><th></th></tr></thead>' +
      '<tbody id="g-tbody">' + UI.tbodyHtml(g) + '</tbody></table></div></section>';
    h += '</div></div>';
    return h;
  },
  updateCount() {
    const g = State.currentGroup(), el = document.getElementById('g-count');
    if (!g || !el) return;
    const n = UI.filteredRows(g).length;
    el.textContent = 'Mostrando ' + n + ' de ' + g.people.length + ' personas';
    /* Cantidades por opción (sobre todo el grupo) para que el cruce de filtros sea evidente */
    [['gCel', 'celula', 'Todas'], ['gSrv', 'servicio', 'Todos']].forEach(function (c) {
      const sel = document.querySelector('select[data-filter="' + c[0] + '"]');
      if (!sel) return;
      Array.prototype.forEach.call(sel.options, function (o) {
        o.textContent = o.value ? U.label(o.value) + ' (' + g.people.filter(function (p) { return U.att(p[c[1]]) === o.value; }).length + ')' : c[2];
      });
    });
    const parts = [];
    if (State.ui.gCel) parts.push('Célula = ' + U.label(State.ui.gCel));
    if (State.ui.gSrv) parts.push('Servicio = ' + U.label(State.ui.gSrv));
    if (parts.length > 1) el.textContent += ' · cumplen ambas condiciones (' + parts.join(' y ') + ')';
  },
  refreshGroupParts() {
    const g = State.currentGroup();
    if (!g || State.ui.tab !== 'grupos') return;
    const a = document.getElementById('g-side'), b = document.getElementById('g-stats'), c = document.getElementById('g-list');
    if (a) a.innerHTML = UI.sideHtml();
    if (b) b.innerHTML = UI.statsHtml(g);
    if (c) c.innerHTML = UI.listHtml(g);
    const hc = document.getElementById('g-head-count');
    if (hc) hc.textContent = U.fmtInt(g.people.length);
    UI.updateCount();
  },
  refreshRow(pid, refocusField) {
    const f = State.findPerson(pid);
    const tr = document.querySelector('tr[data-pid="' + pid + '"]');
    if (f && tr) {
      const cg = State.currentGroup() || f.group;
      const visible = UI.filteredRows(cg).some(function (x) { return x.p.id === pid; });
      if (!visible) {
        const tb = tr.parentNode;
        tr.remove();
        if (tb && !tb.querySelector('tr')) tb.innerHTML = UI.tbodyHtml(cg);
        UI.refreshGroupParts();
        UI.refreshHeader();
        return;
      }
      tr.outerHTML = UI.rowHtml(f.person, f.index, cg.virtual ? f.group.title : null);
      if (refocusField) {
        const el = document.querySelector('tr[data-pid="' + pid + '"] [data-field="' + refocusField + '"]');
        if (el) el.focus();
      }
    }
    UI.refreshGroupParts();
    UI.refreshHeader();
  },

  /* ---------- Excluidos ---------- */
  exRows() {
    const d = State.data, u = State.ui, q = U.key(u.exSearch);
    const rows = [];
    d.excluidos.forEach(function (b) {
      if (u.exGroup && U.key(b.title) !== U.key(u.exGroup)) return;
      b.people.forEach(function (p, i) {
        if (u.exDate && p.fecha !== u.exDate) return;
        if (q && U.key(p.nombre).indexOf(q) === -1) return;
        rows.push({ b: b, p: p, i: i });
      });
    });
    return rows;
  },
  viewExcluidos() {
    const d = State.data, u = State.ui, q = U.key(u.exSearch);
    const blocks = d.excluidos;
    const sel = blocks.filter(function (b) { return u.exGroup && U.key(b.title) === U.key(u.exGroup); })[0] || null;
    if (!sel) u.exGroup = '';
    const scope = sel ? [sel] : blocks;
    const all = [];
    scope.forEach(function (b) { b.people.forEach(function (p, i) { all.push({ b: b, p: p, i: i }); }); });
    const dateSet = {};
    all.forEach(function (x) { if (x.p.fecha && (!q || U.key(x.p.nombre).indexOf(q) !== -1)) dateSet[x.p.fecha] = (dateSet[x.p.fecha] || 0) + 1; });
    if (u.exDate && !all.some(function (x) { return x.p.fecha === u.exDate; })) u.exDate = '';
    if (u.exDate && !dateSet[u.exDate]) dateSet[u.exDate] = 0;
    const dates = Object.keys(dateSet).sort().reverse();
    const rows = all.filter(function (x) {
      if (u.exDate && x.p.fecha !== u.exDate) return false;
      if (q && U.key(x.p.nombre).indexOf(q) === -1) return false;
      return true;
    });
    const pages = Math.max(1, Math.ceil(rows.length / CONFIG.EX_PAGE_SIZE));
    if (u.exPage > pages) u.exPage = pages;
    if (u.exPage < 1) u.exPage = 1;
    const slice = rows.slice((u.exPage - 1) * CONFIG.EX_PAGE_SIZE, u.exPage * CONFIG.EX_PAGE_SIZE);
    const withTel = rows.filter(function (x) { return x.p.tel; }).length;
    const total = blocks.reduce(function (a2, g) { return a2 + g.people.length; }, 0);
    let h = '<div class="g-layout"><aside class="g-side card" id="ex-side"><div class="side-h">Grupos excluidos</div>' +
      '<button type="button" class="side-item ' + (!sel ? 'on' : '') + '" data-act="ex-group" data-title=""><span class="si-t">Todos los excluidos</span><span class="si-m">' + U.fmtInt(total) + ' registros</span></button>' +
      blocks.map(function (b) {
        const on = sel && b === sel;
        return '<button type="button" class="side-item ' + (on ? 'on' : '') + '" data-act="ex-group" data-title="' + U.esc(b.title) + '"><span class="si-t">' + U.esc(b.title) + '</span><span class="si-m">' + U.fmtInt(b.people.length) + ' registros</span></button>';
      }).join('') + '</aside><div class="g-main">';
    h += '<section class="card g-head"><div class="g-title head-row"><h2 class="title-in static">' + U.esc(sel ? sel.title : 'Todos los excluidos') + '</h2>' +
      '<div class="head-chips"><span class="chip">Registro <b>' + U.fmtInt(rows.length) + '</b></span><span class="chip">Con teléfono <b>' + U.fmtInt(withTel) + '</b></span></div></div>' +
      '<div class="g-actions"><button type="button" class="btn" data-act="ex-clear">Limpiar filtros</button><button type="button" class="btn" data-act="ex-dedupe">Eliminar duplicados</button></div></section>';
    h += '<section class="card tblcard"><div class="toolbar">' +
      '<label class="field grow"><span class="sr">Buscar</span><input type="search" data-exfilter="exSearch" value="' + U.esc(u.exSearch) + '" placeholder="Buscar por nombre…"></label>' +
      '<label class="field"><span>Fecha</span><select data-exfilter="exDate"><option value="">Todas</option>' + dates.map(function (x) { return '<option value="' + x + '"' + (u.exDate === x ? ' selected' : '') + '>' + U.isoToEs(x) + ' (' + dateSet[x] + ')</option>'; }).join('') + '</select></label></div>' +
      '<p class="count">Mostrando ' + U.fmtInt(rows.length) + ' de ' + U.fmtInt(all.length) + ' registros · página ' + u.exPage + ' de ' + pages + '</p>' +
      '<div class="tbl-wrap"><table class="tbl edit resp"><thead><tr><th>N°</th><th>Nombre</th>' + (sel ? '' : '<th>Grupo</th>') + '<th>Célula</th><th>Servicio</th><th>Estado</th><th>Fecha</th><th>N° telefónico</th><th>Restaurar en…</th><th></th></tr></thead><tbody>';
    if (!slice.length) h += '<tr class="empty-row"><td colspan="10">No hay registros que coincidan con los filtros.</td></tr>';
    slice.forEach(function (x) {
      const p = x.p, ph = Phone.format(p.tel);
      h += '<tr class="' + (p.nota ? 'row-dno' : '') + '"><td data-label="N°" class="c-num">' + (x.i + 1) + '</td>' +
        '<td data-label="Nombre" class="c-name"><b>' + U.esc(p.nombre) + '</b>' + (p.nota ? '<small class="note-in">' + U.esc(p.nota) + '</small>' : '') + '</td>' +
        (sel ? '' : '<td data-label="Grupo">' + U.esc(x.b.title) + '</td>') +
        '<td data-label="Célula"><span class="pill ' + UI.attClass(p.celula) + '">' + U.esc(U.label(p.celula)) + '</span></td>' +
        '<td data-label="Servicio"><span class="pill ' + UI.attClass(p.servicio) + '">' + U.esc(U.label(p.servicio)) + '</span></td>' +
        '<td data-label="Estado">' + U.esc(U.label(p.estado)) + '</td><td data-label="Fecha">' + U.esc(U.isoToEs(p.fecha) || '—') + '</td>' +
        '<td data-label="Teléfono" class="c-tel"><span class="tel-wrap">' + U.esc(p.tel || '—') + (ph.href ? '<a class="wa" href="' + U.esc(ph.href) + '" target="_blank" rel="noopener noreferrer" aria-label="Abrir WhatsApp de ' + U.esc(p.nombre) + '">WA</a>' : '') + '</span></td>' +
        '<td data-label="Restaurar"><select class="est" data-ex-restore="' + p.id + '" aria-label="Restaurar a ' + U.esc(p.nombre) + ' en un grupo"><option value="">Elegir grupo…</option>' + d.groups.map(function (g) { return '<option value="' + g.id + '">' + U.esc(g.title) + '</option>'; }).join('') + '</select></td>' +
        '<td data-label="" class="c-act"><button type="button" class="icon-btn danger" data-act="ex-del" data-pid="' + p.id + '" aria-label="Eliminar registro de ' + U.esc(p.nombre) + '">🗑</button></td></tr>';
    });
    h += '</tbody></table></div><div class="pager"><button type="button" class="btn ghost sm" data-act="ex-page" data-dir="-1"' + (u.exPage <= 1 ? ' disabled' : '') + '>← Anterior</button><button type="button" class="btn ghost sm" data-act="ex-page" data-dir="1"' + (u.exPage >= pages ? ' disabled' : '') + '>Siguiente →</button></div></section>';
    return h + '</div></div>';
  },

  /* ---------- Auditoría ---------- */
  viewAuditoria() {
    const d = State.data, rows = Calc.audit(d);
    const notes = {
      celSI: 'C5 suma C89+C269+C357+C455+C508 y omite el 6.º grupo (C557); además C89 empieza en la fila 25 y no cuenta a los dos ministros titulares.',
      registrados: 'C19 suma el último N° de cada grupo (A87+A267+…); en el último grupo el N° no coincide con la cantidad real de filas.',
      nuevosSrv: 'C17 cuenta “NUEVO” en la columna Célula (C), no en Servicio.'
    };
    let h = '<section class="card"><header class="card-h"><h2>Auditoría de fórmulas</h2><p>Compara el valor guardado en el Excel, la réplica exacta de sus fórmulas y el conteo corregido que usa la app por defecto.</p></header>' +
      '<div class="tbl-wrap"><table class="tbl resp"><thead><tr><th>Métrica</th><th class="r">Valor en Excel</th><th class="r">Fórmula original replicada</th><th class="r">Conteo corregido</th><th>Estado</th></tr></thead><tbody>';
    rows.forEach(function (r) {
      const same = r.cached === null ? null : (r.cached === r.replicated);
      const fixed = r.replicated !== r.corrected;
      let state = '';
      if (r.cached === null) state = '<span class="badge">Sin valor en caché</span>';
      else if (!same) state = '<span class="badge warn">Réplica ≠ Excel</span>';
      else state = '<span class="badge ok">Réplica exacta</span>';
      if (fixed) state += ' <span class="badge info">Corregido</span>';
      h += '<tr><td data-label="Métrica"><b>' + r.label + '</b>' + (fixed && notes[r.key] ? '<small class="note">' + notes[r.key] + '</small>' : '') + '</td>' +
        '<td data-label="Excel" class="r">' + (r.cached === null ? '—' : U.fmtInt(r.cached)) + '</td><td data-label="Réplica" class="r">' + U.fmtInt(r.replicated) + '</td><td data-label="Corregido" class="r"><b>' + U.fmtInt(r.corrected) + '</b></td><td data-label="Estado">' + state + '</td></tr>';
    });
    h += '</tbody></table></div></section>';

    h += '<section class="card"><header class="card-h"><h2>Filas reales vs. numeración del Excel</h2><p>Los porcentajes del Excel usan el último N° de cada grupo como denominador.</p></header><div class="tbl-wrap"><table class="tbl resp"><thead><tr><th>Grupo</th><th class="r">Filas reales</th><th class="r">Último N°</th><th class="r">Diferencia</th></tr></thead><tbody>';
    d.groups.forEach(function (g) {
      const last = g.people[g.people.length - 1];
      const ln = last && typeof last.n === 'number' ? last.n : g.people.length;
      h += '<tr><td data-label="Grupo">' + U.esc(g.title) + '</td><td data-label="Filas reales" class="r">' + g.people.length + '</td><td data-label="Último N°" class="r">' + ln + '</td><td data-label="Diferencia" class="r">' + (g.people.length - ln === 0 ? '0' : '<b class="warn-t">' + (g.people.length - ln) + '</b>') + '</td></tr>';
    });
    h += '</tbody></table></div></section>';

    h += '<section class="card"><header class="card-h"><h2>Cobertura del libro original</h2><p>Qué hace cada hoja, columna y macro del archivo <i>REPORTE DE ASISTENCIA GENERAL (macros).xlsm</i> dentro de la app.</p></header><div class="tbl-wrap"><table class="tbl resp"><thead><tr><th>Elemento original</th><th>Equivalente en la app</th></tr></thead><tbody>' +
      [
        ['Hoja del período (títulos, totales C5–C19, 6 bloques de grupo)', 'Pestañas Resumen y Grupos y asistencia'],
        ['Columnas N° · Nombre · Célula · Servicio · Estado · Fecha · N° telefónico', 'Tabla editable con listas desplegables, colores SI / NO / NUEVO y filtros'],
        ['Columna F “Fecha” (fórmula circular con HOY())', 'Se registra sola al quedar Célula y Servicio en “NO” y se borra al cambiar'],
        ['Columna I / Q (FILTER de quienes asistieron a ambos)', 'Panel “Asistieron a célula y servicio” con botón Copiar'],
        ['Evento Worksheet_Change (teléfono → +58 y enlace wa.me)', 'Normalización automática y botón WA en cada fila'],
        ['Macros ASIS.CÉLULA, ASIS.SERVICIO, MARCAR TELÉFONO', 'Herramientas de marcado por lista de nombres'],
        ['Macro EXCLUIR → hoja Excluidos', 'Herramienta “Excluir por fecha” y pestaña Excluidos (con restaurar)'],
        ['CARGAR DASHBOARD', 'Botón Dashboard del encabezado'],
        ['ENVIAR A GITHUB (SubirYAvisar)', 'Botón GitHub (sube un .xlsx; el token se escribe al momento y no se guarda; sin aviso a Telegram)'],
        ['Hoja2 (listas desplegables)', 'Pestaña Listas y datos'],
        ['Hoja3 (vacía) y CURRI (ocultas, contenido ajeno al reporte)', 'Solo referencia en Listas y datos']
      ].map(function (x) { return '<tr><td data-label="Original">' + x[0] + '</td><td data-label="App">' + x[1] + '</td></tr>'; }).join('') +
      '</tbody></table></div></section>';
    return h;
  },

  /* ---------- Listas y datos ---------- */
  viewAuxiliares() {
    const d = State.data;
    let h = '<section class="card"><header class="card-h"><h2>Listas desplegables (Hoja2)</h2><p>Alimentan los selectores de Célula, Servicio y Estado.</p></header>' +
      '<div class="two"><div><h3 class="h3">Asistencia</h3><div class="chips">' + d.listas.asistencia.map(function (x) { return '<span class="chip">' + U.esc(U.label(x)) + '</span>'; }).join('') + '</div></div>' +
      '<div><h3 class="h3">Estados</h3><div class="chips">' + d.listas.estados.map(function (x) { return '<span class="chip">' + U.esc(U.label(x)) + '</span>'; }).join('') + '</div>' +
      '<form class="inline-form" data-form="add-estado"><label class="sr" for="new-estado">Nuevo estado</label><input id="new-estado" name="estado" type="text" placeholder="Nuevo estado" maxlength="24" required><button class="btn sm" type="submit">Agregar estado</button></form></div></div></section>';
    h += '<section class="card"><header class="card-h"><h2>Respaldo y datos</h2><p>Los cambios se guardan en este navegador. Exporta un respaldo o vuelve a los datos del archivo original.</p></header>' +
      '<div class="actions"><button type="button" class="btn" data-act="print-pdf">Exportar PDF</button><button type="button" class="btn" data-act="export-xlsx">Exportar Excel (.xlsx)</button><button type="button" class="btn" data-act="export-json">Descargar respaldo (.json)</button><button type="button" class="btn" data-act="open-file">Cargar Excel o respaldo</button><button type="button" class="btn" data-act="blank-all">Nuevo formulario (todo en NO)</button><button type="button" class="btn ghost danger" data-act="reset-data">Restablecer datos originales</button></div>' +
      (d.origen ? '<p class="muted pad">Datos iniciales tomados de: ' + U.esc(d.origen) + '</p>' : '') + '</section>';
    h += '<section class="card"><header class="card-h"><h2>Hojas ocultas del libro</h2><p><b>Hoja3</b> está vacía. <b>CURRI</b> contiene una lista de procedimientos de almacén que no pertenece al reporte; se muestra solo como referencia.</p></header>';
    if (d.curri && d.curri.length) {
      h += '<details class="plain"><summary>Ver contenido de CURRI (' + d.curri.length + ' filas)</summary><div class="tbl-wrap"><table class="tbl"><tbody>' +
        d.curri.map(function (r) { return '<tr><td>' + U.esc(r[0]) + '</td><td>' + U.esc(r[1]) + '</td><td>' + U.esc(r[2]) + '</td></tr>'; }).join('') + '</tbody></table></div></details>';
    }
    return h + '</section>';
  },

  /* ---------- render principal ---------- */
  refreshHeader() {
    const per = document.getElementById('hdr-period');
    if (per) per.textContent = State.data.meta.periodo || 'Sin período';
    const un = document.getElementById('btn-undo');
    if (un) { un.disabled = State.undo.length === 0; un.title = State.undo.length ? 'Deshacer: ' + State.undo[State.undo.length - 1].label : 'Nada que deshacer'; }
    const sv = document.getElementById('save-state');
    if (sv) sv.textContent = State.saveFailed ? 'No se pudo guardar en el navegador' : 'Guardado en este navegador';
  },
  render() {
    const t = State.ui.tab;
    const view = document.getElementById('view');
    let h = '';
    if (t === 'grupos') h = UI.viewGrupos();
    else if (t === 'excluidos') h = UI.viewExcluidos();
    else if (t === 'auditoria') h = UI.viewAuditoria();
    else if (t === 'auxiliares') h = UI.viewAuxiliares();
    else h = UI.viewGrupos();
    view.innerHTML = h;
    U.$$('#tabs [data-tab]').forEach(function (b) {
      const on = b.getAttribute('data-tab') === t;
      b.classList.toggle('on', on);
      b.setAttribute('aria-selected', on ? 'true' : 'false');
    });
    if (t === 'grupos') UI.updateCount();
    UI.refreshHeader();
    document.documentElement.setAttribute('data-theme', State.ui.theme || '');
  },
  go(tab) { State.ui.tab = tab; UI.render(); window.scrollTo(0, 0); },
  changed() { State.saveSoon(); UI.render(); },

  /* ---------- Modales ---------- */
  confirm(o) {
    App.pendingConfirm = o.onOk;
    Modal.open({
      title: o.title,
      body: '<form data-form="confirm"><p>' + o.message + '</p><div class="modal-actions"><button type="button" class="btn" data-act="modal-close">Cancelar</button><button type="submit" class="btn ' + (o.danger ? 'danger-solid' : 'primary') + '">' + U.esc(o.okLabel || 'Aceptar') + '</button></div></form>'
    });
  },
  openToolsMenu() {
    Modal.open({
      title: 'Herramientas (equivalentes de las macros)', wide: true,
      body: '<div class="tool-grid">' + TOOLS.map(function (t) {
        return '<button type="button" class="tool-card" data-act="tool" data-tool="' + t.id + '"><b>' + t.title + '</b><span>' + t.desc + '</span><em>' + t.macro + '</em></button>';
      }).join('') + '</div>'
    });
  },
  openTool(id, scope) {
    const g = State.currentGroup();
    const sc = scope || (g ? 'all' : 'all');
    if (id === 'otros') { Modal.close(true); UI.go('auxiliares'); return; }
    if (id === 'dashboard') { App.openDashboard(); return; }
    if (id === 'github') { UI.openGithub(); return; }
    if (id === 'exclude') { UI.openExclude(scope && scope !== 'all' ? scope : (g && !g.virtual ? g.id : '')); return; }
    const tool = TOOLS.filter(function (t) { return t.id === id; })[0];
    const kind = { impCel: 'cel', impSrv: 'srv' }[id] || id;
    const fixedAll = kind !== id;
    if (!tool) return;
    const ph = fixedAll ? 'Sebastian Chavez, 04246941333, Maria Lopez, Carlos Ruiz' : id === 'tel' ? 'Sebastian Chavez, 04246941333, Daniel Jolley, 04141234567' : (id === 'celTel' ? 'Sebastian Chavez, 04246941333, Daniel Jolley, Arianyel Acosta, 584128679534' : 'Juan Perez, Maria Lopez, Carlos Ruiz');
    const help = fixedAll ? 'Pega los nombres separados por comas o uno por línea. Se buscan en todos los grupos; los números de teléfono solo se muestran en el resumen final.' : id === 'celTel' ? 'Escribe los nombres separados por comas. Si una persona tiene número, colócalo justo después de su nombre.' :
      (id === 'tel' ? 'Escribe cada nombre seguido de su número de teléfono. No se marca asistencia.' : 'Escribe los nombres separados por comas. Los números de teléfono se ignoran en esta herramienta.');
    Modal.open({
      title: tool.title,
      body: '<form data-form="mark" data-tool="' + kind + '"><p class="help">' + help + ' Los nombres se vinculan aunque tengan tildes, errores de escritura o apodos; lo dudoso se confirma antes de aplicar.</p>' +
        (fixedAll ? '<input type="hidden" name="scope" value="all">' : '<label class="field"><span>Alcance</span><select name="scope">' + UI.groupOptions(sc, true, 'Todos los grupos (igual que en Excel)') + '</select></label>') +
        '<label class="field"><span>Nombres</span><textarea name="text" rows="5" placeholder="' + U.esc(ph) + '" required></textarea></label>' +
        '<label class="check"><input type="checkbox" name="ai" checked><span>Usar IA (Gemini) solo para los nombres sin coincidencia clara. Se envían esos nombres y unos pocos candidatos.</span></label>' +
        '<div id="tool-result" aria-live="polite"></div>' +
        '<div class="modal-actions"><button type="button" class="btn" data-act="modal-close">Cerrar</button><button type="submit" class="btn primary">Aplicar</button></div></form>'
    });
    // selecciona el alcance recibido
    const sel = document.querySelector('#modal-root select[name="scope"]');
    if (sel) sel.value = sc;
  },
  datesChips(groupId) {
    const g = State.group(groupId);
    if (!g) return '<span class="muted">Selecciona un grupo.</span>';
    const ds = Macros.datesOf(g);
    if (!ds.length) return '<span class="muted">Este grupo no tiene fechas de doble inasistencia registradas.</span>';
    return ds.map(function (x) { return '<button type="button" class="chip btn-chip" data-act="date-chip" data-iso="' + x.iso + '">' + U.isoToEs(x.iso) + ' <b>' + x.n + '</b></button>'; }).join('');
  },
  openExclude(groupId) {
    const gid = groupId || (State.data.groups[0] ? State.data.groups[0].id : '');
    Modal.open({
      title: 'Excluir y organizar por fecha',
      body: '<form data-form="exclude"><p class="help">Mueve a la hoja <b>Excluidos</b> a las personas del grupo cuya fecha de doble inasistencia coincida con la elegida, y renumera la lista.</p>' +
        '<label class="field"><span>Grupo</span><select name="group" data-ex-group-select>' + UI.groupOptions(gid, false) + '</select></label>' +
        '<label class="field"><span>Fecha a excluir</span><input type="date" name="date" required></label>' +
        '<div class="field"><span>Fechas disponibles en el grupo</span><div class="chips" id="ex-dates">' + UI.datesChips(gid) + '</div></div>' +
        '<div id="tool-result" aria-live="polite"></div>' +
        '<div class="modal-actions"><button type="button" class="btn" data-act="modal-close">Cerrar</button><button type="submit" class="btn primary">Excluir</button></div></form>'
    });
  },
  openAddPerson() {
    const g = State.currentGroup();
    if (!g) return;
    Modal.open({
      title: 'Agregar persona a ' + g.title,
      body: '<form data-form="add-person"><label class="field"><span>Nombre completo</span><input name="nombre" type="text" required autofocus></label><input type="hidden" name="force" value=""><div id="dup-warn" class="notice bad" role="alert" hidden></div>' +
        '<div class="grid3"><label class="field"><span>Estado</span><select name="estado">' + State.data.listas.estados.map(function (e) { return '<option value="' + U.esc(e) + '"' + (e === 'CEL' ? ' selected' : '') + '>' + U.esc(U.label(e)) + '</option>'; }).join('') + '</select></label>' +
        '<label class="field"><span>Célula</span><select name="celula"><option value="">—</option>' + State.data.listas.asistencia.map(function (e) { return '<option value="' + U.esc(e) + '"' + (e === 'NO' ? ' selected' : '') + '>' + U.esc(U.label(e)) + '</option>'; }).join('') + '</select></label>' +
        '<label class="field"><span>Servicio</span><select name="servicio"><option value="">—</option>' + State.data.listas.asistencia.map(function (e) { return '<option value="' + U.esc(e) + '"' + (e === 'NO' ? ' selected' : '') + '>' + U.esc(U.label(e)) + '</option>'; }).join('') + '</select></label></div>' +
        '<label class="field"><span>Teléfono</span><input name="tel" type="text" inputmode="tel" placeholder="0414 1234567"></label>' +
        '<div class="modal-actions"><button type="button" class="btn" data-act="modal-close">Cancelar</button><button type="submit" class="btn primary">Agregar</button></div></form>'
    });
  },
  openGithub() {
    const gh = CONFIG.GH;
    Modal.open({
      title: 'Enviar a GitHub',
      body: '<form data-form="github"><p class="help">Sube el reporte como archivo <b>.xlsx</b> mediante la API de GitHub. El token se usa solo para esta subida y <b>no se guarda</b>. Necesita permiso de escritura en el repositorio.</p>' +
        '<div class="grid2"><label class="field"><span>Propietario</span><input name="owner" value="' + U.esc(gh.owner) + '" required></label><label class="field"><span>Repositorio</span><input name="repo" value="' + U.esc(gh.repo) + '" required></label></div>' +
        '<div class="grid2"><label class="field"><span>Carpeta</span><input name="folder" value="' + U.esc(gh.folder) + '"></label><label class="field"><span>Operador</span><input name="operator" placeholder="¿Quién sube el reporte?"></label></div>' +
        '<label class="field"><span>Nombre del archivo</span><input name="fileName" value="' + U.esc(Exporter.fileName()) + '" required></label>' +
        '<label class="field"><span>Token de GitHub</span><input name="token" type="password" autocomplete="off" required></label>' +
        '<div id="tool-result" aria-live="polite"></div>' +
        '<div class="modal-actions"><button type="button" class="btn" data-act="modal-close">Cerrar</button><button type="submit" class="btn primary">Subir</button></div></form>'
    });
  },
  markResultHtml(r, withUndo) {
    let html = '<b>' + r.rows + ' fila' + (r.rows === 1 ? '' : 's') + ' actualizada' + (r.rows === 1 ? '' : 's') + '</b> · ' + (r.total - r.notFound.length) + ' de ' + r.total + ' nombres vinculados.';
    const moved = r.found.filter(function (f) { return f.indexOf(' → ') !== -1; });
    if (moved.length) html += '<br><small>Vinculados por similitud: ' + moved.map(U.esc).join('; ') + '</small>';
    if (r.restored && r.restored.length) html += '<br><small>Devueltos desde Excluidos a su grupo: ' + r.restored.map(U.esc).join('; ') + '</small>';
    if (r.phonesIgnored) html += '<br><small>Se ignoraron ' + r.phonesIgnored + ' número(s) de teléfono (esta herramienta no los guarda).</small>';
    if (r.notFound.length) html += '<br><b>Sin vincular:</b><ul class="nf">' + r.notFound.map(function (n) { return '<li>' + U.esc(n) + '</li>'; }).join('') + '</ul>';
    if (r.summary) html += '<br><b>Procesados:</b><div class="sumbox">' + U.esc(r.summary) + '</div><button type="button" class="link" data-act="copy-summary">Copiar resumen</button> · ';
    return html + '<button type="button" class="link" data-act="undo">Deshacer este cambio</button>';
  },
  openMarkReview() {
    const job = App.markJob;
    if (!job) return;
    const ai = job.ai || {};
    let rows = '';
    job.entries.forEach(function (e, i) {
      if (e.status !== 'pending') return;
      const sel = e.ai ? e.pick : (e.pick || '');
      const origin = e.ai ? '<span class="badge info">IA</span>' : (e.pick ? '<span class="badge warn">Parecido ' + Math.round(e.score * 100) + '%</span>' : '<span class="badge">Sin coincidencia</span>');
      const seen = {};
      const opts = e.cands.concat(job.members.filter(function (m) { return e.cands.indexOf(m) === -1; })).filter(function (m) { if (seen[m.p.id]) return false; seen[m.p.id] = true; return true; });
      rows += '<tr><td data-label="Nombre escrito"><b>' + U.esc(e.it.name) + '</b></td><td data-label="Origen">' + origin + '</td>' +
        '<td data-label="Vincular con"><select class="est" name="m_' + i + '" aria-label="Vincular ' + U.esc(e.it.name) + '"><option value=""' + (sel ? '' : ' selected') + '>No marcar</option>' +
        opts.map(function (m) { return '<option value="' + m.p.id + '"' + (m.p.id === sel ? ' selected' : '') + '>' + U.esc(m.p.nombre) + ' — ' + U.esc(m.g.title) + (m.ex ? ' (excluido)' : '') + '</option>'; }).join('') + '</select></td></tr>';
    });
    const nAuto = job.entries.filter(function (e) { return e.status === 'auto'; }).length;
    const note = ai.error ? '<div class="notice warn"><b>La IA no estuvo disponible:</b> ' + U.esc(ai.error) + ' Elige manualmente a quién corresponde cada nombre.</div>'
      : (ai.asked ? '<div class="notice">La IA resolvió ' + ai.solved + ' de ' + ai.asked + ' nombre(s). Revisa las sugerencias antes de aplicar.</div>' : '');
    Modal.open({
      title: 'Confirmar nombres', wide: true,
      body: '<form data-form="mark-review">' + note + '<p class="help">' + (nAuto ? nAuto + ' nombre(s) se vincularon automáticamente por similitud. ' : '') + 'Confirma a quién corresponde cada uno de estos:</p>' +
        '<div class="tbl-wrap small" style="max-height:360px"><table class="tbl resp"><thead><tr><th>Nombre escrito</th><th>Origen</th><th>Vincular con</th></tr></thead><tbody>' + rows + '</tbody></table></div>' +
        '<div class="modal-actions"><button type="button" class="btn" data-act="modal-close">Cancelar</button><button type="submit" class="btn primary">Aplicar</button></div></form>'
    });
  },
  openImportPreview(parsed) {
    App.pending = parsed;
    const nPeople = parsed.groups.reduce(function (a, g) { return a + g.people.length; }, 0);
    const nEx = parsed.excluidos.reduce(function (a, g) { return a + g.people.length; }, 0);
    let rows = '';
    parsed.groups.forEach(function (g) { rows += '<tr><td>' + U.esc(g.title) + '</td><td class="r">' + g.people.length + '</td></tr>'; });
    Modal.open({
      title: 'Importar: ' + parsed.fileName, wide: true,
      body: '<form data-form="import-apply">' +
        '<div class="import-sum"><div><b>' + (parsed.mainName ? U.esc(parsed.mainName) : '—') + '</b><span>Hoja principal</span></div><div><b>' + parsed.groups.length + '</b><span>grupos</span></div><div><b>' + U.fmtInt(nPeople) + '</b><span>personas</span></div><div><b>' + (parsed.excName ? U.fmtInt(nEx) : '—') + '</b><span>excluidos' + (parsed.excName ? '' : ' (sin hoja)') + '</span></div></div>' +
        (rows ? '<div class="tbl-wrap small"><table class="tbl"><thead><tr><th>Grupo detectado</th><th class="r">Personas</th></tr></thead><tbody>' + rows + '</tbody></table></div>' : '') +
        '<fieldset class="fs"><legend>Cómo aplicar</legend>' +
        '<label class="radio"><input type="radio" name="mode" value="merge"><span><b>Sincronizar (fusionar)</b> — actualiza por nombre dentro de cada grupo y agrega lo nuevo; no borra nada.</span></label>' +
        '<label class="radio"><input type="radio" name="mode" value="replace" checked><span><b>Sobrescribir (recomendado)</b> — reemplaza todos los grupos y asistencias por los del archivo.</span></label></fieldset>' +
        '<label class="check"><input type="checkbox" name="meta" checked' + (parsed.meta ? '' : ' disabled') + '><span>Importar período y tema' + (parsed.meta && parsed.meta.periodo ? ' (“' + U.esc(parsed.meta.periodo) + '”)' : '') + '</span></label>' +
        '<label class="check"><input type="checkbox" name="exc" ' + (parsed.excName ? 'checked' : 'disabled') + '><span>Importar también la hoja Excluidos</span></label>' +
        '<div class="modal-actions"><button type="button" class="btn" data-act="modal-close">Cancelar</button><button type="submit" class="btn primary">Aplicar importación</button></div></form>'
    });
  }
};

/* --------------------------------------------------------------------------
   App · eventos y arranque
   -------------------------------------------------------------------------- */
const App = {
  pending: null,
  pendingConfirm: null,
  markJob: null,
  markSeq: 0,
  lastImport: null,

  openDashboard() {
    State.save();
    Modal.close(true);
    window.open(CONFIG.DASHBOARD_URL, '_blank', 'noopener');
    Toast.show('Estado guardado en el navegador. Abriendo el dashboard…');
  },
  doUndo() {
    const label = State.undoLast();
    if (label === null) { Toast.show('No hay nada que deshacer.'); return; }
    UI.render();
    Toast.show('Se deshizo: ' + label + '.');
  },
  finishImport(parsed, res) {
    const summary = res.mode === 'replace'
      ? res.groups + ' grupos · ' + res.people + ' personas' + (res.excluidos ? ' · ' + res.excluidos + ' excluidos' : '')
      : res.added + ' nuevas · ' + res.updated + ' actualizadas' + (res.skipped ? ' · ' + res.skipped + ' omitidas' : '') + (res.newGroups ? ' · ' + res.newGroups + ' grupo(s) nuevo(s)' : '') + (res.exAdded ? ' · ' + res.exAdded + ' excluidos nuevos' : '');
    App.lastImport = { name: parsed.fileName, summary: summary };
    App.pending = null;
    Modal.close(true); UI.render();
    Toast.show('Importación completada: ' + summary + '.', { undo: true, ms: 8000 });
  },
  /* Asis. célula / Asis. servicio / teléfonos: coincidencia local + IA de respaldo */
  runMark(tool, text, scope, useAI, say, form) {
    const btn = form ? form.querySelector('button[type="submit"]') : null;
    const done = function () { if (btn) btn.disabled = false; };
    let plan;
    try { plan = Macros.markPlan(text, scope); }
    catch (err) { say('No se pudo analizar la lista: ' + U.esc(err && err.message ? err.message : err), 'bad'); return; }
    if (plan.error) { say(U.esc(plan.error), 'bad'); return; }
    const seq = ++App.markSeq;
    if (btn) btn.disabled = true;
    const hasPending = plan.entries.some(function (e) { return e.status === 'pending'; });
    if (hasPending && useAI) say('Consultando a la IA los nombres sin coincidencia clara…', '');
    const step = (hasPending && useAI) ? Gemini.resolveMarks(plan.entries) : Promise.resolve({ error: null, asked: 0, solved: 0 });
    step.catch(function (err) { return { error: err && err.message ? err.message : 'Error inesperado.', asked: 0, solved: 0 }; }).then(function (ai) {
      done();
      if (seq !== App.markSeq || !Modal.isOpen()) return;
      if (!hasPending) {
        const r = Macros.markApply(tool, plan.entries, function () { return ''; });
        UI.render();
        say(UI.markResultHtml(r, true), r.notFound.length ? 'warn' : 'ok');
        return;
      }
      App.markJob = { tool: tool, entries: plan.entries, members: plan.members, ai: ai };
      UI.openMarkReview();
    }).catch(function (err) {
      done();
      say('No se pudo completar la operación: ' + U.esc(err && err.message ? err.message : err), 'bad');
    });
  },
  namesText(g) {
    return g.title + ' (' + g.people.length + ')\n' + g.people.map(function (p, i) { return (i + 1) + '. ' + p.nombre; }).join('\n');
  },
  bothText(groups) {
    return groups.map(function (g) {
      const names = Macros.bothList(g);
      return g.title + ' (' + names.length + ')\n' + names.map(function (n, i) { return (i + 1) + '. ' + n; }).join('\n');
    }).join('\n\n');
  },
  handleFile(file) {
    if (!file) return;
    const lower = file.name.toLowerCase();
    if (/\.json$/.test(lower)) {
      file.text().then(function (txt) {
        let o = null;
        try { o = JSON.parse(txt); } catch (e) { o = null; }
        if (!o || !o.data || !Array.isArray(o.data.groups)) { Toast.show('El respaldo .json no tiene el formato esperado.', { tone: 'bad' }); return; }
        UI.confirm({
          title: 'Restaurar respaldo', message: 'Se reemplazarán los datos actuales por los del respaldo <b>' + U.esc(file.name) + '</b>. Podrás deshacerlo.', okLabel: 'Restaurar',
          onOk: function () {
            State.snapshot('restaurar respaldo');
            State.data = Model.normalizeData(o.data);
            State.ui.groupId = null; State.ensureGroupSelected(); State.save();
            Modal.close(true); UI.render(); Toast.show('Respaldo restaurado.', { undo: true });
          }
        });
      });
      return;
    }
    if (!/\.(xlsx|xlsm|xls|xlsb)$/.test(lower)) { Toast.show('Formato no compatible. Usa .xlsx o .xlsm.', { tone: 'bad' }); return; }
    Toast.show('Leyendo ' + file.name + '…');
    Parser.readFile(file).then(function (parsed) {
      UI.openImportPreview(parsed);
    }).catch(function (err) {
      Toast.show('No se pudo leer el archivo: ' + (err && err.message ? err.message : err), { tone: 'bad', ms: 9000 });
    });
  },

  onClick(e) {
    const el = e.target.closest('[data-act]');
    if (!el) return;
    const act = el.getAttribute('data-act');
    const d = el.dataset;
    if (act === 'modal-backdrop') { if (e.target === el) Modal.close(); return; }
    if (act === 'modal-close') { Modal.close(); return; }
    if (act === 'tab') { UI.go(d.tab); return; }
    if (act === 'open-file') { document.getElementById('file-input').click(); return; }
    if (act === 'undo') { App.doUndo(); return; }
    if (act === 'theme') {
      const cur = State.ui.theme === 'light' ? 'light' : 'dark';
      State.ui.theme = cur === 'dark' ? 'light' : 'dark';
      State.save(); document.documentElement.setAttribute('data-theme', State.ui.theme); return;
    }
    if (act === 'calc-mode') { State.ui.calcMode = d.mode; State.save(); UI.render(); return; }
    if (act === 'tools') { UI.openToolsMenu(); return; }
    if (act === 'tool') { UI.openTool(d.tool, d.scope); return; }
    if (act === 'dashboard') { App.openDashboard(); return; }
    if (act === 'github') { UI.openGithub(); return; }
    if (act === 'print-pdf') { Print.run(); return; }
    if (act === 'add-date') {
      const r = Macros.addDates();
      if (!r.count) { Toast.show('Nadie por actualizar: no hay personas sin célula y sin servicio que carezcan de fecha.'); return; }
      UI.render();
      Toast.show('Fecha ' + U.isoToEs(r.iso) + ' asignada a ' + r.count + ' persona(s).', { undo: true });
      return;
    }
    if (act === 'export-xlsx') {
      try { const n = Exporter.exportXlsx(); Toast.show('Archivo generado: ' + n); }
      catch (err) { Toast.show('No se pudo exportar: ' + err.message, { tone: 'bad' }); }
      return;
    }
    if (act === 'export-json') { const n = Exporter.exportJson(); Toast.show('Respaldo generado: ' + n); return; }
    if (act === 'open-group') { State.ui.groupId = d.gid; State.ui.tab = 'grupos'; UI.render(); window.scrollTo(0, 0); return; }
    if (act === 'select-group') { State.ui.groupId = d.gid; UI.render(); return; }
    if (act === 'add-group') {
      Modal.open({
        title: 'Nuevo grupo',
        body: '<form data-form="add-group"><label class="field"><span>Nombre del grupo</span><input name="title" type="text" required autofocus placeholder="Ej.: Ministros Renny y Airam"></label><div class="modal-actions"><button type="button" class="btn" data-act="modal-close">Cancelar</button><button type="submit" class="btn primary">Crear grupo</button></div></form>'
      });
      return;
    }
    if (act === 'del-group') {
      const g = State.group(d.gid);
      if (!g) return;
      UI.confirm({
        title: 'Eliminar grupo', danger: true, okLabel: 'Eliminar',
        message: 'Se eliminará el grupo <b>' + U.esc(g.title) + '</b> con sus <b>' + g.people.length + '</b> personas. Podrás deshacerlo.',
        onOk: function () {
          State.snapshot('eliminar grupo ' + g.title);
          State.data.groups = State.data.groups.filter(function (x) { return x.id !== g.id; });
          State.ui.groupId = null; State.ensureGroupSelected(); State.save();
          Modal.close(true); UI.render(); Toast.show('Grupo eliminado.', { undo: true });
        }
      });
      return;
    }
    if (act === 'add-person') { UI.openAddPerson(); return; }
    if (act === 'del-person') {
      const f = State.findPerson(d.pid);
      if (!f) return;
      Macros.removePerson(d.pid);
      UI.render();
      Toast.show('Se eliminó a ' + f.person.nombre + '.', { undo: true });
      return;
    }
    if (act === 'copy-both') {
      const g = State.group(d.gid);
      if (!g) return;
      e.preventDefault();
      const names = Macros.bothList(g);
      if (!names.length) { Toast.show('No hay asistentes a célula y servicio en este grupo.'); return; }
      Clip.copy(g.title + '\n' + names.map(function (n, i) { return (i + 1) + '. ' + n; }).join('\n')).then(function (ok) {
        Toast.show(ok ? 'Lista copiada (' + names.length + ' personas).' : 'No se pudo copiar al portapapeles.', { tone: ok ? '' : 'bad' });
      });
      return;
    }
    if (act === 'copy-summary') {
      const box = el.parentNode.querySelector('.sumbox');
      if (!box) return;
      Clip.copy(box.textContent).then(function (ok) { Toast.show(ok ? 'Resumen copiado.' : 'No se pudo copiar al portapapeles.', { tone: ok ? '' : 'bad' }); });
      return;
    }
    if (act === 'kpi-help') {
      const card = el.closest('.kcard');
      if (card) card.classList.toggle('show-tip');
      return;
    }
    if (act === 'copy-names' || act === 'txt-names') {
      const g = State.group(d.gid);
      if (!g) return;
      const txt = App.namesText(g);
      if (!g.people.length) { Toast.show('Este grupo no tiene personas.'); return; }
      if (act === 'copy-names') {
        Clip.copy(txt).then(function (ok) { Toast.show(ok ? 'Nombres copiados (' + g.people.length + ').' : 'No se pudo copiar al portapapeles.', { tone: ok ? '' : 'bad' }); });
      } else {
        Exporter.download(U.fileSafe('Nombres ' + g.title) + '.txt', new Blob([txt], { type: 'text/plain;charset=utf-8' }));
        Toast.show('Archivo de nombres generado.');
      }
      return;
    }
    if (act === 'copy-all-both') {
      Clip.copy(App.bothText(State.data.groups)).then(function (ok) {
        Toast.show(ok ? 'Listas de todos los grupos copiadas.' : 'No se pudo copiar al portapapeles.', { tone: ok ? '' : 'bad' });
      });
      return;
    }
    if (act === 'clear-filters') {
      const u = State.ui; u.gSearch = ''; u.gEstado = ''; u.gCel = ''; u.gSrv = ''; u.gDouble = false; u.gSort = 'orden';
      UI.render(); return;
    }
    if (act === 'ex-group') { State.ui.exGroup = d.title || ''; State.ui.exDate = ''; State.ui.exPage = 1; UI.render(); return; }
    if (act === 'ex-clear') { State.ui.exGroup = ''; State.ui.exDate = ''; State.ui.exSearch = ''; State.ui.exPage = 1; UI.render(); return; }
    if (act === 'ex-dedupe') {
      const plan = Macros.exDupPlan();
      if (!plan.length) { Toast.show('No se encontraron duplicados en Excluidos.'); return; }
      const rows = plan.slice(0, 60).map(function (x) {
        return '<li><b>' + U.esc(x.dup.nombre) + '</b> <small>(' + U.esc(U.isoToEs(x.dup.fecha) || 'sin fecha') + ')</small> ≈ ' + U.esc(x.keep.nombre) + ' <small>(' + U.esc(U.isoToEs(x.keep.fecha) || 'sin fecha') + ') · ' + U.esc(x.block.title) + (x.exact ? '' : ' · similar') + '</small></li>';
      }).join('');
      UI.confirm({
        title: 'Eliminar duplicados de Excluidos', okLabel: 'Eliminar ' + plan.length, danger: true,
        message: 'Se encontraron <b>' + plan.length + '</b> registro(s) duplicado(s) o similares dentro del mismo grupo. Se eliminará el de la izquierda y se conserva el más reciente (a la derecha).' +
          '<ul class="dup-list">' + rows + '</ul>' + (plan.length > 60 ? '<small>…y ' + (plan.length - 60) + ' más.</small>' : '') + '<small>Podrás deshacerlo.</small>',
        onOk: function () {
          const n = Macros.exDupApply(Macros.exDupPlan());
          Modal.close(true); UI.render();
          Toast.show(n + ' duplicado(s) eliminado(s) de Excluidos.', { undo: true });
        }
      });
      return;
    }
    if (act === 'ex-page') { State.ui.exPage += parseInt(d.dir, 10) || 0; UI.render(); window.scrollTo(0, 0); return; }
    if (act === 'ex-del') {
      let found = null;
      State.data.excluidos.forEach(function (b) { b.people.forEach(function (p, i) { if (p.id === d.pid) found = { b: b, i: i, p: p }; }); });
      if (!found) return;
      State.snapshot('eliminar excluido ' + found.p.nombre);
      found.b.people.splice(found.i, 1);
      Macros.renumber(found.b);
      State.save(); UI.render();
      Toast.show('Registro eliminado de Excluidos.', { undo: true });
      return;
    }
    if (act === 'date-chip') {
      const inp = document.querySelector('#modal-root input[name="date"]');
      if (inp) inp.value = d.iso;
      return;
    }
    if (act === 'blank-all' || act === 'blank-group') {
      const all = act === 'blank-all', tg = all ? null : State.group(d.gid);
      UI.confirm({
        title: 'Poner asistencias en NO', okLabel: 'Poner en NO',
        message: all ? 'Todas las personas de todos los grupos quedarán con Célula y Servicio en <b>NO</b>; las fechas de falta anteriores se conservan. Podrás deshacerlo.' : 'Todas las personas de <b>' + U.esc(tg ? tg.title : '') + '</b> quedarán en <b>NO</b>; las fechas de falta anteriores se conservan. Podrás deshacerlo.',
        onOk: function () {
          State.snapshot('poner asistencias en NO');
          const gs = all ? State.data.groups : (tg ? [tg] : []);
          State.savePrev(gs);
          Model.blankAttendance({ groups: gs }, true);
          State.save(); Modal.close(true); UI.render(); Toast.show('Asistencias en NO.', { undo: true });
        }
      });
      return;
    }
    if (act === 'reset-data') {
      UI.confirm({
        title: 'Restablecer datos', danger: true, okLabel: 'Restablecer',
        message: 'Se descartarán los cambios y se volverá a los datos del archivo original incluido en la aplicación. Podrás deshacerlo.',
        onOk: function () {
          State.snapshot('restablecer datos');
          State.data = Model.seedData();
          State.ui.groupId = null; State.ensureGroupSelected(); State.save();
          Modal.close(true); UI.render(); Toast.show('Datos restablecidos.', { undo: true });
        }
      });
      return;
    }
  },

  onChange(e) {
    const el = e.target;
    // edición de personas
    if (el.matches && el.matches('[data-edit="persona"]')) {
      const f = State.findPerson(el.getAttribute('data-pid'));
      if (!f) return;
      const field = el.getAttribute('data-field'), p = f.person;
      if (field === 'nombre') {
        const v = U.clean(el.value);
        if (!v) { Toast.show('El nombre no puede quedar vacío.', { tone: 'bad' }); el.value = p.nombre; return; }
        p.nombre = v;
      } else if (field === 'celula' || field === 'servicio') { Rules.setAtt(p, field, el.value); }
      else if (field === 'estado') { p.estado = U.up(el.value); }
      else if (field === 'fecha') { p.fecha = U.toISO(el.value); Rules.syncFecha(p); }
      else if (field === 'tel') { p.tel = Phone.format(el.value).text; }
      State.saveSoon();
      UI.refreshRow(p.id, el.tagName === 'SELECT' ? field : null);
      return;
    }
    if (el.matches && el.matches('[data-group-title]')) {
      const g = State.group(el.getAttribute('data-group-title'));
      const v = U.clean(el.value);
      if (!g) return;
      if (!v) { el.value = g.title; Toast.show('El nombre del grupo no puede quedar vacío.', { tone: 'bad' }); return; }
      State.snapshot('renombrar grupo');
      g.title = v; State.saveSoon(); UI.refreshGroupParts(); UI.refreshHeader();
      return;
    }
    if (el.matches && el.matches('[data-ex-restore]')) {
      const gid = el.value, pid = el.getAttribute('data-ex-restore');
      if (!gid) return;
      const tg = State.group(gid);
      let found = null;
      State.data.excluidos.forEach(function (b) { b.people.forEach(function (p, i) { if (p.id === pid) found = { b: b, i: i, p: p }; }); });
      if (!tg || !found) return;
      State.snapshot('restaurar a ' + found.p.nombre);
      found.b.people.splice(found.i, 1);
      Macros.renumber(found.b);
      const np = Model.person({ nombre: found.p.nombre, celula: found.p.celula, servicio: found.p.servicio, estado: found.p.estado, fecha: found.p.fecha, tel: found.p.tel });
      tg.people.push(np);
      Macros.renumber(tg);
      State.save(); UI.render();
      Toast.show(found.p.nombre + ' restaurado en “' + tg.title + '”.', { undo: true });
      return;
    }
    if (el.matches && el.matches('[data-filter]')) {
      const k = el.getAttribute('data-filter');
      State.ui[k] = el.type === 'checkbox' ? el.checked : el.value;
      const g = State.currentGroup();
      if (g) { document.getElementById('g-tbody').innerHTML = UI.tbodyHtml(g); UI.updateCount(); }
      return;
    }
    if (el.matches && el.matches('[data-exfilter]')) {
      if (el.getAttribute('data-exfilter') === 'exSearch') return; // ya se aplica en el evento input
      State.ui[el.getAttribute('data-exfilter')] = el.value; State.ui.exPage = 1; UI.render(); return;
    }
    if (el.matches && el.matches('[data-ex-group-select]')) {
      const box = document.getElementById('ex-dates');
      if (box) box.innerHTML = UI.datesChips(el.value);
      return;
    }
  },
  onInput(e) {
    const el = e.target;
    if (el.matches && el.matches('[data-meta]')) {
      State.data.meta[el.getAttribute('data-meta')] = el.value;
      State.saveSoon(); UI.refreshHeader(); return;
    }
    if (el.matches && el.matches('[data-filter="gSearch"]')) {
      State.ui.gSearch = el.value;
      const g = State.currentGroup();
      if (g) { document.getElementById('g-tbody').innerHTML = UI.tbodyHtml(g); UI.updateCount(); }
      return;
    }
    if (el.matches && el.matches('[data-exfilter="exSearch"]')) {
      State.ui.exSearch = el.value; State.ui.exPage = 1;
      const pos = el.selectionStart;
      UI.render();
      const nx = document.querySelector('[data-exfilter="exSearch"]');
      if (nx) { nx.focus(); try { nx.setSelectionRange(pos, pos); } catch (err) { /* noop */ } }
    }
  },

  onSubmit(e) {
    const form = e.target.closest('form[data-form]');
    if (!form) return;
    e.preventDefault();
    const kind = form.getAttribute('data-form');
    const fd = new FormData(form);
    const out = document.getElementById('tool-result');
    const say = function (html, tone) { if (out) out.innerHTML = '<div class="notice ' + (tone || '') + '">' + html + '</div>'; };

    if (kind === 'confirm') { const cb = App.pendingConfirm; App.pendingConfirm = null; if (cb) cb(); return; }

    if (kind === 'mark') {
      App.runMark(form.getAttribute('data-tool'), String(fd.get('text') || ''), String(fd.get('scope') || 'all'), fd.get('ai') === 'on', say, form);
      return;
    }
    if (kind === 'mark-review') {
      const job = App.markJob;
      if (!job) { Modal.close(); return; }
      const r = Macros.markApply(job.tool, job.entries, function (i) { const v = fd.get('m_' + i); return v == null ? '' : String(v); });
      App.markJob = null;
      UI.render();
      Modal.open({ title: 'Resultado', body: '<div class="notice ' + (r.notFound.length ? 'warn' : 'ok') + '">' + UI.markResultHtml(r) + '</div><div class="modal-actions"><button type="button" class="btn primary" data-act="modal-close">Cerrar</button></div>' });
      return;
    }
    if (kind === 'exclude') {
      const r = Macros.exclude(fd.get('group'), fd.get('date'));
      if (!r.ok) { say(U.esc(r.error), 'bad'); return; }
      if (!r.count) { say('No se encontraron faltas en el grupo “' + U.esc(r.group) + '” para el ' + U.isoToEs(r.iso) + '.', 'warn'); return; }
      UI.render();
      const box = document.getElementById('ex-dates');
      if (box) box.innerHTML = UI.datesChips(fd.get('group'));
      say('<b>¡Proceso completado!</b> Se movieron ' + r.count + ' registro(s) de “' + U.esc(r.group) + '” a la hoja Excluidos y se renumeró el grupo.<br><button type="button" class="link" data-act="undo">Deshacer este cambio</button>', 'ok');
      return;
    }
    if (kind === 'add-person') {
      const g = State.currentGroup();
      const r = Macros.addPerson(g ? g.id : '', { nombre: fd.get('nombre'), estado: fd.get('estado'), celula: fd.get('celula'), servicio: fd.get('servicio'), tel: fd.get('tel'), force: fd.get('force') });
      if (!r.ok && r.dup) {
        const w = document.getElementById('dup-warn'), f = e.target.elements.force;
        if (w) { w.hidden = false; w.textContent = r.error + (r.dup.exact ? ' No se agregó para evitar duplicados.' + (r.dup.where === 'excluido' ? ' Usa Asis. célula/servicio para devolverla a su grupo.' : '') : ' Pulsa “Agregar” de nuevo si es otra persona.'); }
        if (f) f.value = r.dup.exact ? '' : U.key(fd.get('nombre'));
        return;
      }
      if (!r.ok) { Toast.show(r.error, { tone: 'bad' }); return; }
      Modal.close(true); UI.render();
      Toast.show('Persona agregada.', { undo: true });
      return;
    }
    if (kind === 'add-group') {
      const title = U.clean(fd.get('title'));
      if (!title) return;
      State.snapshot('nuevo grupo');
      const g = Model.group({ title: title, people: [] });
      State.data.groups.push(g);
      State.ui.groupId = g.id; State.ui.tab = 'grupos';
      State.save(); Modal.close(true); UI.render();
      Toast.show('Grupo creado.', { undo: true });
      return;
    }
    if (kind === 'add-estado') {
      const v = U.up(fd.get('estado'));
      if (!v) return;
      if (State.data.listas.estados.indexOf(v) === -1) { State.snapshot('nuevo estado'); State.data.listas.estados.push(v); State.save(); }
      UI.render(); return;
    }
    if (kind === 'import-apply') {
      const parsed = App.pending;
      if (!parsed) { Modal.close(); return; }
      const iopts = { mode: fd.get('mode') === 'replace' ? 'replace' : 'merge', withMeta: fd.get('meta') === 'on', withExcluidos: fd.get('exc') === 'on' };
      App.finishImport(parsed, Importer.apply(parsed, iopts));
      return;
    }
    if (kind === 'github') {
      const btn = form.querySelector('button[type="submit"]');
      if (btn) btn.disabled = true;
      say('Subiendo…', '');
      GitHub.upload({ owner: U.clean(fd.get('owner')), repo: U.clean(fd.get('repo')), folder: U.clean(fd.get('folder')), operator: U.clean(fd.get('operator')), fileName: U.clean(fd.get('fileName')), token: String(fd.get('token') || '').trim() })
        .then(function () { say('<b>¡Sincronización exitosa!</b> El archivo quedó en el repositorio.', 'ok'); })
        .catch(function (err) { say('<b>No se pudo subir:</b> ' + U.esc(err && err.message ? err.message : err), 'bad'); })
        .then(function () { if (btn) btn.disabled = false; const t = form.querySelector('input[name="token"]'); if (t) t.value = ''; });
      return;
    }
  },

  bindDrop() {
    const ov = document.getElementById('drop-overlay');
    let depth = 0;
    const hasFiles = function (e) { return e.dataTransfer && Array.prototype.indexOf.call(e.dataTransfer.types || [], 'Files') !== -1; };
    window.addEventListener('dragenter', function (e) { if (!hasFiles(e)) return; e.preventDefault(); depth++; ov.classList.add('show'); });
    window.addEventListener('dragover', function (e) { if (!hasFiles(e)) return; e.preventDefault(); });
    window.addEventListener('dragleave', function (e) { if (!hasFiles(e)) return; depth = Math.max(0, depth - 1); if (!depth) ov.classList.remove('show'); });
    window.addEventListener('drop', function (e) {
      if (!hasFiles(e)) return;
      e.preventDefault(); depth = 0; ov.classList.remove('show');
      const f = e.dataTransfer.files && e.dataTransfer.files[0];
      if (f) App.handleFile(f);
    });
  },

  init() {
    State.init();
    document.addEventListener('click', App.onClick);
    document.addEventListener('change', App.onChange);
    document.addEventListener('input', App.onInput);
    document.addEventListener('submit', App.onSubmit);
    document.addEventListener('keydown', function (e) {
      if (e.key === 'Escape' && Modal.isOpen()) { Modal.close(); return; }
      if ((e.key === 'Enter' || e.key === ' ') && e.target && e.target.id === 'dropzone') { e.preventDefault(); document.getElementById('file-input').click(); }
    });
    const fi = document.getElementById('file-input');
    fi.addEventListener('change', function () {
      const f = fi.files && fi.files[0];
      fi.value = '';
      if (f) App.handleFile(f);
    });
    App.bindDrop();
    window.addEventListener('beforeunload', function () { State.save(); });
    UI.render();
    if (typeof XLSX === 'undefined') {
      Toast.show('SheetJS aún no cargó: la carga/exportación de Excel se activará cuando haya conexión.', { tone: 'warn', ms: 8000 });
    }
  }
};

/* FX: dispara las animaciones de entrada solo al cambiar de vista/grupo y añade ripple en botones */
(function () {
  var last = null, tm = null;
  var base = UI.render;
  UI.render = function () {
    var v = document.getElementById('view');
    var key = State.ui.tab + '|' + State.ui.groupId + '|' + State.ui.exGroup;
    var fresh = key !== last;
    last = key;
    if (v) {
      clearTimeout(tm);
      v.classList.toggle('enter-anim', fresh);
      if (fresh) tm = setTimeout(function () { v.classList.remove('enter-anim'); }, 1900);
    }
    return base.apply(this, arguments);
  };
  document.addEventListener('pointerdown', function (e) {
    var b = e.target.closest && e.target.closest('.btn, .tbtn, .tool-card');
    if (!b || b.disabled) return;
    if (window.matchMedia && window.matchMedia('(prefers-reduced-motion: reduce)').matches) return;
    var r = b.getBoundingClientRect(), s = Math.max(r.width, r.height);
    var d = document.createElement('span');
    d.className = 'fx-ripple';
    d.style.cssText = 'width:' + s + 'px;height:' + s + 'px;left:' + (e.clientX - r.left - s / 2) + 'px;top:' + (e.clientY - r.top - s / 2) + 'px';
    b.appendChild(d);
    setTimeout(function () { if (d.parentNode) d.parentNode.removeChild(d); }, 700);
  }, true);
})();

Print.init();
App.init();

})();
