/* Visir
   - Tareas y secciones: Todoist (API v1, endpoint /sync)
   - Datos propios de la app (etiquetas, ...): almacén local por colecciones,
     sincronizado con OneDrive personal (carpeta de la app) si el usuario lo conecta
*/
(() => {
  'use strict';

  // iPhone/iPad: Safari amplía la página al tocar un campo con letra de menos de 16 px y no la
  // devuelve a su tamaño. Con maximum-scale=1 no lo hace; pellizcar para ampliar sigue funcionando en iOS.
  if (/iPad|iPhone|iPod/.test(navigator.userAgent) || (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1)) {
    const vp = document.querySelector('meta[name="viewport"]');
    if (vp && !/maximum-scale/.test(vp.content)) vp.content += ', maximum-scale=1';
    // Safari recuerda el zoom de la pestaña al recargar; reaplicar la etiqueta lo devuelve a 1
    const reset = () => {
      if (!vp) return;
      const base = vp.content.replace(/,\s*maximum-scale=1/, '');
      vp.content = base;
      requestAnimationFrame(() => { vp.content = base + ', maximum-scale=1'; });
    };
    window.addEventListener('pageshow', () => setTimeout(reset, 50));
    setTimeout(reset, 300);
  }

  // La página no se desplaza nunca: cada pantalla se desplaza por dentro. Si el navegador del móvil la
  // deja movida (al recargar, al cerrar el teclado o al esconder la barra de direcciones), la cabecera
  // queda fuera de la pantalla y no hay forma de volver a ella: se devuelve arriba. Mientras se escribe
  // en un campo no se toca, porque el navegador la mueve para que el campo quede a la vista del teclado.
  if ('scrollRestoration' in history) history.scrollRestoration = 'manual';
  const escribiendo = () => { const a = document.activeElement; return !!a && /^(INPUT|TEXTAREA|SELECT)$/.test(a.tagName); };
  const alInicio = () => {
    if (escribiendo()) return;
    const de = document.documentElement, b = document.body;
    if (window.scrollY || window.scrollX || de.scrollTop || (b && b.scrollTop)) { window.scrollTo(0, 0); de.scrollTop = 0; if (b) b.scrollTop = 0; }
  };
  window.addEventListener('scroll', alInicio, { passive: true });
  window.addEventListener('pageshow', () => setTimeout(alInicio, 60));
  window.addEventListener('resize', () => setTimeout(alInicio, 60));
  document.addEventListener('focusout', () => setTimeout(alInicio, 150));
  if (window.visualViewport) window.visualViewport.addEventListener('resize', () => setTimeout(alInicio, 60));

  // Si la política de seguridad (CSP de index.html) bloquea algo, se avisa y queda en la Auditoría
  // con el dominio, para añadirlo a la lista si es legítimo
  const cspVistos = new Set();
  document.addEventListener('securitypolicyviolation', e => {
    let quien = String(e.blockedURI || '');
    try { quien = /^https?:/.test(quien) ? new URL(quien).host : quien; } catch (err) { /* tal cual */ }
    const clave = e.effectiveDirective + ' ' + quien;
    if (cspVistos.has(clave)) return;
    cspVistos.add(clave);
    setTimeout(() => {
      try {
        toast('La política de seguridad ha bloqueado «' + (quien || 'algo') + '». Si algo no funciona, díselo a quien mantiene Visir.', 'error', null, 12000);
        audit('visir', 'error', 'Bloqueado por la política de seguridad: ' + (quien || '(sin dirección)'), { detalle: ['Regla: ' + e.effectiveDirective] });
      } catch (err) { /* la app aún no ha arrancado */ }
    }, 0);
  });

  const API_URL = 'https://api.todoist.com/api/v1/sync';
  const KEYS = {
    token: 'mp.todoist.token',
    cache: 'mp.todoist.cache',
    datos: 'mp.datos',
    base: 'mp.datos.base',
    onedrive: 'mp.onedrive',
    google: 'mp.google',
    planner: 'mp.planner',
    calendar: 'mp.calendar',
    ui: 'mp.ui'
  };
  const LEGACY_TAGS_KEY = 'mp.tags'; // formato anterior de las etiquetas, se migra al almacén
  const SCHEMA = 1; // versión del formato del almacén
  const GRAPH_FILE = 'https://graph.microsoft.com/v1.0/me/drive/special/approot:/datos.json';
  const OD_SCOPES = ['Files.ReadWrite.AppFolder', 'User.Read'];
  const PALETTE = ['#DBF266', '#7FA2E0', '#F2B35B', '#B39DF0', '#5CCFB8', '#F0857A',
                   '#E68AC4', '#8BD17C', '#6FC3E8', '#D9A77A', '#F5D76E', '#C9D0DC'];
  const SMALL = window.matchMedia('(max-width: 1099px)');

  // ---------- almacenamiento local ----------
  const store = {
    get(key, fallback) {
      try {
        const raw = localStorage.getItem(key);
        return raw ? JSON.parse(raw) : fallback;
      } catch (e) { return fallback; }
    },
    set(key, value) {
      try { localStorage.setItem(key, JSON.stringify(value)); }
      catch (e) { toast('No se pudo guardar en este navegador.', 'error'); }
    }
  };

  // ---------- estado ----------
  const S = {
    token: store.get(KEYS.token, ''),
    data: store.get(KEYS.cache, null),
    datos: loadDatos(),
    tags: null,
    od: Object.assign({ clientId: '', account: '', etag: null, syncedAt: null }, store.get(KEYS.onedrive, {})),
    odBase: store.get(KEYS.base, null),
    odState: 'idle', // idle | syncing | login | error
    gg: Object.assign({ clientId: '', account: '', token: null, exp: 0, syncedAt: null }, store.get(KEYS.google, {})),
    pl: Object.assign({ account: '', plans: [], planId: null, buckets: [], tasks: null, cats: {}, syncedAt: null }, store.get(KEYS.planner, {})),
    plState: 'idle', // idle | syncing | login | error
    cal: Object.assign({ events: [], from: null, to: null, syncedAt: null }, store.get(KEYS.calendar, {})),
    calState: 'idle', // idle | syncing | error
    ggState: 'idle', // idle | syncing | login | error
    ui: Object.assign({ sidebarHidden: false, projectId: null, view: 'personal' }, store.get(KEYS.ui, {})),
    filter: new Set(),
    syncing: false,
    editing: null,
    sortables: []
  };

  function normalizeTags(t) {
    const out = { list: [], assign: {} };
    if (!t || typeof t !== 'object') return out;
    if (Array.isArray(t.list)) {
      out.list = t.list
        .filter(x => x && typeof x.id === 'string' && typeof x.name === 'string' && isHex(x.color))
        .map(x => ({ id: x.id, name: x.name.slice(0, 40), color: x.color }));
    }
    if (t.assign && typeof t.assign === 'object') {
      for (const [k, v] of Object.entries(t.assign)) {
        if (Array.isArray(v)) out.assign[k] = v.filter(id => typeof id === 'string');
      }
    }
    return out;
  }

  S.tags = tagsFromDoc(S.datos);

  // ---------- almacén de datos de la app ----------
  // Documento: { schema, colecciones: { [nombre]: { [id]: registro } } }.
  // Cada registro lleva su id; la fusión con OneDrive trabaja registro a registro.
  function emptyDoc() { return { schema: SCHEMA, colecciones: {} }; }

  function normalizeDoc(d) {
    const out = emptyDoc();
    if (!d || typeof d !== 'object') return out;
    out.schema = Number.isInteger(d.schema) ? d.schema : SCHEMA;
    const cols = d.colecciones && typeof d.colecciones === 'object' ? d.colecciones : {};
    for (const [name, recs] of Object.entries(cols)) {
      if (!recs || typeof recs !== 'object' || Array.isArray(recs)) continue;
      out.colecciones[name] = {};
      for (const [id, r] of Object.entries(recs)) {
        if (r && typeof r === 'object' && r.id === id) out.colecciones[name][id] = r;
      }
    }
    return out;
  }

  function loadDatos() {
    const saved = store.get(KEYS.datos, null);
    if (saved) return normalizeDoc(saved);
    // Primera vez con el almacén: se traen las etiquetas del formato anterior
    const doc = emptyDoc();
    writeTags(doc, normalizeTags(store.get(LEGACY_TAGS_KEY, null)));
    store.set(KEYS.datos, doc);
    return doc;
  }

  // Etiquetas en el almacén: "etiquetas" ({id, name, color}), "asignaciones" ({id: taskId, tags: [...]})
  // y el orden aparte, en "orden" ({id: 'etiquetas', ids: [...]}), para que reordenar o borrar
  // no cuente como cambio en cada etiqueta al fusionar con otro dispositivo.
  function writeTags(doc, tags) {
    const etiquetas = {}, asignaciones = {};
    for (const t of tags.list) etiquetas[t.id] = { id: t.id, name: t.name, color: t.color };
    for (const [taskId, ids] of Object.entries(tags.assign)) {
      if (taskId.startsWith('tmp-') || !ids.length) continue;
      asignaciones[taskId] = { id: taskId, tags: ids.slice() };
    }
    doc.colecciones.etiquetas = etiquetas;
    doc.colecciones.asignaciones = asignaciones;
    doc.colecciones.orden = Object.assign({}, doc.colecciones.orden, { etiquetas: { id: 'etiquetas', ids: tags.list.map(t => t.id) } });
  }

  function tagsFromDoc(doc) {
    const ord = ((doc.colecciones.orden || {}).etiquetas || {}).ids || [];
    const pos = id => { const i = ord.indexOf(id); return i < 0 ? Infinity : i; };
    const et = Object.values(doc.colecciones.etiquetas || {}).sort((a, b) => pos(a.id) - pos(b.id) || a.name.localeCompare(b.name));
    const assign = {};
    for (const r of Object.values(doc.colecciones.asignaciones || {})) assign[r.id] = r.tags;
    return normalizeTags({ list: et, assign });
  }

  // JSON con las claves ordenadas, para comparar registros sin depender del orden de las propiedades
  function stable(v) {
    if (v === undefined) return '';
    if (Array.isArray(v)) return '[' + v.map(stable).join(',') + ']';
    if (v && typeof v === 'object') return '{' + Object.keys(v).sort().map(k => JSON.stringify(k) + ':' + stable(v[k])).join(',') + '}';
    return JSON.stringify(v);
  }

  // Fusión a tres bandas, registro a registro: si solo cambió un lado gana ese cambio
  // (también los borrados); si cambiaron los dos, gana este dispositivo.
  function mergeDocs(base, local, remote) {
    const out = emptyDoc();
    out.schema = Math.max(local.schema, remote.schema);
    const names = new Set([...Object.keys(base.colecciones), ...Object.keys(local.colecciones), ...Object.keys(remote.colecciones)]);
    for (const name of names) {
      const b = base.colecciones[name] || {}, l = local.colecciones[name] || {}, r = remote.colecciones[name] || {};
      const res = {};
      for (const id of new Set([...Object.keys(b), ...Object.keys(l), ...Object.keys(r)])) {
        const sb = stable(b[id]), sl = stable(l[id]), sr = stable(r[id]);
        const pick = sl === sb ? r[id] : (sr === sb ? l[id] : l[id]);
        if (pick !== undefined) res[id] = pick;
      }
      out.colecciones[name] = res;
    }
    return out;
  }

  const saveDatos = () => { auditarDatos(); store.set(KEYS.datos, S.datos); odSchedulePush(); calSchedule(); };

  // ---------- auditoría ----------
  // Colección "auditoria" del almacén (se comparte entre dispositivos por OneDrive):
  // { id, ts, disp, fuente, tipo: 'cambio'|'sync'|'error'|'conexion', texto, detalle?: [..], auto?, fuentes? }.
  // Pasados 90 días (o por encima de 5.000 entradas) se archiva en OneDrive, en logs/AAAA-MM.txt.
  const AUD_DIAS = 90, AUD_MAX = 5000;
  const AUD_FUENTES = { visir: ['Visir', '#DBF266'], todoist: ['Todoist', '#F2A65A'], planner: ['Planner', '#7FA2E0'], contactos: ['Contactos', '#6FC3E8'],
    calendario: ['Calendario', '#8BD17C'], onedrive: ['OneDrive', '#5F7FC0'], google: ['Google', '#C9B6F2'], notas: ['Notas', '#F2C14E'] };
  // Nombre del dispositivo: el que ponga el usuario en Ajustes o, si no, sistema y navegador
  // (el navegador no deja leer el nombre del equipo)
  function dispAuto() {
    const ua = navigator.userAgent || '';
    const ipad = /iPad/.test(ua) || (/Macintosh/.test(ua) && navigator.maxTouchPoints > 1);
    const so = ipad ? 'iPad' : /iPhone/.test(ua) ? 'iPhone' : /Android/.test(ua) ? 'Android' : /Windows/.test(ua) ? 'Windows' : /Mac OS X|Macintosh/.test(ua) ? 'Mac' : /Linux/.test(ua) ? 'Linux' : 'Otro';
    const nav = /Edg\//.test(ua) ? 'Edge' : /OPR\//.test(ua) ? 'Opera' : /Firefox\/|FxiOS/.test(ua) ? 'Firefox' : /Chrome\/|CriOS/.test(ua) ? 'Chrome' : /Safari\//.test(ua) ? 'Safari' : 'Navegador';
    return so + ' · ' + nav;
  }
  const dispNombre = () => (store.get('mp.dispositivo', {}).nombre || '').trim() || dispAuto();
  let audRender = null;
  function audit(fuente, tipo, texto, opts = {}) {
    const ts = Date.now();
    const rec = { id: 'a' + ts.toString(36) + Math.random().toString(36).slice(2, 7), ts, disp: dispNombre(), fuente, tipo, texto: String(texto || '').slice(0, 300) };
    if (opts.detalle && opts.detalle.length) rec.detalle = opts.detalle.slice(0, 300).map(x => String(x).slice(0, 300));
    if (opts.auto) rec.auto = true;
    if (opts.fuentes) rec.fuentes = opts.fuentes;
    S.datos.colecciones.auditoria = Object.assign({}, S.datos.colecciones.auditoria, { [rec.id]: rec });
    store.set(KEYS.datos, S.datos);
    audProgramarSubida();
    if (S.ui && S.ui.view === 'auditoria') { clearTimeout(audRender); audRender = setTimeout(() => { if (S.ui.view === 'auditoria') renderAuditoria(); }, 200); }
  }
  const plural = (n, uno, varios) => n + ' ' + (n === 1 ? uno : (varios || uno + 's'));
  // Resultado de una sincronización ({ fuente, detalle: [...], error }). Las automáticas se registran solo
  // si traen cambios o fallan; las del botón Sincronizar las registra el botón, todas juntas.
  // Una sesión caducada (kind 'login') no es un error: se anota «hay que reconectar» y, al reconectar,
  // se registra la conexión. Las automáticas con la sesión caducada no registran nada.
  function finSync(fuente, opts, detalle, error, kind) {
    const nombre = AUD_FUENTES[fuente][0];
    const reconectar = !!error && kind === 'login';
    const res = { fuente, detalle: detalle || [], error: error && !reconectar ? error : null, reconectar };
    res.texto = reconectar ? nombre + ': hay que reconectar (sesión caducada)'
      : error ? nombre + ': ' + error : nombre + ': ' + (res.detalle.length ? plural(res.detalle.length, 'cambio') : 'sin cambios');
    if (reconectar) return res;
    if (!opts.manual && (error || res.detalle.length)) audit(fuente, error ? 'error' : 'sync', res.texto, { detalle: error ? null : res.detalle, auto: true });
    if (opts.manual && error) audit(fuente, 'error', res.texto);
    return res;
  }
  // Diferencias entre dos listas por id: [nuevos, quitados, cambiados]
  function difLista(prev, next, nombre, firma) {
    const a = new Map((prev || []).map(x => [x.id, x])), b = new Map((next || []).map(x => [x.id, x]));
    const out = [];
    for (const [id, x] of b) if (!a.has(id)) out.push(['nuevo', x]); else if (firma(a.get(id)) !== firma(x)) out.push(['cambio', x]);
    for (const [id, x] of a) if (!b.has(id)) out.push(['fuera', x]);
    return out.map(([k, x]) => [k, nombre(x)]);
  }

  // Cambios en los datos propios de la app: se comparan con la última foto, registro a registro
  const AUD_FUERA = new Set(['auditoria', 'contactos', 'gruposContactos']); // los contactos los registra su sincronización
  let audSnap = null;
  function snapDatos(doc) {
    const out = {};
    for (const [n, col] of Object.entries((doc || S.datos).colecciones)) {
      if (AUD_FUERA.has(n)) continue;
      out[n] = {};
      for (const [id, r] of Object.entries(col || {})) out[n][id] = stable(r);
    }
    return out;
  }
  function difSnaps(prev, now) {
    const out = [];
    for (const n of new Set([...Object.keys(prev), ...Object.keys(now)])) {
      const a = prev[n] || {}, b = now[n] || {};
      const cuenta = { alta: 0, cambio: 0, baja: 0 }; // trayectos del coche: se resumen («N trayectos añadidos»)
      for (const id of new Set([...Object.keys(a), ...Object.keys(b)])) {
        if (a[id] === b[id]) continue;
        const kind = a[id] === undefined ? 'alta' : b[id] === undefined ? 'baja' : 'cambio';
        if (n === 'trayectos') { cuenta[kind]++; continue; }
        let rec = {};
        try { rec = JSON.parse(b[id] || a[id]) || {}; } catch (e) { /* registro raro */ }
        const t = describeRegistro(n, id, kind, rec);
        if (t) out.push(t);
      }
      if (n === 'trayectos') {
        if (cuenta.alta) out.push(plural(cuenta.alta, 'trayecto del coche añadido', 'trayectos del coche añadidos'));
        if (cuenta.cambio) out.push(plural(cuenta.cambio, 'trayecto del coche modificado', 'trayectos del coche modificados'));
        if (cuenta.baja) out.push(plural(cuenta.baja, 'trayecto del coche borrado', 'trayectos del coche borrados'));
      }
    }
    return out;
  }
  function describeRegistro(n, id, kind, r) {
    const verbo = { alta: 'añadido', cambio: 'modificado', baja: 'borrado' }[kind];
    const verba = { alta: 'añadida', cambio: 'modificada', baja: 'borrada' }[kind];
    const q = x => '«' + String(x || '').slice(0, 80) + '»';
    const tarea = tid => { const t = tareaNombre(tid); return t ? q(t) : 'una tarea'; };
    const contacto = cid => { const c = (S.datos.colecciones.contactos || {})[cid]; return c ? c.nombre : 'un contacto'; };
    switch (n) {
      case 'gastos': return 'Gasto ' + q(r.concepto) + ' ' + verbo;
      case 'pagos': return 'Pago de ' + q(r.concepto) + (r.fecha ? ' (' + r.fecha + ')' : '') + ' ' + verbo;
      case 'repostajes': return 'Repostaje del ' + (r.fecha || '') + ' ' + verbo;
      case 'consumos': return 'Factura de ' + (r.tipo || 'consumo') + (r.fin ? ' hasta ' + r.fin : '') + ' ' + verba;
      case 'santos': return 'Santo ' + q(r.nombre) + ' ' + verbo;
      case 'diasSenalados': return r.quitado ? 'Día señalado ' + q((SENALADOS_BASE.find(b => b.id === id) || {}).nombre || id) + ' quitado' : 'Día señalado ' + q(r.nombre) + ' ' + verbo;
      case 'festivos': return r.quitado ?'Festivo oficial del ' + (r.fecha || id) + ' quitado' : 'Festivo ' + q(r.nombre) + ' (' + (r.fecha || id) + ') ' + verbo;
      case 'etiquetas': return 'Etiqueta ' + q(r.name) + ' ' + verba;
      case 'asignaciones': return String(id).startsWith('tmp-') ? null : 'Etiquetas de la tarea ' + tarea(id) + ' cambiadas';
      case 'orden': return 'Orden de las etiquetas cambiado';
      case 'prioridades': return 'Prioridad de la tarea ' + tarea(id) + ': ' + (kind === 'baja' ? 'quitada' : 'P' + r.p);
      case 'cumpledias': return kind === 'baja' ? 'Dejar de seguir en Cumples: ' + contacto(id) : kind === 'alta' ? 'Seguir en Cumples: ' + contacto(id) : null;
      case 'personas': return 'Persona ' + q(r.name) + ' ' + verba;
      case 'coloresContactos': return 'Color de la categoría ' + q((grupoMap()[id]) || id) + ' cambiado';
      case 'fechasTareas': return kind === 'baja' ? 'Fecha de la tarea ' + tarea(id) + ' pasada al calendario' : 'Fecha en el calendario de la tarea ' + tarea(id) + (kind === 'alta' ? ' puesta' : ' cambiada');
      case 'duracionTareas': return kind === 'baja' ? 'Duración de la tarea ' + tarea(id) + ' quitada' : 'Duración de la tarea ' + tarea(id) + ': ' + (r.dias ? r.dias + ' días' : r.min + ' min');
      case 'ajustes': return id === 'calendario' ? 'Calendario elegido: ' + q(r.nombre) : id === 'heima' ? 'Dirección de Heima ' + (r.url ? 'cambiada' : 'quitada') : 'Ajuste ' + q(id) + ' ' + verbo;
      default: return n + ' ' + q(id) + ' ' + verbo;
    }
  }
  function auditarDatos() {
    const now = snapDatos();
    if (!audSnap) { audSnap = now; return; }
    const det = difSnaps(audSnap, now);
    audSnap = now;
    if (!det.length) return;
    const ts = Date.now();
    const rec = { id: 'a' + ts.toString(36) + Math.random().toString(36).slice(2, 7), ts, disp: dispNombre(), fuente: 'visir', tipo: 'cambio',
      texto: det.length === 1 ? det[0] : plural(det.length, 'cambio') + ' en Visir' };
    if (det.length > 1) rec.detalle = det.slice(0, 300);
    S.datos.colecciones.auditoria = Object.assign({}, S.datos.colecciones.auditoria, { [rec.id]: rec });
    if (S.ui && S.ui.view === 'auditoria') { clearTimeout(audRender); audRender = setTimeout(() => { if (S.ui.view === 'auditoria') renderAuditoria(); }, 200); }
  }

  // Excepción a la sincronización manual (decisión del usuario), solo para la Auditoría:
  // - cada registro (cambio, sincronización, conexión…) se envía a OneDrive al momento: segundo y medio
  //   después, para juntar los que llegan de golpe. Sin registros no se envía nada; si OneDrive está en
  //   error o con la sesión caducada no se intenta (así un error no provoca otro intento y otro registro);
  // - con la pantalla Auditoría abierta y visible, cada 2 minutos se lee y sube el fichero de OneDrive.
  // Solo OneDrive: Todoist, Planner y Google no se tocan.
  const AUD_SUBIDA_MS = 1500, AUD_REFRESCO_MS = 120000;
  let audSubidaTimer = null, audRefresco = null, audUltimaLectura = 0;
  const audPendiente = () => {
    if (!S.odBase) return Object.keys(S.datos.colecciones.auditoria || {}).length > 0;
    return stable(S.datos.colecciones.auditoria || {}) !== stable(normalizeDoc(S.odBase).colecciones.auditoria || {});
  };
  const odUsable = () => odConnected() && S.odState !== 'login' && S.odState !== 'error';
  function audProgramarSubida() {
    if (!odUsable()) return;
    clearTimeout(audSubidaTimer);
    audSubidaTimer = setTimeout(() => {
      if (!odUsable() || !audPendiente()) return;
      if (S.odState === 'syncing') { audProgramarSubida(); return; } // en cuanto termine la que está en marcha
      syncDatos();
    }, AUD_SUBIDA_MS);
  }
  async function audActualizar(opts = {}) {
    if (!odConnected() || S.odState === 'syncing' || S.odState === 'login') return;
    audUltimaLectura = Date.now();
    await syncDatos(opts);
    if (S.ui.view === 'auditoria') renderAuditoria();
  }
  // Refresco periódico: solo con la Auditoría abierta y la pestaña visible
  function audVigilar() {
    const activa = S.ui.view === 'auditoria' && document.visibilityState === 'visible' && odConnected();
    if (!activa) { clearInterval(audRefresco); audRefresco = null; return; }
    if (!audRefresco) audRefresco = setInterval(() => { if (S.ui.view === 'auditoria' && document.visibilityState === 'visible') audActualizar(); else audVigilar(); }, AUD_REFRESCO_MS);
    if (Date.now() - audUltimaLectura > AUD_REFRESCO_MS) audActualizar();
  }
  document.addEventListener('visibilitychange', () => {
    // Al salir de la app se intenta subir lo pendiente (el móvil suspende la pestaña al poco)
    if (document.visibilityState === 'hidden' && odUsable() && S.odState !== 'syncing' && audPendiente()) { clearTimeout(audSubidaTimer); syncDatos(); }
    audVigilar();
  });

  // Nombres de tareas de Todoist vistos en esta sesión (para describir cambios de tareas que ya no están)
  const nombresTareas = new Map();
  function recordarNombres() { for (const i of (S.data && S.data.items) || []) nombresTareas.set(i.id, cleanTitle(i.content)); }
  const tareaNombre = id => { const i = S.data && S.data.items.find(x => x.id === id); if (i) return cleanTitle(i.content); const pt = (S.pl.tasks || []).find(x => x.id === id); return pt ? pt.title : nombresTareas.get(id) || ''; };
  const saveOd = () => store.set(KEYS.onedrive, S.od);
  const saveTags = () => {
    writeTags(S.datos, S.tags);
    saveDatos();
  };
  // Tras traer cambios de otro dispositivo; conserva las asignaciones de tareas aún sin crear en Todoist
  function applyDatos(doc) {
    const pendientes = Object.entries(S.tags.assign).filter(([k]) => k.startsWith('tmp-'));
    S.datos = doc;
    audSnap = snapDatos(); // lo que llega de fuera lo registra quien lo trae (OneDrive, importar)
    store.set(KEYS.datos, S.datos);
    S.tags = tagsFromDoc(S.datos);
    for (const [k, v] of pendientes) S.tags.assign[k] = v;
  }
  const saveUi = () => store.set(KEYS.ui, S.ui);
  const saveCache = () => { store.set(KEYS.cache, S.data); recordarNombres(); };

  // ---------- utilidades ----------
  function uid() {
    if (window.crypto && crypto.randomUUID) return crypto.randomUUID();
    return 'id-' + Date.now().toString(36) + '-' + Math.random().toString(36).slice(2);
  }
  function isHex(c) { return typeof c === 'string' && /^#[0-9a-fA-F]{6}$/.test(c); }

  // Crea elementos del DOM sin usar innerHTML (los textos de Todoist nunca se interpretan como HTML)
  function h(tag, attrs, ...children) {
    const el = document.createElement(tag);
    if (attrs) {
      for (const [k, v] of Object.entries(attrs)) {
        if (v === null || v === undefined || v === false) continue;
        if (k === 'class') el.className = v;
        else if (k === 'style') el.style.cssText = v;
        else if (k === 'dataset') Object.assign(el.dataset, v);
        else if (k.startsWith('on') && typeof v === 'function') el.addEventListener(k.slice(2), v);
        else if (k === 'value') el.value = v;
        else el.setAttribute(k, v === true ? '' : v);
      }
    }
    for (const child of children.flat(Infinity)) {
      if (child === null || child === undefined || child === false) continue;
      el.append(child.nodeType ? child : document.createTextNode(String(child)));
    }
    return el;
  }

  function svg(paths, opts = {}) {
    const ns = 'http://www.w3.org/2000/svg';
    const el = document.createElementNS(ns, 'svg');
    el.setAttribute('viewBox', '0 0 24 24');
    el.setAttribute('aria-hidden', 'true');
    if (opts.cls) el.setAttribute('class', opts.cls);
    for (const p of paths) {
      const node = document.createElementNS(ns, p.tag || 'path');
      for (const [k, v] of Object.entries(p)) if (k !== 'tag') node.setAttribute(k, v);
      el.append(node);
    }
    return el;
  }
  const ICON = {
    plus: () => svg([{ d: 'M12 5v14M5 12h14' }]),
    close: () => svg([{ d: 'M6 6l12 12M18 6L6 18' }]),
    trash: () => svg([{ d: 'M4 7h16M10 11v6M14 11v6M6 7l1 13h10l1-13M9 7V4h6v3' }]),
    edit: () => svg([{ d: 'M4 20h4L19 9l-4-4L4 16v4zM13.5 6.5l4 4' }]),
    ext: () => svg([{ d: 'M14 4h6v6M20 4l-9 9' }, { d: 'M18 14v5a1 1 0 0 1-1 1H5a1 1 0 0 1-1-1V7a1 1 0 0 1 1-1h5' }]),
    file: () => svg([{ d: 'M14 3H7a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2V8z' }, { d: 'M14 3v5h5M9 13h6M9 17h4' }]),
    check: () => svg([{ d: 'M5 12l5 5 9-10' }]),
    calendar: () => svg([{ tag: 'rect', x: '3', y: '5', width: '18', height: '16', rx: '2' }, { d: 'M16 3v4M8 3v4M3 10h18' }]),
    left: () => svg([{ d: 'M15 6l-6 6 6 6' }]),
    right: () => svg([{ d: 'M9 6l6 6-6 6' }]),
    halo: () => svg([{ tag: 'ellipse', cx: '12', cy: '4', rx: '5.5', ry: '1.8' }, { tag: 'circle', cx: '12', cy: '11', r: '3.5' }, { d: 'M5 21a7 7 0 0 1 14 0' }]),
    cake: () => svg([{ d: 'M4 21h16M5 21v-6a2 2 0 0 1 2-2h10a2 2 0 0 1 2 2v6M5 17c1.5 1 3 1 4.5 0s3-1 4.5 0 3 1 5 0M12 13V9' }]),
    comment: () => svg([{ d: 'M20 11.5a7.5 7.5 0 0 1-10.9 6.7L4 19.5l1.3-4.6A7.5 7.5 0 1 1 20 11.5z' }]),
    tag: () => svg([{ d: 'M20.6 13.4l-7.2 7.2a2 2 0 0 1-2.8 0L3 13V3h10l7.6 7.6a2 2 0 0 1 0 2.8z' }, { tag: 'circle', cx: '7.5', cy: '7.5', r: '1.5' }]),
    grip: () => svg([
      { tag: 'circle', cx: '8', cy: '5', r: '2' }, { tag: 'circle', cx: '16', cy: '5', r: '2' },
      { tag: 'circle', cx: '8', cy: '12', r: '2' }, { tag: 'circle', cx: '16', cy: '12', r: '2' },
      { tag: 'circle', cx: '8', cy: '19', r: '2' }, { tag: 'circle', cx: '16', cy: '19', r: '2' }
    ], { cls: 'grip' })
  };

  // Quita el formato markdown de Todoist para mostrar el título limpio
  function cleanTitle(s) {
    return String(s || '')
      .replace(/\[([^\]]+)\]\([^)]*\)/g, '$1')
      .replace(/(\*\*|__)(.+?)\1/g, '$2')
      .replace(/`([^`]+)`/g, '$1')
      .trim();
  }

  function relTime(ts) {
    if (!ts) return 'nunca';
    const min = Math.round((Date.now() - ts) / 60000);
    if (min < 1) return 'hace un momento';
    if (min < 60) return 'hace ' + min + ' min';
    const hrs = Math.round(min / 60);
    if (hrs < 24) return 'hace ' + hrs + ' h';
    const days = Math.round(hrs / 24);
    return days === 1 ? 'ayer' : 'hace ' + days + ' días';
  }

  // ---------- avisos ----------
  function toast(message, kind = 'ok', action = null, ms = 5000) {
    const box = document.getElementById('toasts');
    const el = h('div', { class: 'toast' + (kind === 'error' ? ' error' : ''), role: kind === 'error' ? 'alert' : 'status' },
      h('span', null, message));
    if (action) {
      el.append(h('button', {
        type: 'button',
        onclick: () => { el.remove(); action.fn(); }
      }, action.label));
    }
    box.append(el);
    setTimeout(() => el.remove(), ms);
  }

  // ---------- API de Todoist ----------
  class ApiError extends Error {
    constructor(kind, message) { super(message); this.kind = kind; }
  }

  async function apiCall(params, token = S.token) {
    let res;
    try {
      res = await fetch(API_URL, {
        method: 'POST',
        headers: { Authorization: 'Bearer ' + token },
        body: new URLSearchParams(params)
      });
    } catch (e) {
      throw new ApiError('network', 'No se pudo conectar con Todoist. Revisa la conexión.');
    }
    if (res.status === 401 || res.status === 403) throw new ApiError('auth', 'Todoist no acepta el token. Revisa que esté bien copiado.');
    if (res.status === 429) throw new ApiError('rate', 'Demasiadas peticiones a Todoist. Espera un minuto.');
    if (!res.ok) throw new ApiError('http', 'Todoist respondió con un error (' + res.status + ').');
    return res.json();
  }

  async function fetchAll(token = S.token) {
    const r = await apiCall({
      sync_token: '*',
      resource_types: JSON.stringify(['user', 'projects', 'sections', 'items', 'notes'])
    }, token);
    const projects = (r.projects || [])
      .filter(p => !p.is_deleted && !p.is_archived)
      .sort((a, b) => (b.inbox_project ? 1 : 0) - (a.inbox_project ? 1 : 0) || (a.child_order || 0) - (b.child_order || 0));
    const inboxId = (r.user && r.user.inbox_project_id) || (projects.find(p => p.inbox_project) || {}).id || null;
    const sections = (r.sections || []).filter(s => !s.is_deleted && !s.is_archived);
    const items = (r.items || []).filter(i => !i.is_deleted && !i.checked).map(i => ({
      id: i.id,
      content: i.content,
      project_id: i.project_id,
      section_id: i.section_id || null,
      parent_id: i.parent_id || null,
      child_order: i.child_order || 0,
      added_at: i.added_at || '',
      recurring: !!(i.due && i.due.is_recurring),
      due: i.due && i.due.date ? { date: i.due.date, string: i.due.string || '' } : null
    }));
    // Comentarios de tareas activas
    const active = new Set(items.map(i => i.id));
    const notes = (r.notes || []).filter(n => !n.is_deleted && active.has(n.item_id)).map(n => {
      const f = n.file_attachment;
      return {
        id: n.id,
        item_id: n.item_id,
        content: n.content || '',
        posted_at: n.posted_at || null,
        file: f && /^https:\/\//.test(f.file_url || '') ? { name: f.file_name || 'Archivo adjunto', url: f.file_url } : null
      };
    });
    return {
      projects: projects.map(p => ({ id: p.id, name: p.name, inbox: !!p.inbox_project })),
      sections: sections.map(s => ({ id: s.id, name: s.name, project_id: s.project_id, order: s.section_order || 0 })),
      items,
      notes,
      conFechas: true, // copia con las fechas de Todoist (las anteriores no las traían)
      inboxId,
      syncedAt: Date.now()
    };
  }

  // Texto de auditoría de un comando de Todoist
  function describeCmd(c) {
    const a = c.args || {}, q = x => '«' + String(x || '').slice(0, 80) + '»';
    const t = id => q(tareaNombre(id) || 'tarea');
    const sec = id => { const x = S.data && S.data.sections.find(s => s.id === id); return x ? q(x.name) : '«Sin sección»'; };
    const notaTarea = id => { const n = S.data && (S.data.notes || []).find(x => x.id === id); return n ? t(n.item_id) : 'una tarea'; };
    switch (c.type) {
      case 'item_add': return 'Tarea creada: ' + q(cleanTitle(a.content));
      case 'item_update': return a.content === undefined && 'due' in a
        ? (a.due ? 'Fecha de la tarea ' + t(a.id) + ': ' + a.due.date.replace('T', ' ').slice(0, 16) : 'Fecha de la tarea ' + t(a.id) + ' quitada')
        : 'Tarea renombrada: ' + q(cleanTitle(a.content));
      case 'item_move': return 'Tarea ' + t(a.id) + ' movida a ' + (a.section_id ? sec(a.section_id) : '«Sin sección»');
      case 'item_reorder': return 'Tareas reordenadas';
      case 'item_close': return 'Tarea completada: ' + t(a.id);
      case 'item_uncomplete': return 'Tarea recuperada: ' + t(a.id);
      case 'note_add': return 'Comentario añadido en ' + t(a.item_id);
      case 'note_update': return 'Comentario editado en ' + notaTarea(a.id);
      case 'note_delete': return 'Comentario borrado en ' + notaTarea(a.id);
      default: return 'Cambio en Todoist (' + c.type + ')';
    }
  }

  async function runCommands(commands) {
    S.escribiendo = (S.escribiendo || 0) + 1;
    S.ultimaEscritura = Date.now();
    try { return await runCommandsRaw(commands); }
    finally { S.escribiendo--; S.ultimaEscritura = Date.now(); }
  }
  async function runCommandsRaw(commands) {
    const todos = commands.map(describeCmd);
    const desc = todos.length > 1 && todos.some(d => d !== 'Tareas reordenadas') ? todos.filter(d => d !== 'Tareas reordenadas') : todos;
    const resumen = desc.length === 1 ? desc[0] : desc.every(d => d === desc[0]) ? desc[0] : plural(desc.length, 'cambio') + ' en Todoist';
    let r;
    try { r = await apiCall({ commands: JSON.stringify(commands) }); }
    catch (e) { audit('todoist', 'error', 'No se pudo guardar en Todoist: ' + resumen, { detalle: [e.message] }); throw e; }
    const status = r.sync_status || {};
    for (const c of commands) {
      const st = status[c.uuid];
      if (st !== 'ok') {
        const msg = st && st.error ? 'Todoist rechazó el cambio: ' + st.error : 'Todoist rechazó el cambio.';
        audit('todoist', 'error', 'Todoist rechazó: ' + describeCmd(c), { detalle: [msg] });
        throw new ApiError('command', msg);
      }
    }
    audit('todoist', 'cambio', resumen, { detalle: desc.length > 1 && !desc.every(d => d === desc[0]) ? desc : null });
    return r.temp_id_mapping || {};
  }

  async function doSync(opts = {}) {
    if (S.syncing || !S.token) return null;
    S.syncing = true;
    if (!opts.auto) renderSyncState();
    let res = null, cambio = true;
    const t0 = Date.now();
    try {
      const prev = S.data;
      const nuevo = await fetchAll();
      // Automático: si mientras tanto hiciste un cambio, esta copia ya no vale (se lee en la próxima vuelta)
      if (opts.auto && (S.escribiendo || (S.ultimaEscritura || 0) >= t0)) { cambio = false; return null; }
      cambio = !prev || tdFirma(prev) !== tdFirma(nuevo);
      S.data = nuevo;
      saveCache();
      const det = !prev ? [] : difLista(prev.items, S.data.items, i => cleanTitle(i.content), i => i.content + '|' + (i.section_id || '') + '|' + i.project_id)
        .map(([k, n]) => (k === 'nuevo' ? 'Tarea nueva: «' : k === 'fuera' ? 'Tarea completada o borrada: «' : 'Tarea cambiada: «') + n + '»');
      res = finSync('todoist', opts, det);
      if (!prev) res.texto = 'Todoist: ' + plural(S.data.items.length, 'tarea leída', 'tareas leídas');
      if (!opts.silent) toast('Sincronizado con Todoist');
    } catch (e) {
      // Automático: un fallo de red no avisa ni se apunta (se reintenta en la próxima vuelta); el token inválido, sí
      if (opts.auto && e.kind !== 'auth') { cambio = false; return null; }
      res = finSync('todoist', opts, null, e.message, e.kind === 'auth' ? 'login' : e.kind);
      toast(e.message, 'error');
      if (e.kind === 'auth') openSetup(e.message);
    } finally {
      S.syncing = false;
      if (!opts.auto) renderAll();
      else {
        renderSyncState();
        // Solo se repinta lo de Todoist y solo si ha cambiado algo; si mientras leía te has puesto a escribir
        // o has abierto algo, se deja para cuando termines (no se pierde lo que estás escribiendo)
        if (cambio && S.data) { if (tdOcupadoUI()) S.tdRepintar = true; else tdRepintar(); }
      }
    }
    return res;
  }
  const tdFirma = d => JSON.stringify([d.projects, d.sections, d.items.map(i => [i.id, i.content, i.section_id, i.project_id, i.child_order, i.added_at]), (d.notes || []).map(n => [n.id, n.content])]);

  // ---- refresco automático de Todoist (decisión del usuario: la única fuente que se pone al día sola) ----
  // Cada minuto con la pestaña visible, al volver a ella y al abrir la app. No se lanza mientras arrastras,
  // tienes abierto el panel de una tarea, una ventana o estás escribiendo, ni con un cambio tuyo enviándose.
  const TD_AUTO_MS = 60000;
  function tdRepintar() {
    S.tdRepintar = false;
    if (VIEWS[S.ui.view] && VIEWS[S.ui.view].board && !isWork()) { renderProjects(); renderTagbar(); renderBoard(); }
    else if (S.ui.view === 'compra') renderCompra();
  }
  const tdOcupado = () => !!(S.escribiendo || S.syncing) || tdOcupadoUI();
  function tdOcupadoUI() {
    if (S.editing) return true;
    if (document.querySelector('#modalRoot .modal-wrap, .card-drag, .card-chosen, .sortable-chosen, .sortable-fallback')) return true;
    const a = document.activeElement;
    return !!(a && /^(INPUT|TEXTAREA|SELECT)$/.test(a.tagName));
  }
  function tdAuto() {
    if (!S.token || document.visibilityState !== 'visible' || tdOcupado()) return;
    if (S.tdRepintar) tdRepintar();
    if (S.data && Date.now() - (S.data.syncedAt || 0) < TD_AUTO_MS - 5000) return;
    doSync({ silent: true, auto: true });
  }
  setInterval(tdAuto, 15000); // comprueba a menudo, lee como mucho una vez por minuto (y en cuanto dejas de estar ocupado)
  document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'visible') tdAuto(); });

  // Fechas de las tareas: la de Todoist (inicio, con o sin hora) manda; lo que dura va en Visir
  // (colección "duracionTareas": { id, dias } o { id, min }), porque la duración de Todoist es de pago.
  const pad2 = n => String(n).padStart(2, '0');
  function dueDe(item) {
    const d = item && item.due;
    if (d && d.date) {
      if (d.date.length <= 10) return { ymd: d.date, hm: '' };
      if (/Z$/.test(d.date)) { const x = new Date(d.date); return { ymd: localYmd(x), hm: pad2(x.getHours()) + ':' + pad2(x.getMinutes()) }; }
      return { ymd: d.date.slice(0, 10), hm: d.date.slice(11, 16) };
    }
    // Fecha guardada solo en Visir por una versión anterior, mientras no se pase a Todoist
    const f = item && (S.datos.colecciones.fechasTareas || {})[item.id];
    return f && isYmd(f.fecha) ? { ymd: f.fecha, hm: '' } : null;
  }
  // Inicio y fin de la tarea en el calendario: { ymd, hm, finYmd, finHm } (fin: día siguiente al último, como Google)
  function fechaTarea(item) {
    const d = dueDe(item);
    if (!d) return null;
    const dur = (S.datos.colecciones.duracionTareas || {})[item.id] || {};
    if (!d.hm) return Object.assign(d, { finYmd: addDays(d.ymd, Math.max(1, dur.dias || 1)), finHm: '' });
    const ini = new Date(d.ymd + 'T' + d.hm + ':00'), fin = new Date(ini.getTime() + Math.max(1, dur.min || 60) * 60000);
    return Object.assign(d, { finYmd: localYmd(fin), finHm: pad2(fin.getHours()) + ':' + pad2(fin.getMinutes()) });
  }
  const esCompra = item => { const p = compraProyecto(); return !!p && item.project_id === p.id; };
  // Si una escritura falla, se vuelve a leer Todoist para dejar el tablero como está de verdad
  async function recover(err) {
    toast(err.message, 'error');
    await doSync({ silent: true });
  }

  // ---------- OneDrive (cuenta personal de Microsoft) ----------
  // Login con MSAL.js; el fichero datos.json vive en la carpeta de la app (/Aplicaciones/<app>).
  // Escritura con If-Match (eTag): si otro dispositivo escribió antes, se vuelve a leer y se fusiona.
  class OdError extends Error {
    constructor(kind, message) { super(message); this.kind = kind; }
  }
  let msalApp = null;     // PublicClientApplication ya inicializada
  let msalLoading = null; // promesa de carga e inicialización
  let odTimer = null;
  let odAgain = false;

  const odConnected = () => !!(S.od.clientId && S.od.account);
  const appUrl = () => location.origin + location.pathname.replace(/index\.html$/, '');

  // Carga msal-browser.min.js solo si el usuario ha configurado OneDrive
  function loadMsal() {
    if (msalLoading) return msalLoading;
    msalLoading = new Promise((resolve, reject) => {
      if (window.msal) return resolve();
      const sc = document.createElement('script');
      sc.src = 'msal-browser.min.js';
      sc.onload = resolve;
      sc.onerror = () => reject(new OdError('load', 'No se pudo cargar el módulo de inicio de sesión de Microsoft.'));
      document.head.append(sc);
    }).then(async () => {
      const app = new msal.PublicClientApplication({
        auth: { clientId: S.od.clientId, authority: 'https://login.microsoftonline.com/consumers', redirectUri: appUrl() },
        cache: { cacheLocation: 'localStorage' }
      });
      await app.initialize();
      msalApp = app;
      // Vuelta del login de Microsoft (la respuesta llega en la dirección de la página)
      try {
        const res = await app.handleRedirectPromise();
        if (res && res.account) {
          if (res.state === 'planner' || !isPersonalAcc(res.account)) plLoggedIn(res.account);
          else odLoggedIn(res.account, true);
        }
        if (res && res.account) sessionStorage.removeItem(MS_SILENCIOSO);
      } catch (e) {
        // El intento sin pantalla (prompt=none) no ha valido: se va al inicio de sesión normal
        const sil = msSilencioso();
        if (sil && !sil.normal && /interaction_required|login_required|consent_required|account_selection_required|no_tokens_found|invalid_grant/.test((e && (e.errorCode + ' ' + e.message)) || '')) {
          setTimeout(() => msLogin(sil.s).catch(err => toast('No se pudo conectar con Microsoft: ' + (err.errorMessage || err.message || err.errorCode), 'error', null, 10000)), 0);
          return app;
        }
        const cancelled = /access_denied|user_cancelled/.test((e && (e.errorCode + ' ' + e.message)) || '');
        toast(cancelled ? 'Has cancelado el inicio de sesión de Microsoft.' : 'No se pudo iniciar sesión con Microsoft: ' + (e.errorMessage || e.message || e.errorCode), 'error', null, 10000);
      }
      return app;
    });
    msalLoading.catch(() => { msalLoading = null; });
    return msalLoading;
  }

  // En la caché de MSAL conviven la cuenta personal (OneDrive) y la del trabajo (Planner):
  // la personal es la del directorio de cuentas de Microsoft (consumers)
  const CONSUMERS_TID = '9188040d-6c67-4c5b-b112-36a304b66dad';
  const isPersonalAcc = a => a && (a.tenantId === CONSUMERS_TID || (a.idTokenClaims && a.idTokenClaims.tid === CONSUMERS_TID));
  function odAccount() {
    if (!msalApp) return null;
    return msalApp.getAllAccounts().find(isPersonalAcc) || null;
  }

  function odLoggedIn(account, notify) {
    const antes = !!S.od.account;
    S.od.account = account.username || account.name || 'Cuenta de Microsoft';
    saveOd();
    S.odState = 'idle';
    renderSyncState();
    if (notify) toast('OneDrive conectado');
    audit('onedrive', 'conexion', antes ? 'OneDrive reconectado' : 'OneDrive conectado');
    syncDatos();
  }

  // Login por redirección: la página va a Microsoft y vuelve; al volver lo procesa loadMsal().
  // (Sin ventana emergente: el login de Microsoft aísla su ventana y MSAL 4 deja de poder leerla.)
  // Reconectar (OneDrive o Planner). Si ya hay cuenta, primero se intenta sin pantalla (prompt=none):
  // si la sesión de Microsoft sigue abierta en el navegador, va y vuelve sin pedir nada. Si no vale,
  // al volver se repite con la pantalla normal (la marca evita repetir el intento sin pantalla en bucle).
  const MS_SILENCIOSO = 'mp.ms.silencioso';
  function msSilencioso() {
    try { const v = JSON.parse(sessionStorage.getItem(MS_SILENCIOSO) || 'null'); return v && Date.now() - v.t < 120000 ? v : null; }
    catch (e) { return null; }
  }
  async function msLogin(servicio) {
    if (!msalApp) await loadMsal();
    clearStaleInteraction();
    // Cuenta del trabajo: Planner y, con permisos aparte, las notas (OneDrive del trabajo) y sus reuniones (Outlook)
    const pl = servicio !== 'onedrive';
    const acc = pl ? plAccount() : odAccount();
    const hint = pl ? S.pl.account : acc && acc.username;
    const req = { scopes: servicio === 'notas' ? NT_SCOPES : servicio === 'reuniones' ? NT_CAL_SCOPES : pl ? PL_SCOPES : OD_SCOPES };
    if (pl) { req.authority = ORG_AUTH; req.state = 'planner'; }
    if (hint) req.loginHint = hint;
    const sil = msSilencioso();
    if (hint && !(sil && sil.s === servicio)) {
      sessionStorage.setItem(MS_SILENCIOSO, JSON.stringify({ s: servicio, t: Date.now() }));
      req.prompt = 'none';
    } else if (pl) {
      if (sil) sessionStorage.setItem(MS_SILENCIOSO, JSON.stringify(Object.assign(sil, { normal: true })));
      if (!hint) req.prompt = 'select_account';
    } else {
      if (sil) sessionStorage.setItem(MS_SILENCIOSO, JSON.stringify(Object.assign(sil, { normal: true })));
      req.prompt = 'select_account';
    }
    await msalApp.loginRedirect(req);
  }

  async function odConnect() {
    try {
      await msLogin('onedrive');
    } catch (e) {
      toast('No se pudo conectar con OneDrive: ' + (e.errorMessage || e.message || e.errorCode), 'error', null, 10000);
    }
  }

  // Un intento anterior que no terminó deja la marca de "inicio de sesión en curso" y bloquea
  // los siguientes (interaction_in_progress); al pulsar Conectar se descarta
  function clearStaleInteraction() {
    for (const st of [sessionStorage, localStorage]) {
      try { Object.keys(st).filter(k => k.startsWith('msal.') && k.endsWith('interaction.status')).forEach(k => st.removeItem(k)); }
      catch (e) { /* almacenamiento no disponible */ }
    }
  }

  async function odDisconnect() {
    audit('onedrive', 'conexion', 'OneDrive desconectado');
    try {
      if (!msalApp) await loadMsal();
      const acc = odAccount();
      if (acc) await msalApp.clearCache({ account: acc });
    } catch (e) { /* aunque falle, se olvida la cuenta en la app */ }
    S.od.account = '';
    S.od.etag = null;
    S.od.syncedAt = null;
    saveOd();
    S.odBase = null;
    localStorage.removeItem(KEYS.base);
    S.odState = 'idle';
    renderSyncState();
  }

  async function odToken() {
    if (!msalApp) await loadMsal();
    const acc = odAccount();
    if (!acc) throw new OdError('login', 'Conecta de nuevo OneDrive.');
    try {
      const r = await msalApp.acquireTokenSilent({ scopes: OD_SCOPES, account: acc });
      return r.accessToken;
    } catch (e) {
      if (e instanceof msal.InteractionRequiredAuthError || (e && /interaction_required|login_required|consent_required|no_tokens_found/.test(e.errorCode || ''))) {
        throw new OdError('login', 'La sesión de OneDrive ha caducado. Vuelve a conectar.');
      }
      throw new OdError('network', 'No se pudo conectar con Microsoft. Revisa la conexión.');
    }
  }

  async function graphFetch(url, opts) {
    try { return await fetch(url, opts); }
    catch (e) { throw new OdError('network', 'No se pudo conectar con OneDrive. Revisa la conexión.'); }
  }

  // Lee datos.json: null si aún no existe
  async function odPull(token) {
    const r = await graphFetch(GRAPH_FILE, { headers: { Authorization: 'Bearer ' + token } });
    if (r.status === 404) return null;
    if (r.status === 401) throw new OdError('login', 'La sesión de OneDrive ha caducado. Vuelve a conectar.');
    if (!r.ok) throw new OdError('http', 'OneDrive respondió con un error (' + r.status + ').');
    const meta = await r.json();
    const url = meta['@microsoft.graph.downloadUrl'];
    if (!url) throw new OdError('http', 'OneDrive no devolvió el fichero de datos.');
    const c = await graphFetch(url);
    if (!c.ok) throw new OdError('http', 'No se pudo descargar el fichero de datos (' + c.status + ').');
    let json;
    try { json = await c.json(); } catch (e) { throw new OdError('format', 'El fichero de datos de OneDrive está dañado.'); }
    return { etag: meta.eTag, doc: normalizeDoc(json) };
  }

  // Escribe datos.json solo si nadie lo ha cambiado desde etag (o si no existe, cuando etag es null)
  async function odPush(token, doc, etag) {
    const headers = { Authorization: 'Bearer ' + token, 'Content-Type': 'application/json' };
    if (etag) headers['If-Match'] = etag; else headers['If-None-Match'] = '*';
    const body = JSON.stringify({ app: 'mi-panel', schema: doc.schema, guardado: new Date().toISOString(), colecciones: doc.colecciones });
    const r = await graphFetch(GRAPH_FILE + ':/content', { method: 'PUT', headers, body });
    if (r.status === 412 || r.status === 409) return { conflict: true };
    if (r.status === 401) throw new OdError('login', 'La sesión de OneDrive ha caducado. Vuelve a conectar.');
    if (!r.ok) throw new OdError('http', 'OneDrive no aceptó los cambios (' + r.status + ').');
    const meta = await r.json();
    return { etag: meta.eTag };
  }

  async function syncDatos(opts = {}) {
    if (!odConnected()) return null;
    if (S.odState === 'syncing') { odAgain = true; return null; }
    clearTimeout(odTimer);
    odProgramado = false;
    S.odState = 'syncing';
    renderSyncState();
    let res = null;
    const traidos = [];
    let subido = false;
    try {
      const token = await odToken();
      let done = false;
      for (let i = 0; i < 4 && !done; i++) {
        const remote = await odPull(token);
        if (remote && remote.doc.schema > SCHEMA) {
          throw new OdError('schema', 'Los datos de OneDrive son de una versión más nueva de la app. Recarga la página.');
        }
        const base = normalizeDoc(S.odBase);
        let merged = S.datos;
        if (remote && remote.etag !== S.od.etag) merged = mergeDocs(base, S.datos, remote.doc);
        if (stable(merged.colecciones) !== stable(S.datos.colecciones)) {
          // Lo que llega de otro dispositivo (sin contar la auditoría)
          const antes = snapDatos(), despues = snapDatos(merged);
          traidos.push(...difSnaps(antes, despues));
          const cA = S.datos.colecciones.contactos || {}, cB = merged.colecciones.contactos || {};
          if (stable(cA) !== stable(cB)) traidos.push('Contactos actualizados desde otro dispositivo');
          applyDatos(merged);
          renderAll();
          if (S.editing) renderDrawer();
        }
        if (remote && stable(merged.colecciones) === stable(remote.doc.colecciones)) {
          S.odBase = remote.doc;
          S.od.etag = remote.etag;
          done = true;
        } else {
          const pr = await odPush(token, merged, remote ? remote.etag : null);
          if (pr.conflict) continue; // otro dispositivo escribió entretanto: leer y fusionar otra vez
          S.odBase = normalizeDoc(merged);
          S.od.etag = pr.etag;
          subido = true;
          done = true;
        }
      }
      if (!done) throw new OdError('conflict', 'OneDrive cambió varias veces seguidas. Vuelve a sincronizar.');
      store.set(KEYS.base, S.odBase);
      S.od.syncedAt = Date.now();
      saveOd();
      S.odState = 'idle';
      res = finSync('onedrive', opts, traidos.map(t => 'De otro dispositivo: ' + t));
      if (subido && opts.manual) res.texto = 'OneDrive: ' + (traidos.length ? plural(traidos.length, 'cambio traído', 'cambios traídos') + ' de otro dispositivo' : 'nada nuevo de otros dispositivos') + ' · subidos los cambios de este';
      // Pasados 90 días, el historial se archiva en OneDrive (logs/AAAA-MM.txt)
      try { await archivarAuditoria(token); } catch (e) { audit('onedrive', 'error', 'No se pudo archivar el historial: ' + (e.message || ''), { auto: true }); }
      if (opts.notify) toast('Datos sincronizados con OneDrive');
    } catch (e) {
      res = finSync('onedrive', opts, null, e.message || 'Error al sincronizar con OneDrive.', e.kind);
      S.odState = e.kind === 'login' ? 'login' : 'error';
      if (e.kind === 'login') pedirReconexion('OneDrive', 'La sesión de OneDrive ha caducado: tus datos de Visir no se guardan en la nube hasta que reconectes.', odConnect, { auto: !opts.manual && !opts.notify });
      else if (opts.manual || opts.notify) toast(e.message || 'Error al sincronizar con OneDrive.', 'error');
    } finally {
      renderSyncState();
      if (odAgain) { odAgain = false; odSchedulePush(); }
    }
    return res;
  }

  // ---- archivo del historial de auditoría en OneDrive: logs/AAAA-MM.txt ----
  // Una línea por entrada, separada por tabuladores: id, fecha y hora, dispositivo, fuente, tipo, texto, detalle.
  // Si dos dispositivos archivan a la vez, el id evita repetir líneas.
  const AUD_TIPOS = { cambio: 'Cambio', sync: 'Sincronización', error: 'Error', conexion: 'Conexión' };
  const two = n => String(n).padStart(2, '0');
  const fechaHora = ts => { const d = new Date(ts); return d.getFullYear() + '-' + two(d.getMonth() + 1) + '-' + two(d.getDate()) + ' ' + two(d.getHours()) + ':' + two(d.getMinutes()) + ':' + two(d.getSeconds()); };
  const limpio = x => String(x || '').replace(/[\t\r\n]+/g, ' ').trim();
  const lineaAud = r => [r.id, fechaHora(r.ts), limpio(r.disp), (AUD_FUENTES[r.fuente] || [r.fuente])[0], (AUD_TIPOS[r.tipo] || r.tipo) + (r.auto ? ' (automático)' : ''), limpio(r.texto), limpio((r.detalle || []).join(' | '))].join('\t');
  async function odGetText(token, path) {
    const r = await graphFetch(graphPath(path), { headers: { Authorization: 'Bearer ' + token } });
    if (r.status === 404) return '';
    if (r.status === 401) throw new OdError('login', 'La sesión de OneDrive ha caducado. Vuelve a conectar.');
    if (!r.ok) throw new OdError('http', 'OneDrive respondió con un error (' + r.status + ').');
    const url = (await r.json())['@microsoft.graph.downloadUrl'];
    const c = await graphFetch(url);
    if (!c.ok) throw new OdError('http', 'No se pudo leer ' + path + ' (' + c.status + ').');
    return c.text();
  }
  async function odPutText(token, path, text) {
    const r = await graphFetch(graphPath(path) + ':/content', { method: 'PUT', headers: { Authorization: 'Bearer ' + token, 'Content-Type': 'text/plain; charset=utf-8' }, body: text });
    if (r.status === 401) throw new OdError('login', 'La sesión de OneDrive ha caducado. Vuelve a conectar.');
    if (!r.ok) throw new OdError('http', 'OneDrive no aceptó ' + path + ' (' + r.status + ').');
  }
  async function archivarAuditoria(token) {
    const todas = Object.values(S.datos.colecciones.auditoria || {}).sort((a, b) => b.ts - a.ts);
    const lim = Date.now() - AUD_DIAS * 86400000;
    const viejas = todas.filter((r, i) => r.ts < lim || i >= AUD_MAX);
    if (!viejas.length) return 0;
    const porMes = {};
    for (const r of viejas) { const d = new Date(r.ts); (porMes[d.getFullYear() + '-' + two(d.getMonth() + 1)] = porMes[d.getFullYear() + '-' + two(d.getMonth() + 1)] || []).push(r); }
    const ficheros = [];
    for (const [mes, recs] of Object.entries(porMes)) {
      const path = 'logs/' + mes + '.txt';
      let txt = await odGetText(token, path);
      const ya = new Set(txt.split('\n').map(l => l.split('\t')[0]));
      if (!txt) txt = '# Visir · historial de ' + mes + '\n# id\tfecha y hora\tdispositivo\tfuente\ttipo\tdescripción\tdetalle\n';
      const nuevas = recs.filter(r => !ya.has(r.id)).sort((a, b) => a.ts - b.ts).map(lineaAud);
      if (nuevas.length) { await odPutText(token, path, txt.replace(/\n?$/, '\n') + nuevas.join('\n') + '\n'); ficheros.push(path); }
    }
    const rest = Object.assign({}, S.datos.colecciones.auditoria);
    for (const r of viejas) delete rest[r.id];
    S.datos.colecciones.auditoria = rest;
    store.set(KEYS.datos, S.datos);
    odAgain = true; // el borrado se sube en la siguiente vuelta
    audit('onedrive', 'sync', 'Historial archivado: ' + plural(viejas.length, 'entrada') + (ficheros.length ? ' en ' + ficheros.join(', ') : ''), { auto: true });
    return viejas.length;
  }

  // Tras un cambio en los datos de la app se sube a OneDrive al poco (agrupando cambios seguidos)
  function odSchedulePush() {
    if (!odConnected() || S.odState === 'login') return;
    if (S.odState === 'syncing') { odAgain = true; return; }
    clearTimeout(odTimer);
    odProgramado = true;
    odTimer = setTimeout(() => syncDatos(), 1500);
  }
  let odProgramado = false;

  // Antes de apuntar algo nuevo (gasto, pago, repostaje) se trae lo de OneDrive si la copia tiene más de
  // 2 minutos: así no se repite lo que ya se apuntó en otro dispositivo. Es lo único que sincroniza sin
  // pulsar Sincronizar, y solo porque vas a escribir. Con la sesión caducada o sin red, sigue con lo que hay.
  const OD_FRESCO_MS = 2 * 60000;
  async function conDatosAlDia(fn) {
    if (odConnected() && S.odState !== 'login' && navigator.onLine !== false && (!S.od.syncedAt || Date.now() - S.od.syncedAt > OD_FRESCO_MS)) {
      const aviso = setTimeout(() => toast('Trayendo lo último de OneDrive…'), 400);
      const espera = ms => new Promise(r => setTimeout(r, ms));
      const sync = (async () => {
        while (S.odState === 'syncing') await espera(200);
        if (!S.od.syncedAt || Date.now() - S.od.syncedAt > OD_FRESCO_MS) await syncDatos();
      })().catch(() => null);
      await Promise.race([sync, espera(8000)]); // si OneDrive tarda, no te deja esperando
      clearTimeout(aviso);
    }
    fn();
  }

  // Pendiente de subir (sin contar la auditoría, que viaja con el siguiente cambio o sincronización)
  const sinAud = c => { const o = Object.assign({}, c); delete o.auditoria; return o; };
  const odPending = () => !S.odBase || stable(sinAud(S.datos.colecciones)) !== stable(sinAud(normalizeDoc(S.odBase).colecciones));

  // ---------- Trabajo: Microsoft Planner ----------
  // Misma App Registration y misma MSAL que OneDrive, con la cuenta del trabajo (autoridad
  // "organizations"). Graph v1.0; cada escritura lleva el etag de la tarea (If-Match).
  const PL_SCOPES = ['Tasks.ReadWrite', 'User.Read'];
  const ORG_AUTH = 'https://login.microsoftonline.com/organizations';
  const GRAPH = 'https://graph.microsoft.com/v1.0';
  // Colores aproximados de las 25 etiquetas de Planner (category1 … category25)
  const PL_COLORS = [['Rosa', '#E68AC4'], ['Rojo', '#F0857A'], ['Amarillo', '#F5D76E'], ['Verde', '#8BD17C'], ['Azul', '#7FA2E0'],
    ['Morado', '#B39DF0'], ['Bronce', '#D9A77A'], ['Lima', '#DBF266'], ['Aguamarina', '#6FC3E8'], ['Gris', '#9AA4B5'],
    ['Plata', '#C9D0DC'], ['Marrón', '#B08968'], ['Arándano', '#C9607F'], ['Naranja', '#F2A65A'], ['Melocotón', '#F5B9A0'],
    ['Caléndula', '#F2C14E'], ['Verde claro', '#B5E48C'], ['Verde oscuro', '#5C9E6E'], ['Verde azulado', '#5CCFB8'], ['Azul claro', '#A8C8F0'],
    ['Azul oscuro', '#5F7FC0'], ['Lavanda', '#C9B6F2'], ['Ciruela', '#A7679F'], ['Gris claro', '#B8BFCB'], ['Gris oscuro', '#6E7A8E']];
  class PlError extends Error {
    constructor(kind, message) { super(message); this.kind = kind; }
  }
  const isWork = () => S.ui.view === 'trabajo';
  const savePl = () => store.set(KEYS.planner, S.pl);
  const plConnected = () => !!(S.od.clientId && S.pl.account);
  function plAccount() {
    if (!msalApp) return null;
    return msalApp.getAllAccounts().find(a => !isPersonalAcc(a) && (!S.pl.account || a.username === S.pl.account)) || null;
  }

  async function plConnect() {
    if (!S.od.clientId) { toast('Primero pon el Id. de aplicación de Microsoft en Ajustes → OneDrive.', 'error'); return; }
    try {
      await msLogin('planner');
    } catch (e) {
      toast('No se pudo conectar con Planner: ' + (e.errorMessage || e.message || e.errorCode), 'error', null, 10000);
    }
  }

  function plLoggedIn(account) {
    const antes = !!S.pl.account;
    S.pl.account = account.username || account.name || 'Cuenta del trabajo';
    savePl();
    S.plState = 'idle';
    toast(antes ? 'Planner reconectado' : 'Planner conectado');
    audit('planner', 'conexion', antes ? 'Planner reconectado' : 'Planner conectado');
    plReanudar().catch(() => null).then(() => plSync());
    if (ntEnUso() || sessionStorage.getItem(NT_NEXT)) ntTrasLogin();
  }

  async function plDisconnect() {
    audit('planner', 'conexion', 'Planner desconectado');
    try {
      if (!msalApp) await loadMsal();
      const acc = plAccount();
      if (acc) await msalApp.clearCache({ account: acc });
    } catch (e) { /* se olvida igualmente */ }
    S.pl = { account: '', plans: [], planId: null, buckets: [], tasks: null, cats: {}, syncedAt: null };
    savePl();
    S.plState = 'idle';
    renderAll();
  }

  async function plToken() {
    if (!msalApp) await loadMsal();
    const acc = plAccount();
    if (!acc) throw new PlError('login', 'Conecta de nuevo tu cuenta del trabajo.');
    try {
      const r = await msalApp.acquireTokenSilent({ scopes: PL_SCOPES, account: acc, authority: 'https://login.microsoftonline.com/' + (acc.tenantId || 'organizations') });
      return r.accessToken;
    } catch (e) {
      if (e instanceof msal.InteractionRequiredAuthError || (e && /interaction_required|login_required|consent_required|no_tokens_found/.test(e.errorCode || ''))) {
        throw new PlError('login', 'La sesión del trabajo ha caducado. Vuelve a conectar.');
      }
      throw new PlError('network', 'No se pudo conectar con Microsoft. Revisa la conexión.');
    }
  }

  // Texto de auditoría de una escritura en Planner
  function describePl(method, path, body) {
    const q = x => '«' + String(x || '').slice(0, 80) + '»';
    const m = /^\/planner\/tasks\/([^/]+)(\/details)?$/.exec(path);
    const t = m ? plTask(m[1]) || plQuitadas[m[1]] : null, nom = q((body && body.title) || (t && t.title) || 'tarea');
    if (method === 'POST' && path === '/planner/tasks') return 'Tarea creada: ' + nom;
    if (/\/planner\/plans\/[^/]+\/details$/.test(path)) return 'Nombres de las etiquetas del plan cambiados';
    if (m && m[2]) return 'Notas guardadas en ' + nom;
    if (m && body) {
      if (body.percentComplete === 100) return 'Tarea completada: ' + nom;
      if (body.percentComplete === 0) return 'Tarea recuperada: ' + nom;
      const partes = [];
      if (body.title) partes.push('renombrada');
      if (body.bucketId) { const b = S.pl.buckets.find(x => x.id === body.bucketId); partes.push('movida a ' + q(b ? b.name : 'otra columna')); }
      else if (body.orderHint) partes.push('reordenada');
      if (body.appliedCategories) partes.push('etiquetas cambiadas');
      return 'Tarea ' + nom + ': ' + (partes.join(', ') || 'modificada');
    }
    return 'Cambio en Planner';
  }

  // Con la sesión caducada, el cambio no se pierde: se apunta (con su etag) y se envía al reconectar
  async function plCall(method, path, body, etag, reintento) {
    if (method === 'GET') return plCallRaw(method, path, body, etag);
    const desc = describePl(method, path, body);
    try { const r = await plCallRaw(method, path, body, etag); audit('planner', 'cambio', desc); return r; }
    catch (e) {
      if (e.kind === 'login') { if (!reintento) plEncolar({ method, path, body, etag, desc }); throw e; }
      audit('planner', 'error', 'No se pudo guardar en Planner: ' + desc, { detalle: [e.message] });
      throw e;
    }
  }

  // Cambios pendientes de Planner (localStorage, así sobreviven a la ida y vuelta del login; un día como mucho)
  const PL_PEND = 'mp.planner.pendientes';
  function plPendientes() {
    try { return (JSON.parse(localStorage.getItem(PL_PEND) || '[]') || []).filter(o => Date.now() - o.t < 86400000); }
    catch (e) { return []; }
  }
  function plEncolar(op) {
    try { localStorage.setItem(PL_PEND, JSON.stringify(plPendientes().concat(Object.assign({ t: Date.now() }, op)))); }
    catch (e) { /* almacenamiento no disponible */ }
  }
  // Al volver del login: se envían en orden. Si una tarea se cambió dos veces, la segunda llevaba el etag
  // de antes de la primera: se lee el nuevo y se repite (solo en ese caso; si la cambió otro, se avisa).
  async function plReanudar() {
    const ops = plPendientes();
    localStorage.removeItem(PL_PEND);
    if (!ops.length) return;
    let ok = 0;
    const fallos = [], tocadas = new Set();
    for (let i = 0; i < ops.length; i++) {
      const o = ops[i];
      try { await plCall(o.method, o.path, o.body, o.etag, true); ok++; }
      catch (e) {
        let err = e;
        if (e.kind === 'conflict' && o.etag && tocadas.has(o.path)) {
          try { const cur = await plCallRaw('GET', o.path); await plCall(o.method, o.path, o.body, plEtag(cur), true); ok++; err = null; }
          catch (e2) { err = e2; }
        }
        if (err && err.kind === 'login') { ops.slice(i).forEach(x => plEncolar(x)); break; }
        if (err) fallos.push(o.desc);
      }
      tocadas.add(o.path);
    }
    if (fallos.length) toast('No se pudo guardar en Planner: ' + fallos.join('; ') + '. Revísalo.', 'error', null, 12000);
    else if (ok) toast(ok === 1 ? 'Cambio guardado en Planner' : ok + ' cambios guardados en Planner');
  }
  async function plCallRaw(method, path, body, etag) {
    const token = await plToken();
    const headers = { Authorization: 'Bearer ' + token };
    if (body !== undefined) headers['Content-Type'] = 'application/json';
    if (etag) headers['If-Match'] = etag;
    if (method === 'PATCH') headers.Prefer = 'return=representation';
    let r;
    try { r = await fetch(/^https:/.test(path) ? path : GRAPH + path, { method, headers, body: body === undefined ? undefined : JSON.stringify(body) }); }
    catch (e) { throw new PlError('network', 'No se pudo conectar con Planner. Revisa la conexión.'); }
    if (r.status === 401) throw new PlError('login', 'La sesión del trabajo ha caducado. Vuelve a conectar.');
    if (r.status === 412 || r.status === 409) throw new PlError('conflict', 'La tarea ha cambiado en Planner; se vuelve a leer.');
    if (r.status === 403) throw new PlError('http', 'Planner no permite esta acción (403). Revisa el permiso Tasks.ReadWrite de la app.');
    if (r.status === 204) return {};
    let data = null;
    try { data = await r.json(); } catch (e) { /* sin cuerpo */ }
    if (!r.ok) throw new PlError('http', 'Planner respondió con un error (' + r.status + ')' + (data && data.error && data.error.message ? ': ' + data.error.message : '') + '.');
    return data || {};
  }
  async function plList(path) {
    let out = [], next = path;
    while (next) { const r = await plCall('GET', next); out = out.concat(r.value || []); next = r['@odata.nextLink'] || null; }
    return out;
  }
  const plEtag = o => o['@odata.etag'] || o.etag || null;
  const plTaskFrom = t => ({
    id: t.id, title: t.title || '', bucketId: t.bucketId, planId: t.planId, orderHint: t.orderHint || '',
    cats: Object.keys(t.appliedCategories || {}).filter(k => t.appliedCategories[k]).sort((a, b) => +a.slice(8) - +b.slice(8)),
    hasDescription: !!t.hasDescription, etag: plEtag(t)
  });
  // Prioridad P1 / P2 / P3 de las tareas de Trabajo: solo de Visir (decisión del usuario: no se escribe en Planner).
  // Colección «prioridades» del almacén ({id: id de la tarea, p: 1-3}); colorea la tarjeta.
  const PL_PRIO = [null, { n: 'P1', color: '#F0857A' }, { n: 'P2', color: '#F2B35B' }, { n: 'P3', color: '#7FA2E0' }];
  const prioDe = id => { const r = (S.datos.colecciones.prioridades || {})[id]; return r && [1, 2, 3].includes(r.p) ? r.p : 0; };
  function ponerPrio(id, n) {
    if (prioDe(id) === n) return;
    const col = Object.assign({}, S.datos.colecciones.prioridades);
    if (n) col[id] = { id, p: n }; else delete col[id];
    S.datos.colecciones.prioridades = col;
    saveDatos();
  }
  const normTitle = s => String(s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().trim();

  async function plSync(opts = {}) {
    if (!plConnected() || S.plState === 'syncing') return null;
    S.plState = 'syncing';
    renderSyncState();
    let res = null;
    const prevTasks = S.pl.tasks, prevPlan = S.pl.planId;
    try {
      const plans = (await plList('/me/planner/plans')).map(p => ({ id: p.id, title: p.title }));
      plans.sort((a, b) => a.title.localeCompare(b.title, 'es'));
      let planId = plans.some(p => p.id === S.pl.planId) ? S.pl.planId : null;
      if (!planId) planId = (plans.find(p => normTitle(p.title) === 'tareas mias') || plans[0] || {}).id || null;
      let buckets = [], tasks = [], cats = Object.assign({}, S.pl.cats);
      if (planId) {
        const [bk, tk, det] = await Promise.all([
          plList('/planner/plans/' + planId + '/buckets'),
          plList('/planner/plans/' + planId + '/tasks'),
          plCall('GET', '/planner/plans/' + planId + '/details')
        ]);
        buckets = bk.map(b => ({ id: b.id, name: b.name, orderHint: b.orderHint || '' })).sort((a, b) => a.orderHint < b.orderHint ? 1 : a.orderHint > b.orderHint ? -1 : 0); // Planner los muestra de mayor a menor
        tasks = tk.filter(t => (t.percentComplete || 0) < 100).map(plTaskFrom);
        cats[planId] = { etag: plEtag(det), names: det.categoryDescriptions || {} };
      }
      Object.assign(S.pl, { plans, planId, buckets, tasks, cats, syncedAt: Date.now() });
      savePl();
      S.plState = 'idle';
      const det = !prevTasks || prevPlan !== planId ? [] : difLista(prevTasks, tasks, t => t.title, t => t.title + '|' + t.bucketId + '|' + t.cats.join())
        .map(([k, n]) => (k === 'nuevo' ? 'Tarea nueva: «' : k === 'fuera' ? 'Tarea completada o borrada: «' : 'Tarea cambiada: «') + n + '»');
      res = finSync('planner', opts, det);
      if (!prevTasks || prevPlan !== planId) res.texto = 'Planner: ' + plural(tasks.length, 'tarea leída', 'tareas leídas');
      if (opts.notify) toast('Sincronizado con Planner');
    } catch (e) {
      res = finSync('planner', opts, null, e.message, e.kind);
      S.plState = e.kind === 'login' ? 'login' : 'error';
      if (e.kind === 'login') pedirReconexion('Planner', 'La sesión del trabajo ha caducado (dura un día): reconecta para ver y cambiar tus tareas de Planner.', plConnect, { auto: !opts.manual });
      else toast(e.message || 'Error al leer Planner.', 'error');
    } finally {
      renderAll();
    }
    return res;
  }

  // Si una escritura falla se avisa y se vuelve a leer Planner
  let plYendo = false;
  async function plRecover(e) {
    // Sesión caducada: el cambio ya está apuntado; se va a reconectar (sin pantalla si se puede) y al volver se envía
    if (e.kind === 'login') {
      S.plState = 'login';
      renderSyncState();
      if (!plYendo) { plYendo = true; toast('La sesión del trabajo ha caducado: reconectando para guardar el cambio…'); setTimeout(plConnect, 700); }
      return;
    }
    toast(e.message || 'Planner no aceptó el cambio.', 'error');
    await plSync();
  }

  const plTask = id => (S.pl.tasks || []).find(t => t.id === id);
  // Etiquetas del plan: las que tienen nombre o están puestas en alguna tarea
  function plTags() {
    const names = ((S.pl.cats || {})[S.pl.planId] || {}).names || {};
    const used = new Set((S.pl.tasks || []).filter(t => t.planId === S.pl.planId).flatMap(t => t.cats));
    const out = [];
    for (let i = 1; i <= 25; i++) {
      const k = 'category' + i, name = names[k];
      if (name || used.has(k)) out.push({ id: k, name: name || PL_COLORS[i - 1][0], color: PL_COLORS[i - 1][1] });
    }
    return out;
  }
  function plColumns() {
    if (!S.pl.tasks || !S.pl.planId) return [];
    // Planner ordena por orderHint (comparación ordinal; el menor va primero)
    const ord = (a, b) => a.orderHint < b.orderHint ? -1 : a.orderHint > b.orderHint ? 1 : 0;
    const items = S.pl.tasks.filter(t => t.planId === S.pl.planId);
    return S.pl.buckets.map(b => ({ key: b.id, name: b.name, items: items.filter(t => t.bucketId === b.id).sort(ord) }));
  }
  function plReplace(t) {
    const i = S.pl.tasks.findIndex(x => x.id === t.id);
    if (i >= 0) S.pl.tasks[i] = t; else S.pl.tasks.push(t);
    savePl();
  }

  async function plDrop(evt) {
    const id = evt.item.dataset.taskId;
    const toKey = evt.to.dataset.sectionKey, fromKey = evt.from.dataset.sectionKey;
    if (fromKey === toKey && evt.oldIndex === evt.newIndex) return;
    const t = plTask(id);
    if (!t || id.startsWith('tmp-')) return;
    // Nuevo orderHint entre las tarjetas vecinas: "<anterior> <siguiente>!" (Planner calcula el valor)
    const ids = [...evt.to.querySelectorAll('.card')].map(el => el.dataset.taskId);
    const pos = ids.indexOf(id);
    const prev = pos > 0 ? plTask(ids[pos - 1]) : null, next = pos < ids.length - 1 ? plTask(ids[pos + 1]) : null;
    const body = { orderHint: (prev ? prev.orderHint : '') + ' ' + (next ? next.orderHint : '') + '!' };
    if (fromKey !== toKey) { body.bucketId = toKey; t.bucketId = toKey; }
    // en pantalla, al momento: hint provisional entre los vecinos
    t.orderHint = prev && next ? prev.orderHint + '~' : prev ? prev.orderHint + '~' : next ? '' : t.orderHint;
    savePl();
    setTimeout(renderBoard, 0);
    try { plReplace(plTaskFrom(await plCall('PATCH', '/planner/tasks/' + id, body, t.etag))); renderBoard(); }
    catch (e) { await plRecover(e); }
  }

  const plQuitadas = {}; // completadas hace nada (ya fuera de la lista): para el nombre en la Auditoría
  async function plComplete(id) {
    const t = plTask(id);
    if (!t) return;
    plQuitadas[id] = t;
    S.pl.tasks = S.pl.tasks.filter(x => x.id !== id);
    savePl();
    renderBoard();
    try {
      const done = plTaskFrom(await plCall('PATCH', '/planner/tasks/' + id, { percentComplete: 100 }, t.etag));
      toast('Tarea completada', 'ok', { label: 'Deshacer', fn: () => plUncomplete(done) });
    } catch (e) { await plRecover(e); }
  }
  async function plUncomplete(t) {
    S.pl.tasks.push(t);
    savePl();
    renderBoard();
    try { plReplace(plTaskFrom(await plCall('PATCH', '/planner/tasks/' + t.id, { percentComplete: 0 }, t.etag))); renderBoard(); }
    catch (e) { await plRecover(e); }
  }

  // Etiquetas de una tarea: appliedCategories con true/false para cada cambio
  async function plSetCats(id, ids) {
    const t = plTask(id);
    if (!t || id.startsWith('tmp-')) return;
    const applied = {};
    for (const k of t.cats) if (!ids.includes(k)) applied[k] = false;
    for (const k of ids) if (!t.cats.includes(k)) applied[k] = true;
    if (!Object.keys(applied).length) return;
    t.cats = ids.slice().sort((a, b) => +a.slice(8) - +b.slice(8));
    savePl();
    renderBoard();
    try { plReplace(plTaskFrom(await plCall('PATCH', '/planner/tasks/' + id, { appliedCategories: applied }, t.etag))); renderBoard(); }
    catch (e) { await plRecover(e); }
  }

  async function plSaveDrawer(ed, name, tagIds) {
    if (ed.mode === 'edit') {
      const t = plTask(ed.taskId);
      if (!t) return;
      const body = {};
      if (name !== ed.original.trim()) { body.title = name; t.title = name; }
      const applied = {};
      for (const k of t.cats) if (!tagIds.includes(k)) applied[k] = false;
      for (const k of tagIds) if (!t.cats.includes(k)) applied[k] = true;
      if (Object.keys(applied).length) { body.appliedCategories = applied; t.cats = tagIds.slice(); }
      ponerPrio(t.id, ed.prio);
      const notesChanged = ed.notesLoaded && ed.notes !== ed.notesOrig;
      if (notesChanged) t.hasDescription = !!ed.notes.trim();
      savePl();
      renderBoard();
      try {
        if (Object.keys(body).length) plReplace(plTaskFrom(await plCall('PATCH', '/planner/tasks/' + t.id, body, t.etag)));
        if (notesChanged) {
          await plCall('PATCH', '/planner/tasks/' + t.id + '/details', { description: ed.notes }, ed.detailsEtag);
          const fresh = plTask(t.id);
          if (fresh) { fresh.hasDescription = !!ed.notes.trim(); savePl(); }
        }
        renderBoard();
      } catch (e) { await plRecover(e); }
      return;
    }
    // Nueva tarea, arriba del todo de la columna (decisión del usuario): orderHint " <primera>!"
    const col = plColumns().find(c => c.key === ed.sectionKey) || plColumns()[0];
    if (!col) return;
    const first = col.items.find(t => !String(t.id).startsWith('tmp-'));
    const tmp = { id: 'tmp-' + uid(), title: name, bucketId: col.key, planId: S.pl.planId, orderHint: '', cats: tagIds.slice(), hasDescription: false, etag: null };
    S.pl.tasks.push(tmp);
    renderBoard();
    const applied = {};
    for (const k of tagIds) applied[k] = true;
    try {
      const created = await plCall('POST', '/planner/tasks', { planId: S.pl.planId, bucketId: col.key, title: name, orderHint: ' ' + (first ? first.orderHint : '') + '!', appliedCategories: applied });
      if (ed.prio) ponerPrio(created.id, ed.prio);
      S.pl.tasks = S.pl.tasks.filter(x => x.id !== tmp.id);
      plReplace(plTaskFrom(created));
      renderBoard();
    } catch (e) {
      S.pl.tasks = S.pl.tasks.filter(x => x.id !== tmp.id);
      await plRecover(e);
    }
  }

  // Notas de la tarea (campo "Notas" de Planner): se leen al abrir el panel y se guardan con Guardar
  function plNotesSection(ed) {
    const area = h('textarea', { class: 'input textarea', rows: '5', placeholder: 'Cargando notas…', 'aria-label': 'Notas', disabled: true });
    area.addEventListener('input', () => { ed.notes = area.value; });
    plCall('GET', '/planner/tasks/' + ed.taskId + '/details').then(d => {
      if (S.editing !== ed) return;
      ed.notes = ed.notesOrig = d.description || '';
      ed.detailsEtag = plEtag(d);
      ed.notesLoaded = true;
      area.value = ed.notes;
      area.disabled = false;
      area.placeholder = 'Sin notas';
    }).catch(e => {
      area.placeholder = e.kind === 'login' ? 'Conecta tu cuenta del trabajo para ver las notas.' : 'No se pudieron leer las notas.';
    });
    return h('div', { class: 'field' }, h('label', { class: 'field-label' }, 'Notas'), area, h('p', { class: 'hint' }, 'Se guardan en Planner con «Guardar».'));
  }

  // Nombres de las etiquetas del plan (los colores los fija Planner)
  function openPlLabels() {
    const det = (S.pl.cats || {})[S.pl.planId];
    if (!det) { toast('Primero sincroniza con Planner.', 'error'); return; }
    const inputs = {};
    const rows = PL_COLORS.map(([color, hex], i) => {
      const k = 'category' + (i + 1);
      const inp = h('input', { class: 'input tm-name', type: 'text', maxlength: '100', placeholder: color + ' (sin nombre)', 'aria-label': 'Nombre de la etiqueta ' + color });
      inp.value = det.names[k] || '';
      inputs[k] = inp;
      return h('div', { class: 'tm-row' }, h('div', { class: 'tm-main' }, h('span', { class: 'swatch static', style: '--c:' + hex, title: color }), inp));
    });
    let close = null;
    const save = async () => {
      const changes = {};
      for (const [k, inp] of Object.entries(inputs)) {
        const v = inp.value.trim();
        if (v !== (det.names[k] || '')) changes[k] = v || null;
      }
      close();
      if (!Object.keys(changes).length) return;
      Object.assign(det.names, changes);
      savePl();
      renderTagbar();
      renderBoard();
      try {
        await plCall('PATCH', '/planner/plans/' + S.pl.planId + '/details', { categoryDescriptions: changes }, det.etag);
        await plSync();
      } catch (e) { await plRecover(e); }
    };
    close = openModal('Etiquetas de Planner', h('div', { class: 'form' },
      h('p', { class: 'hint' }, 'Son las etiquetas de este plan en Planner: el nombre que pongas aquí se verá también allí. Los colores los fija Planner.'),
      h('div', { class: 'tm-list pl-labels' }, rows),
      h('div', { class: 'row-actions modal-foot' }, h('span', { class: 'spacer' }),
        h('button', { type: 'button', class: 'btn subtle small', onclick: () => close() }, 'Cancelar'),
        h('button', { type: 'button', class: 'btn primary small', onclick: save }, 'Guardar'))));
  }

  // ---------- Google (contactos: lectura y escritura) ----------
  // OAuth 2.0 para aplicaciones de navegador (flujo implícito) por redirección: la página va a Google
  // y vuelve con un token de acceso de una hora en el fragmento de la dirección. Sin librerías de Google.
  const GG_SCOPES = 'https://www.googleapis.com/auth/contacts https://www.googleapis.com/auth/calendar.events https://www.googleapis.com/auth/calendar.calendarlist.readonly email';
  const GG_STATE = 'mp.google.state';
  const GG_NEXT = 'mp.google.next'; // qué hacer al volver de Google: { edit: id|null, draft }
  const PERSON_FIELDS = 'names,emailAddresses,phoneNumbers,birthdays,events,biographies,memberships,addresses,organizations';
  const PEOPLE = 'https://people.googleapis.com/v1/';
  class GgError extends Error {
    constructor(kind, message) { super(message); this.kind = kind; }
  }
  const saveGg = () => store.set(KEYS.google, S.gg);
  const ggConnected = () => !!(S.gg.clientId && S.gg.account);
  const ggTokenOk = () => !!S.gg.token && Date.now() < S.gg.exp - 60000;

  // consent: vuelve a mostrar la pantalla de permisos (si la vez anterior no se marcó el de contactos)
  // Con la cuenta ya conocida, primero sin pantalla (prompt=none): si la sesión de Google sigue abierta
  // en el navegador, va y vuelve sin pedir nada; si no, al volver se repite con la pantalla normal.
  const GG_SILENCIOSO = 'mp.google.silencioso';
  function ggLogin(consent) {
    const state = uid();
    sessionStorage.setItem(GG_STATE, state);
    const q = new URLSearchParams({ client_id: S.gg.clientId, redirect_uri: appUrl(), response_type: 'token', scope: GG_SCOPES, include_granted_scopes: 'true', state });
    if (S.gg.account) q.set('login_hint', S.gg.account);
    if (consent === true) q.set('prompt', S.gg.account ? 'consent' : 'consent select_account');
    else if (!S.gg.account) q.set('prompt', 'select_account');
    else if (Date.now() - (+sessionStorage.getItem(GG_SILENCIOSO) || 0) > 120000) {
      sessionStorage.setItem(GG_SILENCIOSO, String(Date.now()));
      q.set('prompt', 'none');
    }
    location.assign('https://accounts.google.com/o/oauth2/v2/auth?' + q);
  }

  // Vuelta del login de Google. Solo se procesa si el "state" es el que se guardó al salir
  // (así no se confunde con la vuelta de Microsoft).
  function ggHandleReturn() {
    const hash = location.hash.slice(1);
    if (!/(^|&)(access_token|error)=/.test(hash)) return;
    const q = new URLSearchParams(hash);
    const saved = sessionStorage.getItem(GG_STATE);
    if (!saved || q.get('state') !== saved) return;
    sessionStorage.removeItem(GG_STATE);
    history.replaceState(null, '', location.pathname + location.search);
    if (q.get('error')) {
      // El intento sin pantalla no ha valido: con la pantalla normal (se conserva lo pendiente)
      if (/^(interaction_required|login_required|consent_required|account_selection_required)$/.test(q.get('error')) && Date.now() - (+sessionStorage.getItem(GG_SILENCIOSO) || 0) < 120000) { ggLogin(); return; }
      toast(q.get('error') === 'access_denied' ? 'Has cancelado la conexión con Google.' : 'Google no permitió la conexión (' + q.get('error') + ').', 'error', null, 10000);
      return;
    }
    const scope = q.get('scope') || '';
    if (!/auth\/contacts(\.readonly)?(\s|$)/.test(scope)) {
      sessionStorage.removeItem(GG_NEXT);
      toast('Google no ha dado permiso para tus contactos: marca la casilla de contactos.', 'error', { label: 'Volver a pedir', fn: () => ggLogin(true) }, 15000);
      return;
    }
    S.gg.write = /auth\/contacts(\s|$)/.test(scope);
    S.gg.cal = /auth\/calendar\.events(\s|$)/.test(scope) && /calendar\.calendarlist/.test(scope);
    sessionStorage.removeItem(GG_SILENCIOSO);
    S.gg.token = q.get('access_token');
    S.gg.exp = Date.now() + (parseInt(q.get('expires_in'), 10) || 3600) * 1000;
    saveGg();
    ggAfterLogin();
  }

  async function ggAfterLogin() {
    audit('google', 'conexion', S.gg.account ? 'Google reconectado' : 'Google conectado');
    try {
      if (!S.gg.account) {
        const me = await ggGet('https://www.googleapis.com/oauth2/v3/userinfo');
        S.gg.account = me.email || 'Cuenta de Google';
        saveGg();
        toast('Google conectado');
      }
    } catch (e) { /* se reintenta al sincronizar */ }
    S.ggState = 'idle';
    let next = null;
    try { next = JSON.parse(sessionStorage.getItem(GG_NEXT) || 'null'); } catch (e) { /* nada */ }
    sessionStorage.removeItem(GG_NEXT);
    await syncContactos();
    applyView();
    // Un evento que no se pudo guardar con el permiso caducado: se guarda ahora
    if (next && next.calOp) await calEjecutarPendiente(next.calOp);
    calSync();
    if (next && next.calAbrir !== undefined) {
      if (S.ui.view !== 'calendario') showView('calendario');
      openCalEvent(next.calAbrir);
    }
    if (next && 'edit' in next) {
      if (!S.gg.write) { toast('Para editar hay que marcar el permiso de editar contactos en Google.', 'error', { label: 'Volver a pedir', fn: () => ggLogin(true) }, 15000); return; }
      if (S.ui.view !== 'contactos') showView('contactos');
      openEditContacto(next.edit, next.draft || null, !!(next.guardar && next.draft));
    }
  }

  // Antes de escribir: hace falta un permiso vigente que incluya editar. Si no, se va a Google
  // y al volver se continúa con "next" (abrir el formulario, con el borrador si lo había).
  function ggEnsureWrite(next) {
    if (ggTokenOk() && S.gg.write) return true;
    sessionStorage.setItem(GG_NEXT, JSON.stringify(next));
    ggLogin(!S.gg.write);
    return false;
  }

  function ggDisconnect() {
    audit('google', 'conexion', 'Google desconectado');
    if (S.gg.token) fetch('https://oauth2.googleapis.com/revoke?token=' + encodeURIComponent(S.gg.token), { method: 'POST', mode: 'no-cors' }).catch(() => {});
    S.gg.account = '';
    S.gg.token = null;
    S.gg.exp = 0;
    S.gg.syncedAt = null;
    saveGg();
    S.ggState = 'idle';
    renderSyncState();
  }

  const ggGet = url => ggCall('GET', url);
  async function ggCall(method, url, body) {
    if (!ggTokenOk()) throw new GgError('login', 'La sesión de Google ha caducado. Vuelve a conectar.');
    const opts = { method, headers: { Authorization: 'Bearer ' + S.gg.token } };
    if (body !== undefined) { opts.headers['Content-Type'] = 'application/json'; opts.body = JSON.stringify(body); }
    let r;
    try { r = await fetch(url, opts); }
    catch (e) { throw new GgError('network', 'No se pudo conectar con Google. Revisa la conexión.'); }
    if (r.status === 401) { S.gg.token = null; saveGg(); throw new GgError('login', 'La sesión de Google ha caducado. Vuelve a conectar.'); }
    let data = null;
    try { data = await r.json(); } catch (e) { /* sin cuerpo */ }
    if (r.ok) return data || {};
    const e0 = data && data.error;
    const det = e0 && Array.isArray(e0.errors) && e0.errors[0] && e0.errors[0].message;
    const msg = (e0 && (det && det !== e0.message ? e0.message + ' — ' + det : e0.message || e0.status)) || '';
    const esCal = url.includes('/calendar/');
    if (r.status === 403 && esCal && /insufficient|scope|PERMISSION/i.test(msg)) { S.gg.cal = false; saveGg(); throw new GgError('scope', 'Google no deja usar el calendario con el permiso actual.'); }
    if (r.status === 403 && esCal) throw new GgError('http', 'Google Calendar no responde (403). Revisa que la Google Calendar API esté activada en tu proyecto.' + (msg ? ' ' + msg : ''));
    if (r.status === 403 && method !== 'GET') { S.gg.write = false; saveGg(); throw new GgError('scope', 'Google no deja modificar tus contactos con el permiso actual.'); }
    if (r.status === 403) throw new GgError('http', 'Google no deja leer los contactos (403). Revisa que la People API esté activada en tu proyecto.');
    if (r.status === 400 && /etag|FAILED_PRECONDITION|out of date/i.test(msg)) throw new GgError('conflict', 'Este contacto ha cambiado en Google mientras lo editabas.');
    throw new GgError('http', 'Google respondió con un error (' + r.status + ')' + (msg ? ': ' + msg : '') + '.');
  }

  // Contacto de Google -> registro de la colección "contactos". Guarda lo necesario para volver a
  // escribirlo sin perder datos: etag (versión), nombre de pila y apellidos, tipos originales y grupos.
  function contactFrom(p, groups) {
    const prim = arr => (arr || []).find(x => x.metadata && x.metadata.primary) || (arr || [])[0];
    const nm = prim(p.names);
    const bd = prim((p.birthdays || []).filter(b => b.date && b.date.month && b.date.day));
    const two = n => String(n).padStart(2, '0');
    const org = prim(p.organizations);
    const id = 'g-' + String(p.resourceName).replace(/^people\//, '');
    const labels = [], grupos = [];
    let favorito = false;
    for (const m of p.memberships || []) {
      const rn = m.contactGroupMembership && m.contactGroupMembership.contactGroupResourceName;
      if (rn === 'contactGroups/starred') favorito = true;
      else if (groups[rn]) { labels.push(groups[rn]); grupos.push(rn); }
    }
    const items = arr => (arr || []).map(x => ({ valor: x.value, tipo: x.type || '', etiqueta: x.formattedType || '' })).filter(x => x.valor);
    return {
      id, resourceName: p.resourceName, etag: p.etag || null,
      nombre: (nm && nm.displayName) || [nm && nm.givenName, nm && nm.familyName].filter(Boolean).join(' ') || (prim(p.emailAddresses) || {}).value || 'Sin nombre',
      nombrePila: (nm && nm.givenName) || '', apellidos: (nm && nm.familyName) || '',
      telefonos: items(p.phoneNumbers),
      emails: items(p.emailAddresses),
      cumple: bd ? (bd.date.year ? bd.date.year + '-' : '--') + two(bd.date.month) + '-' + two(bd.date.day) : null,
      notas: ((p.biographies || [])[0] || {}).value || '',
      etiquetas: labels.sort((a, b) => a.localeCompare(b, 'es')),
      grupos: grupos.sort(),
      favorito,
      direcciones: (p.addresses || []).map(x => ({ valor: x.formattedValue || [x.streetAddress, x.postalCode, x.city].filter(Boolean).join(', '), tipo: x.type || '', etiqueta: x.formattedType || '' })).filter(x => x.valor),
      org: { nombre: (org && org.name) || '', cargo: (org && org.title) || '' },
      empresa: org ? [org.name, org.title].filter(Boolean).join(' · ') : ''
    };
  }

  // Fecha «Santo» de un contacto en Google (guardada por una versión anterior de la app)
  const esFechaSanto = e => /^(santo|onomastica)$/.test(normName(e.type || e.formattedType));

  // Categorías del usuario: colección "gruposContactos" ({id: resourceName, nombre})
  const grupoMap = () => Object.fromEntries(Object.values(S.datos.colecciones.gruposContactos || {}).map(g => [g.id, g.nombre]));

  async function syncContactos(opts = {}) {
    if (!ggConnected() && !S.gg.token) return null;
    if (S.ggState === 'syncing') return null;
    S.ggState = 'syncing';
    renderSyncState();
    let res = null;
    try {
      const groups = {}, grecs = {};
      let page = '';
      do {
        const r = await ggGet(PEOPLE + 'contactGroups?pageSize=1000' + (page ? '&pageToken=' + encodeURIComponent(page) : ''));
        for (const g of r.contactGroups || []) if (g.groupType === 'USER_CONTACT_GROUP') {
          groups[g.resourceName] = g.formattedName || g.name;
          grecs[g.resourceName] = { id: g.resourceName, nombre: groups[g.resourceName] };
        }
        page = r.nextPageToken || '';
      } while (page);
      const recs = {}, conSanto = [];
      do {
        const r = await ggGet(PEOPLE + 'people/me/connections?personFields=' + PERSON_FIELDS + '&pageSize=1000' + (page ? '&pageToken=' + encodeURIComponent(page) : ''));
        for (const p of r.connections || []) {
          const c = contactFrom(p, groups); recs[c.id] = c;
          if ((p.events || []).some(esFechaSanto)) conSanto.push(p);
        }
        page = r.nextPageToken || '';
      } while (page);
      // Una vez por dispositivo: quita de Google las fechas «Santo» que guardó una versión anterior
      // de la app (el santo ya no va en el contacto, sino en el santoral de Cumples)
      if (!S.gg.santosLimpios && S.gg.write) {
        let fallos = 0;
        for (const p of conSanto) {
          try {
            const np = await ggCall('PATCH', PEOPLE + p.resourceName + ':updateContact?updatePersonFields=events&personFields=' + PERSON_FIELDS,
              { etag: p.etag, events: p.events.filter(e => !esFechaSanto(e)).map(e => Object.assign({ date: e.date }, e.type ? { type: e.type } : {})) });
            const c = contactFrom(np, groups); recs[c.id] = c;
          } catch (e) { fallos++; }
        }
        if (!fallos) { S.gg.santosLimpios = true; saveGg(); }
        if (conSanto.length - fallos > 0) {
          toast('Quitado el santo de ' + (conSanto.length - fallos) + (conSanto.length - fallos === 1 ? ' contacto' : ' contactos') + ' en Google');
          audit('contactos', 'cambio', 'Santo quitado de ' + plural(conSanto.length - fallos, 'contacto') + ' en Google', { auto: true });
        }
      }
      const prevC = Object.values(S.datos.colecciones.contactos || {});
      const det = !prevC.length ? [] : difLista(prevC, Object.values(recs), c => c.nombre, c => stable(c))
        .map(([k, n]) => (k === 'nuevo' ? 'Contacto nuevo: ' : k === 'fuera' ? 'Contacto que ya no está: ' : 'Contacto cambiado: ') + n);
      res = finSync('contactos', opts, det);
      if (!prevC.length) res.texto = 'Contactos: ' + plural(Object.keys(recs).length, 'contacto leído', 'contactos leídos');
      if (stable(recs) !== stable(S.datos.colecciones.contactos || {}) || stable(grecs) !== stable(S.datos.colecciones.gruposContactos || {})) {
        S.datos.colecciones.contactos = recs;
        S.datos.colecciones.gruposContactos = grecs;
        saveDatos();
      }
      S.gg.syncedAt = Date.now();
      saveGg();
      S.ggState = 'idle';
      if (S.ui.view === 'contactos' || S.ui.view === 'calendario') applyView();
      if (opts.notify) toast(Object.keys(recs).length + ' contactos actualizados desde Google');
    } catch (e) {
      res = finSync('contactos', opts, null, e.message, e.kind);
      S.ggState = e.kind === 'login' ? 'login' : 'error';
      if (e.kind === 'login') pedirReconexion('Google', 'El permiso de Google ha caducado (dura una hora): reconecta para actualizar contactos y calendario.', ggLogin, { auto: !opts.manual });
      else toast(e.message || 'Error al leer los contactos de Google.', 'error');
    } finally {
      renderSyncState();
    }
    return res;
  }

  // ---- escritura en Google ----
  // f: { nombrePila, apellidos, telefonos, emails, cumple: {dia, mes, anio}|null, notas, org, direcciones, categorias: [nombres], favorito }
  function personBody(f) {
    const list = (arr, key) => arr.filter(x => x.valor.trim()).map(x => ({ [key]: x.valor.trim(), type: x.tipo || 'other' }));
    const body = {
      names: [{ givenName: f.nombrePila.trim(), familyName: f.apellidos.trim() }],
      phoneNumbers: list(f.telefonos, 'value'),
      emailAddresses: list(f.emails, 'value'),
      birthdays: f.cumple ? [{ date: Object.assign({ month: f.cumple.mes, day: f.cumple.dia }, f.cumple.anio ? { year: f.cumple.anio } : {}) }] : [],
      biographies: f.notas.trim() ? [{ value: f.notas.trim(), contentType: 'TEXT_PLAIN' }] : [],
      organizations: f.org.nombre.trim() || f.org.cargo.trim() ? [{ name: f.org.nombre.trim(), title: f.org.cargo.trim() }] : [],
      addresses: list(f.direcciones, 'formattedValue')
    };
    return body;
  }

  async function saveContacto(cur, f) {
    const groups = grupoMap();
    let person;
    if (cur) {
      person = await ggCall('PATCH', PEOPLE + cur.resourceName + ':updateContact?updatePersonFields=names,phoneNumbers,emailAddresses,birthdays,biographies,organizations,addresses&personFields=' + PERSON_FIELDS,
        Object.assign({ etag: cur.etag }, personBody(f)));
    } else {
      person = await ggCall('POST', PEOPLE + 'people:createContact?personFields=' + PERSON_FIELDS, personBody(f));
    }
    const rn = person.resourceName;
    // Categorías: las nuevas se crean en Google; después se añade o quita el contacto de cada una
    const byName = Object.fromEntries(Object.entries(groups).map(([k, v]) => [v, k]));
    const want = [];
    for (const name of f.categorias) {
      let g = byName[name];
      if (!g) {
        const created = await ggCall('POST', PEOPLE + 'contactGroups', { contactGroup: { name } });
        g = created.resourceName;
        groups[g] = created.formattedName || created.name || name;
        S.datos.colecciones.gruposContactos = Object.assign({}, S.datos.colecciones.gruposContactos, { [g]: { id: g, nombre: groups[g] } });
      }
      want.push(g);
    }
    const had = cur ? cur.grupos || [] : [];
    if (f.favorito) want.push('contactGroups/starred');
    if (cur && cur.favorito) had.push('contactGroups/starred');
    const changes = [];
    for (const g of want) if (!had.includes(g)) changes.push([g, { resourceNamesToAdd: [rn] }]);
    for (const g of had) if (!want.includes(g)) changes.push([g, { resourceNamesToRemove: [rn] }]);
    for (const [g, body] of changes) await ggCall('POST', PEOPLE + g + '/members:modify', body);
    if (changes.length) person = await ggGet(PEOPLE + rn + '?personFields=' + PERSON_FIELDS); // etag y grupos al día
    const rec = contactFrom(person, groups);
    S.datos.colecciones.contactos = Object.assign({}, S.datos.colecciones.contactos, { [rec.id]: rec });
    audit('contactos', 'cambio', (cur ? 'Contacto modificado: ' : 'Contacto creado: ') + rec.nombre);
    saveDatos();
    return rec;
  }

  async function deleteContacto(c) {
    await ggCall('DELETE', PEOPLE + c.resourceName + ':deleteContact');
    audit('contactos', 'cambio', 'Contacto borrado: ' + c.nombre);
    const rest = Object.assign({}, S.datos.colecciones.contactos);
    delete rest[c.id];
    S.datos.colecciones.contactos = rest;
    const marks = Object.assign({}, S.datos.colecciones.cumpledias);
    delete marks[c.id];
    S.datos.colecciones.cumpledias = marks;
    saveDatos();
  }

  // Vuelve a leer un contacto de Google (tras un conflicto)
  async function reloadContacto(c) {
    try {
      const p = await ggGet(PEOPLE + c.resourceName + '?personFields=' + PERSON_FIELDS);
      const rec = contactFrom(p, grupoMap());
      S.datos.colecciones.contactos = Object.assign({}, S.datos.colecciones.contactos, { [rec.id]: rec });
      saveDatos();
      return rec;
    } catch (e) { return null; }
  }

  // Desde un botón: si el permiso caducó, se va a Google (vuelve y sincroniza solo)
  function ggRefresh() {
    if (!S.gg.clientId) { openSettings(); return; }
    if (ggTokenOk()) syncContactos({ notify: true });
    else ggLogin();
  }

  // ---------- Calendario (Google Calendar) ----------
  // Mismo login de Google. El calendario elegido se guarda en el almacén (colección "ajustes",
  // registro "calendario"). La app crea y mantiene sus propios eventos, marcados con
  // extendedProperties.private { mpApp: '1', mpKey }: cumpleaños, cumpledías especiales,
  // gastos marcados y tareas de Personal con fecha. Los demás eventos solo se leen.
  const CALAPI = 'https://www.googleapis.com/calendar/v3/';
  const calCfg = () => ((S.datos.colecciones.ajustes || {}).calendario) || null;
  const calReady = () => ggConnected() && !!S.gg.cal && !!calCfg();
  const saveCal = () => store.set(KEYS.calendar, S.cal);
  const ymdOf = t => new Date(t).toISOString().slice(0, 10);
  const addDays = (ymd, n) => ymdOf(utcDay(ymd) + n * DAY);
  let calTimer = null;

  async function calList() {
    const r = await ggGet(CALAPI + 'users/me/calendarList?minAccessRole=writer&maxResults=250');
    return (r.items || []).map(c => ({ id: c.id, nombre: c.summaryOverride || c.summary, color: c.backgroundColor, primary: !!c.primary }));
  }

  // Repetición de un gasto en el calendario. Solo reglas que entiende cualquier calendario (decisión tras ver que
  // Outlook leía «FREQ=MONTHLY;BYMONTH=3» como «cada mes»): mensual, cada k meses (INTERVAL) o anual. Si los meses
  // no van a intervalos regulares (p. ej. marzo y mayo), un evento anual por cada mes (`gastoEventos`).
  // El 29-31 pasa al último día si el mes es más corto (el 31, «último día del mes»).
  const gastoMeses = g => (Array.isArray(g.meses) && g.meses.length ? g.meses : mesesPara(g.periodicidad, 1)).slice().sort((a, b) => a - b);
  function gastoDia(d) {
    if (d <= 28) return 'BYMONTHDAY=' + d;
    if (d >= 31) return 'BYMONTHDAY=-1';
    const dias = []; for (let i = 28; i <= d; i++) dias.push(i);
    return 'BYMONTHDAY=' + dias.join(',') + ';BYSETPOS=-1';
  }
  function gastoIntervalo(meses) {
    if (meses.length === 1) return 12;
    const k = meses[1] - meses[0];
    if (12 % k || meses.length !== 12 / k) return 0;
    return meses.every((m, i) => !i || m - meses[i - 1] === k) ? k : 0;
  }
  function gastoRRule(g) {
    const k = gastoIntervalo(gastoMeses(g));
    if (k === 12) return 'RRULE:FREQ=YEARLY';
    return 'RRULE:FREQ=MONTHLY' + (k > 1 ? ';INTERVAL=' + k : '') + ';' + gastoDia(g.dia || 1);
  }
  // Eventos de un gasto: uno con su repetición o, con meses irregulares, uno anual por mes («gasto:<id>:<mes>»)
  function gastoEventos(g, year) {
    const vs = vencimientos(g, year, year + 1);
    if (!vs.length) return [];
    if (gastoIntervalo(gastoMeses(g))) return [{ key: 'gasto:' + g.id, fecha: ymdOf(vs[0]), rrule: gastoRRule(g) }];
    const out = [];
    for (const m of gastoMeses(g)) {
      const v = vs.find(t => new Date(t).getUTCMonth() + 1 === m);
      if (v !== undefined) out.push({ key: 'gasto:' + g.id + ':' + String(m).padStart(2, '0'), fecha: ymdOf(v), rrule: 'RRULE:FREQ=YEARLY' });
    }
    return out;
  }

  // Nombre corto para el calendario: nombre de pila y primer apellido (o las dos primeras palabras)
  function shortName(c) {
    const pila = (c.nombrePila || '').trim(), ap = (c.apellidos || '').trim();
    if (pila) return ap ? pila + ' ' + ap.split(/\s+/)[0] : pila;
    return c.nombre.trim().split(/\s+/).slice(0, 2).join(' ');
  }

  // Eventos que la app debe tener en el calendario, por clave
  function calDesired() {
    const out = new Map();
    const ev = (key, summary, date, extra) => out.set(key, Object.assign({
      summary, start: { date }, end: { date: addDays(date, 1) }, transparency: 'transparent',
      description: 'Creado por Visir.', reminders: { useDefault: true },
      extendedProperties: { private: { mpApp: '1', mpKey: key } }
    }, extra));
    const today = todayUtc(), year = new Date(today).getUTCFullYear();
    // Cumpleaños y cumpledías especiales (múltiplos de 5.000 días) de los contactos seguidos
    for (const c of contactos()) {
      if (!cdMarked(c.id) || !c.cumple) continue;
      const full = /^\d{4}/.test(c.cumple);
      const mmdd = c.cumple.slice(-5);
      const start = full ? c.cumple : year + '-' + (mmdd === '02-29' && !isLeap(year) ? '02-28' : mmdd);
      ev('cumple:' + c.id, shortName(c) + ' · cumpleaños', start, {
        recurrence: [mmdd === '02-29' ? 'RRULE:FREQ=YEARLY;BYMONTH=2;BYMONTHDAY=-1' : 'RRULE:FREQ=YEARLY'], colorId: '4'
      });
      if (!full) continue;
      const birth = utcDay(c.cumple), lived = Math.round((today - birth) / DAY);
      let k = Math.max(5000, Math.ceil(lived / 5000) * 5000);
      for (let i = 0; i < 2; i++, k += 5000) ev('dias:' + c.id + ':' + k, shortName(c) + ' · ' + fmtNum(k) + ' días', ymdOf(birth + k * DAY), { colorId: '6' });
    }
    // Santos elegidos del santoral de Cumples (uno por nombre, aunque lo lleven varias personas)
    for (const st of santosDeCumples().lista) {
      // Los del santoral, solo si alguien de Cumples se llama así; los añadidos a mano, siempre (decisión del usuario)
      if (!st.calendario || (!st.personas.length && !st.manual)) continue;
      ev('santo:' + st.clave, santoTitulo(st), year + '-' + (st.fecha === '02-29' && !isLeap(year) ? '02-28' : st.fecha), {
        recurrence: [st.fecha === '02-29' ? 'RRULE:FREQ=YEARLY;BYMONTH=2;BYMONTHDAY=-1' : 'RRULE:FREQ=YEARLY'], colorId: '10',
        description: (st.personas.length ? 'Lo celebran: ' + st.personas.map(shortName).join(', ') + '.\n' : '') + 'Creado por Visir.'
      });
    }
    // Festivos de la lista (Calendario → Festivos): un evento rojo por día
    for (const f of festivosLista()) ev('festivo:' + f.fecha, 'Festivo · ' + f.nombre, f.fecha, { colorId: '11' });
    // Días señalados (no festivos): uno anual por día, en azul pavo real
    for (const s of senaladosLista()) ev('senalado:' + s.id, s.nombre, senaladoFecha(s, year), { recurrence: [senaladoRRule(s)], colorId: '7' });
    // Gastos marcados para el calendario (activos)
    for (const g of gastos()) {
      if (!g.calendario || g.activo === false) continue;
      for (const x of gastoEventos(g, year)) ev(x.key, g.concepto, x.fecha, { recurrence: [x.rrule], colorId: '5' });
    }
    return out;
  }

  const calT = x => (x && x.date || '') + '|' + (x && x.dateTime ? Date.parse(x.dateTime) : '');
  const calSame = (e, d) => e.summary === d.summary && calT(e.start) === calT(d.start) && calT(e.end) === calT(d.end) && (e.transparency || 'opaque') === (d.transparency || 'opaque') &&
    (e.recurrence || []).join() === (d.recurrence || []).join() && (e.colorId || '') === (d.colorId || '') && (e.description || '') === (d.description || '');

  // Una vez: cada tarea de Todoist con fecha (no recurrente, fuera de «Compra») pasa a ser un evento normal
  // del calendario (sin la marca de la app) y se le quita la fecha en Todoist (decisión del usuario: las
  // fechas viven en Calendario). Si el evento de la tarea ya existía, se convierte en el mismo evento.
  // Las ya pasadas a Google quedan apuntadas (mp.convertidas) por si falla Todoist, para no duplicarlas.
  const CONV_KEY = 'mp.convertidas';
  async function convertirTareasConFecha(mine, cid, cambios) {
    const hechas = new Set(store.get(CONV_KEY, []) || []);
    const tz = localTz();
    const conv = [];
    for (const t of S.data.items) {
      if (String(t.id).startsWith('tmp-') || t.recurring || esCompra(t)) continue;
      const f = fechaTarea(t);
      if (!f) continue;
      conv.push(t);
      if (hechas.has(t.id)) continue;
      const body = { summary: cleanTitle(t.content), description: '', reminders: { useDefault: true } };
      if (f.hm) { body.start = { dateTime: f.ymd + 'T' + f.hm + ':00', timeZone: tz }; body.end = { dateTime: f.finYmd + 'T' + f.finHm + ':00', timeZone: tz }; }
      else { body.start = { date: f.ymd }; body.end = { date: f.finYmd }; }
      const ya = mine.find(e => ((e.extendedProperties || {}).private || {}).mpKey === 'tarea:' + t.id);
      if (ya) await ggCall('PUT', CALAPI + 'calendars/' + cid + '/events/' + encodeURIComponent(ya.id), body);
      else await ggCall('POST', CALAPI + 'calendars/' + cid + '/events', body);
      hechas.add(t.id);
      store.set(CONV_KEY, [...hechas]);
      cambios.push('Tarea con fecha pasada a evento: «' + body.summary + '»');
    }
    // Quitar la fecha en Todoist (las de la versión anterior que solo estaban en Visir no la tienen)
    const cmds = conv.filter(t => t.due).map(t => ({ type: 'item_update', uuid: uid(), args: { id: t.id, due: null } }));
    if (cmds.length) {
      try { await runCommands(cmds); for (const t of conv) t.due = null; saveCache(); }
      catch (e) { toast('Las tareas con fecha ya están en el calendario, pero no se pudo quitar su fecha en Todoist: ' + e.message, 'error'); return new Set([...hechas].map(id => 'tarea:' + id)); }
    }
    store.set(CONV_KEY, []);
    const cols = S.datos.colecciones;
    if (Object.keys(cols.fechasTareas || {}).length || Object.keys(cols.duracionTareas || {}).length) { cols.fechasTareas = {}; cols.duracionTareas = {}; saveDatos(); }
    if (conv.length) { toast(plural(conv.length, 'tarea con fecha pasada', 'tareas con fecha pasadas') + ' a eventos del calendario. Las tienes en Calendario → Lista.'); renderAll(); }
    return new Set([...hechas].map(id => 'tarea:' + id));
  }

  // Deja los eventos de la app como mandan los datos: crea, cambia o borra solo los suyos
  async function calReconcile() {
    const cid = encodeURIComponent(calCfg().calendarId);
    const mine = [];
    let page = '';
    do {
      const r = await ggGet(CALAPI + 'calendars/' + cid + '/events?privateExtendedProperty=' + encodeURIComponent('mpApp=1') + '&maxResults=2500' + (page ? '&pageToken=' + encodeURIComponent(page) : ''));
      mine.push(...(r.items || []));
      page = r.nextPageToken || '';
    } while (page);
    const cambios = [];
    // Las tareas con fecha (versión anterior) pasan a ser eventos tuyos; las que quedaron hechas salen de la lista
    if (S.data && S.data.conFechas) {
      const hechas = await convertirTareasConFecha(mine, cid, cambios);
      for (let i = mine.length - 1; i >= 0; i--) if (hechas.has(((mine[i].extendedProperties || {}).private || {}).mpKey)) mine.splice(i, 1);
    }
    const want = calDesired();
    const seen = new Set();
    for (const e of mine) {
      const key = ((e.extendedProperties || {}).private || {}).mpKey;
      // Sin datos de Todoist cargados no se tocan los eventos de tareas
      if (key && key.startsWith('tarea:') && !(S.data && S.data.conFechas)) { seen.add(key); continue; }
      const d = want.get(key);
      if (!d || seen.has(key)) { await ggCall('DELETE', CALAPI + 'calendars/' + cid + '/events/' + encodeURIComponent(e.id)); cambios.push('Evento de Visir borrado: «' + (e.summary || '') + '»'); continue; }
      seen.add(key);
      if (!calSame(e, d)) { await ggCall('PUT', CALAPI + 'calendars/' + cid + '/events/' + encodeURIComponent(e.id), d); cambios.push('Evento de Visir puesto al día: «' + d.summary + '»'); }
    }
    for (const [key, d] of want) if (!seen.has(key)) { await ggCall('POST', CALAPI + 'calendars/' + cid + '/events', d); cambios.push('Evento de Visir creado: «' + d.summary + '»'); }
    return cambios;
  }

  // Lee los eventos (todos, ya desplegados) de un intervalo de días para la vista de mes
  async function calFetch(fromYmd, toYmd) {
    const cid = encodeURIComponent(calCfg().calendarId);
    const items = [];
    let page = '';
    do {
      const r = await ggGet(CALAPI + 'calendars/' + cid + '/events?singleEvents=true&orderBy=startTime&maxResults=2500&timeMin=' + encodeURIComponent(fromYmd + 'T00:00:00Z') + '&timeMax=' + encodeURIComponent(toYmd + 'T00:00:00Z') + (page ? '&pageToken=' + encodeURIComponent(page) : ''));
      items.push(...(r.items || []));
      page = r.nextPageToken || '';
    } while (page);
    const evs = items.filter(e => e.status !== 'cancelled').map(e => ({
      id: e.id, title: e.summary || '(sin título)', allDay: !!(e.start && e.start.date),
      start: (e.start && (e.start.date || e.start.dateTime)) || '', end: (e.end && (e.end.date || e.end.dateTime)) || '',
      key: ((e.extendedProperties || {}).private || {}).mpKey || '', link: e.htmlLink || '', serie: e.recurringEventId || ''
    }));
    // Se sustituye lo leído en ese intervalo y se conserva el resto
    const inRange = e => e.start.slice(0, 10) >= fromYmd && e.start.slice(0, 10) < toYmd;
    S.cal.events = S.cal.events.filter(e => !inRange(e)).concat(evs);
    S.cal.from = S.cal.from && S.cal.from < fromYmd ? S.cal.from : fromYmd;
    S.cal.to = S.cal.to && S.cal.to > toYmd ? S.cal.to : toYmd;
    saveCal();
  }

  async function calSync(opts = {}) {
    if (!calReady() || !ggTokenOk() || S.calState === 'syncing') return null;
    clearTimeout(calTimer);
    S.calState = 'syncing';
    renderSyncState();
    let res = null;
    try {
      const lista = await calReconcile();
      S.calPendiente = false;
      const cambios = lista.length;
      res = finSync('calendario', opts, lista);
      const t = new Date(todayUtc());
      const from = ymdOf(Date.UTC(t.getUTCFullYear(), t.getUTCMonth() - 2, 1));
      const to = ymdOf(Date.UTC(t.getUTCFullYear(), t.getUTCMonth() + 13, 1));
      S.cal.events = [];
      await calFetch(from, to);
      await calFetchLista();
      S.cal.syncedAt = Date.now();
      saveCal();
      S.calState = 'idle';
      if (opts.notify) toast('Calendario sincronizado' + (cambios ? ' (' + cambios + (cambios === 1 ? ' cambio)' : ' cambios)') : ''));
    } catch (e) {
      res = finSync('calendario', opts, null, e.message || 'Error con Google Calendar.', e.kind);
      S.calState = 'error';
      if (e.kind === 'login') { S.calState = 'idle'; S.calPendiente = true; pedirReconexion('Google', 'El permiso de Google ha caducado (dura una hora): reconecta para poner al día tu calendario.', ggLogin, { auto: !opts.manual }); }
      else if (e.kind === 'scope') toast(e.message, 'error', { label: 'Dar permiso', fn: () => ggLogin(true) }, 15000);
      else toast(e.message || 'Error con Google Calendar.', 'error');
    } finally {
      renderSyncState();
      if (S.ui.view === 'calendario') renderCal();
    }
    return res;
  }

  // ---- reconectar: ventana en el centro (no un aviso abajo que se pierde) ----
  // Junta en una sola ventana los servicios que hay que reconectar. Solo se abre por algo que hace
  // el usuario (Sincronizar, abrir una factura…): lo automático (sincronizaciones en segundo plano,
  // subida de la Auditoría, puesta al día del calendario) nunca interrumpe, se queda pendiente y se
  // ve solo en el aviso de la cabecera (decisión del usuario).
  const reconexiones = new Map(); // servicio -> { texto, fn }
  let reconCerrar = null, reconPintar = null;
  function pedirReconexion(servicio, texto, fn, opts = {}) {
    if (opts.auto) { renderSyncState(); return; }
    reconexiones.set(servicio, { texto, fn });
    if (reconPintar) { reconPintar(); return; }
    const body = h('div', { class: 'form' });
    reconPintar = () => body.replaceChildren(...[
      ...[...reconexiones].map(([sv, r]) => h('div', { class: 'recon-row' },
        h('div', { class: 'recon-txt' }, h('strong', null, sv), h('span', null, r.texto)),
        h('button', { type: 'button', class: 'btn primary small', onclick: () => { reconexiones.clear(); reconCerrar(); r.fn(); } }, 'Reconectar'))),
      h('div', { class: 'row-actions modal-foot' }, h('span', { class: 'spacer' }),
        h('button', { type: 'button', class: 'btn subtle small', onclick: () => reconCerrar() }, 'Ahora no'))
    ]);
    reconPintar();
    reconCerrar = openModal(reconexiones.size > 1 ? 'Hay que reconectar' : 'Hay que reconectar ' + servicio, body, { onClose: () => { reconexiones.clear(); reconPintar = null; reconCerrar = null; } });
  }

  // Tras un cambio en datos que afectan al calendario, se pone al día al poco (si el permiso sigue vigente)
  function calSchedule() {
    // Sin permiso vigente se queda pendiente (aviso en la cabecera) y se pone al día al reconectar
    if (calReady() && !ggTokenOk()) { S.calPendiente = true; renderSyncState(); return; }
    if (!calReady() || !ggTokenOk()) return;
    clearTimeout(calTimer);
    calTimer = setTimeout(() => calSync(), 2500);
  }

  // ---------- datos derivados ----------
  function currentProjectId() {
    if (!S.data) return null;
    const ids = S.data.projects.map(p => p.id);
    if (S.ui.projectId && ids.includes(S.ui.projectId)) return S.ui.projectId;
    return S.data.inboxId || ids[0] || null;
  }

  function columns() {
    if (isWork()) return plColumns();
    const pid = currentProjectId();
    if (!pid) return [];
    // Personal: siempre la tarea más reciente arriba (por fecha de alta, como lo tiene puesto el usuario en Todoist)
    const byOrder = (a, b) => (b.added_at || '').localeCompare(a.added_at || '') || a.child_order - b.child_order;
    const secs = S.data.sections.filter(s => s.project_id === pid).sort((a, b) => a.order - b.order);
    const items = S.data.items.filter(i => i.project_id === pid && !i.parent_id);
    const cols = [];
    const loose = items.filter(i => !i.section_id).sort(byOrder);
    if (loose.length || !secs.length) cols.push({ key: 'none', name: 'Sin sección', items: loose });
    for (const s of secs) {
      cols.push({ key: s.id, name: s.name, items: items.filter(i => i.section_id === s.id).sort(byOrder) });
    }
    return cols;
  }

  // Etiquetas del tablero activo: las de la app en Personal, las de Planner en Trabajo
  const tagList = () => isWork() ? plTags() : S.tags.list;
  const tagById = id => tagList().find(t => t.id === id);
  const assigned = taskId => (isWork() ? ((plTask(taskId) || {}).cats || []) : (S.tags.assign[taskId] || [])).filter(id => tagById(id));
  const tagUsage = tagId => Object.values(S.tags.assign).filter(arr => arr.includes(tagId)).length;
  const boardReady = () => isWork() ? !!(S.pl.tasks && S.pl.planId) : !!S.data;

  // En el móvil no hay bandeja de etiquetas: tampoco filtro (por si quedó uno puesto con la pantalla ancha)
  const sinBandeja = () => window.matchMedia('(max-width: 700px)').matches;
  function isVisible(item) {
    if (!S.filter.size || sinBandeja()) return true;
    return assigned(item.id).some(id => S.filter.has(id));
  }

  // ---------- render ----------
  function renderAll() {
    applyLayout();
    applyView();
    renderProjects();
    renderSyncState();
    renderTagbar();
    renderBoard();
  }

  function applyLayout() {
    const app = document.getElementById('app');
    app.classList.toggle('sb-hidden', !SMALL.matches && S.ui.sidebarHidden);
    if (!SMALL.matches) {
      app.classList.remove('sb-open');
      document.getElementById('sidebarScrim').hidden = true;
    }
  }

  function renderProjects() {
    const sel = document.getElementById('projectSelect');
    sel.replaceChildren();
    if (isWork()) {
      for (const p of S.pl.plans || []) sel.append(h('option', { value: p.id, selected: p.id === S.pl.planId }, p.title));
      return;
    }
    if (!S.data) return;
    const pid = currentProjectId();
    for (const p of S.data.projects) {
      sel.append(h('option', { value: p.id, selected: p.id === pid }, p.inbox ? 'Bandeja de entrada' : p.name));
    }
  }

  // Cabecera: cuándo se sincronizó la fuente de esta pantalla y, si alguna conexión necesita
  // atención (reconectar o error), un aviso que se puede pulsar
  const VIEJO_MS = 12 * 3600000; // aviso de copia vieja en la cabecera
  function renderSyncState() {
    const busy = S.syncing || S.odState === 'syncing' || S.plState === 'syncing' || S.ggState === 'syncing' || S.calState === 'syncing' || S.ntState === 'syncing';
    const v = S.ui.view;
    const ts = v === 'notas' ? S.nt.syncedAt : v === 'trabajo' ? S.pl.syncedAt : v === 'personal' || v === 'compra' ? (S.data && S.data.syncedAt) : v === 'contactos' ? S.gg.syncedAt : v === 'calendario' ? S.cal.syncedAt : S.od.syncedAt;
    document.getElementById('syncInfo').textContent = busy ? 'Sincronizando…' : ts ? 'Sincronizado ' + relTime(ts) : '';
    const warns = [];
    if (odConnected() && (S.odState === 'login' || S.odState === 'error')) warns.push(['OneDrive', S.odState, odConnect]);
    if (plConnected() && (S.plState === 'login' || S.plState === 'error')) warns.push(['Planner', S.plState, plConnect]);
    if (plConnected() && (ntEnUso() || v === 'notas') && S.plState !== 'login' && (S.ntState === 'login' || S.ntState === 'permiso')) warns.push(['Notas', 'login', () => ntConectar('sync')]);
    else if (plConnected() && ntEnUso() && S.ntState === 'error') warns.push(['Notas', 'error', () => ntSync({ manual: true })]);
    if (ggConnected() && (S.ggState === 'login' || (S.calPendiente && !ggTokenOk()))) warns.push(['Google', 'login', ggLogin]);
    else if (ggConnected() && S.ggState === 'error') warns.push(['Google', 'error', ggRefresh]);
    if (calReady() && S.calState === 'error') warns.push(['Calendario', 'error', openSettings]);
    // Copia vieja: en las pantallas de datos de OneDrive y en Trabajo, si hace más de 12 h que no se
    // sincroniza (o quedaron cambios sin subir), aviso en rojo; pulsándolo, sincroniza
    const sincronizar = () => document.getElementById('syncBtn').click();
    const desde = ts => { const r = relTime(ts); return r === 'nunca' ? 'nunca sincronizado' : 'sin sincronizar ' + (r === 'ayer' ? 'desde ayer' : 'desde ' + r); };
    if (!busy && (v === 'gastos' || v === 'consumos' || v === 'contactos') && odConnected() && S.odState === 'idle') {
      if (odPending() && !odProgramado) warns.push(['OneDrive', 'viejo', sincronizar, 'cambios sin subir']);
      else if (!S.od.syncedAt || Date.now() - S.od.syncedAt > VIEJO_MS) warns.push(['OneDrive', 'viejo', sincronizar, desde(S.od.syncedAt)]);
    }
    if (!busy && v === 'trabajo' && plConnected() && S.plState === 'idle' && (!S.pl.syncedAt || Date.now() - S.pl.syncedAt > VIEJO_MS)) warns.push(['Planner', 'viejo', sincronizar, desde(S.pl.syncedAt)]);
    const w = document.getElementById('syncWarn');
    w.hidden = !warns.length;
    w.replaceChildren(...warns.map(([name, st, fn, txt]) => h('button', { type: 'button', class: 'warn-pill', onclick: st === 'login' || st === 'viejo' || name === 'Notas' ? () => fn() : openSettings,
      title: st === 'viejo' ? 'Pulsa para sincronizar' : st === 'login' ? 'Pulsa para volver a conectar' : 'Revisa la conexión en Ajustes' },
      name + (st === 'viejo' ? ': ' + txt : st === 'login' ? ': reconectar' : ': error'))));
    const btn = document.getElementById('syncBtn');
    btn.disabled = busy;
    btn.classList.toggle('is-syncing', busy);
  }

  function renderTagbar() {
    const bar = document.getElementById('tagbar');
    bar.replaceChildren();
    bar.classList.toggle('filtering', S.filter.size > 0);
    const tags = tagList();
    bar.append(h('span', { class: 'tagbar-label' }, ICON.tag(),
      h('span', null, tags.length ? 'Arrastra a una tarea · pulsa para filtrar' : isWork() ? 'Este plan aún no tiene etiquetas' : 'Aún no tienes etiquetas')));

    for (const t of tags) {
      const pill = h('button', {
        type: 'button',
        class: 'tag-pill' + (S.filter.has(t.id) ? ' active' : ''),
        style: '--c:' + t.color,
        'aria-pressed': S.filter.has(t.id) ? 'true' : 'false'
      }, ICON.grip(), t.name);
      attachTagDrag(pill, t);
      bar.append(pill);
    }

    const end = h('div', { class: 'tagbar-end' });
    if (S.filter.size) {
      end.append(h('button', { type: 'button', class: 'btn subtle small', onclick: () => { S.filter.clear(); renderTagbar(); renderBoard(); } }, 'Quitar filtro'));
    }
    end.append(h('button', { type: 'button', class: 'btn subtle small', onclick: isWork() ? openPlLabels : openTagManager },
      tags.length ? 'Gestionar' : 'Crear etiquetas'));
    bar.append(end);
  }

  function renderBoard() {
    const board = document.getElementById('board');
    S.sortables.forEach(s => s.destroy());
    S.sortables = [];
    board.replaceChildren();
    if (isWork() && !plConnected()) {
      board.append(h('div', { class: 'board-empty' },
        h('p', null, 'Conecta tu cuenta del trabajo para ver aquí tus tareas de Planner.'),
        h('button', { type: 'button', class: 'btn primary small', onclick: S.od.clientId ? plConnect : openSettings }, S.od.clientId ? 'Conectar con Planner' : 'Ir a Ajustes')));
      return;
    }
    if (!boardReady()) return;

    for (const col of columns()) {
      const visible = col.items.filter(isVisible);
      const list = h('div', { class: 'col-list', dataset: { sectionKey: col.key } }, visible.map(renderCard));
      const column = h('section', { class: 'column', 'aria-label': col.name },
        h('div', { class: 'col-head' },
          h('h2', { title: col.name }, col.name),
          h('span', { class: 'count' }, String(S.filter.size ? visible.length : col.items.length))),
        list,
        !visible.length ? h('p', { class: 'col-empty' }, S.filter.size ? 'Nada con este filtro' : 'Sin tareas') : null,
        h('button', { type: 'button', class: 'col-add', onclick: () => openNew(col.key, false) }, ICON.plus(), 'Añadir tarea')
      );
      board.append(column);

      S.sortables.push(Sortable.create(list, {
        group: 'tasks',
        sort: isWork(), // en Personal el orden es por fecha: arrastrar solo cambia de columna
        animation: 160,
        forceFallback: true,
        fallbackClass: 'card-drag',
        fallbackTolerance: 4,
        delayOnTouchOnly: true,
        delay: 180,
        filter: '.check, .pending',
        preventOnFilter: false,
        ghostClass: 'card-ghost',
        chosenClass: 'card-chosen',
        onEnd: onCardDrop
      }));
    }
  }

  function renderCard(item) {
    const tags = assigned(item.id).map(tagById);
    const pending = item.id.startsWith('tmp-');
    const work = isWork();
    const hasNotes = work ? item.hasDescription : (S.data.notes || []).some(n => n.item_id === item.id);

    const title = work ? item.title : cleanTitle(item.content);
    const notesLabel = work ? 'Tiene notas' : 'Tiene comentarios';
    const prio = work ? PL_PRIO[prioDe(item.id)] : null;
    return h('div', {
      class: 'card' + (pending ? ' pending' : '') + (hasNotes ? ' has-notes' : '') + (prio ? ' prio' : ''),
      dataset: { taskId: item.id },
      style: '--strip:' + (prio ? prio.color : tags[0] ? tags[0].color : 'transparent') + (prio ? ';--prio:' + prio.color : '')
    },
      h('button', {
        type: 'button', class: 'check', 'aria-label': 'Completar tarea', disabled: pending,
        onclick: e => { e.stopPropagation(); completeTask(item.id); }
      }),
      h('button', {
        type: 'button', class: 'card-title', title,
        onclick: () => { if (!pending) openEdit(item.id); }
      }, title),
      hasNotes ? h('span', { class: 'card-notes' }, h('span', { title: notesLabel, 'aria-label': notesLabel }, ICON.comment())) : null,
      tags.length || prio ? h('span', { class: 'card-tags' },
        prio ? h('span', { class: 'mini-prio' }, prio.n) : null,
        tags.map(t => h('span', { class: 'mini-tag', style: '--c:' + t.color }, t.name))) : null
    );
  }

  // ---------- acciones sobre tareas ----------
  async function onCardDrop(evt) {
    if (isWork()) return plDrop(evt);
    const id = evt.item.dataset.taskId;
    const fromKey = evt.from.dataset.sectionKey;
    const toKey = evt.to.dataset.sectionKey;
    if (fromKey === toKey && evt.oldIndex === evt.newIndex) return;
    const item = S.data.items.find(i => i.id === id);
    if (!item) return;

    const commands = [];
    if (fromKey !== toKey) {
      const args = { id };
      if (toKey === 'none') args.project_id = currentProjectId();
      else args.section_id = toKey;
      commands.push({ type: 'item_move', uuid: uid(), args });
      item.section_id = toKey === 'none' ? null : toKey;
    }
    // Personal va por fecha de alta (la más reciente arriba): no se envía orden a Todoist
    saveCache();
    setTimeout(renderBoard, 0);
    if (!commands.length) return;
    try { await runCommands(commands); }
    catch (e) { await recover(e); }
  }

  async function completeTask(id) {
    if (isWork()) return plComplete(id);
    const idx = S.data.items.findIndex(i => i.id === id);
    if (idx < 0) return;
    const [item] = S.data.items.splice(idx, 1);
    saveCache();
    renderBoard();
    renderProjects();
    const undo = item.recurring ? null : { label: 'Deshacer', fn: () => undoComplete(item) };
    toast(item.recurring ? 'Tarea recurrente completada' : 'Tarea completada', 'ok', undo);
    try {
      await runCommands([{ type: 'item_close', uuid: uid(), args: { id } }]);
      if (item.recurring) await doSync({ silent: true });
    } catch (e) { await recover(e); }
  }

  async function undoComplete(item) {
    S.data.items.push(item);
    saveCache();
    renderBoard();
    renderProjects();
    try { await runCommands([{ type: 'item_uncomplete', uuid: uid(), args: { id: item.id } }]); }
    catch (e) { await recover(e); }
  }

  function assignTag(taskId, tagId) {
    if (!taskId || taskId.startsWith('tmp-')) return;
    if (isWork()) { const cur = assigned(taskId); if (!cur.includes(tagId)) plSetCats(taskId, cur.concat(tagId)); return; }
    const list = S.tags.assign[taskId] || [];
    if (list.includes(tagId)) return;
    S.tags.assign[taskId] = list.concat(tagId);
    saveTags();
    renderBoard();
  }

  // ---------- arrastrar etiquetas a tareas ----------
  function attachTagDrag(pill, tag) {
    pill.addEventListener('pointerdown', e => {
      if (e.button !== 0) return;
      const start = { x: e.clientX, y: e.clientY };
      let ghost = null;
      let target = null;
      let moved = false;
      try { pill.setPointerCapture(e.pointerId); } catch (_) { /* sin captura */ }

      const onMove = ev => {
        if (!moved) {
          if (Math.hypot(ev.clientX - start.x, ev.clientY - start.y) < 6) return;
          moved = true;
          ghost = pill.cloneNode(true);
          ghost.classList.add('tag-ghost');
          ghost.classList.remove('active');
          document.body.append(ghost);
          pill.classList.add('dragging');
          document.body.classList.add('tag-dragging');
        }
        ghost.style.transform = 'translate(' + (ev.clientX + 10) + 'px,' + (ev.clientY + 10) + 'px)';
        const under = document.elementFromPoint(ev.clientX, ev.clientY);
        const card = under ? under.closest('.card:not(.pending)') : null;
        if (card !== target) {
          if (target) target.classList.remove('drop-target');
          target = card;
          if (target) target.classList.add('drop-target');
        }
      };
      const finish = ev => {
        pill.removeEventListener('pointermove', onMove);
        pill.removeEventListener('pointerup', finish);
        pill.removeEventListener('pointercancel', finish);
        if (ghost) ghost.remove();
        pill.classList.remove('dragging');
        document.body.classList.remove('tag-dragging');
        if (target) target.classList.remove('drop-target');
        if (ev.type === 'pointercancel') return;
        if (!moved) {
          if (S.filter.has(tag.id)) S.filter.delete(tag.id); else S.filter.add(tag.id);
          renderTagbar();
          renderBoard();
          return;
        }
        if (target) assignTag(target.dataset.taskId, tag.id);
      };
      pill.addEventListener('pointermove', onMove);
      pill.addEventListener('pointerup', finish);
      pill.addEventListener('pointercancel', finish);
    });
    // El teclado (Enter/Espacio) filtra
    pill.addEventListener('keydown', e => {
      if (e.key === 'Enter' || e.key === ' ') {
        e.preventDefault();
        if (S.filter.has(tag.id)) S.filter.delete(tag.id); else S.filter.add(tag.id);
        renderTagbar();
        renderBoard();
      }
    });
  }

  // ---------- panel de tarea (nueva / editar) ----------
  function openNew(sectionKey, fromHeader) {
    if (!boardReady()) return;
    S.editing = { mode: 'new', sectionKey, fromHeader, name: '', tagIds: [], work: isWork(), prio: 0 };
    renderDrawer();
  }

  function openEdit(taskId) {
    const item = isWork() ? plTask(taskId) : S.data.items.find(i => i.id === taskId);
    if (!item) return;
    const name = isWork() ? item.title : item.content;
    S.editing = { mode: 'edit', taskId, name, original: name, tagIds: assigned(taskId).slice(), work: isWork(), prio: isWork() ? prioDe(taskId) : 0 };
    renderDrawer();
  }

  function closeDrawer() {
    S.editing = null;
    document.getElementById('drawer').hidden = true;
    document.getElementById('drawerScrim').hidden = true;
  }

  function columnName(key) {
    const col = columns().find(c => c.key === key);
    return col ? col.name : 'Sin sección';
  }

  // Prioridad (solo Trabajo): Sin / P1 / P2 / P3
  function prioField(ed) {
    const box = h('div', { class: 'prio-seg', role: 'group', 'aria-label': 'Prioridad' });
    const pintar = () => box.replaceChildren(...[0, 1, 2, 3].map(n => h('button', {
      type: 'button', class: 'prio-op' + (ed.prio === n ? ' on' : ''), 'aria-pressed': ed.prio === n ? 'true' : 'false',
      style: n ? '--c:' + PL_PRIO[n].color : '',
      onclick: () => { ed.prio = n; pintar(); }
    }, n ? PL_PRIO[n].n : 'Sin')));
    pintar();
    return h('div', { class: 'field' }, h('span', { class: 'field-label' }, 'Prioridad'), box,
      h('p', { class: 'hint' }, 'Solo en Visir (no cambia nada en Planner). Colorea la tarjeta.'));
  }

  function renderDrawer() {
    const ed = S.editing;
    const drawer = document.getElementById('drawer');
    drawer.replaceChildren();
    if (!ed) return;

    const item = ed.mode === 'edit' ? (isWork() ? plTask(ed.taskId) : S.data.items.find(i => i.id === ed.taskId)) : null;
    const where = ed.mode === 'edit'
      ? 'en ' + columnName(isWork() ? item && item.bucketId : item && item.section_id ? item.section_id : 'none')
      : 'en ' + columnName(ed.sectionKey);

    const nameInput = h('input', {
      class: 'input', id: 'taskName', type: 'text', value: ed.name, maxlength: '500',
      placeholder: 'Nombre de la tarea', autocomplete: 'off'
    });
    nameInput.addEventListener('input', () => { ed.name = nameInput.value; });
    nameInput.addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); saveDrawer(); } });

    const chips = h('div', { class: 'chips' });
    const drawChips = () => {
      chips.replaceChildren();
      for (const t of tagList()) {
        const on = ed.tagIds.includes(t.id);
        chips.append(h('button', {
          type: 'button', class: 'chip' + (on ? ' on' : ''), style: '--c:' + t.color, 'aria-pressed': on ? 'true' : 'false',
          onclick: () => {
            ed.tagIds = on ? ed.tagIds.filter(x => x !== t.id) : ed.tagIds.concat(t.id);
            drawChips();
          }
        }, h('span', { class: 'dot' }), t.name));
      }
    };
    drawChips();

    const commentsField = ed.mode === 'edit' && !ed.taskId.startsWith('tmp-') ? (isWork() ? plNotesSection(ed) : commentsSection(ed.taskId)) : null;
    let columnField = null;
    if (ed.mode === 'new' && ed.fromHeader) {
      const sel = h('select', { class: 'select', id: 'taskColumn' },
        columns().map(c => h('option', { value: c.key, selected: c.key === ed.sectionKey }, c.name)));
      sel.addEventListener('change', () => { ed.sectionKey = sel.value; });
      columnField = h('div', { class: 'field' }, h('label', { class: 'field-label', for: 'taskColumn' }, 'Columna'), sel);
    }

    // drawer.append no ignora null (lo pinta como texto), así que se filtran los huecos
    drawer.append(...[
      h('div', { class: 'drawer-head' },
        h('div', null,
          h('h2', null, ed.mode === 'new' ? 'Nueva tarea' : 'Editar tarea'),
          ed.fromHeader ? null : h('p', null, where)),
        h('button', { type: 'button', class: 'icon-btn', 'aria-label': 'Cerrar', onclick: closeDrawer }, ICON.close())),
      h('div', { class: 'field' }, h('label', { class: 'field-label', for: 'taskName' }, 'Nombre'), nameInput),
      columnField,
      isWork() ? prioField(ed) : null,
      h('div', { class: 'field' },
        h('span', { class: 'field-label' }, 'Etiquetas'),
        tagList().length ? chips : h('p', { class: 'hint' }, isWork() ? 'Este plan aún no tiene etiquetas.' : 'Todavía no has creado etiquetas.'),
        tagList().length
          ? h('p', { class: 'hint' }, 'Pulsa una etiqueta para asignarla o quitarla.')
          : h('div', null, h('button', { type: 'button', class: 'btn ghost small', onclick: isWork() ? openPlLabels : openTagManager }, 'Crear etiquetas'))),
      commentsField,
      h('div', { class: 'drawer-foot' },
        ed.mode === 'edit'
          ? h('button', { type: 'button', class: 'btn ghost small', onclick: () => { const id = ed.taskId; closeDrawer(); completeTask(id); } }, 'Completar')
          : null,
        h('span', { class: 'spacer' }),
        h('button', { type: 'button', class: 'btn subtle small', onclick: closeDrawer }, 'Cancelar'),
        h('button', { type: 'button', class: 'btn primary small', onclick: saveDrawer }, ed.mode === 'new' ? 'Crear tarea' : 'Guardar'))
    ].filter(Boolean));

    drawer.hidden = false;
    document.getElementById('drawerScrim').hidden = false;
    setTimeout(() => nameInput.focus(), 50);
  }

  // ---------- comentarios (se guardan en Todoist al momento, aparte del botón Guardar) ----------
  function notesOf(taskId) {
    return (S.data.notes || []).filter(n => n.item_id === taskId)
      .sort((a, b) => String(a.posted_at || '').localeCompare(String(b.posted_at || '')));
  }

  function noteDate(iso) {
    const d = new Date(iso);
    if (!iso || isNaN(d)) return '';
    const opts = { day: 'numeric', month: 'short', hour: '2-digit', minute: '2-digit' };
    if (d.getFullYear() !== new Date().getFullYear()) opts.year = 'numeric';
    return d.toLocaleString('es-ES', opts);
  }

  function commentsSection(taskId) {
    const box = h('div', { class: 'field' });
    let editingId = null;
    // Pinta el cambio optimista al momento y otra vez cuando responde Todoist
    const run = p => { draw(); renderBoard(); p.then(() => { draw(); renderBoard(); }); };

    // Atajos en los cuadros de texto: Ctrl/Cmd+Intro guarda, Escape cancela sin cerrar el panel
    const keys = (area, onSave, onCancel) => area.addEventListener('keydown', e => {
      if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) { e.preventDefault(); onSave(); }
      else if (e.key === 'Escape' && onCancel) { e.stopPropagation(); onCancel(); }
    });

    const draw = () => {
      if (!box.isConnected && box.childElementCount) return;
      const notes = notesOf(taskId);
      const list = h('div', { class: 'notes' });
      let focusArea = null;
      for (const n of notes) {
        const pending = n.id.startsWith('tmp-');
        if (n.id === editingId) {
          const area = h('textarea', { class: 'input textarea', rows: '3', 'aria-label': 'Editar comentario' });
          area.value = n.content;
          const save = () => run(updateNote(n, area.value));
          const cancel = () => { editingId = null; draw(); };
          keys(area, () => { editingId = null; save(); }, cancel);
          list.append(h('div', { class: 'note' }, area,
            h('div', { class: 'note-actions' },
              h('button', { type: 'button', class: 'btn subtle small', onclick: cancel }, 'Cancelar'),
              h('button', { type: 'button', class: 'btn primary small', onclick: () => { editingId = null; save(); } }, 'Guardar'))));
          focusArea = area;
          continue;
        }
        list.append(h('div', { class: 'note' + (pending ? ' pending' : '') },
          h('div', { class: 'note-meta' },
            h('span', null, pending ? 'Enviando…' : noteDate(n.posted_at)),
            pending ? null : h('span', { class: 'note-tools' },
              h('button', { type: 'button', class: 'icon-btn mini', 'aria-label': 'Editar comentario', onclick: () => { editingId = n.id; draw(); } }, ICON.edit()),
              h('button', { type: 'button', class: 'icon-btn mini', 'aria-label': 'Borrar comentario', onclick: () => run(deleteNote(n)) }, ICON.trash()))),
          n.content ? h('div', { class: 'note-text' }, n.content) : null,
          n.file ? h('a', { class: 'note-file', href: n.file.url, target: '_blank', rel: 'noopener noreferrer' }, n.file.name) : null));
      }

      const area = h('textarea', { class: 'input textarea', rows: '2', placeholder: 'Escribe un comentario', 'aria-label': 'Nuevo comentario' });
      const add = () => {
        const text = area.value.trim();
        if (!text) { area.focus(); return; }
        run(addNote(taskId, text));
      };
      keys(area, add, null);

      box.replaceChildren(...[
        h('span', { class: 'field-label' }, 'Comentarios'),
        notes.length ? list : null,
        area,
        h('div', { class: 'note-actions' },
          h('span', { class: 'hint' }, 'Se guardan en Todoist al momento.'),
          h('button', { type: 'button', class: 'btn ghost small', onclick: add }, 'Comentar'))
      ].filter(Boolean));
      if (focusArea) {
        focusArea.focus();
        focusArea.setSelectionRange(focusArea.value.length, focusArea.value.length);
      }
    };
    draw();
    return box;
  }

  async function addNote(taskId, content) {
    const tempId = 'tmp-' + uid();
    const note = { id: tempId, item_id: taskId, content, posted_at: new Date().toISOString(), file: null };
    S.data.notes = (S.data.notes || []).concat(note);
    try {
      const map = await runCommands([{ type: 'note_add', temp_id: tempId, uuid: uid(), args: { item_id: taskId, content } }]);
      const realId = map[tempId];
      if (!realId) throw new ApiError('command', 'Todoist no devolvió el identificador del comentario.');
      note.id = realId;
      saveCache();
    } catch (e) {
      S.data.notes = S.data.notes.filter(n => n.id !== tempId);
      await recover(e);
    }
  }

  async function updateNote(note, value) {
    const content = value.trim();
    if (!content || content === note.content) return;
    note.content = content;
    saveCache();
    try { await runCommands([{ type: 'note_update', uuid: uid(), args: { id: note.id, content } }]); }
    catch (e) { await recover(e); }
  }

  async function deleteNote(note) {
    if (!confirm('¿Borrar este comentario? También se borrará en Todoist.')) return;
    S.data.notes = S.data.notes.filter(n => n.id !== note.id);
    saveCache();
    try { await runCommands([{ type: 'note_delete', uuid: uid(), args: { id: note.id } }]); }
    catch (e) { await recover(e); }
  }

  async function saveDrawer() {
    const ed = S.editing;
    if (!ed) return;
    const name = ed.name.trim();
    if (!name) {
      toast('Escribe un nombre para la tarea.', 'error');
      return;
    }
    const tagIds = ed.tagIds.filter(id => tagById(id));
    closeDrawer();
    if (ed.work) return plSaveDrawer(ed, name, tagIds);

    if (ed.mode === 'edit') {
      const item = S.data.items.find(i => i.id === ed.taskId);
      if (!item) return;
      S.tags.assign[ed.taskId] = tagIds;
      saveTags();
      const renamed = name !== ed.original.trim();
      if (renamed) { item.content = name; saveCache(); }
      renderBoard();
      if (renamed) {
        try { await runCommands([{ type: 'item_update', uuid: uid(), args: { id: item.id, content: name } }]); }
        catch (e) { await recover(e); }
      }
      return;
    }

    // Nueva tarea
    const pid = currentProjectId();
    const tempId = 'tmp-' + uid();
    const sectionId = ed.sectionKey === 'none' ? null : ed.sectionKey;
    // Las tareas nuevas van arriba del todo de su sección (decisión del usuario)
    const siblings = S.data.items.filter(i => i.project_id === pid && (i.section_id || null) === sectionId && !i.parent_id).sort((a, b) => a.child_order - b.child_order);
    const item = { id: tempId, content: name, project_id: pid, section_id: sectionId, parent_id: null, child_order: 1, added_at: new Date().toISOString(), recurring: false, due: null };
    siblings.forEach((i, k) => { i.child_order = k + 2; });
    S.data.items.push(item);
    S.tags.assign[tempId] = tagIds;
    renderBoard();
    renderProjects();

    const args = { content: name, project_id: pid };
    if (sectionId) args.section_id = sectionId;
    try {
      // En el mismo envío: crear y ponerla la primera (el temp_id vale para el reorder)
      const orden = [{ id: tempId, child_order: 1 }].concat(siblings.filter(i => !String(i.id).startsWith('tmp-')).map(i => ({ id: i.id, child_order: i.child_order })));
      const map = await runCommands([{ type: 'item_add', temp_id: tempId, uuid: uid(), args }, { type: 'item_reorder', uuid: uid(), args: { items: orden } }]);
      const realId = map[tempId];
      if (!realId) throw new ApiError('command', 'Todoist no devolvió el identificador de la tarea.');
      item.id = realId;
      S.tags.assign[realId] = S.tags.assign[tempId] || [];
      delete S.tags.assign[tempId];
      saveTags();
      saveCache();
      renderBoard();
    } catch (e) {
      S.data.items = S.data.items.filter(i => i.id !== tempId);
      delete S.tags.assign[tempId];
      saveTags();
      await recover(e);
    }
  }

  // ---------- modales ----------
  function openModal(title, body, opts = {}) {
    const root = document.getElementById('modalRoot');
    const close = () => {
      wrap.remove();
      document.removeEventListener('keydown', onKey);
      if (opts.onClose) opts.onClose();
    };
    const onKey = e => { if (e.key === 'Escape' && !opts.locked) close(); };
    const modal = h('div', { class: 'modal', role: 'dialog', 'aria-modal': 'true', 'aria-label': title },
      h('div', { class: 'modal-head' },
        h('h2', null, title),
        opts.locked ? null : h('button', { type: 'button', class: 'icon-btn', 'aria-label': 'Cerrar', onclick: close }, ICON.close())),
      body);
    const wrap = h('div', { class: 'modal-wrap' }, modal);
    wrap.addEventListener('mousedown', e => { if (e.target === wrap && !opts.locked) close(); });
    document.addEventListener('keydown', onKey);
    root.append(wrap);
    return close;
  }

  // Conectar Todoist
  function openSetup(errorMsg) {
    document.getElementById('modalRoot').replaceChildren();
    const input = h('input', { class: 'input', id: 'tokenInput', type: 'password', placeholder: 'Pega aquí tu token de Todoist', autocomplete: 'off' });
    const error = h('p', { class: 'error', role: 'alert' }, errorMsg || '');
    error.hidden = !errorMsg;
    const btn = h('button', { type: 'button', class: 'btn primary' }, 'Conectar');
    const hasToken = !!S.token;

    const body = h('div', { style: 'display:flex;flex-direction:column;gap:16px' },
      h('p', null, 'Para leer y actualizar tus tareas, la app necesita tu token personal de Todoist.'),
      h('ol', { class: 'steps' },
        h('li', null, 'Abre Todoist en el navegador.'),
        h('li', null, 'Ve a Ajustes → Integraciones → Desarrollador.'),
        h('li', null, 'Copia el token de API y pégalo aquí.')),
      h('div', { class: 'field' }, h('label', { class: 'field-label', for: 'tokenInput' }, 'Token de API'), input),
      error,
      h('p', { class: 'muted' }, 'El token se guarda solo en este navegador. Tendrás que pegarlo una vez en cada dispositivo.'),
      h('div', { class: 'row-actions' }, btn));

    const close = openModal('Conecta tu Todoist', body, { locked: !hasToken });

    const connect = async () => {
      const token = input.value.trim();
      if (!token) { error.textContent = 'Pega el token primero.'; error.hidden = false; return; }
      btn.disabled = true;
      btn.textContent = 'Conectando…';
      try {
        const data = await fetchAll(token);
        S.token = token;
        store.set(KEYS.token, token);
        audit('todoist', 'conexion', 'Todoist conectado (token nuevo)');
        S.data = data;
        saveCache();
        close();
        renderAll();
        toast('Todoist conectado');
      } catch (e) {
        error.textContent = e.message;
        error.hidden = false;
        btn.disabled = false;
        btn.textContent = 'Conectar';
      }
    };
    btn.addEventListener('click', connect);
    input.addEventListener('keydown', e => { if (e.key === 'Enter') connect(); });
    setTimeout(() => input.focus(), 50);
  }

  // Gestor de etiquetas
  function openTagManager() {
    if (S.editing) closeDrawer();
    const body = h('div', { style: 'display:flex;flex-direction:column;gap:14px' });
    let openPaletteId = null;
    let confirmId = null;
    let confirmTimer = null;
    let listSortable = null;

    const changed = () => { saveTags(); renderTagbar(); renderBoard(); };

    const palette = (current, onPick) => {
      const box = h('div', { class: 'palette' });
      for (const c of PALETTE) {
        box.append(h('button', {
          type: 'button', class: c.toLowerCase() === current.toLowerCase() ? 'sel' : '', style: '--c:' + c,
          'aria-label': 'Color ' + c, onclick: () => onPick(c)
        }));
      }
      const custom = h('input', { type: 'color', value: current, 'aria-label': 'Color personalizado' });
      custom.addEventListener('change', () => { if (isHex(custom.value)) onPick(custom.value); });
      box.append(h('label', null, 'Otro', custom));
      return box;
    };

    const draw = () => {
      body.replaceChildren();
      const list = h('div', { class: 'tm-list' });

      for (const t of S.tags.list) {
        const name = h('input', { class: 'input tm-name', type: 'text', value: t.name, maxlength: '40', 'aria-label': 'Nombre de la etiqueta' });
        name.addEventListener('change', () => {
          const v = name.value.trim();
          if (!v) { name.value = t.name; return; }
          t.name = v;
          changed();
        });
        const uses = tagUsage(t.id);
        const isConfirm = confirmId === t.id;
        const del = h('button', {
          type: 'button', class: 'icon-btn tm-del' + (isConfirm ? ' confirm' : ''),
          'aria-label': 'Borrar etiqueta',
          onclick: () => {
            if (uses > 0 && !isConfirm) {
              confirmId = t.id;
              clearTimeout(confirmTimer);
              confirmTimer = setTimeout(() => { confirmId = null; draw(); }, 4000);
              draw();
              return;
            }
            S.tags.list = S.tags.list.filter(x => x.id !== t.id);
            for (const k of Object.keys(S.tags.assign)) S.tags.assign[k] = S.tags.assign[k].filter(id => id !== t.id);
            S.filter.delete(t.id);
            confirmId = null;
            changed();
            draw();
          }
        }, isConfirm ? 'Borrar (en ' + uses + (uses === 1 ? ' tarea)' : ' tareas)') : ICON.trash());

        const row = h('div', { class: 'tm-row', dataset: { id: t.id } },
          h('div', { class: 'tm-main' },
            h('span', { class: 'tm-handle', 'aria-hidden': 'true' }, ICON.grip()),
            h('button', {
              type: 'button', class: 'swatch', style: '--c:' + t.color, 'aria-label': 'Cambiar color',
              onclick: () => { openPaletteId = openPaletteId === t.id ? null : t.id; draw(); }
            }),
            name, del),
          openPaletteId === t.id ? palette(t.color, c => { t.color = c; openPaletteId = null; changed(); draw(); }) : null);
        list.append(row);
      }
      if (!S.tags.list.length) list.append(h('p', { class: 'muted' }, 'Crea tu primera etiqueta: por ejemplo "Llamar", "Comprar" o "Casa".'));

      // Nueva etiqueta
      const used = S.tags.list.map(t => t.color.toLowerCase());
      let newColor = PALETTE.find(c => !used.includes(c.toLowerCase())) || PALETTE[0];
      let showNewPalette = false;
      const newName = h('input', { class: 'input tm-name', type: 'text', maxlength: '40', placeholder: 'Nueva etiqueta', 'aria-label': 'Nombre de la nueva etiqueta' });
      const newSwatch = h('button', { type: 'button', class: 'swatch', style: '--c:' + newColor, 'aria-label': 'Color de la nueva etiqueta' });
      const newPaletteSlot = h('div');
      newSwatch.addEventListener('click', () => {
        showNewPalette = !showNewPalette;
        newPaletteSlot.replaceChildren(showNewPalette ? palette(newColor, c => {
          newColor = c;
          newSwatch.style.setProperty('--c', c);
          showNewPalette = false;
          newPaletteSlot.replaceChildren();
        }) : '');
      });
      const add = () => {
        const v = newName.value.trim();
        if (!v) { newName.focus(); return; }
        S.tags.list.push({ id: 't-' + uid(), name: v, color: newColor });
        changed();
        draw();
        const again = body.querySelector('input[placeholder="Nueva etiqueta"]');
        if (again) again.focus();
      };
      newName.addEventListener('keydown', e => { if (e.key === 'Enter') add(); });

      body.append(
        list,
        h('div', { class: 'tm-row' },
          h('div', { class: 'tm-new' }, newSwatch, newName,
            h('button', { type: 'button', class: 'btn primary small', onclick: add }, 'Añadir')),
          newPaletteSlot),
        h('p', { class: 'muted' }, 'Arrastra por el asa para cambiar el orden. Las etiquetas se guardan en este navegador y, si lo conectas, en OneDrive.'));

      if (listSortable) listSortable.destroy();
      listSortable = Sortable.create(list, {
        handle: '.tm-handle',
        animation: 150,
        forceFallback: true,
        onEnd: () => {
          const ids = [...list.querySelectorAll('.tm-row')].map(r => r.dataset.id);
          S.tags.list.sort((a, b) => ids.indexOf(a.id) - ids.indexOf(b.id));
          changed();
        }
      });
    };

    draw();
    openModal('Etiquetas', body, {
      onClose: () => {
        if (listSortable) listSortable.destroy();
        clearTimeout(confirmTimer);
        renderAll();
      }
    });
  }

  // Ajustes · OneDrive
  function odSection() {
    const box = h('div', { class: 'modal-section' });
    const GUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;

    const draw = () => {
      const intro = h('p', { class: 'muted' }, 'Guarda los datos de la app en tu OneDrive personal (en una carpeta propia de la app) y los sincroniza entre tus dispositivos.');
      if (!S.od.clientId) {
        const input = h('input', { class: 'input', type: 'text', placeholder: 'Id. de aplicación (cliente)', autocomplete: 'off', spellcheck: 'false', 'aria-label': 'Id. de aplicación (cliente)' });
        const saveId = () => {
          const v = input.value.trim();
          if (!GUID.test(v)) { toast('El Id. de aplicación tiene este formato: 1234abcd-12ab-34cd-56ef-1234567890ab', 'error'); input.focus(); return; }
          S.od.clientId = v;
          saveOd();
          loadMsal().then(draw).catch(e => toast(e.message, 'error'));
          draw();
        };
        input.addEventListener('keydown', e => { if (e.key === 'Enter') saveId(); });
        box.replaceChildren(h('h3', null, 'OneDrive'), intro,
          h('p', { class: 'muted' }, 'Pega el Id. de aplicación (cliente) del registro que creaste en Microsoft Entra.'),
          input,
          h('div', { class: 'row-actions' }, h('button', { type: 'button', class: 'btn ghost small', onclick: saveId }, 'Guardar')));
        return;
      }

      const changeId = h('button', {
        type: 'button', class: 'btn subtle small',
        onclick: async () => {
          if (!confirm('¿Cambiar el Id. de aplicación? Se desconectará OneDrive en este navegador.')) return;
          await odDisconnect();
          S.od.clientId = '';
          saveOd();
          msalApp = null; msalLoading = null;
          location.reload();
        }
      }, 'Cambiar Id. de aplicación');

      if (!odConnected()) {
        box.replaceChildren(h('h3', null, 'OneDrive'), intro,
          h('p', { class: 'muted' }, 'Al conectar, tus datos de este navegador se juntan con los que ya haya en OneDrive; no se pierde nada.'),
          h('div', { class: 'row-actions' },
            h('button', { type: 'button', class: 'btn primary small', onclick: () => { odConnect(); } }, 'Conectar con OneDrive'),
            changeId));
        return;
      }

      const estado = S.odState === 'syncing' ? 'Sincronizando…'
        : S.odState === 'login' ? 'La sesión ha caducado: pulsa Reconectar.'
        : S.odState === 'error' ? 'La última sincronización falló.'
        : odPending() ? 'Hay cambios sin subir.'
        : 'Última sincronización: ' + relTime(S.od.syncedAt) + '.';
      box.replaceChildren(h('h3', null, 'OneDrive'),
        h('p', { class: 'muted' }, 'Conectado como ', h('strong', null, S.od.account), '.'),
        h('p', { class: 'muted' }, estado),
        h('div', { class: 'row-actions' },
          S.odState === 'login'
            ? h('button', { type: 'button', class: 'btn primary small', onclick: () => { odConnect(); } }, 'Reconectar')
            : h('button', { type: 'button', class: 'btn ghost small', onclick: () => syncDatos({ notify: true }) }, 'Sincronizar ahora'),
          h('button', {
            type: 'button', class: 'btn subtle small',
            onclick: async () => {
              if (!confirm('¿Desconectar OneDrive en este navegador? Tus datos se quedan en OneDrive y en este navegador.')) return;
              await odDisconnect();
              draw();
            }
          }, 'Desconectar')));
    };
    draw();
    // Mientras Ajustes está abierto, refleja los cambios de estado (login, sincronización)
    const timer = setInterval(() => { if (!box.isConnected) clearInterval(timer); else if (!(box.contains(document.activeElement) && document.activeElement.tagName === 'INPUT')) draw(); }, 1000);
    return box;
  }

  // Ajustes · Planner (cuenta del trabajo, misma App Registration que OneDrive)
  function plSection() {
    const box = h('div', { class: 'modal-section' });
    const draw = () => {
      const intro = h('p', { class: 'muted' }, 'Tus tareas de Microsoft Planner en la pantalla Trabajo, con la cuenta del trabajo. Usa el mismo Id. de aplicación que OneDrive.');
      if (!S.od.clientId) {
        box.replaceChildren(h('h3', null, 'Trabajo (Planner)'), intro, h('p', { class: 'hint' }, 'Pon primero el Id. de aplicación en la sección OneDrive.'));
        return;
      }
      if (!plConnected()) {
        box.replaceChildren(h('h3', null, 'Trabajo (Planner)'), intro,
          h('div', { class: 'row-actions' }, h('button', { type: 'button', class: 'btn primary small', onclick: () => { plConnect(); } }, 'Conectar con Planner')));
        return;
      }
      const plan = (S.pl.plans || []).find(p => p.id === S.pl.planId);
      box.replaceChildren(h('h3', null, 'Trabajo (Planner)'),
        h('p', { class: 'muted' }, 'Conectado como ', h('strong', null, S.pl.account), '.'),
        h('p', { class: 'muted' }, (plan ? 'Plan: ' + plan.title + '. ' : '') + (S.plState === 'login' ? 'La sesión ha caducado: pulsa Reconectar.' : S.pl.syncedAt ? 'Última sincronización: ' + relTime(S.pl.syncedAt) + '.' : 'Sin sincronizar todavía.')),
        h('div', { class: 'row-actions' },
          S.plState === 'login'
            ? h('button', { type: 'button', class: 'btn primary small', onclick: () => { plConnect(); } }, 'Reconectar')
            : h('button', { type: 'button', class: 'btn ghost small', onclick: () => plSync({ notify: true }) }, 'Sincronizar ahora'),
          h('button', {
            type: 'button', class: 'btn subtle small',
            onclick: async () => {
              if (!confirm('¿Desconectar Planner en este navegador? En Planner no se borra nada.')) return;
              await plDisconnect();
              draw();
            }
          }, 'Desconectar')));
    };
    draw();
    const timer = setInterval(() => { if (!box.isConnected) clearInterval(timer); else if (!(box.contains(document.activeElement) && document.activeElement.tagName === 'INPUT')) draw(); }, 1000);
    return box;
  }

  // Ajustes · Google
  function ggSection() {
    const box = h('div', { class: 'modal-section' });
    const draw = () => {
      const intro = h('p', { class: 'muted' }, 'Tus contactos (con sus teléfonos, correos, cumpleaños, notas y categorías) y tu calendario de Google.');
      if (!S.gg.clientId) {
        const input = h('input', { class: 'input', type: 'text', placeholder: 'ID de cliente de Google', autocomplete: 'off', spellcheck: 'false', 'aria-label': 'ID de cliente de Google' });
        const saveId = () => {
          const v = input.value.trim();
          if (!/^[\w-]+\.apps\.googleusercontent\.com$/.test(v)) { toast('El ID de cliente termina en .apps.googleusercontent.com', 'error'); input.focus(); return; }
          S.gg.clientId = v;
          saveGg();
          draw();
        };
        input.addEventListener('keydown', e => { if (e.key === 'Enter') saveId(); });
        box.replaceChildren(h('h3', null, 'Google'), intro,
          h('p', { class: 'muted' }, 'Pega el ID de cliente que creaste en Google Cloud (tipo «Aplicación web»).'),
          input, h('div', { class: 'row-actions' }, h('button', { type: 'button', class: 'btn ghost small', onclick: saveId }, 'Guardar')));
        return;
      }
      const changeId = h('button', {
        type: 'button', class: 'btn subtle small',
        onclick: () => {
          if (!confirm('¿Cambiar el ID de cliente de Google? Se desconectará Google en este navegador.')) return;
          ggDisconnect();
          S.gg.clientId = '';
          saveGg();
          draw();
        }
      }, 'Cambiar ID de cliente');
      if (!ggConnected()) {
        box.replaceChildren(h('h3', null, 'Google'), intro,
          h('div', { class: 'row-actions' }, h('button', { type: 'button', class: 'btn primary small', onclick: ggLogin }, 'Conectar con Google'), changeId));
        return;
      }
      const n = Object.keys(S.datos.colecciones.contactos || {}).length;
      const cal = calCfg();
      const calLine = h('p', { class: 'muted' }, 'Calendario: ', cal ? h('strong', null, cal.nombre) : 'sin elegir', '. ',
        !S.gg.cal ? h('button', { type: 'button', class: 'btn subtle small inline', onclick: () => ggLogin(true) }, 'Dar permiso de Calendar')
          : h('button', { type: 'button', class: 'btn subtle small inline', onclick: openCalPicker }, cal ? 'Cambiar' : 'Elegir calendario'));
      box.replaceChildren(h('h3', null, 'Google'),
        h('p', { class: 'muted' }, 'Conectado como ', h('strong', null, S.gg.account), '.'),
        h('p', { class: 'muted' }, n + ' contactos · ' + (S.gg.syncedAt ? 'leídos ' + relTime(S.gg.syncedAt) : 'sin leer todavía') + '. El permiso de Google dura una hora; después, «Actualizar contactos» vuelve a pedirlo.'),
        calLine,
        h('div', { class: 'row-actions' },
          h('button', { type: 'button', class: 'btn ghost small', onclick: ggRefresh }, 'Actualizar contactos'),
          h('button', {
            type: 'button', class: 'btn subtle small',
            onclick: () => {
              if (!confirm('¿Desconectar Google en este navegador? Los contactos ya leídos se quedan en la app.')) return;
              ggDisconnect();
              draw();
            }
          }, 'Desconectar')));
    };
    draw();
    const timer = setInterval(() => { if (!box.isConnected) clearInterval(timer); else if (!(box.contains(document.activeElement) && document.activeElement.tagName === 'INPUT')) draw(); }, 1000);
    return box;
  }

  // Ajustes
  // Nombre de este dispositivo para la auditoría (se guarda solo en este navegador)
  function dispSection() {
    const inp = h('input', { class: 'input', type: 'text', maxlength: '40', placeholder: dispAuto(), 'aria-label': 'Nombre de este dispositivo', autocomplete: 'off' });
    inp.value = (store.get('mp.dispositivo', {}).nombre || '');
    const guardar = () => {
      const v = inp.value.trim(), antes = dispNombre();
      store.set('mp.dispositivo', { nombre: v });
      if (dispNombre() !== antes) audit('visir', 'conexion', 'Dispositivo renombrado: ' + antes + ' → ' + dispNombre());
      toast('Nombre del dispositivo guardado');
    };
    inp.addEventListener('keydown', e => { if (e.key === 'Enter') guardar(); });
    return h('div', { class: 'modal-section' },
      h('h3', null, 'Este dispositivo'),
      h('p', { class: 'muted' }, 'Nombre con el que sale en la Auditoría (p. ej. PC trabajo, PC casa, iPad). El navegador no deja leer el nombre del equipo; si lo dejas vacío se usa «' + dispAuto() + '».'),
      h('div', { class: 'row-edit two' }, inp, h('button', { type: 'button', class: 'btn ghost small', onclick: guardar }, 'Guardar')));
  }

  // ---- Heima: la parte privada, servida por el NAS de casa y embebida aquí ----
  // La dirección se guarda en el almacén (ajustes → heima), así vale en todos los dispositivos; nunca va en el código.
  // Antes de embeberla se llama a su /api/ping.php: si no responde, no estás en casa (o el NAS no está).
  const HEIMA_EJEMPLO = 'https://laki.local:8443/';
  const heimaUrl = () => { const u = ((S.datos.colecciones.ajustes || {}).heima || {}).url || ''; return /^https:\/\/[^\s]+$/.test(u) ? u.replace(/\/?$/, '/') : ''; };
  let heimaEstado = null; // { url, ok, ts }
  async function heimaPing(url) {
    const ctl = new AbortController();
    const t = setTimeout(() => ctl.abort(), 5000);
    try {
      const r = await fetch(url + 'api/ping.php', { cache: 'no-store', signal: ctl.signal });
      const j = await r.json();
      return !!(r.ok && j && j.app === 'heima');
    } catch (e) { return false; } finally { clearTimeout(t); }
  }
  function renderHeima(forzar) {
    const root = document.getElementById('viewHeima');
    const url = heimaUrl();
    const nota = (titulo, texto, botones) => { root.replaceChildren(h('section', { class: 'panel heima-nota' },
      h('h2', null, titulo), h('p', { class: 'muted' }, texto), h('div', { class: 'row-actions' }, ...botones))); pintarHeimaSecs(); };
    if (!url) return nota('Heima', 'Heima es tu parte privada, servida por el NAS de casa. Pon su dirección en Ajustes → Heima.', [h('button', { type: 'button', class: 'btn primary small', onclick: openSettings }, 'Ir a Ajustes')]);
    // Ya abierta con la misma dirección: no se recarga (Sincronizar y otros repintados no la tocan)
    const marco = root.querySelector('iframe.heima-marco');
    if (!forzar && marco && marco.dataset.url === url) return;
    if (!forzar && heimaEstado && heimaEstado.url === url && heimaEstado.ok === false && Date.now() - heimaEstado.ts < 15000) return;
    root.replaceChildren(h('section', { class: 'panel heima-nota' }, h('p', { class: 'muted' }, 'Buscando Heima en casa…')));
    pintarHeimaSecs();
    heimaPing(url).then(ok => {
      heimaEstado = { url, ok, ts: Date.now() };
      if (S.ui.view !== 'heima') return;
      if (!ok) return nota('Heima solo está disponible en casa', 'No responde ' + url.replace(/^https:\/\//, '').replace(/\/$/, '') + '. Comprueba que estás en la red de casa y que el NAS está encendido. Si es la primera vez en este aparato, ábrelo aparte una vez: el navegador puede pedir permiso para acceder a la red local o avisar del certificado.', [
        h('button', { type: 'button', class: 'btn primary small', onclick: () => renderHeima(true) }, 'Reintentar'),
        h('button', { type: 'button', class: 'btn ghost small', onclick: () => window.open(url, '_blank', 'noopener') }, ICON.ext(), 'Abrir aparte')]);
      // La sección elegida va en la dirección (#finanzas): así abre directamente en ella
      root.replaceChildren(h('iframe', { class: 'heima-marco', src: url + '#' + heimaSec(), title: 'Heima', dataset: { url }, referrerpolicy: 'no-referrer' }));
      pintarHeimaSecs();
    });
  }
  // Secciones de Heima (Red, Casa, Finanzas) en la cabecera de Visir, a la derecha del título (decisión del usuario):
  // al pulsarlas se avisa al marco con postMessage (solo al origen de Heima); Heima, embebida, esconde sus pestañas.
  const HEIMA_SECS = [
    ['red', 'Red', () => svg([{ d: 'M2 9a15 15 0 0 1 20 0' }, { d: 'M5.5 12.5a10 10 0 0 1 13 0' }, { d: 'M9 16a5 5 0 0 1 6 0' }, { d: 'M12 19.5h.01' }])],
    ['nas', 'NAS', () => svg([{ d: 'M5 3h14v18H5z' }, { d: 'M5 9h14M5 15h14' }, { d: 'M9 6h.01M9 12h.01M9 18h.01' }])],
    ['domotica', 'Domótica', () => svg([{ d: 'M3 11l9-7 9 7' }, { d: 'M5 10v10h14V10' }, { d: 'M10 20v-6h4v6' }])],
    ['finanzas', 'Finanzas', () => svg([{ d: 'M4 4v16h16' }, { d: 'M8 14l3.5-4 3 3L20 6.5' }])]];
  // «casa» (antes de partirla en NAS y Domótica) → NAS
  const heimaSec = () => { const s = S.ui.heimaSec === 'casa' ? 'nas' : S.ui.heimaSec; return HEIMA_SECS.some(x => x[0] === s) ? s : 'red'; };
  function pintarHeimaSecs() {
    const nav = document.getElementById('heimaSecs');
    const marco = document.querySelector('#viewHeima iframe.heima-marco');
    nav.hidden = S.ui.view !== 'heima' || !marco;
    if (nav.hidden) return;
    nav.replaceChildren(...HEIMA_SECS.map(([k, l, ic]) => h('button', {
      type: 'button', class: 'heima-sec' + (k === heimaSec() ? ' active' : ''), 'aria-pressed': k === heimaSec() ? 'true' : 'false', title: l,
      onclick: () => {
        S.ui.heimaSec = k; saveUi(); pintarHeimaSecs();
        try { marco.contentWindow.postMessage({ heima: 'seccion', s: k }, new URL(marco.dataset.url).origin); } catch (e) { /* marco aún sin cargar */ }
      }
    }, ic(), h('span', null, l))));
  }

  function heimaSection() {
    const inp = h('input', { class: 'input', type: 'url', placeholder: HEIMA_EJEMPLO, 'aria-label': 'Dirección de Heima', autocomplete: 'off', inputmode: 'url' });
    inp.value = heimaUrl();
    const guardar = () => {
      const v = inp.value.trim();
      if (v && !/^https:\/\/[^\s]+$/.test(v)) { toast('La dirección tiene que empezar por https://', 'error'); return; }
      S.datos.colecciones.ajustes = Object.assign({}, S.datos.colecciones.ajustes, { heima: { id: 'heima', url: v } });
      saveDatos();
      heimaEstado = null;
      toast(v ? 'Dirección de Heima guardada' : 'Heima sin dirección');
      if (S.ui.view === 'heima') renderHeima(true);
    };
    inp.addEventListener('keydown', e => { if (e.key === 'Enter') guardar(); });
    return h('div', { class: 'modal-section' },
      h('h3', null, 'Heima'),
      h('p', { class: 'muted' }, 'Dirección de Heima en el NAS de casa (con https y el nombre .local del NAS, p. ej. ' + HEIMA_EJEMPLO + '). Solo funciona estando en casa.'),
      h('div', { class: 'row-edit two' }, inp, h('button', { type: 'button', class: 'btn ghost small', onclick: guardar }, 'Guardar')));
  }

  function openSettings() {
    const fileInput = h('input', { type: 'file', accept: 'application/json,.json', hidden: true });
    fileInput.addEventListener('change', async () => {
      const file = fileInput.files && fileInput.files[0];
      if (!file) return;
      try {
        const parsed = JSON.parse(await file.text());
        if (parsed && parsed.datos) {
          // Copia del almacén: se sustituyen solo las colecciones que trae el fichero
          const doc = normalizeDoc(parsed.datos);
          if (doc.schema > SCHEMA) throw new Error('versión');
          const names = Object.keys(doc.colecciones);
          if (!names.length) throw new Error('vacío');
          const resumen = names.map(n => n + ' (' + Object.keys(doc.colecciones[n]).length + ')').join(', ');
          if (!confirm('Se sustituirán estos datos por los del fichero: ' + resumen + '. El resto no se toca. ¿Continuar?')) return;
          const merged = normalizeDoc(S.datos);
          for (const n of names) merged.colecciones[n] = doc.colecciones[n];
          applyDatos(merged);
          audit('visir', 'cambio', 'Datos importados de un fichero', { detalle: names.map(n => n + ': ' + plural(Object.keys(doc.colecciones[n]).length, 'registro')) });
          saveDatos();
        } else {
          // Formato antiguo: solo etiquetas
          const tags = normalizeTags(parsed && parsed.tags ? parsed.tags : parsed);
          if (!tags.list.length) throw new Error('vacío');
          if (!confirm('Se sustituirán tus etiquetas actuales por las del fichero (' + tags.list.length + ' etiquetas). ¿Continuar?')) return;
          S.tags = tags;
          saveTags();
        }
        renderAll();
        toast('Datos importados');
      } catch (e) {
        toast('El fichero no tiene un formato válido.', 'error');
      } finally {
        fileInput.value = '';
      }
    });

    const exportData = () => {
      const blob = new Blob([JSON.stringify({ app: 'mi-panel', version: 2, exportedAt: new Date().toISOString(), datos: S.datos }, null, 2)], { type: 'application/json' });
      const url = URL.createObjectURL(blob);
      const a = h('a', { href: url, download: 'visir-datos.json' });
      document.body.append(a);
      a.click();
      a.remove();
      setTimeout(() => URL.revokeObjectURL(url), 1000);
    };

    const masked = S.token ? '••••••••' + S.token.slice(-4) : 'sin conectar';
    let close = null;
    const body = h('div', { style: 'display:flex;flex-direction:column;gap:16px' },
      h('div', { class: 'modal-section', style: 'border-top:none;padding-top:0' },
        h('h3', null, 'Todoist'),
        h('p', { class: 'muted' }, 'Token: ' + masked),
        h('div', { class: 'row-actions' },
          h('button', { type: 'button', class: 'btn ghost small', onclick: () => { close(); openSetup(); } }, 'Cambiar token'))),
      h('div', { class: 'modal-section' },
        h('h3', null, 'Etiquetas de tareas'),
        h('p', { class: 'muted' }, 'Crea, renombra, ordena y elige el color de las etiquetas que arrastras a las tareas.'),
        h('div', { class: 'row-actions' }, h('button', { type: 'button', class: 'btn ghost small', onclick: () => { close(); openTagManager(); } }, 'Gestionar etiquetas'))),
      odSection(),
      plSection(),
      ggSection(),
      heimaSection(),
      dispSection(),
      h('div', { class: 'modal-section' },
        h('h3', null, 'Copia de seguridad'),
        h('p', { class: 'muted' }, 'Exporta todos los datos de la app en un fichero, o importa una copia. Al importar se sustituye solo lo que trae el fichero (por ejemplo, gastos y pagos); lo demás no se toca.'),
        h('div', { class: 'row-actions' },
          h('button', { type: 'button', class: 'btn ghost small', onclick: exportData }, 'Exportar'),
          h('button', { type: 'button', class: 'btn ghost small', onclick: () => fileInput.click() }, 'Importar'),
          fileInput)),
      h('div', { class: 'modal-section' },
        h('h3', null, 'Este navegador'),
        h('p', { class: 'muted' }, 'Borra de este navegador el token, los datos de la app, la sesión de OneDrive y la copia local de tareas. En Todoist y OneDrive no se borra nada.'),
        h('div', { class: 'row-actions' },
          h('button', {
            type: 'button', class: 'btn danger small',
            onclick: () => {
              const aviso = odConnected() && !odPending()
                ? '¿Borrar todos los datos de la app en este navegador? Tus datos siguen en OneDrive.'
                : '¿Borrar todos los datos de la app en este navegador? Exporta antes una copia si quieres conservarlos.';
              if (!confirm(aviso)) return;
              if (S.gg.token) ggDisconnect();
              Object.values(KEYS).concat(LEGACY_TAGS_KEY).forEach(k => localStorage.removeItem(k));
              Object.keys(localStorage).filter(k => k.startsWith('msal.')).forEach(k => localStorage.removeItem(k));
              location.reload();
            }
          }, 'Borrar datos de este navegador'))));
    close = openModal('Ajustes', body);
  }

  // ---------- pantallas ----------
  // Pantallas propias: sección en index.html (#view<Nombre>), función que la pinta y acción del botón principal
  const VIEWS = {
    personal: { title: 'Personal', add: 'Añadir tarea', board: 'Todoist' },
    trabajo: { title: 'Trabajo', add: 'Añadir tarea', board: 'Planner' },
    notas: { title: 'Notas', eyebrow: 'Reuniones', add: 'Nueva nota', el: 'viewNotas', render: () => renderNotas(), onAdd: () => ntNueva() },
    compra: { title: 'Compra', eyebrow: 'Lista de la compra', add: 'Añadir', el: 'viewCompra', render: () => renderCompra(), onAdd: () => { const i = document.getElementById('compraInput'); if (i) i.focus(); } },
    calendario: { title: 'Calendario', eyebrow: () => calCfg() ? calCfg().nombre : 'Google Calendar', add: 'Nuevo evento', el: 'viewCalendario', render: () => renderCal(), onAdd: () => openCalEvent(null) },
    contactos: { title: 'Contactos', eyebrow: 'Agenda y cumples', add: () => ctTab() === 'agenda' ? 'Nuevo contacto' : 'Elegir contactos', el: 'viewContactos', render: () => renderCumpledias(), onAdd: () => ctTab() === 'agenda' ? openEditContacto(null) : openCdPicker() },
    gastos: { title: 'Gastos', eyebrow: 'Pagos recurrentes', add: 'Nuevo gasto', el: 'viewGastos', render: () => renderGastos(), onAdd: () => openGasto(null) },
    consumos: { title: 'Consumos', eyebrow: 'Luz, gas, agua y coche', add: () => cTipo === 'coche' ? 'Repostar' : 'Subir facturas', el: 'viewConsumos', render: () => renderConsumos(), onAdd: () => cTipo === 'coche' ? openRepostaje(null) : pickFacturas() },
    heima: { title: 'Heima', eyebrow: 'En casa', add: 'Abrir aparte', addIcon: 'ext', el: 'viewHeima', render: () => renderHeima(), onAdd: () => { const u = heimaUrl(); if (u) window.open(u, '_blank', 'noopener'); else openSettings(); } },
    auditoria: { title: 'Auditoría', eyebrow: 'Historial de cambios', add: 'Exportar CSV', addIcon: 'file', el: 'viewAuditoria', render: () => renderAuditoria(), onAdd: () => exportarAuditoria() }
  };

  function applyView() {
    if (S.ui.view === 'cumpledias') S.ui.view = 'contactos'; // nombre anterior de la pantalla
    if (S.ui.view !== 'auditoria') audVigilar();
    if (!VIEWS[S.ui.view]) S.ui.view = 'personal';
    const v = S.ui.view, cfg = VIEWS[v], board = !!cfg.board;
    if (board) document.getElementById('eyebrowSrc').textContent = cfg.board;
    document.querySelectorAll('.nav-item[data-view]').forEach(a => {
      const on = a.dataset.view === v;
      a.classList.toggle('active', on);
      if (on) a.setAttribute('aria-current', 'page'); else a.removeAttribute('aria-current');
    });
    document.getElementById('viewTitle').textContent = cfg.title;
    document.getElementById('eyebrowTodoist').hidden = !board;
    const eb = document.getElementById('eyebrowOther');
    eb.hidden = board;
    eb.textContent = (typeof cfg.eyebrow === 'function' ? cfg.eyebrow() : cfg.eyebrow) || '';
    document.getElementById('addLabel').textContent = typeof cfg.add === 'function' ? cfg.add() : cfg.add;
    const addBtn = document.getElementById('addBtn');
    addBtn.querySelector('svg').replaceWith(ICON[cfg.addIcon || 'plus']());
    document.getElementById('tagbar').hidden = !board;
    document.getElementById('boardWrap').hidden = !board;
    for (const [k, c] of Object.entries(VIEWS)) if (c.el) document.getElementById(c.el).hidden = k !== v;
    if (cfg.render) cfg.render();
    pintarHeimaSecs();
  }

  function showView(v) {
    if (S.editing) closeDrawer();
    if (VIEWS[v] && VIEWS[v].board && v !== S.ui.view) S.filter.clear();
    S.ui.view = v;
    saveUi();
    if (SMALL.matches) toggleSidebar(false);
    if (VIEWS[v] && VIEWS[v].board) renderAll(); else applyView();
  }

  // ---------- pantalla Calendario (vista de mes) ----------
  let calMonth = null; // primer día del mes visible (ms UTC)
  let calSel = null;   // día elegido (AAAA-MM-DD)
  let calLoading = false;
  const DIAS_SEM = ['L', 'M', 'X', 'J', 'V', 'S', 'D'];
  const localYmd = d => d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0');

  function evColor(e) {
    const k = e.key || '';
    if (k.startsWith('cumple:')) return '#E68AC4';
    if (k.startsWith('dias:')) return '#F2B35B';
    if (k.startsWith('santo:')) return SANTO_COLOR;
    if (k.startsWith('festivo:')) return FESTIVO_COLOR;
    if (k.startsWith('senalado:')) return SENALADO_COLOR;
    if (k.startsWith('gasto:')) return '#F5D76E';
    // Tus eventos, en lima (decisión del usuario: con el color del calendario apenas se veían)
    return '#DBF266';
  }
  const evOrigin = e => (e.key || '').startsWith('cumple:') ? 'Cumpleaños' : (e.key || '').startsWith('dias:') ? 'Cumpledías' : (e.key || '').startsWith('santo:') ? 'Santo' : (e.key || '').startsWith('festivo:') ? 'Festivo' : (e.key || '').startsWith('senalado:') ? 'Día señalado' : (e.key || '').startsWith('gasto:') ? 'Gasto' : (e.key || '').startsWith('tarea:') ? 'Tarea' : '';
  // Día(s) de un evento: los de todo el día ocupan [inicio, fin); los de hora, su día local de inicio
  function evOnDay(e, ymd) {
    if (e.allDay) return e.start <= ymd && ymd < (e.end || addDays(e.start, 1));
    return localYmd(new Date(e.start)) === ymd;
  }
  const evTime = e => e.allDay ? 'Todo el día' : new Date(e.start).toLocaleTimeString('es-ES', { hour: '2-digit', minute: '2-digit' });

  function renderCal() {
    const root = document.getElementById('viewCalendario');
    root.dataset.day = String(todayUtc());
    const box = (msg, label, fn) => root.replaceChildren(h('section', { class: 'panel' }, h('p', { class: 'muted empty-note' }, msg),
      label ? h('div', { class: 'row-actions' }, h('button', { type: 'button', class: 'btn primary small', onclick: fn }, label)) : null));
    if (!ggConnected()) return box('Conecta tu cuenta de Google en Ajustes para ver aquí tu calendario.', 'Ir a Ajustes', openSettings);
    if (!S.gg.cal) return box('Falta el permiso de Google Calendar. Al pulsar, Google te pedirá aceptarlo (marca las casillas de Calendar).', 'Dar permiso', () => ggLogin(true));
    if (!calCfg()) return box('Elige en Ajustes el calendario que quieres usar.', 'Elegir calendario', openCalPicker);

    const today = ymdOf(todayUtc());
    if (calVista() === 'semana') return renderSemana(root, today);
    if (calVista() === 'lista') return renderLista(root, today);
    if (calMonth === null) { const t = new Date(todayUtc()); calMonth = Date.UTC(t.getUTCFullYear(), t.getUTCMonth(), 1); }
    const m = new Date(calMonth), Y = m.getUTCFullYear(), M = m.getUTCMonth();
    const first = ymdOf(calMonth), next = ymdOf(Date.UTC(Y, M + 1, 1));
    if (!calSel || calSel.slice(0, 7) !== first.slice(0, 7)) calSel = today.slice(0, 7) === first.slice(0, 7) ? today : first;

    // Mes fuera de lo ya leído: se lee si el permiso sigue vigente
    if ((!S.cal.from || first < S.cal.from || next > S.cal.to) && ggTokenOk() && !calLoading) {
      calLoading = true;
      calFetch(ymdOf(Date.UTC(Y, M - 1, 1)), ymdOf(Date.UTC(Y, M + 2, 1)))
        .catch(e => toast(e.message || 'No se pudo leer el calendario.', 'error'))
        .finally(() => { calLoading = false; if (S.ui.view === 'calendario') renderCal(); });
    }

    const nav = h('div', { class: 'cal-nav' },
      h('button', { type: 'button', class: 'icon-btn', 'aria-label': 'Mes anterior', onclick: () => { calMonth = Date.UTC(Y, M - 1, 1); renderCal(); } }, ICON.left()),
      h('h2', null, cap(new Date(calMonth).toLocaleDateString('es-ES', { month: 'long', year: 'numeric', timeZone: 'UTC' }))),
      h('button', { type: 'button', class: 'icon-btn', 'aria-label': 'Mes siguiente', onclick: () => { calMonth = Date.UTC(Y, M + 1, 1); renderCal(); } }, ICON.right()),
      h('button', { type: 'button', class: 'btn subtle small', onclick: () => { calMonth = null; calSel = null; renderCal(); } }, 'Hoy'),
      calVistaSeg(),
      h('button', { type: 'button', class: 'btn subtle small', onclick: () => openFestivos() }, 'Festivos'),
      botonBuscarCal(),
      calLoading ? h('span', { class: 'muted' }, 'Leyendo…') : null,
      calLeyenda());

    const grid = h('div', { class: 'cal-grid' }, DIAS_SEM.map(d => h('span', { class: 'cal-wd' }, d)));
    const offset = (m.getUTCDay() + 6) % 7; // lunes = 0
    const start = calMonth - offset * DAY;
    const weeks = Math.ceil((offset + new Date(Date.UTC(Y, M + 1, 0)).getUTCDate()) / 7);
    for (let i = 0; i < weeks * 7; i++) {
      const ymd = ymdOf(start + i * DAY);
      const evs = S.cal.events.filter(e => evOnDay(e, ymd));
      const cell = h('button', {
        type: 'button', class: 'cal-day' + (ymd.slice(0, 7) !== first.slice(0, 7) ? ' out' : '') + (ymd === today ? ' today' : '') + (ymd === calSel ? ' sel' : '') + (festivoDe(ymd) ? ' festivo' : ''),
        'aria-label': fmtDay(utcDay(ymd)) + (evs.length ? ', ' + evs.length + (evs.length === 1 ? ' evento' : ' eventos') : ''),
        onclick: () => { calSel = ymd; if (ymd.slice(0, 7) !== first.slice(0, 7)) calMonth = Date.UTC(+ymd.slice(0, 4), +ymd.slice(5, 7) - 1, 1); renderCal(); }
      },
        h('span', { class: 'cal-num' }, String(+ymd.slice(8))),
        h('span', { class: 'cal-evs' }, evs.slice(0, 3).map(e => h('span', { class: 'cal-ev', style: '--c:' + evColor(e) }, e.title)),
          evs.length > 3 ? h('span', { class: 'cal-more' }, '+' + (evs.length - 3)) : null),
        h('span', { class: 'cal-dots' }, evs.slice(0, 4).map(e => h('span', { class: 'cal-dot', style: '--c:' + evColor(e) }))));
      grid.append(cell);
    }

    const dayEvs = evsDelDia(calSel);
    const evInner = e => [h('span', { class: 'cat-dot', style: '--c:' + evColor(e) }),
      h('span', { class: 'ev-main' }, h('span', { class: 'ev-name' }, e.title), h('span', { class: 'ev-what' },
        [evTime(e), e.serie && !e.key ? 'se repite' : '', evOrigin(e) ? 'lo gestiona la app (' + evOrigin(e).toLowerCase() + ')' : ''].filter(Boolean).join(' · ')))];
    const list = h('div', { class: 'ev-list' }, dayEvs.map(e =>
      h('button', { type: 'button', class: 'ev cal-item cal-own', onclick: () => e.key ? openAppEvent(e) : openCalEvent(e) }, ...evInner(e))));
    if (!dayEvs.length) list.append(h('p', { class: 'muted empty-note' }, 'Sin eventos este día.'));

    root.replaceChildren(
      h('section', { class: 'panel' }, nav, grid),
      h('section', { class: 'panel' }, h('div', { class: 'panel-head' }, h('h2', null, cap(new Date(utcDay(calSel)).toLocaleDateString('es-ES', { weekday: 'long', day: 'numeric', month: 'long', timeZone: 'UTC' })))), list));
  }

  // Vista: mes o semana (recordada por dispositivo en mp.ui.calVista; por defecto semana en el móvil)
  const PHONE = window.matchMedia('(max-width: 700px)');
  const calVista = () => ['mes', 'semana', 'lista'].includes(S.ui.calVista) ? S.ui.calVista : PHONE.matches ? 'semana' : 'mes';
  const evsDelDia = ymd => S.cal.events.filter(e => evOnDay(e, ymd)).sort((a, b) => (a.allDay === b.allDay ? a.start.localeCompare(b.start) : a.allDay ? -1 : 1));
  const abrirEvento = e => e.key ? openAppEvent(e) : openCalEvent(e);
  function calVistaSeg() {
    const v = calVista();
    return h('div', { class: 'seg cal-vista', role: 'group', 'aria-label': 'Vista del calendario' },
      [['mes', 'Mes'], ['semana', 'Semana'], ['lista', 'Lista']].map(([k, l]) => h('button', {
        type: 'button', class: v === k ? 'on' : '', 'aria-pressed': v === k ? 'true' : 'false',
        onclick: () => {
          S.ui.calVista = k; saveUi();
          if (k === 'mes' && calSel) { const d = new Date(utcDay(calSel)); calMonth = Date.UTC(d.getUTCFullYear(), d.getUTCMonth(), 1); }
          renderCal();
        }
      }, l)));
  }
  const calLeyenda = () => h('div', { class: 'legend cal-legend' },
    h('span', { class: 'lg', style: '--c:#DBF266' }, 'Tus eventos'),
    h('span', { class: 'lg', style: '--c:#E68AC4' }, 'Cumpleaños'), h('span', { class: 'lg', style: '--c:#F2B35B' }, 'Cumpledías'), h('span', { class: 'lg', style: '--c:' + SANTO_COLOR }, 'Santos'),
    h('span', { class: 'lg', style: '--c:#F5D76E' }, 'Gastos'), h('span', { class: 'lg', style: '--c:' + FESTIVO_COLOR }, 'Festivos'),
    h('span', { class: 'lg', style: '--c:' + SENALADO_COLOR }, 'Días señalados'));

  // Vista de semana (lunes a domingo): cada día con sus eventos con el nombre entero.
  // En el móvil, un día debajo de otro; en pantallas anchas, siete columnas.
  function renderSemana(root, today) {
    if (!calSel) calSel = today;
    const lun = utcDay(calSel) - ((new Date(utcDay(calSel)).getUTCDay() + 6) % 7) * DAY;
    const dias = Array.from({ length: 7 }, (_, i) => ymdOf(lun + i * DAY));
    const desde = dias[0], hasta = addDays(dias[6], 1);
    if ((!S.cal.from || desde < S.cal.from || hasta > S.cal.to) && ggTokenOk() && !calLoading) {
      calLoading = true;
      calFetch(addDays(desde, -31), addDays(hasta, 62))
        .catch(e => toast(e.message || 'No se pudo leer el calendario.', 'error'))
        .finally(() => { calLoading = false; if (S.ui.view === 'calendario') renderCal(); });
    }
    const mover = n => { calSel = addDays(calSel, n); const d = new Date(utcDay(calSel)); calMonth = Date.UTC(d.getUTCFullYear(), d.getUTCMonth(), 1); renderCal(); };
    const f = (ymd, o) => new Date(utcDay(ymd)).toLocaleDateString('es-ES', Object.assign({ timeZone: 'UTC' }, o));
    const a = dias[0], b = dias[6];
    const titulo = a.slice(0, 7) === b.slice(0, 7) ? (+a.slice(8)) + ' – ' + f(b, { day: 'numeric', month: 'short', year: 'numeric' })
      : a.slice(0, 4) === b.slice(0, 4) ? f(a, { day: 'numeric', month: 'short' }) + ' – ' + f(b, { day: 'numeric', month: 'short', year: 'numeric' })
      : f(a, { day: 'numeric', month: 'short', year: 'numeric' }) + ' – ' + f(b, { day: 'numeric', month: 'short', year: 'numeric' });
    const nav = h('div', { class: 'cal-nav' },
      h('button', { type: 'button', class: 'icon-btn', 'aria-label': 'Semana anterior', onclick: () => mover(-7) }, ICON.left()),
      h('h2', null, titulo.replace(/\./g, '')),
      h('button', { type: 'button', class: 'icon-btn', 'aria-label': 'Semana siguiente', onclick: () => mover(7) }, ICON.right()),
      h('button', { type: 'button', class: 'btn subtle small', onclick: () => { calMonth = null; calSel = null; renderCal(); } }, 'Hoy'),
      calVistaSeg(),
      h('button', { type: 'button', class: 'btn subtle small', onclick: () => openFestivos() }, 'Festivos'),
      botonBuscarCal(),
      calLoading ? h('span', { class: 'muted' }, 'Leyendo…') : null,
      calLeyenda());
    const semana = h('div', { class: 'cal-week' }, dias.map(ymd => {
      const evs = evsDelDia(ymd);
      return h('div', { class: 'wk-day' + (ymd === today ? ' today' : '') + (ymd === calSel ? ' sel' : '') + (festivoDe(ymd) ? ' festivo' : '') },
        h('button', { type: 'button', class: 'wk-head', 'aria-label': cap(f(ymd, { weekday: 'long', day: 'numeric', month: 'long' })), onclick: () => { calSel = ymd; renderCal(); } },
          h('span', { class: 'wk-wd' }, f(ymd, { weekday: 'short' }).replace('.', '')),
          h('span', { class: 'wk-num' }, String(+ymd.slice(8)))),
        h('div', { class: 'wk-evs' }, evs.length ? evs.map(e => h('button', { type: 'button', class: 'wk-ev', style: '--c:' + evColor(e), onclick: () => abrirEvento(e) },
          e.allDay ? null : h('span', { class: 'wk-time' }, evTime(e)),
          h('span', { class: 'wk-title' }, e.title))) : h('span', { class: 'wk-none' }, 'Sin eventos')));
    }));
    root.replaceChildren(h('section', { class: 'panel' }, nav, semana));
  }

  // ---- vista Lista: tus eventos (los que no son de la app), los próximos o los pasados ----
  // Se leen sin desplegar las series (una fila por evento o serie), desde hace un año y sin límite hacia delante,
  // así salen también fechas lejanas (una caducidad dentro de cinco años). Se guardan para verlas sin conexión.
  async function calFetchLista() {
    const cid = encodeURIComponent(calCfg().calendarId);
    const items = [];
    let page = '';
    do {
      const r = await ggGet(CALAPI + 'calendars/' + cid + '/events?singleEvents=false&maxResults=2500&timeMin=' + encodeURIComponent(addDays(ymdOf(todayUtc()), -366) + 'T00:00:00Z') + (page ? '&pageToken=' + encodeURIComponent(page) : ''));
      items.push(...(r.items || []));
      page = r.nextPageToken || '';
    } while (page);
    S.cal.lista = items.filter(e => e.status !== 'cancelled' && !e.recurringEventId && e.start && ((e.extendedProperties || {}).private || {}).mpApp !== '1').map(e => ({
      id: e.id, title: e.summary || '(sin título)', allDay: !!e.start.date,
      start: e.start.date || e.start.dateTime || '', end: (e.end && (e.end.date || e.end.dateTime)) || '',
      rrule: (e.recurrence || []).find(l => /^RRULE:/i.test(l)) || ''
    }));
    S.cal.listaAt = Date.now();
    saveCal();
  }
  // Primer y último día (locales) de un evento
  const evDias = e => {
    const ini = e.allDay ? e.start.slice(0, 10) : localYmd(new Date(e.start));
    const ult = e.allDay ? addDays((e.end || addDays(ini, 1)).slice(0, 10), -1) : localYmd(new Date(e.end || e.start));
    return { ini, ult: ult < ini ? ini : ult };
  };
  const REP_TXT = { WEEKLY: 'cada semana', MONTHLY: 'cada mes', YEARLY: 'cada año', DAILY: 'cada día' };
  // Ocurrencia que toca de un evento: la próxima (o la que está en curso) o, si ya no habrá más, la última.
  // Las series se calculan por su frecuencia (cada N días, semanas, meses o años desde la fecha de inicio).
  function ocurrencia(e, hoy) {
    const { ini, ult } = evDias(e);
    const dur = Math.round((utcDay(ult) - utcDay(ini)) / DAY);
    if (!e.rrule) return { ini, ult, pasado: ult < hoy };
    const p = Object.fromEntries(e.rrule.replace(/^RRULE:/i, '').split(';').map(x => x.split('=')).map(([k, v]) => [String(k).toUpperCase(), v]));
    const n = Math.max(1, +p.INTERVAL || 1), freq = String(p.FREQ || '').toUpperCase();
    const until = p.UNTIL ? p.UNTIL.slice(0, 4) + '-' + p.UNTIL.slice(4, 6) + '-' + p.UNTIL.slice(6, 8) : null;
    const count = +p.COUNT || Infinity;
    const d0 = new Date(utcDay(ini));
    const kesima = k => freq === 'DAILY' ? addDays(ini, k * n) : freq === 'WEEKLY' ? addDays(ini, k * n * 7)
      : freq === 'MONTHLY' ? ymdOf(Date.UTC(d0.getUTCFullYear(), d0.getUTCMonth() + k * n, Math.min(d0.getUTCDate(), new Date(Date.UTC(d0.getUTCFullYear(), d0.getUTCMonth() + k * n + 1, 0)).getUTCDate())))
      : freq === 'YEARLY' ? ymdOf(Date.UTC(d0.getUTCFullYear() + k * n, d0.getUTCMonth(), Math.min(d0.getUTCDate(), new Date(Date.UTC(d0.getUTCFullYear() + k * n, d0.getUTCMonth() + 1, 0)).getUTCDate())))
      : null;
    if (!kesima(0)) return { ini, ult, pasado: false, rep: 'se repite' };
    let last = null;
    for (let k = 0; k < count && k < 5000; k++) {
      const a = kesima(k);
      if (until && a > until) break;
      last = a;
      if (addDays(a, dur) >= hoy) return { ini: a, ult: addDays(a, dur), pasado: false, rep: REP_TXT[freq] };
    }
    return last ? { ini: last, ult: addDays(last, dur), pasado: true, rep: REP_TXT[freq] } : { ini, ult, pasado: true, rep: REP_TXT[freq] };
  }
  let calListaModo = 'proximos', calListaQ = '';
  // En Mes y Semana: «Buscar» lleva a la Lista con el buscador listo
  const botonBuscarCal = () => h('button', { type: 'button', class: 'btn subtle small', onclick: () => {
    S.ui.calVista = 'lista'; saveUi(); calListaModo = 'proximos'; renderCal();
    const b = document.querySelector('.agenda-bar input[type=search]'); if (b) b.focus();
  } }, 'Buscar');
  function renderLista(root, today) {
    if (!S.cal.listaAt && ggTokenOk() && !calLoading) {
      calLoading = true;
      calFetchLista().catch(e => toast(e.message || 'No se pudo leer el calendario.', 'error'))
        .finally(() => { calLoading = false; if (S.ui.view === 'calendario') renderCal(); });
    }
    const conVisir = !!S.ui.calListaVisir, pasados = calListaModo === 'pasados';
    let filas = (S.cal.lista || []).map(e => Object.assign({ e }, ocurrencia(e, today)));
    // Los de Visir (cumpleaños, santos, gastos…): la próxima vez de cada uno, de lo ya leído
    if ((conVisir || calListaQ.trim()) && !pasados) {
      const vistos = new Set();
      for (const e of S.cal.events.filter(x => x.key).sort((a, b) => a.start.localeCompare(b.start))) {
        const d = evDias(e);
        if (d.ult < today || vistos.has(e.key)) continue;
        vistos.add(e.key);
        filas.push({ e, ini: d.ini, ult: d.ult, pasado: false, app: true });
      }
    }
    const q = normName(calListaQ);
    filas = filas.filter(f => f.pasado === pasados && coincide(q, f.e.title, f.app ? evOrigin(f.e) : ''))
      .sort((a, b) => pasados ? b.ini.localeCompare(a.ini) : a.ini.localeCompare(b.ini) || (a.e.allDay === b.e.allDay ? a.e.start.localeCompare(b.e.start) : a.e.allDay ? -1 : 1));
    const f = (ymd, o) => new Date(utcDay(ymd)).toLocaleDateString('es-ES', Object.assign({ timeZone: 'UTC' }, o)).replace(/\./g, '');
    const cuenta = x => {
      if (x.ini <= today && today <= x.ult) return x.ini === x.ult ? 'hoy' : 'en curso';
      const d = Math.round((utcDay(x.ini) - utcDay(today)) / DAY);
      const txt = n => n === 1 ? 'mañana' : n < 60 ? n + ' días' : n < 730 ? Math.round(n / 30.4) + ' meses' : Math.round(n / 365.25) + ' años';
      return d > 0 ? (d === 1 ? 'mañana' : 'en ' + txt(d)) : d === -1 ? 'ayer' : 'hace ' + txt(-d);
    };
    const lista = h('div', { class: 'agenda' });
    let mes = '';
    for (const x of filas) {
      const m = x.ini.slice(0, 7);
      if (m !== mes) { mes = m; lista.append(h('h3', { class: 'agenda-mes' }, cap(f(x.ini, { month: 'long', year: 'numeric' })))); }
      const e = x.e;
      const hora = e.allDay ? '' : new Date(e.start).toLocaleTimeString('es-ES', { hour: '2-digit', minute: '2-digit' }) + (e.end ? '–' + new Date(e.end).toLocaleTimeString('es-ES', { hour: '2-digit', minute: '2-digit' }) : '');
      const rango = x.ult !== x.ini ? 'hasta el ' + f(x.ult, { weekday: 'short', day: 'numeric', month: 'short' }) : '';
      const abrir = () => x.app ? openAppEvent(e) : openCalEvent({ id: e.id, serie: e.rrule ? e.id : '', start: e.start });
      lista.append(h('button', { type: 'button', class: 'agenda-row' + (x.pasado ? ' pasado' : ''), style: '--c:' + evColor(e), onclick: abrir },
        h('span', { class: 'agenda-dia' }, h('span', { class: 'agenda-num' }, String(+x.ini.slice(8))), h('span', { class: 'agenda-wd' }, f(x.ini, { weekday: 'short' }))),
        h('span', { class: 'ev-main' }, h('span', { class: 'ev-name' }, e.title),
          h('span', { class: 'ev-what' }, [rango, hora || (x.ult === x.ini ? 'todo el día' : ''), x.rep, x.app ? evOrigin(e).toLowerCase() : ''].filter(Boolean).join(' · '))),
        h('span', { class: 'agenda-cuenta' }, cuenta(x))));
    }
    if (!filas.length) lista.append(h('p', { class: 'muted empty-note' }, q ? 'Nada coincide con la búsqueda.' : pasados ? 'Sin eventos en el último año.' : S.cal.listaAt ? 'No tienes eventos próximos. Créalos con «Nuevo evento».' : ggTokenOk() ? 'Leyendo…' : 'Sincroniza para ver aquí tus eventos.'));
    const buscar = h('input', { class: 'input', type: 'search', placeholder: 'Buscar en el calendario', 'aria-label': 'Buscar eventos', value: calListaQ, autocomplete: 'off' });
    buscar.addEventListener('input', () => { calListaQ = buscar.value; const pos = buscar.selectionStart; renderCal(); const b = document.querySelector('.agenda-bar input[type=search]'); if (b) { b.focus(); try { b.setSelectionRange(pos, pos); } catch (er) { /* */ } } });
    const visir = h('input', { type: 'checkbox', id: 'agVisir', checked: conVisir });
    visir.addEventListener('change', () => { S.ui.calListaVisir = visir.checked; saveUi(); renderCal(); });
    const nav = h('div', { class: 'cal-nav' },
      h('h2', null, 'Tus eventos'),
      calVistaSeg(),
      h('button', { type: 'button', class: 'btn subtle small', onclick: () => openFestivos() }, 'Festivos'),
      calLoading ? h('span', { class: 'muted' }, 'Leyendo…') : null);
    const barra = h('div', { class: 'agenda-bar' },
      h('div', { class: 'seg', role: 'group', 'aria-label': 'Próximos o pasados' }, [['proximos', 'Próximos'], ['pasados', 'Pasados']].map(([k, l]) =>
        h('button', { type: 'button', class: calListaModo === k ? 'on' : '', 'aria-pressed': calListaModo === k ? 'true' : 'false', onclick: () => { calListaModo = k; renderCal(); } }, l))),
      buscar,
      pasados ? null : h('label', { class: 'check-line', for: 'agVisir' }, visir, 'Incluir los de Visir'));
    root.replaceChildren(h('section', { class: 'panel' }, nav, barra, lista));
  }

  // ---- festivos ----
  // Colección "festivos": { id: 'AAAA-MM-DD', fecha, nombre, tipo: nacional|autonomico|local|empresa|otro }.
  // Se crean como eventos rojos en el calendario («Festivo · nombre») y sombrean el día en Visir.
  // Los oficiales de cada año (Comunitat Valenciana y València ciudad) van aquí y se cargan con un botón;
  // hay que añadir cada año nuevo cuando se publique su calendario laboral.
  const FESTIVO_COLOR = '#E5534B';
  const FESTIVO_TIPOS = { nacional: 'Nacional', autonomico: 'Autonómico', local: 'Local', empresa: 'De empresa', otro: 'Otro' };
  const FESTIVOS_OFICIALES = {
    2026: [ // DOGV: calendario laboral 2026 de la Comunitat Valenciana y fiestas locales de València
      ['2026-01-01', 'Año Nuevo', 'nacional'], ['2026-01-06', 'Epifanía del Señor', 'nacional'],
      ['2026-01-22', 'San Vicente Mártir', 'local'], ['2026-03-19', 'San José', 'autonomico'],
      ['2026-04-03', 'Viernes Santo', 'nacional'], ['2026-04-06', 'Lunes de Pascua', 'autonomico'],
      ['2026-04-13', 'San Vicente Ferrer', 'local'], ['2026-05-01', 'Fiesta del Trabajo', 'nacional'],
      ['2026-06-24', 'San Juan', 'autonomico'], ['2026-08-15', 'Asunción de la Virgen', 'nacional'],
      ['2026-10-09', 'Día de la Comunitat Valenciana', 'autonomico'], ['2026-10-12', 'Fiesta Nacional de España', 'nacional'],
      ['2026-12-08', 'Inmaculada Concepción', 'nacional'], ['2026-12-25', 'Navidad', 'nacional']
    ],
    2027: [ // DOGV: Decreto 42/2026 (calendario laboral 2027 de la Comunitat Valenciana); locales de València aprobados por el Ayuntamiento
      ['2027-01-01', 'Año Nuevo', 'nacional'], ['2027-01-06', 'Epifanía del Señor', 'nacional'],
      ['2027-01-22', 'San Vicente Mártir', 'local'], ['2027-03-19', 'San José', 'autonomico'],
      ['2027-03-26', 'Viernes Santo', 'nacional'], ['2027-03-29', 'Lunes de Pascua', 'autonomico'],
      ['2027-04-05', 'San Vicente Ferrer', 'local'], ['2027-05-01', 'Fiesta del Trabajo', 'nacional'],
      ['2027-10-09', 'Día de la Comunitat Valenciana', 'autonomico'], ['2027-10-12', 'Fiesta Nacional de España', 'nacional'],
      ['2027-11-01', 'Todos los Santos', 'nacional'], ['2027-12-06', 'Día de la Constitución', 'nacional'],
      ['2027-12-08', 'Inmaculada Concepción', 'nacional'], ['2027-12-25', 'Navidad', 'nacional']
    ]
  };
  // Un oficial quitado a propósito se guarda como { quitado: true } para no volver a ofrecerlo al cargar
  const festivosLista = () => Object.values(S.datos.colecciones.festivos || {}).filter(f => isYmd(f.fecha) && f.nombre && !f.quitado).sort((a, b) => a.fecha.localeCompare(b.fecha));
  const festivoDe = ymd => { const f = (S.datos.colecciones.festivos || {})[ymd]; return f && f.nombre && !f.quitado ? f : null; };
  const esOficial = ymd => (FESTIVOS_OFICIALES[+String(ymd).slice(0, 4)] || []).some(([fe]) => fe === ymd);
  function quitarFestivo(ymd) {
    const rest = Object.assign({}, S.datos.colecciones.festivos);
    if (esOficial(ymd)) rest[ymd] = { id: ymd, fecha: ymd, quitado: true }; else delete rest[ymd];
    S.datos.colecciones.festivos = rest;
  }
  function guardarFestivo(f) {
    S.datos.colecciones.festivos = Object.assign({}, S.datos.colecciones.festivos, { [f.fecha]: { id: f.fecha, fecha: f.fecha, nombre: f.nombre, tipo: f.tipo } });
  }

  // ---- días señalados (no festivos: Día de la Madre, Día del Padre…) ----
  // Colección "diasSenalados": { id, nombre, regla: 'fija', mes, dia } o { id, nombre, regla: 'semana', mes, n (1-4, o -1 = último), sem (1 = lunes … 7 = domingo) }.
  // Un evento anual en azul pavo real (colorId 7), sin sombrear el día. Los de base salen sin guardar nada;
  // si se quitan quedan como { quitado: true } y si se cambian se guarda el registro.
  const SENALADO_COLOR = '#039BE5';
  const SENALADOS_BASE = [
    { id: 'madre', nombre: 'Día de la Madre', regla: 'semana', mes: 5, n: 1, sem: 7 },
    { id: 'padre', nombre: 'Día del Padre', regla: 'fija', mes: 3, dia: 19 }
  ];
  const DIAS_SEMANA_LARGOS = ['lunes', 'martes', 'miércoles', 'jueves', 'viernes', 'sábado', 'domingo'];
  const ORDINALES = { 1: 'Primer', 2: 'Segundo', 3: 'Tercer', 4: 'Cuarto', '-1': 'Último' };
  const senaladoOk = s => s && s.nombre && !s.quitado && s.mes >= 1 && s.mes <= 12 &&
    (s.regla === 'fija' ? s.dia >= 1 && s.dia <= 31 : s.regla === 'semana' && ORDINALES[s.n] && s.sem >= 1 && s.sem <= 7);
  function senaladosLista() {
    const col = S.datos.colecciones.diasSenalados || {};
    const out = SENALADOS_BASE.map(b => col[b.id] || b);
    for (const r of Object.values(col)) if (!SENALADOS_BASE.some(b => b.id === r.id)) out.push(r);
    return out.filter(senaladoOk);
  }
  const diasMes = (y, m) => new Date(Date.UTC(y, m, 0)).getUTCDate();
  // Fecha del día señalado en un año (AAAA-MM-DD)
  function senaladoFecha(s, y) {
    const mm = String(s.mes).padStart(2, '0');
    if (s.regla === 'fija') return y + '-' + mm + '-' + String(Math.min(s.dia, diasMes(y, s.mes))).padStart(2, '0');
    const jsSem = s.sem % 7; // getUTCDay: 0 = domingo
    let d;
    if (s.n > 0) { const pri = new Date(Date.UTC(y, s.mes - 1, 1)).getUTCDay(); d = 1 + (jsSem - pri + 7) % 7 + (s.n - 1) * 7; }
    else { const ult = diasMes(y, s.mes), u = new Date(Date.UTC(y, s.mes - 1, ult)).getUTCDay(); d = ult - (u - jsSem + 7) % 7; }
    return y + '-' + mm + '-' + String(d).padStart(2, '0');
  }
  function senaladoRRule(s) {
    if (s.regla === 'semana') return 'RRULE:FREQ=YEARLY;BYMONTH=' + s.mes + ';BYDAY=' + s.n + ['MO', 'TU', 'WE', 'TH', 'FR', 'SA', 'SU'][s.sem - 1];
    // 29-F y días que no existen en todos los años del mes: el último día del mes
    return s.dia > 28 && s.dia >= diasMes(2025, s.mes) ? 'RRULE:FREQ=YEARLY;BYMONTH=' + s.mes + ';BYMONTHDAY=-1' : 'RRULE:FREQ=YEARLY';
  }
  const senaladoRegla = s => s.regla === 'fija' ? s.dia + ' de ' + MESES_LARGOS[s.mes - 1]
    : ORDINALES[s.n] + ' ' + DIAS_SEMANA_LARGOS[s.sem - 1] + ' de ' + MESES_LARGOS[s.mes - 1];
  function guardarSenalado(s) {
    S.datos.colecciones.diasSenalados = Object.assign({}, S.datos.colecciones.diasSenalados, { [s.id]: s });
  }
  function quitarSenalado(id) {
    const rest = Object.assign({}, S.datos.colecciones.diasSenalados);
    if (SENALADOS_BASE.some(b => b.id === id)) rest[id] = { id, quitado: true }; else delete rest[id];
    S.datos.colecciones.diasSenalados = rest;
  }

  // Ventana «Festivos»: lista por años para revisar, añadir, cambiar y borrar; debajo, los días señalados
  function openFestivos(anioIni) {
    let anio = anioIni || new Date().getFullYear();
    let editando = null; // fecha del festivo que se está editando, o 'nuevo'
    let editSen = null;  // id del día señalado que se está editando, o 'nuevo'
    const body = h('div', { class: 'form festivos' });
    const diaTxt = ymd => cap(new Date(utcDay(ymd)).toLocaleDateString('es-ES', { weekday: 'short', day: 'numeric', month: 'short', timeZone: 'UTC' })).replace(/\./g, '');
    const formulario = cur => {
      const fecha = h('input', { class: 'input', type: 'date', 'aria-label': 'Fecha', value: cur ? cur.fecha : anio + '-12-24' });
      const nombre = h('input', { class: 'input', type: 'text', maxlength: '80', placeholder: 'Nombre (p. ej. Nochebuena)', 'aria-label': 'Nombre', autocomplete: 'off', value: cur ? cur.nombre : '' });
      const tipo = h('select', { class: 'select', 'aria-label': 'Tipo' }, Object.entries(FESTIVO_TIPOS).map(([k, l]) => h('option', { value: k, selected: (cur ? cur.tipo : 'empresa') === k }, l)));
      const ok = () => {
        const fe = fecha.value, n = nombre.value.trim();
        if (!isYmd(fe)) { toast('Elige la fecha.', 'error'); return; }
        if (!n) { toast('Escribe el nombre.', 'error'); nombre.focus(); return; }
        if (cur && cur.fecha !== fe) quitarFestivo(cur.fecha);
        guardarFestivo({ fecha: fe, nombre: n, tipo: tipo.value });
        saveDatos();
        editando = null; anio = +fe.slice(0, 4); pinta();
        if (S.ui.view === 'calendario') renderCal();
      };
      nombre.addEventListener('keydown', e => { if (e.key === 'Enter') ok(); });
      setTimeout(() => nombre.focus(), 30);
      return h('div', { class: 'fest-form' }, h('div', { class: 'fest-campos' }, fecha, nombre, tipo),
        h('div', { class: 'row-actions' }, h('span', { class: 'spacer' }),
          h('button', { type: 'button', class: 'btn subtle small', onclick: () => { editando = null; pinta(); } }, 'Cancelar'),
          h('button', { type: 'button', class: 'btn primary small', onclick: ok }, cur ? 'Guardar' : 'Añadir')));
    };
    const formSenalado = cur => {
      const nombre = h('input', { class: 'input', type: 'text', maxlength: '80', placeholder: 'Nombre (p. ej. San Valentín)', 'aria-label': 'Nombre', autocomplete: 'off', value: cur ? cur.nombre : '' });
      const regla = h('select', { class: 'select', 'aria-label': 'Cómo se calcula' },
        h('option', { value: 'fija', selected: !cur || cur.regla === 'fija' }, 'Fecha fija'),
        h('option', { value: 'semana', selected: !!cur && cur.regla === 'semana' }, 'Día de la semana'));
      const n = h('select', { class: 'select', 'aria-label': 'Cuál' }, Object.entries(ORDINALES).map(([k, l]) => h('option', { value: k, selected: String(cur && cur.n || 1) === k }, l)));
      const sem = h('select', { class: 'select', 'aria-label': 'Día de la semana' }, DIAS_SEMANA_LARGOS.map((l, i) => h('option', { value: String(i + 1), selected: (cur && cur.sem || 7) === i + 1 }, l)));
      const dia = h('select', { class: 'select', 'aria-label': 'Día' }, Array.from({ length: 31 }, (_, i) => h('option', { value: String(i + 1), selected: (cur && cur.dia || 14) === i + 1 }, String(i + 1))));
      const mes = h('select', { class: 'select', 'aria-label': 'Mes' }, MESES_LARGOS.map((l, i) => h('option', { value: String(i + 1), selected: (cur ? cur.mes : 2) === i + 1 }, 'de ' + l)));
      const campos = h('div', { class: 'sen-campos' });
      const ponCampos = () => campos.replaceChildren(...(regla.value === 'fija' ? [dia, mes] : [n, sem, mes]));
      regla.addEventListener('change', ponCampos); ponCampos();
      const ok = () => {
        const nom = nombre.value.trim();
        if (!nom) { toast('Escribe el nombre.', 'error'); nombre.focus(); return; }
        const s = { id: cur ? cur.id : uid(), nombre: nom, regla: regla.value, mes: +mes.value };
        if (s.regla === 'fija') {
          s.dia = +dia.value;
          if (s.dia > diasMes(2024, s.mes)) { toast(cap(MESES_LARGOS[s.mes - 1]) + ' no tiene ' + s.dia + ' días.', 'error'); return; }
        } else { s.n = +n.value; s.sem = +sem.value; }
        guardarSenalado(s);
        saveDatos();
        editSen = null; pinta();
        if (S.ui.view === 'calendario') renderCal();
      };
      nombre.addEventListener('keydown', e => { if (e.key === 'Enter') ok(); });
      setTimeout(() => nombre.focus(), 30);
      return h('div', { class: 'fest-form' }, h('div', { class: 'fest-campos sen' }, nombre, regla), campos,
        h('div', { class: 'row-actions' }, h('span', { class: 'spacer' }),
          h('button', { type: 'button', class: 'btn subtle small', onclick: () => { editSen = null; pinta(); } }, 'Cancelar'),
          h('button', { type: 'button', class: 'btn primary small', onclick: ok }, cur ? 'Guardar' : 'Añadir')));
    };
    const pintaSenalados = () => {
      const lista = senaladosLista().map(s => ({ s, fecha: senaladoFecha(s, anio) })).sort((a, b) => a.fecha.localeCompare(b.fecha));
      const filas = lista.map(({ s, fecha }) => editSen === s.id ? formSenalado(s) : h('div', { class: 'fest-row sen' },
        h('span', { class: 'fest-fecha' }, diaTxt(fecha)),
        h('span', { class: 'fest-nombre' }, s.nombre),
        h('span', { class: 'fest-tipo' }, senaladoRegla(s)),
        h('button', { type: 'button', class: 'icon-btn mini', 'aria-label': 'Cambiar ' + s.nombre, onclick: () => { editSen = s.id; pinta(); } }, ICON.edit()),
        h('button', { type: 'button', class: 'icon-btn mini', 'aria-label': 'Quitar ' + s.nombre, onclick: () => {
          if (!confirm('¿Quitar «' + s.nombre + '» de los días señalados? Se borrará también su evento del calendario.')) return;
          quitarSenalado(s.id);
          saveDatos(); pinta(); if (S.ui.view === 'calendario') renderCal();
        } }, ICON.trash())));
      return [
        h('h3', { class: 'fest-sec' }, 'Días señalados'),
        filas.length ? h('div', { class: 'fest-list' }, filas) : h('p', { class: 'muted empty-note' }, 'Sin días señalados.'),
        editSen === 'nuevo' ? formSenalado(null) : h('div', { class: 'row-actions' },
          h('button', { type: 'button', class: 'btn ghost small', onclick: () => { editSen = 'nuevo'; pinta(); } }, ICON.plus(), 'Añadir día señalado')),
        h('p', { class: 'hint' }, 'No son festivos: salen en tu calendario con su nombre, en azul, cada año en su día (los de día de la semana, como el Día de la Madre, se calculan solos), y no se sombrean.')
      ];
    };
    const pinta = () => {
      const lista = festivosLista().filter(f => f.fecha.startsWith(anio + '-'));
      const oficiales = FESTIVOS_OFICIALES[anio] || [];
      const faltan = oficiales.filter(([fe]) => !(S.datos.colecciones.festivos || {})[fe]); // ni cargado ni quitado
      const filas = lista.map(f => editando === f.fecha ? formulario(f) : h('div', { class: 'fest-row' },
        h('span', { class: 'fest-fecha' }, diaTxt(f.fecha)),
        h('span', { class: 'fest-nombre' }, f.nombre),
        h('span', { class: 'fest-tipo t-' + f.tipo }, FESTIVO_TIPOS[f.tipo] || 'Otro'),
        h('button', { type: 'button', class: 'icon-btn mini', 'aria-label': 'Cambiar ' + f.nombre, onclick: () => { editando = f.fecha; pinta(); } }, ICON.edit()),
        h('button', { type: 'button', class: 'icon-btn mini', 'aria-label': 'Quitar ' + f.nombre, onclick: () => {
          if (!confirm('¿Quitar «' + f.nombre + '» de los festivos? Se borrará también su evento del calendario.')) return;
          quitarFestivo(f.fecha);
          saveDatos(); pinta(); if (S.ui.view === 'calendario') renderCal();
        } }, ICON.trash())));
      body.replaceChildren(...[
        h('div', { class: 'fest-anio' },
          h('button', { type: 'button', class: 'icon-btn', 'aria-label': 'Año anterior', onclick: () => { anio--; editando = null; pinta(); } }, ICON.left()),
          h('h3', null, String(anio)),
          h('button', { type: 'button', class: 'icon-btn', 'aria-label': 'Año siguiente', onclick: () => { anio++; editando = null; pinta(); } }, ICON.right())),
        faltan.length ? h('div', { class: 'fest-cargar' },
          h('p', { class: 'hint' }, plural(faltan.length, 'festivo oficial', 'festivos oficiales') + ' de ' + anio + ' (Comunitat Valenciana y València ciudad) sin cargar.'),
          h('button', { type: 'button', class: 'btn primary small', onclick: () => {
            for (const [fe, n, t] of faltan) guardarFestivo({ fecha: fe, nombre: n, tipo: t });
            saveDatos(); pinta(); if (S.ui.view === 'calendario') renderCal();
            toast(plural(faltan.length, 'festivo cargado', 'festivos cargados') + '. Revísalos y cambia lo que haga falta.');
          } }, 'Cargar festivos de ' + anio))
          : !oficiales.length ? h('p', { class: 'hint' }, 'Visir aún no tiene los festivos oficiales de ' + anio + '. Cuando se publique el calendario laboral, pídelos o añádelos a mano.') : null,
        filas.length ? h('div', { class: 'fest-list' }, filas) : h('p', { class: 'muted empty-note' }, 'Sin festivos en ' + anio + '.'),
        editando === 'nuevo' ? formulario(null) : h('div', { class: 'row-actions' },
          h('button', { type: 'button', class: 'btn ghost small', onclick: () => { editando = 'nuevo'; pinta(); } }, ICON.plus(), 'Añadir día')),
        h('p', { class: 'hint' }, 'Cada festivo sale en tu calendario como «Festivo · nombre», en rojo, y el día se sombrea en Visir. Añade aquí también los días que os da la empresa.'),
        ...pintaSenalados()
      ].filter(Boolean)); // replaceChildren escribe «null» si le llega un hueco
    };
    pinta();
    openModal('Festivos y días señalados', body);
  }

  // Evento creado por la app: ventana de solo lectura con acceso a lo que lo genera
  function openAppEvent(e) {
    const [tipo, id] = e.key.split(':');
    let desc = '', accion = null;
    if (tipo === 'cumple' || tipo === 'dias') {
      const c = (S.datos.colecciones.contactos || {})[id];
      desc = tipo === 'cumple' ? 'Cumpleaños de un contacto que sigues en Cumples.' : 'Cumpledías especial (múltiplo de 5.000 días de vida) de un contacto que sigues en Cumples.';
      if (c) accion = ['Ver contacto', () => openContacto(id)];
    } else if (tipo === 'santo') {
      const st = santosDeCumples().lista.find(x => x.clave === id);
      desc = 'Santo del santoral de Cumples' + (st && st.personas.length ? '. Lo celebran: ' + st.personas.map(c => c.nombre).join(', ') + '.' : '.');
      if (st) accion = ['Editar santo', () => openSanto(st)];
    } else if (tipo === 'gasto') {
      const g = (S.datos.colecciones.gastos || {})[id];
      desc = 'Gasto con «Mostrar en el calendario».' + (g ? ' Se repite según sus meses de cobro.' : '');
      if (g) accion = ['Ver gasto', () => openGasto(id)];
    } else if (tipo === 'festivo') {
      const f = festivoDe(id);
      desc = f ? 'Festivo ' + FESTIVO_TIPOS[f.tipo].toLowerCase() + ', de tu lista de festivos.' : 'Festivo de tu lista de festivos.';
      accion = ['Ver festivos', () => openFestivos(+String(id).slice(0, 4))];
    } else if (tipo === 'senalado') {
      const s = senaladosLista().find(x => x.id === id);
      desc = 'Día señalado (no festivo)' + (s ? ': ' + senaladoRegla(s).toLowerCase() + '.' : '.');
      accion = ['Ver días señalados', () => openFestivos(+String(e.start || '').slice(0, 4) || undefined)];
    } else if (tipo === 'tarea') {
      const t = S.data && S.data.items.find(i => i.id === id);
      desc = 'Tarea de Personal con fecha en Todoist.';
      if (t) accion = ['Abrir tarea', () => { if (S.ui.view !== 'personal') showView('personal'); openEdit(id); }];
    }
    const dia = (e.start || '').slice(0, 10);
    let close = null;
    const body = h('div', { class: 'form' },
      h('div', { class: 'field' }, h('span', { class: 'field-label' }, 'Fecha'),
        h('span', null, (isYmd(dia) ? cap(new Date(utcDay(dia)).toLocaleDateString('es-ES', { weekday: 'long', day: 'numeric', month: 'long', year: 'numeric', timeZone: 'UTC' })) : '') + (e.allDay ? '' : ' · ' + evTime(e)))),
      desc ? h('p', null, desc) : null,
      h('p', { class: 'hint' }, 'Lo crea y lo mantiene la app: si lo cambias o lo borras en Google, vuelve como estaba. Se cambia desde su pantalla.'),
      h('div', { class: 'row-actions modal-foot' },
        h('span', { class: 'spacer' }),
        h('button', { type: 'button', class: 'btn subtle small', onclick: () => close() }, 'Cerrar'),
        accion ? h('button', { type: 'button', class: 'btn primary small', onclick: () => { close(); accion[1](); } }, accion[0]) : null));
    close = openModal(e.title, body);
  }

  // ---- eventos propios del usuario (sin la marca de la app: la puesta al día nunca los toca) ----
  const REPETIR = [['', 'No se repite'], ['RRULE:FREQ=WEEKLY', 'Cada semana'], ['RRULE:FREQ=MONTHLY', 'Cada mes'], ['RRULE:FREQ=YEARLY', 'Cada año']];
  const localTz = () => { try { return Intl.DateTimeFormat().resolvedOptions().timeZone || 'Europe/Madrid'; } catch (e) { return 'Europe/Madrid'; } };
  // Ir a reconectar con Google y, al volver, seguir con "next" (abrir un evento o enviar un cambio apuntado)
  function calIrAGoogle(next, que) {
    sessionStorage.setItem(GG_NEXT, JSON.stringify(next));
    toast('El permiso de Google ha caducado: reconectando para ' + que + '…');
    setTimeout(() => ggLogin(), 600);
  }
  async function calEjecutarPendiente(op) {
    try {
      await ggCall(op.method, op.url, op.body);
      audit('calendario', 'cambio', op.texto);
      toast(op.msg);
    } catch (e) {
      audit('calendario', 'error', 'No se pudo guardar: ' + op.texto, { detalle: [e.message || ''] });
      toast((e.message || 'Google Calendar no ha aceptado el cambio.') + ' (' + op.texto + ')', 'error', null, 12000);
    }
  }
  // Crear (ev = null) o editar un evento del calendario. Los repetidos se editan como serie.
  async function openCalEvent(ev) {
    if (!calReady()) { toast('Elige antes un calendario en Ajustes.', 'error'); return; }
    // Para editar hay que leerlo de Google: con el permiso caducado se reconecta y al volver se abre.
    // Uno nuevo se puede escribir ya: si al guardar sigue caducado, se guarda al volver de reconectar.
    if (ev && !ggTokenOk()) { calIrAGoogle({ calAbrir: ev }, 'abrir el evento'); return; }
    const cid = encodeURIComponent(calCfg().calendarId);
    let src = null;
    if (ev) {
      try {
        src = await ggGet(CALAPI + 'calendars/' + cid + '/events/' + encodeURIComponent(ev.serie || ev.id));
        // Si era una repetición concreta (copia guardada sin el dato de la serie), se lee la serie
        if (src.recurringEventId) { ev = Object.assign({}, ev, { serie: src.recurringEventId }); src = await ggGet(CALAPI + 'calendars/' + cid + '/events/' + encodeURIComponent(src.recurringEventId)); }
      }
      catch (e) { toast(e.message || 'No se pudo leer el evento.', 'error'); return; }
      if (((src.extendedProperties || {}).private || {}).mpApp === '1') { toast('Este evento lo gestiona la app: se cambia desde su pantalla.', 'error'); return; }
    }
    const tz = (src && src.start && src.start.timeZone) || localTz();
    const allDay0 = src ? !!src.start.date : true;
    // Fecha y hora locales de un dateTime de Google
    const partes = dt => { const d = new Date(dt); return { ymd: localYmd(d), hm: String(d.getHours()).padStart(2, '0') + ':' + String(d.getMinutes()).padStart(2, '0') }; };
    const ini = src ? (src.start.date ? { ymd: src.start.date, hm: '' } : partes(src.start.dateTime)) : { ymd: calSel || ymdOf(todayUtc()), hm: '' };
    const fin = src ? (src.end.date ? { ymd: src.end.date, hm: '' } : partes(src.end.dateTime)) : null;
    // Último día del evento (los de todo el día acaban, en Google, el día siguiente al último)
    const ult0 = !fin ? ini.ymd : fin.hm ? fin.ymd : addDays(fin.ymd, -1);
    // Repetición: la línea RRULE manda; las demás (EXDATE, días quitados de la serie) se conservan
    const recLines = (src && src.recurrence) || [];
    const rrule = recLines.find(l => /^RRULE:/i.test(l)) || '';
    const recOtras = recLines.filter(l => l !== rrule);
    // Google añade a veces partes que no cambian nada (WKST, INTERVAL=1, el día de la fecha de inicio)
    const recSimple = r => {
      const parts = r.replace(/^RRULE:/i, '').split(';').filter(x => x && !/^WKST=/i.test(x) && !/^INTERVAL=1$/i.test(x));
      const freq = (parts.find(x => /^FREQ=/i.test(x)) || '').toUpperCase();
      if (parts.length === 1) return 'RRULE:' + freq;
      const ini = src && (src.start.date || (src.start.dateTime || '').slice(0, 10));
      if (!ini) return r;
      const d = new Date(utcDay(ini)), wd = ['SU', 'MO', 'TU', 'WE', 'TH', 'FR', 'SA'][d.getUTCDay()];
      const resto = parts.filter(x => x.toUpperCase() !== freq);
      const igual = x => { const [k, v] = x.toUpperCase().split('='); return (k === 'BYDAY' && freq === 'FREQ=WEEKLY' && v === wd) || (k === 'BYMONTHDAY' && v === String(d.getUTCDate())) || (k === 'BYMONTH' && freq === 'FREQ=YEARLY' && v === String(d.getUTCMonth() + 1)); };
      return resto.every(igual) ? 'RRULE:' + freq : r;
    };
    const rec0 = rrule ? recSimple(rrule) : '';
    const opts = REPETIR.slice();
    if (rec0 && !opts.some(o => o[0] === rec0)) opts.push([rec0, 'Personalizada (como está en Google)']);

    const titulo = h('input', { class: 'input', type: 'text', maxlength: '200', 'aria-label': 'Título', placeholder: 'Título', autocomplete: 'off' });
    titulo.value = src ? src.summary || '' : '';
    const fecha = h('input', { class: 'input', type: 'date', 'aria-label': 'Fecha' });
    fecha.value = ini.ymd;
    // «Hasta»: para lo que dura varios días (un viaje). Se mueve con la fecha de inicio
    const hasta = h('input', { class: 'input', type: 'date', 'aria-label': 'Hasta el día' });
    hasta.value = ult0 > ini.ymd ? ult0 : ini.ymd;
    let prevFecha = fecha.value;
    const moverHasta = () => {
      if (isYmd(prevFecha) && isYmd(fecha.value) && isYmd(hasta.value)) hasta.value = addDays(hasta.value, Math.round((utcDay(fecha.value) - utcDay(prevFecha)) / DAY));
      else if (isYmd(fecha.value) && !isYmd(hasta.value)) hasta.value = fecha.value;
      if (isYmd(fecha.value)) prevFecha = fecha.value;
    };
    fecha.addEventListener('change', moverHasta);
    // Aviso: el del calendario o uno propio (los de todo el día, a las 9:00 del día del aviso; Google admite hasta 4 semanas)
    const AVISOS = [['def', 'El del calendario'], ['no', 'Sin aviso'], ['0', 'A la hora del evento'], ['1', '1 día antes'], ['7', '1 semana antes'], ['28', '4 semanas antes']];
    const rem = src && src.reminders;
    const avisoMin = (k, allDay) => k === '0' ? 0 : +k * 1440 - (allDay ? 540 : 0);
    let aviso0 = 'def';
    if (rem && !rem.useDefault) {
      const ov = rem.overrides || [];
      if (!ov.length) aviso0 = 'no';
      else if (ov.length === 1) aviso0 = (AVISOS.find(([k]) => /^\d+$/.test(k) && avisoMin(k, allDay0) === ov[0].minutes) || ['custom'])[0];
      else aviso0 = 'custom';
    }
    const aviso = h('select', { class: 'select', 'aria-label': 'Aviso' }, AVISOS.concat(aviso0 === 'custom' ? [['custom', 'Personalizado (como está en Google)']] : []).map(([v, l]) => h('option', { value: v }, l)));
    aviso.value = aviso0;
    const todo = h('input', { type: 'checkbox', id: 'ceTodo', checked: allDay0 });
    const hIni = h('input', { class: 'input', type: 'time', 'aria-label': 'Hora de inicio' });
    const hFin = h('input', { class: 'input', type: 'time', 'aria-label': 'Hora de fin' });
    hIni.value = ini.hm || '10:00';
    hFin.value = fin && fin.hm ? fin.hm : '11:00';
    const horas = h('div', { class: 'form-row' },
      h('div', { class: 'field' }, h('span', { class: 'field-label' }, 'Hora de inicio'), hIni),
      h('div', { class: 'field' }, h('span', { class: 'field-label' }, 'Hora de fin'), hFin));
    const pintaHoras = () => { horas.hidden = todo.checked; };
    todo.addEventListener('change', pintaHoras);
    pintaHoras();
    // Al cambiar la hora de inicio, la de fin se mueve con ella
    let prevIni = hIni.value;
    hIni.addEventListener('change', () => {
      const toMin = v => +v.slice(0, 2) * 60 + +v.slice(3, 5);
      if (/^\d{2}:\d{2}$/.test(prevIni) && /^\d{2}:\d{2}$/.test(hIni.value) && /^\d{2}:\d{2}$/.test(hFin.value)) {
        const m = (toMin(hFin.value) + toMin(hIni.value) - toMin(prevIni) + 1440) % 1440;
        hFin.value = String(Math.floor(m / 60)).padStart(2, '0') + ':' + String(m % 60).padStart(2, '0');
      }
      prevIni = hIni.value;
    });
    const repetir = h('select', { class: 'select', 'aria-label': 'Repetir' }, opts.map(([v, l]) => h('option', { value: v }, l)));
    repetir.value = rec0;
    const notas = h('textarea', { class: 'input textarea', rows: '3', 'aria-label': 'Notas' });
    notas.value = src ? src.description || '' : '';

    let close = null;
    const saveBtn = h('button', { type: 'button', class: 'btn primary small' }, ev ? 'Guardar' : 'Crear evento');
    const tras = async msg => {
      close();
      toast(msg);
      try { await calFetch(S.cal.from || ymdOf(todayUtc()), S.cal.to || addDays(ymdOf(todayUtc()), 400)); await calFetchLista(); } catch (e) { /* se verá al sincronizar */ }
      if (S.ui.view === 'calendario') renderCal();
    };
    // Permiso caducado: el cambio se apunta y se envía al volver de reconectar (no se pierde lo escrito)
    const pendiente = op => { close(); calIrAGoogle({ calOp: op }, 'guardar el cambio'); };
    const fallo = e => {
      if (e.kind === 'login') toast('El permiso de Google ha caducado.', 'error', { label: 'Reconectar', fn: () => ggLogin() }, 10000);
      else if (e.kind === 'scope') toast(e.message, 'error', { label: 'Dar permiso', fn: () => ggLogin(true) }, 15000);
      else toast(e.message || 'Google Calendar no ha aceptado el cambio.', 'error', null, 10000);
    };
    saveBtn.addEventListener('click', async () => {
      const t = titulo.value.trim(), f = fecha.value;
      if (!t) { toast('Escribe el título.', 'error'); titulo.focus(); return; }
      if (!isYmd(f)) { toast('Elige la fecha.', 'error'); return; }
      const u = isYmd(hasta.value) ? hasta.value : f;
      if (u < f) { toast('«Hasta» es anterior a la fecha de inicio.', 'error'); return; }
      const body = { summary: t, description: notas.value.trim() };
      if (todo.checked) {
        body.start = { date: f, dateTime: null, timeZone: null };
        body.end = { date: addDays(u, 1), dateTime: null, timeZone: null };
      } else {
        if (!/^\d{2}:\d{2}$/.test(hIni.value) || !/^\d{2}:\d{2}$/.test(hFin.value)) { toast('Pon la hora de inicio y de fin.', 'error'); return; }
        // Mismo día y acaba antes de empezar: es al día siguiente
        const fFin = u === f && hFin.value <= hIni.value ? addDays(f, 1) : u;
        body.start = { dateTime: f + 'T' + hIni.value + ':00', timeZone: tz, date: null };
        body.end = { dateTime: fFin + 'T' + hFin.value + ':00', timeZone: tz, date: null };
      }
      if (aviso.value !== 'custom' && (!src || aviso.value !== aviso0 || (aviso.value !== 'def' && aviso.value !== 'no' && todo.checked !== allDay0))) {
        body.reminders = aviso.value === 'def' ? { useDefault: true } : { useDefault: false, overrides: aviso.value === 'no' ? [] : [{ method: 'popup', minutes: avisoMin(aviso.value, todo.checked) }] };
      }
      // Si la repetición no cambia se deja la de Google tal cual; si cambia, se conservan los días quitados
      body.recurrence = !repetir.value ? [] : repetir.value === rec0 && rrule ? recLines.slice() : [repetir.value].concat(recOtras);
      saveBtn.disabled = true;
      saveBtn.textContent = 'Guardando…';
      // Al editar, los null (para borrar date o dateTime) solo hacen falta si cambia de «todo el día» a con hora o al revés
      if (src && todo.checked === allDay0) for (const k of ['start', 'end']) for (const x of Object.keys(body[k])) if (body[k][x] === null) delete body[k][x];
      // Sin repetición antes ni ahora: no se toca
      if (src && !recLines.length && !body.recurrence.length) delete body.recurrence;
      if (!src) {
        for (const k of ['start', 'end']) for (const x of Object.keys(body[k])) if (body[k][x] === null) delete body[k][x];
        if (!body.recurrence.length) delete body.recurrence;
      }
      const op = src
        ? { method: 'PATCH', url: CALAPI + 'calendars/' + cid + '/events/' + encodeURIComponent(src.id), body, texto: 'Evento modificado: «' + t + '»' + (serie ? ' (toda la serie)' : ''), msg: 'Evento guardado en Google Calendar' }
        : { method: 'POST', url: CALAPI + 'calendars/' + cid + '/events', body, texto: 'Evento creado: «' + t + '»', msg: 'Evento creado en Google Calendar' };
      if (!ggTokenOk()) { pendiente(op); return; }
      try {
        await ggCall(op.method, op.url, op.body);
        audit('calendario', 'cambio', op.texto);
        await tras(op.msg);
      } catch (e) {
        if (e.kind === 'login') { pendiente(op); return; }
        audit('calendario', 'error', 'No se pudo guardar el evento «' + t + '»', { detalle: [e.message || ''] });
        saveBtn.disabled = false;
        saveBtn.textContent = ev ? 'Guardar' : 'Crear evento';
        fallo(e);
      }
    });
    const borrar = async (id, pregunta, msg) => {
      if (!confirm(pregunta)) return;
      const nom = '«' + (src.summary || 'evento') + '»';
      const op = { method: 'DELETE', url: CALAPI + 'calendars/' + cid + '/events/' + encodeURIComponent(id), texto: id === src.id ? (serie ? 'Serie borrada: ' : 'Evento borrado: ') + nom : 'Evento borrado solo el ' + (ev.start || '').slice(0, 10) + ': ' + nom, msg };
      if (!ggTokenOk()) { pendiente(op); return; }
      try {
        await ggCall(op.method, op.url);
        audit('calendario', 'cambio', op.texto);
        await tras(msg);
      }
      catch (e) { if (e.kind === 'login') { pendiente(op); return; } audit('calendario', 'error', 'No se pudo borrar ' + nom, { detalle: [e.message || ''] }); fallo(e); }
    };
    const serie = !!(ev && ev.serie);
    const fld = (label, ...els) => h('div', { class: 'field' }, h('span', { class: 'field-label' }, label), ...els);
    const body = h('div', { class: 'form' },
      fld('Título', titulo),
      h('div', { class: 'form-row' }, fld('Fecha', fecha), fld('Hasta el día', hasta)),
      h('label', { class: 'check-line', for: 'ceTodo' }, todo, 'Todo el día'),
      horas,
      h('div', { class: 'form-row' }, fld('Repetir', repetir), fld('Aviso', aviso)),
      h('p', { class: 'hint' }, '«Hasta el día» es para lo que dura varios días, como un viaje; si es un solo día, déjalo igual que la fecha.'),
      fld('Notas', notas),
      serie ? h('p', { class: 'hint' }, 'Se repite: los cambios se aplican a toda la serie.') : null,
      h('div', { class: 'row-actions modal-foot' },
        ev && serie && ev.id !== ev.serie ? h('button', { type: 'button', class: 'btn danger small', onclick: () => borrar(ev.id, '¿Borrar solo el evento de este día?', 'Borrado el evento de ese día') }, 'Borrar este día') : null,
        ev ? h('button', { type: 'button', class: 'btn danger small', onclick: () => borrar(src.id, serie ? '¿Borrar toda la serie? Se puede recuperar desde la papelera de Google Calendar (30 días).' : '¿Borrar este evento? Se puede recuperar desde la papelera de Google Calendar (30 días).', 'Evento borrado') }, serie ? 'Borrar la serie' : 'Borrar') : null,
        h('span', { class: 'spacer' }),
        h('button', { type: 'button', class: 'btn subtle small', onclick: () => close() }, 'Cancelar'),
        saveBtn));
    close = openModal(ev ? 'Editar evento' : 'Nuevo evento', body);
    if (!ev) setTimeout(() => titulo.focus(), 50);
  }

  // Elegir el calendario de Google (se guarda en el almacén: vale para todos los dispositivos)
  async function openCalPicker() {
    if (!S.gg.cal) { ggLogin(true); return; }
    if (!ggTokenOk()) { pedirReconexion('Google', 'El permiso de Google ha caducado: reconecta y vuelve a elegir el calendario.', ggLogin); return; }
    let cals;
    try { cals = await calList(); } catch (e) { toast(e.message, 'error'); return; }
    if (!cals.length) { toast('No hay calendarios en los que puedas escribir.', 'error'); return; }
    const cur = calCfg();
    let close = null;
    const list = h('div', { class: 'pick-list' }, cals.map(c => h('button', {
      type: 'button', class: 'pick' + (cur && cur.calendarId === c.id ? ' on' : ''),
      onclick: () => {
        S.datos.colecciones.ajustes = Object.assign({}, S.datos.colecciones.ajustes, { calendario: { id: 'calendario', calendarId: c.id, nombre: c.nombre, color: isHex(c.color) ? c.color : null } });
        S.cal = { events: [], from: null, to: null, syncedAt: null };
        saveCal();
        saveDatos();
        close();
        toast('Calendario: ' + c.nombre);
        applyView();
        calSync({ notify: true });
      }
    }, h('span', { class: 'pick-box', style: isHex(c.color) ? 'background:' + c.color + ';border-color:' + c.color : '' }), h('span', { class: 'ev-main' }, h('span', { class: 'ev-name' }, c.nombre), h('span', { class: 'ev-what' }, c.primary ? 'Calendario principal' : '')))));
    close = openModal('Elige el calendario', h('div', { class: 'form' },
      h('p', { class: 'hint' }, 'La app leerá sus eventos y creará en él los suyos: cumpleaños y cumpledías especiales de los contactos que sigues, los gastos marcados, los santos, los festivos y los días señalados.'), list));
  }

  // ---------- contactos: cumpledías y cumpleaños ----------
  // Colección "personas": { id, name, birth: 'AAAA-MM-DD' }. Pensada para crecer
  // (p. ej. un vínculo con contactos de Google más adelante).
  const DAY = 86400000;
  const MILESTONE = 1000;
  let cdFilter = 'todo'; // todo | cumple | dias | santo

  const personas = () => Object.values(S.datos.colecciones.personas || {});
  const utcDay = ymd => { const [y, m, d] = ymd.split('-').map(Number); return Date.UTC(y, m - 1, d); };
  const todayUtc = () => { const n = new Date(); return Date.UTC(n.getFullYear(), n.getMonth(), n.getDate()); };
  const isLeap = y => (y % 4 === 0 && y % 100 !== 0) || y % 400 === 0;
  const fmtNum = n => n.toLocaleString('es-ES');
  const fmtDay = t => new Date(t).toLocaleDateString('es-ES', { day: 'numeric', month: 'short', year: 'numeric', timeZone: 'UTC' });
  const isYmd = v => /^\d{4}-\d{2}-\d{2}$/.test(v || '') && !isNaN(utcDay(v));

  function untilText(n) {
    if (n === 0) return 'hoy';
    if (n === 1) return 'mañana';
    if (n < 60) return 'en ' + n + ' días';
    if (n < 730) return 'en ' + Math.round(n / 30.44) + ' meses';
    return 'en ' + (n / 365.25).toFixed(1).replace('.', ',') + ' años';
  }

  // Próximos hitos de una persona (desde hoy, incluido): tres de días de vida y su próximo cumpleaños
  function personEvents(p, today) {
    if (/^--\d{2}-\d{2}$/.test(p.birth || '')) {
      // Sin año (contactos de Google): solo el cumpleaños, sin edad ni días de vida
      const bm = +p.birth.slice(2, 4) - 1, bd = +p.birth.slice(5, 7);
      const onYear = y => Date.UTC(y, bm, bm === 1 && bd === 29 && !isLeap(y) ? 28 : bd);
      let y = new Date(today).getUTCFullYear();
      if (onYear(y) < today) y++;
      return [{ kind: 'cumple', p, value: null, date: onYear(y), until: Math.round((onYear(y) - today) / DAY) }];
    }
    const birth = utcDay(p.birth);
    const lived = Math.round((today - birth) / DAY);
    const out = [];
    let k = Math.max(MILESTONE, Math.ceil(lived / MILESTONE) * MILESTONE);
    for (let i = 0; i < 3; i++, k += MILESTONE) out.push({ kind: 'dias', p, value: k, date: birth + k * DAY });
    const b = new Date(birth), bm = b.getUTCMonth(), bd = b.getUTCDate();
    const onYear = y => Date.UTC(y, bm, bm === 1 && bd === 29 && !isLeap(y) ? 28 : bd); // 29-F: el 28 en años no bisiestos
    let y = new Date(today).getUTCFullYear();
    if (onYear(y) < today) y++;
    out.push({ kind: 'cumple', p, value: y - b.getUTCFullYear(), date: onYear(y) });
    return out.map(e => Object.assign(e, { until: Math.round((e.date - today) / DAY) }));
  }

  // Pantalla Contactos: pestañas Agenda (contactos de Google) y Cumpledías
  const contactos = () => Object.values(S.datos.colecciones.contactos || {});
  const ctTab = () => S.ui.ctTab || (contactos().length ? 'agenda' : 'cumpledias');
  const normName = s => String(s || '').normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().replace(/\s+/g, ' ').trim();
  // Color de cada categoría de Google: el elegido por el usuario (colección "coloresContactos",
  // {id: resourceName del grupo, color}) o, si no hay, uno estable sacado del nombre
  function catColorC(name) {
    const rn = Object.entries(grupoMap()).find(([, n]) => n === name);
    const elegido = rn && ((S.datos.colecciones.coloresContactos || {})[rn[0]] || {}).color;
    if (isHex(elegido)) return elegido;
    let hsh = 0;
    for (const ch of String(name)) hsh = (hsh * 31 + ch.codePointAt(0)) >>> 0;
    return PALETTE[hsh % PALETTE.length];
  }

  function openCatColors() {
    const grupos = Object.entries(grupoMap()).sort((a, b) => a[1].localeCompare(b[1], 'es'));
    if (!grupos.length) { toast('No hay categorías en tus contactos.', 'error'); return; }
    const list = h('div', { class: 'cat-colors' });
    let open = null;
    const draw = () => list.replaceChildren(...grupos.map(([rn, name]) => {
      const color = catColorC(name);
      const row = h('div', { class: 'tm-row' },
        h('div', { class: 'tm-main' },
          h('button', { type: 'button', class: 'swatch', style: '--c:' + color, 'aria-label': 'Cambiar color de ' + name, onclick: () => { open = open === rn ? null : rn; draw(); } }),
          h('span', { class: 'cat-name' }, name)),
        open === rn ? colorPicker(color, c => {
          S.datos.colecciones.coloresContactos = Object.assign({}, S.datos.colecciones.coloresContactos, { [rn]: { id: rn, color: c } });
          saveDatos();
          open = null;
          draw();
        }) : null);
      return row;
    }));
    draw();
    openModal('Colores de las categorías', h('div', { class: 'form' },
      h('p', { class: 'hint' }, 'Solo cambia cómo se ven en la app; en Google las categorías no tienen color.'), list),
      { onClose: () => { if (S.ui.view === 'contactos') renderCumpledias(); } });
  }

  // Paleta de colores con opción de color libre
  function colorPicker(current, onPick) {
    const box = h('div', { class: 'palette' });
    for (const c of PALETTE) {
      box.append(h('button', { type: 'button', class: c.toLowerCase() === String(current).toLowerCase() ? 'sel' : '', style: '--c:' + c, 'aria-label': 'Color ' + c, onclick: () => onPick(c) }));
    }
    const custom = h('input', { type: 'color', value: isHex(current) ? current : PALETTE[0], 'aria-label': 'Color personalizado' });
    custom.addEventListener('change', () => { if (isHex(custom.value)) onPick(custom.value); });
    box.append(h('label', null, 'Otro', custom));
    return box;
  }
  // Contactos marcados para Cumpledías: colección "cumpledias" ({id: id del contacto})
  const cdMarked = id => !!(S.datos.colecciones.cumpledias || {})[id];
  function setCdMark(id, on) {
    const marks = Object.assign({}, S.datos.colecciones.cumpledias);
    if (on) marks[id] = { id }; else delete marks[id];
    S.datos.colecciones.cumpledias = marks;
    saveDatos();
  }
  let agQuery = '';
  let agCat = null; // null | '★' | nombre de categoría

  // Personas de Cumpledías: los contactos marcados (con cumpleaños) y, si quedan, las añadidas a mano antes
  function cumplePeople() {
    const google = contactos().filter(c => cdMarked(c.id) && c.cumple).map(c => ({ id: c.id, name: c.nombre, birth: c.cumple, src: 'google' }));
    const ya = new Set(google.map(p => normName(p.name)));
    const manual = personas().filter(p => isYmd(p.birth) && !ya.has(normName(p.name))).map(p => ({ id: p.id, name: p.name, birth: p.birth, src: 'manual' }));
    return google.concat(manual).sort((a, b) => a.name.localeCompare(b.name, 'es'));
  }

  // Elegir qué contactos salen en Cumpledías (solo los que tienen cumpleaños)
  function openCdPicker() {
    const all = contactos().filter(c => c.cumple).sort((a, b) => a.nombre.localeCompare(b.nombre, 'es'));
    if (!all.length) { toast(contactos().length ? 'Ningún contacto tiene cumpleaños. Añádeselo al editarlo.' : 'Primero conecta Google y lee tus contactos.', 'error'); return; }
    let q = '';
    const search = h('input', { class: 'input search', type: 'search', placeholder: 'Buscar contacto', 'aria-label': 'Buscar contacto', autocomplete: 'off' });
    const list = h('div', { class: 'pick-list' });
    const draw = () => {
      const nq = normName(q);
      list.replaceChildren(...all.filter(c => !nq || normName(c.nombre).includes(nq)).map(c => {
        const on = cdMarked(c.id);
        return h('button', { type: 'button', class: 'pick' + (on ? ' on' : ''), 'aria-pressed': on ? 'true' : 'false', onclick: () => { setCdMark(c.id, !on); draw(); } },
          h('span', { class: 'pick-box' }, on ? ICON.check() : null),
          h('span', { class: 'ev-main' }, h('span', { class: 'ev-name' }, c.nombre), h('span', { class: 'ev-what' }, cumpleText(c.cumple))));
      }));
    };
    search.addEventListener('input', () => { q = search.value; draw(); });
    draw();
    openModal('Contactos en Cumples', h('div', { class: 'form' },
      h('p', { class: 'hint' }, 'Marca los contactos cuyos cumpleaños y días de vida quieres seguir. Solo aparecen los que tienen cumpleaños en Google. También puedes marcarlos con el pastel de la Agenda.'),
      search, list), { onClose: () => renderCumpledias() });
    setTimeout(() => search.focus(), 50);
  }

  function cumpleText(cumple) {
    if (!cumple) return 'Sin cumpleaños';
    if (/^\d{4}/.test(cumple)) return fmtDay(utcDay(cumple));
    const [mm, dd] = cumple.slice(2).split('-');
    return (+dd) + ' de ' + MESES_LARGOS_CT[+mm - 1] + ' (sin año)';
  }

  function renderCumpledias() {
    const root = document.getElementById('viewContactos');
    const today = todayUtc();
    root.dataset.day = String(today);
    const tab = ctTab();
    const tabs = h('div', { class: 'seg', role: 'group', 'aria-label': 'Vista' },
      [['agenda', 'Agenda'], ['cumpledias', 'Cumples']].map(([k, label]) =>
        h('button', { type: 'button', class: tab === k ? 'on' : '', 'aria-pressed': tab === k ? 'true' : 'false', onclick: () => { S.ui.ctTab = k; saveUi(); applyView(); } }, label)));
    const head = h('div', { class: 'g-toolbar' }, tabs);
    root.replaceChildren(head, ...(tab === 'agenda' ? agendaNodes() : cumpleNodes(today)));
  }

  function agendaNodes() {
    const all = contactos().sort((a, b) => a.nombre.localeCompare(b.nombre, 'es'));
    if (!all.length) {
      return [h('section', { class: 'panel' },
        h('p', { class: 'muted empty-note' }, S.gg.clientId
          ? 'Aún no has leído tus contactos de Google.'
          : 'Conecta tu cuenta de Google en Ajustes para ver aquí tus contactos (teléfonos, correos, cumpleaños, notas y categorías).'),
        h('div', { class: 'row-actions' }, S.gg.clientId
          ? h('button', { type: 'button', class: 'btn primary small', onclick: ggRefresh }, ggConnected() ? 'Leer contactos' : 'Conectar con Google')
          : h('button', { type: 'button', class: 'btn ghost small', onclick: openSettings }, 'Ir a Ajustes')))];
    }
    const cats = [...new Set(all.flatMap(c => c.etiquetas || []))].sort((a, b) => a.localeCompare(b, 'es'));
    if (agCat && agCat !== '★' && agCat !== 'cumples' && !cats.includes(agCat)) agCat = null;
    const search = h('input', { class: 'input search', type: 'search', placeholder: 'Buscar por nombre, teléfono o correo', value: agQuery, 'aria-label': 'Buscar contactos', autocomplete: 'off' });
    const chip = (key, label, color) => h('button', {
      type: 'button', class: 'chip' + (agCat === key ? ' on' : ''), style: '--c:' + color, 'aria-pressed': agCat === key ? 'true' : 'false',
      onclick: () => { agCat = agCat === key ? null : key; renderCumpledias(); }
    }, key === null ? null : h('span', { class: 'dot' }), label);
    const chips = h('div', { class: 'chips' },
      chip(null, 'Todos', '#C9D0DC'),
      all.some(c => c.favorito) ? chip('★', 'Favoritos', '#DBF266') : null,
      all.some(c => cdMarked(c.id)) ? chip('cumples', 'En Cumples', '#E68AC4') : null,
      cats.map(c => chip(c, c, catColorC(c))),
      cats.length ? h('button', { type: 'button', class: 'btn subtle small', onclick: openCatColors, title: 'Elegir los colores de las categorías' }, 'Colores') : null);
    const count = h('span', { class: 'panel-total' });
    const list = h('div', { class: 'ev-list' });
    const draw = () => {
      const q = normName(agQuery), qd = agQuery.replace(/\D/g, '');
      const shown = all.filter(c => (agCat === null || (agCat === '★' ? c.favorito : agCat === 'cumples' ? cdMarked(c.id) : (c.etiquetas || []).includes(agCat))) &&
        (!q || normName(c.nombre).includes(q) || (c.emails || []).some(e => normName(e.valor).includes(q)) || (qd.length >= 3 && (c.telefonos || []).some(t => t.valor.replace(/\D/g, '').includes(qd)))));
      count.textContent = shown.length + (shown.length === 1 ? ' contacto' : ' contactos');
      list.replaceChildren(...shown.slice(0, 400).map(contactRow));
      if (!shown.length) list.append(h('p', { class: 'muted empty-note' }, 'Ningún contacto coincide.'));
    };
    search.addEventListener('input', () => { agQuery = search.value; draw(); });
    draw();
    const refresh = h('button', { type: 'button', class: 'btn ghost small', onclick: ggRefresh, title: S.gg.syncedAt ? 'Leídos ' + relTime(S.gg.syncedAt) : '' }, 'Actualizar desde Google');
    return [h('section', { class: 'panel' },
      h('div', { class: 'panel-head' }, search, count, refresh), chips, list)];
  }

  // Fila de la Agenda: pulsar abre la ficha; el pastel marca o desmarca para Cumples sin abrirla
  function contactRow(c) {
    const color = (c.etiquetas || []).length ? catColorC(c.etiquetas[0]) : '#9AA4B5';
    const ini = c.nombre.split(/\s+/).filter(Boolean).slice(0, 2).map(w => w[0]).join('').toUpperCase();
    const sub = [];
    if ((c.telefonos || [])[0]) sub.push(c.telefonos[0].valor);
    if ((c.emails || [])[0]) sub.push(c.emails[0].valor);
    const cake = h('button', { type: 'button', class: 'icon-btn mini cake-toggle' });
    const paint = () => {
      const on = cdMarked(c.id);
      cake.classList.toggle('on', on);
      cake.setAttribute('aria-pressed', on ? 'true' : 'false');
      cake.setAttribute('aria-label', on ? 'Quitar de Cumples' : 'Seguir en Cumples');
      cake.title = on ? 'En Cumples (pulsa para quitar)' : c.cumple ? 'Seguir en Cumples' : 'Sin cumpleaños: añádeselo con Editar';
    };
    cake.append(ICON.cake());
    cake.addEventListener('click', e => {
      e.stopPropagation();
      const on = !cdMarked(c.id);
      setCdMark(c.id, on);
      paint();
      if (on && !c.cumple) toast('Sin cumpleaños no saldrá en Cumples: añádeselo con Editar.', 'error');
    });
    paint();
    return h('div', { class: 'ev contact', onclick: () => openContacto(c.id) },
      h('span', { class: 'avatar', style: '--c:' + color }, ini || '·'),
      h('button', { type: 'button', class: 'ev-main as-btn' },
        h('span', { class: 'ev-name' }, c.nombre, c.favorito ? h('span', { class: 'star', title: 'Favorito' }, ' ★') : null),
        h('span', { class: 'ev-what' }, sub.join(' · ') || 'Sin teléfono ni correo')),
      h('span', { class: 'cat-dots' }, (c.etiquetas || []).slice(0, 4).map(e => h('span', { class: 'cat-dot', style: '--c:' + catColorC(e), title: e }))),
      cake);
  }

  // Ficha de contacto (solo lectura; se edita en Google Contactos)
  function openContacto(id) {
    const c = (S.datos.colecciones.contactos || {})[id];
    if (!c) return;
    const rows = [];
    const sect = (label, items) => { if (items.length) rows.push(h('div', { class: 'field' }, h('span', { class: 'field-label' }, label), ...items)); };
    const line = (main, tipo, href) => h('div', { class: 'ct-line' },
      href ? h('a', { href, class: 'ct-link' }, main) : h('span', null, main),
      tipo ? h('span', { class: 'ct-type' }, tipo) : null);
    sect('Teléfonos', (c.telefonos || []).map(t => line(t.valor, t.tipo, 'tel:' + t.valor.replace(/[^\d+]/g, ''))));
    sect('Correos', (c.emails || []).map(e => line(e.valor, e.tipo, /^[^\s@]+@[^\s@]+$/.test(e.valor) ? 'mailto:' + e.valor : null)));
    if (c.cumple) {
      const full = /^\d{4}/.test(c.cumple);
      const [, mm, dd] = c.cumple.replace(/^--/, '0000-').split('-');
      const txt = full ? fmtDay(utcDay(c.cumple)) : (+dd) + ' de ' + MESES_LARGOS_CT[+mm - 1];
      sect('Cumpleaños', [line(txt, full ? Math.floor((todayUtc() - utcDay(c.cumple)) / DAY / 365.2425) + ' años' : '', null)]);
    }
    if ((c.etiquetas || []).length) sect('Categorías', [h('div', { class: 'chips' }, c.etiquetas.map(e => h('span', { class: 'chip on static', style: '--c:' + catColorC(e) }, h('span', { class: 'dot' }), e)))]);
    if (c.empresa) sect('Empresa', [line(c.empresa, '', null)]);
    sect('Direcciones', (c.direcciones || []).map(d => line(d.valor, d.tipo, null)));
    if (c.notas) sect('Notas', [h('div', { class: 'note-text' }, c.notas)]);
    const gid = String(c.resourceName || '').replace(/^people\//, '');
    const mark = h('input', { type: 'checkbox', id: 'ctCd', checked: cdMarked(c.id) });
    mark.addEventListener('change', () => { setCdMark(c.id, mark.checked); if (mark.checked && !c.cumple) toast('Sin cumpleaños no saldrá en Cumples: añádeselo con Editar.', 'error'); });
    let close = null;
    const body = h('div', { class: 'form' }, ...rows,
      rows.length ? null : h('p', { class: 'muted' }, 'Este contacto no tiene más datos.'),
      h('label', { class: 'check-line', for: 'ctCd' }, mark, 'Seguir en Cumples'),
      h('div', { class: 'row-actions modal-foot' },
        h('a', { class: 'btn subtle small', href: 'https://contacts.google.com/person/' + encodeURIComponent(gid), target: '_blank', rel: 'noopener noreferrer' }, 'Abrir en Google'),
        h('span', { class: 'spacer' }),
        h('button', { type: 'button', class: 'btn primary small', onclick: () => { close(); openEditContacto(c.id); } }, ICON.edit(), 'Editar')));
    close = openModal(c.nombre + (c.favorito ? ' ★' : ''), body, { onClose: () => { if (S.ui.view === 'contactos') renderCumpledias(); } });
  }
  // Formulario de contacto (crear o editar): se guarda en Google
  const TIPOS_TEL = [['mobile', 'Móvil'], ['home', 'Casa'], ['work', 'Trabajo'], ['other', 'Otro']];
  const TIPOS_MAIL = [['home', 'Personal'], ['work', 'Trabajo'], ['other', 'Otro']];
  const TIPOS_DIR = [['home', 'Casa'], ['work', 'Trabajo'], ['other', 'Otro']];

  // guardar: al volver de reconectar, se guarda solo el borrador (lo escrito antes de que caducara el permiso)
  async function openEditContacto(id, draft, guardar) {
    let cur = id ? (S.datos.colecciones.contactos || {})[id] : null;
    if (id && !cur) { toast('Ese contacto ya no está.', 'error'); return; }
    if (!ggEnsureWrite({ edit: id || null, draft: draft || null })) return;
    // Contacto nuevo: antes, la lista al día desde Google (así no se crea otra vez uno que ya está)
    if (!id && !draft && ggTokenOk() && (!S.gg.syncedAt || Date.now() - S.gg.syncedAt > OD_FRESCO_MS)) await syncContactos().catch(() => null);
    if (cur && !cur.etag) {
      // Datos guardados por una versión anterior de la app: se releen antes de editar
      await syncContactos();
      cur = (S.datos.colecciones.contactos || {})[id];
      if (!cur || !cur.etag) { toast('No se pudo preparar el contacto para editarlo. Pulsa «Actualizar desde Google».', 'error'); return; }
    }
    const parts = cur && cur.cumple ? cur.cumple.replace(/^--/, '0-').split('-').map(Number) : null;
    const f = draft || {
      nombrePila: cur ? cur.nombrePila || (cur.apellidos ? '' : cur.nombre) : '', apellidos: cur ? cur.apellidos || '' : '',
      telefonos: cur ? cur.telefonos.map(x => ({ valor: x.valor, tipo: x.tipo, etiqueta: x.etiqueta })) : [{ valor: '', tipo: 'mobile' }],
      emails: cur ? cur.emails.map(x => ({ valor: x.valor, tipo: x.tipo, etiqueta: x.etiqueta })) : [{ valor: '', tipo: 'home' }],
      cumple: parts ? { anio: parts[0] || null, mes: parts[1], dia: parts[2] } : null,
      notas: cur ? cur.notas || '' : '',
      org: cur ? Object.assign({ nombre: '', cargo: '' }, cur.org) : { nombre: '', cargo: '' },
      direcciones: cur ? (cur.direcciones || []).map(x => ({ valor: x.valor, tipo: x.tipo, etiqueta: x.etiqueta })) : [],
      categorias: cur ? (cur.etiquetas || []).slice() : [],
      favorito: cur ? !!cur.favorito : false
    };

    const inp = (attrs, val, onInput) => {
      const el = h('input', Object.assign({ class: 'input', autocomplete: 'off' }, attrs));
      el.value = val || '';
      el.addEventListener('input', () => onInput(el.value));
      return el;
    };
    // Lista editable (teléfonos, correos, direcciones): valor + tipo + quitar
    const rowsEditor = (arr, tipos, attrs, addLabel, defTipo) => {
      const box = h('div', { class: 'rows-edit' });
      const draw = () => {
        box.replaceChildren(...arr.map((it, i) => {
          const opts = tipos.slice();
          if (it.tipo && !opts.some(o => o[0] === it.tipo)) opts.push([it.tipo, it.etiqueta || it.tipo]);
          const sel = h('select', { class: 'select', 'aria-label': 'Tipo' }, opts.map(([v, l]) => h('option', { value: v, selected: v === (it.tipo || defTipo) }, l)));
          sel.addEventListener('change', () => { it.tipo = sel.value; });
          if (!it.tipo) it.tipo = defTipo;
          return h('div', { class: 'row-edit' }, inp(attrs, it.valor, v => { it.valor = v; }), sel,
            h('button', { type: 'button', class: 'icon-btn mini', 'aria-label': 'Quitar', onclick: () => { arr.splice(i, 1); draw(); } }, ICON.close()));
        }), h('button', { type: 'button', class: 'btn subtle small add-row', onclick: () => { arr.push({ valor: '', tipo: defTipo }); draw(); } }, ICON.plus(), addLabel));
      };
      draw();
      return box;
    };

    const dia = inp({ type: 'text', inputmode: 'numeric', placeholder: 'Día', 'aria-label': 'Día', maxlength: '2' }, f.cumple ? String(f.cumple.dia) : '', () => {});
    const mes = h('select', { class: 'select', 'aria-label': 'Mes' }, h('option', { value: '' }, 'Mes'), MESES_LARGOS_CT.map((m, i) => h('option', { value: String(i + 1), selected: f.cumple && f.cumple.mes === i + 1 }, m)));
    const anio = inp({ type: 'text', inputmode: 'numeric', placeholder: 'Año', 'aria-label': 'Año', maxlength: '4' }, f.cumple && f.cumple.anio ? String(f.cumple.anio) : '', () => {});

    const cats = [...new Set(Object.values(grupoMap()).concat(f.categorias))].sort((a, b) => a.localeCompare(b, 'es'));
    const catBox = h('div', { class: 'chips' });
    const drawCats = () => catBox.replaceChildren(...cats.map(c => {
      const on = f.categorias.includes(c);
      return h('button', { type: 'button', class: 'chip' + (on ? ' on' : ''), style: '--c:' + catColorC(c), 'aria-pressed': on ? 'true' : 'false',
        onclick: () => { f.categorias = on ? f.categorias.filter(x => x !== c) : f.categorias.concat(c); drawCats(); } }, h('span', { class: 'dot' }), c);
    }));
    drawCats();
    const nuevaCat = inp({ type: 'text', placeholder: 'Nueva categoría', 'aria-label': 'Nueva categoría', maxlength: '60' }, '', () => {});
    const addCat = () => {
      const v = nuevaCat.value.trim();
      if (!v) return;
      if (!cats.includes(v)) cats.push(v);
      if (!f.categorias.includes(v)) f.categorias.push(v);
      nuevaCat.value = '';
      drawCats();
    };
    nuevaCat.addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); addCat(); } });
    const fav = h('input', { type: 'checkbox', id: 'ceFav', checked: f.favorito });
    fav.addEventListener('change', () => { f.favorito = fav.checked; });
    const notas = h('textarea', { class: 'input textarea', rows: '3', 'aria-label': 'Notas' });
    notas.value = f.notas;
    notas.addEventListener('input', () => { f.notas = notas.value; });

    let close = null;
    const saveBtn = h('button', { type: 'button', class: 'btn primary small' }, cur ? 'Guardar' : 'Crear contacto');
    const readCumple = () => {
      const d = dia.value.trim(), m = mes.value, y = anio.value.trim();
      if (!d && !m && !y) return { ok: true, val: null };
      const dn = +d, mn = +m, yn = y ? +y : null;
      const max = new Date(Date.UTC(yn || 2000, mn, 0)).getUTCDate();
      if (!(mn >= 1 && mn <= 12) || !(dn >= 1 && dn <= max) || (yn !== null && !(yn >= 1900 && yn <= new Date().getFullYear()))) return { ok: false };
      return { ok: true, val: { dia: dn, mes: mn, anio: yn } };
    };
    const save = async () => {
      const bd = readCumple();
      if (!bd.ok) { toast('Revisa la fecha de cumpleaños (día y mes; el año es opcional).', 'error'); return; }
      f.cumple = bd.val;
      if (!f.nombrePila.trim() && !f.apellidos.trim()) { toast('Escribe al menos el nombre.', 'error'); return; }
      saveBtn.disabled = true;
      saveBtn.textContent = 'Guardando…';
      try {
        await saveContacto(cur, f);
        close();
        toast(cur ? 'Contacto guardado en Google' : 'Contacto creado en Google');
        if (S.ui.view === 'contactos') renderCumpledias();
      } catch (e) {
        saveBtn.disabled = false;
        saveBtn.textContent = cur ? 'Guardar' : 'Crear contacto';
        if (e.kind === 'login' || e.kind === 'scope') {
          // Se guarda lo escrito y se vuelve aquí después de pasar por Google
          sessionStorage.setItem(GG_NEXT, JSON.stringify({ edit: id || null, draft: f, guardar: e.kind === 'login' }));
          if (e.kind === 'login') toast('El permiso de Google ha caducado: reconectando para guardar el contacto…');
          ggLogin(e.kind === 'scope');
          return;
        }
        if (e.kind === 'conflict') {
          close();
          const fresh = await reloadContacto(cur);
          toast('Este contacto cambió en Google mientras lo editabas: se ha recargado. Vuelve a hacer el cambio.', 'error', null, 10000);
          if (fresh) openEditContacto(fresh.id);
          return;
        }
        audit('contactos', 'error', 'No se pudo guardar el contacto ' + (cur ? cur.nombre : 'nuevo'), { detalle: [e.message || ''] });
        toast(e.message || 'No se pudo guardar en Google.', 'error', null, 10000);
      }
    };
    saveBtn.addEventListener('click', save);

    const fld = (label, ...els) => h('div', { class: 'field' }, h('span', { class: 'field-label' }, label), ...els);
    const body = h('div', { class: 'form' },
      h('div', { class: 'form-row' },
        fld('Nombre', inp({ type: 'text', maxlength: '80', 'aria-label': 'Nombre' }, f.nombrePila, v => { f.nombrePila = v; })),
        fld('Apellidos', inp({ type: 'text', maxlength: '80', 'aria-label': 'Apellidos' }, f.apellidos, v => { f.apellidos = v; }))),
      fld('Teléfonos', rowsEditor(f.telefonos, TIPOS_TEL, { type: 'tel', inputmode: 'tel', placeholder: 'Teléfono', 'aria-label': 'Teléfono' }, 'Añadir teléfono', 'mobile')),
      fld('Correos', rowsEditor(f.emails, TIPOS_MAIL, { type: 'email', inputmode: 'email', placeholder: 'Correo', 'aria-label': 'Correo' }, 'Añadir correo', 'home')),
      fld('Cumpleaños', h('div', { class: 'date-parts' }, dia, mes, anio), h('p', { class: 'hint' }, 'Día y mes; el año es opcional.')),
      fld('Categorías', catBox, h('div', { class: 'row-edit two' }, nuevaCat, h('button', { type: 'button', class: 'btn ghost small', onclick: addCat }, 'Añadir'))),
      h('label', { class: 'check-line', for: 'ceFav' }, fav, 'Favorito (destacado en Google)'),
      h('div', { class: 'form-row' },
        fld('Empresa', inp({ type: 'text', maxlength: '120', 'aria-label': 'Empresa' }, f.org.nombre, v => { f.org.nombre = v; })),
        fld('Cargo', inp({ type: 'text', maxlength: '120', 'aria-label': 'Cargo' }, f.org.cargo, v => { f.org.cargo = v; }))),
      fld('Direcciones', rowsEditor(f.direcciones, TIPOS_DIR, { type: 'text', placeholder: 'Dirección', 'aria-label': 'Dirección' }, 'Añadir dirección', 'home')),
      fld('Notas', notas),
      h('div', { class: 'row-actions modal-foot' },
        cur ? h('button', {
          type: 'button', class: 'btn danger small',
          onclick: async () => {
            if (!confirm('¿Borrar a ' + cur.nombre + ' de Google? Se puede recuperar en Google Contactos con «Deshacer cambios» (hasta 30 días).')) return;
            try { await deleteContacto(cur); close(); toast('Contacto borrado de Google'); renderCumpledias(); }
            catch (e) {
              if (e.kind === 'login' || e.kind === 'scope') { sessionStorage.setItem(GG_NEXT, JSON.stringify({ edit: id })); ggLogin(e.kind === 'scope'); return; }
              toast(e.message || 'No se pudo borrar.', 'error');
            }
          }
        }, 'Borrar') : null,
        h('span', { class: 'spacer' }),
        h('button', { type: 'button', class: 'btn subtle small', onclick: () => close() }, 'Cancelar'),
        saveBtn));
    close = openModal(cur ? 'Editar contacto' : 'Nuevo contacto', body);
    if (guardar) setTimeout(save, 0);
  }

  // ---------- santoral ----------
  // Los santos no van en los contactos: la app tiene su santoral y, con los nombres de los
  // contactos seguidos en Cumples, el usuario elige qué santos van al calendario (uno por nombre).
  // Colección "santos": { id: clave (nombre normalizado), nombre, fecha: 'MM-DD', genero: 'm'|'f',
  // calendario: bool, manual: bool }. Solo se guarda lo que el usuario toca; el resto sale del santoral.
  const SANTO_COLOR = '#4CC38A'; // verde (en Google, color 10 «albahaca»); el lila se confundía con el color del calendario
  // Fecha más habitual en España
  const SANTORAL = {
    '01-01': 'Manuel Manuela', '01-06': 'Reyes', '01-10': 'Gonzalo', '01-17': 'Antón', '01-19': 'Mario',
    '01-20': 'Sebastián Fabián', '01-21': 'Inés', '01-22': 'Vicente Vicenta', '01-26': 'Paula', '02-03': 'Blas Óscar',
    '02-05': 'Águeda', '02-11': 'Lourdes', '02-14': 'Valentín', '02-19': 'Álvaro', '02-26': 'Alejandro Alejandra',
    '03-09': 'Francisca', '03-13': 'Rodrigo', '03-17': 'Patricio', '03-19': 'José Josefa Josefina', '03-25': 'Encarnación Anunciación',
    '04-01': 'Hugo', '04-03': 'Ricardo', '04-04': 'Isidoro', '04-23': 'Jorge', '04-25': 'Marcos', '04-27': 'Montserrat',
    '04-29': 'Catalina', '05-03': 'Felipe', '05-13': 'Fátima', '05-15': 'Isidro', '05-17': 'Pascual', '05-30': 'Fernando',
    '06-13': 'Antonio Antonia', '06-24': 'Juan', '06-29': 'Pedro Pablo', '07-03': 'Tomás', '07-07': 'Fermín',
    '07-10': 'Cristóbal', '07-11': 'Benito', '07-13': 'Enrique', '07-16': 'Carmen', '07-21': 'Daniel', '07-22': 'Magdalena',
    '07-24': 'Cristina', '07-25': 'Santiago Jaime Jacobo', '07-26': 'Ana Joaquín', '07-29': 'Marta Beatriz', '07-31': 'Ignacio',
    '08-01': 'Alfonso', '08-03': 'Lidia', '08-05': 'Nieves', '08-07': 'Cayetano', '08-08': 'Domingo', '08-10': 'Lorenzo',
    '08-11': 'Clara Susana', '08-15': 'Asunción Paloma', '08-18': 'Elena Helena', '08-20': 'Bernardo', '08-23': 'Rosa',
    '08-24': 'Bartolomé', '08-25': 'Luis', '08-27': 'Mónica', '08-28': 'Agustín', '08-31': 'Ramón',
    '09-08': 'Natividad Nuria Covadonga', '09-12': 'María', '09-15': 'Dolores', '09-17': 'Roberto', '09-21': 'Mateo',
    '09-24': 'Mercedes', '09-29': 'Miguel Gabriel Rafael', '09-30': 'Jerónimo', '10-02': 'Ángel', '10-04': 'Francisco',
    '10-07': 'Rosario', '10-11': 'Begoña', '10-12': 'Pilar', '10-13': 'Eduardo', '10-15': 'Teresa', '10-18': 'Lucas',
    '10-19': 'Laura', '10-20': 'Irene', '10-28': 'Simón Judas', '11-03': 'Silvia', '11-04': 'Carlos', '11-09': 'Almudena',
    '11-11': 'Martín', '11-13': 'Diego', '11-15': 'Alberto', '11-22': 'Cecilia', '11-30': 'Andrés', '12-03': 'Javier',
    '12-04': 'Bárbara', '12-06': 'Nicolás', '12-08': 'Concepción Inmaculada', '12-12': 'Guadalupe', '12-13': 'Lucía',
    '12-18': 'Esperanza', '12-25': 'Noelia Belén', '12-26': 'Esteban', '12-29': 'David'
  };
  // Nombres de mujer que no acaban en "a" (los que acaban en "a" ya se tratan como de mujer)
  const SANTO_FEM = ['reyes', 'ines', 'lourdes', 'encarnacion', 'anunciacion', 'montserrat', 'carmen', 'nieves', 'asuncion',
    'natividad', 'dolores', 'mercedes', 'rosario', 'pilar', 'concepcion', 'belen', 'beatriz'];
  const SANTO_MASC = ['santiago', 'luca', 'bautista', 'judas']; // de hombre aunque acaben en "a"
  const SANTO_SANTO = ['tomas', 'domingo', 'toribio', 'tome']; // «Santo Tomás», no «San Tomás»
  // Hipocorísticos y variantes
  const SANTO_ALIAS = { paco: 'francisco', pancho: 'francisco', fran: 'francisco', manolo: 'manuel', nacho: 'ignacio', quique: 'enrique',
    rafa: 'rafael', alex: 'alejandro', lola: 'dolores', loli: 'dolores', maite: 'teresa', tere: 'teresa', chema: 'jose', pepe: 'jose',
    pepa: 'josefa', pepi: 'josefa', pili: 'pilar', merche: 'mercedes', charo: 'rosario', toni: 'antonio', tono: 'antonio',
    santi: 'santiago', xavier: 'javier', jordi: 'jorge', pau: 'pablo', joan: 'juan', josep: 'jose', marc: 'marcos', pere: 'pedro',
    nico: 'nicolas', jaume: 'jaime', cris: 'cristina', concha: 'concepcion', inma: 'inmaculada', mari: 'maria' };
  const santoGenero = clave => SANTO_FEM.includes(clave) ? 'f' : SANTO_MASC.includes(clave) ? 'm' : /a$/.test(clave) ? 'f' : 'm';
  const SANTO_IDX = (() => {
    const m = {};
    for (const [fecha, nombres] of Object.entries(SANTORAL)) for (const n of nombres.split(' ')) {
      const k = normName(n);
      if (!m[k]) m[k] = { clave: k, nombre: n, fecha, genero: santoGenero(k) };
    }
    return m;
  })();
  const santosGuardados = () => S.datos.colecciones.santos || {};
  // Santo de un nombre de pila: primero los añadidos a mano, después el santoral.
  // "María del Carmen" -> Carmen; "Juan Carlos" -> Juan; "Pepe" -> José.
  function santoDe(pila) {
    const w = normName(pila).replace(/[^a-z ]/g, ' ').split(' ').filter(x => x && !['de', 'del', 'la', 'las', 'los', 'y'].includes(x));
    if (!w.length) return null;
    const esMaria = ['maria', 'mari', 'ma', 'm'].includes(w[0]);
    const cands = [w.join(' ')].concat(esMaria && w.length > 1 ? [w.slice(1).join(' '), w[1]] : [], [w[0]], esMaria ? ['maria'] : []);
    const guard = santosGuardados();
    // Los añadidos a mano mandan, aparezcan donde aparezcan en el nombre ("Ana Gemma" -> Gemma)
    for (const c of cands.concat(w)) if (guard[c] && guard[c].manual) return Object.assign({}, guard[c], { clave: c });
    for (const c of cands) {
      const a = Object.prototype.hasOwnProperty.call(SANTO_ALIAS, c) ? SANTO_ALIAS[c] : c;
      if (SANTO_IDX[a]) return SANTO_IDX[a];
    }
    return null;
  }
  // Nombre de pila: el de Google o, si no lo hay, la primera palabra del nombre
  const pilaDe = c => (c.nombrePila || '').trim() || c.nombre.trim().split(/\s+/)[0];
  // Santos de los contactos seguidos en Cumples, uno por nombre, con lo guardado por el usuario encima
  function santosDeCumples() {
    const by = {}, sinSanto = [];
    for (const c of contactos().filter(c => cdMarked(c.id)).sort((a, b) => a.nombre.localeCompare(b.nombre, 'es'))) {
      const base = santoDe(pilaDe(c));
      if (!base) { sinSanto.push(c); continue; }
      if (!by[base.clave]) {
        const g = santosGuardados()[base.clave] || {};
        by[base.clave] = { clave: base.clave, nombre: g.nombre || base.nombre, fecha: /^\d{2}-\d{2}$/.test(g.fecha || '') ? g.fecha : base.fecha,
          genero: g.genero || base.genero, calendario: !!g.calendario, manual: !!g.manual, cambiado: !!g.fecha && !g.manual && g.fecha !== base.fecha,
          fechaSantoral: base.manual ? null : (SANTO_IDX[base.clave] || {}).fecha || null, personas: [] };
      }
      by[base.clave].personas.push(c);
    }
    // Los añadidos a mano salen siempre, aunque nadie de Cumples se llame así (para verlos y poder borrarlos)
    for (const g of Object.values(santosGuardados())) {
      if (!g.manual || by[g.id] || !/^\d{2}-\d{2}$/.test(g.fecha || '')) continue;
      by[g.id] = { clave: g.id, nombre: g.nombre, fecha: g.fecha, genero: g.genero || 'm', calendario: !!g.calendario, manual: true, cambiado: false, fechaSantoral: null, personas: [] };
    }
    const lista = Object.values(by).sort((a, b) => a.fecha.localeCompare(b.fecha) || a.nombre.localeCompare(b.nombre, 'es'));
    return { lista, sinSanto };
  }
  const santoTitulo = st => (st.genero === 'f' ? 'Santa ' : SANTO_SANTO.includes(st.clave) ? 'Santo ' : 'San ') + st.nombre;
  const santoFechaTxt = f => (+f.slice(3)) + ' de ' + MESES_LARGOS_CT[+f.slice(0, 2) - 1];
  function guardarSanto(st, cambios) {
    const rec = Object.assign({ id: st.clave, nombre: st.nombre, fecha: st.fecha, genero: st.genero, calendario: !!st.calendario, manual: !!st.manual }, cambios);
    S.datos.colecciones.santos = Object.assign({}, S.datos.colecciones.santos, { [rec.id]: rec });
    saveDatos();
  }
  // Próxima fecha (ms UTC, desde hoy incluido) de un 'MM-DD'
  function proximaFecha(mmdd, today) {
    const m = +mmdd.slice(0, 2) - 1, d = +mmdd.slice(3);
    const on = y => Date.UTC(y, m, m === 1 && d === 29 && !isLeap(y) ? 28 : d);
    const y = new Date(today).getUTCFullYear();
    return on(y) < today ? on(y + 1) : on(y);
  }

  // Editar un santo (fecha y San/Santa) o añadir uno a mano para un nombre que no está en el santoral
  function openSanto(st) {
    const nuevo = !st;
    const nombre = h('input', { class: 'input', type: 'text', maxlength: '40', 'aria-label': 'Nombre', placeholder: 'Nombre (p. ej. Zoe)', autocomplete: 'off' });
    nombre.value = st ? st.nombre : '';
    const gen = h('select', { class: 'select', 'aria-label': 'San o Santa' }, h('option', { value: 'm' }, 'San'), h('option', { value: 'f' }, 'Santa'));
    gen.value = st ? st.genero : 'm';
    nombre.addEventListener('input', () => { if (nuevo) gen.value = santoGenero(normName(nombre.value.trim())); });
    const dia = h('input', { class: 'input', type: 'text', inputmode: 'numeric', maxlength: '2', placeholder: 'Día', 'aria-label': 'Día' });
    const mes = h('select', { class: 'select', 'aria-label': 'Mes' }, h('option', { value: '' }, 'Mes'), MESES_LARGOS_CT.map((m, i) => h('option', { value: String(i + 1) }, m)));
    if (st) { dia.value = String(+st.fecha.slice(3)); mes.value = String(+st.fecha.slice(0, 2)); }
    let close = null;
    const save = () => {
      const n = nombre.value.trim().replace(/^(san|santa|santo)\s+/i, ''), dn = +dia.value.trim(), mn = +mes.value;
      if (!n) { toast('Escribe el nombre.', 'error'); return; }
      if (!(mn >= 1 && mn <= 12) || !(dn >= 1 && dn <= new Date(Date.UTC(2000, mn, 0)).getUTCDate())) { toast('Revisa el día y el mes.', 'error'); return; }
      const fecha = String(mn).padStart(2, '0') + '-' + String(dn).padStart(2, '0');
      if (nuevo) {
        const clave = normName(n).replace(/[^a-z ]/g, ' ').replace(/\s+/g, ' ').trim();
        if (!clave) { toast('Escribe el nombre.', 'error'); return; }
        guardarSanto({ clave, nombre: n, fecha, genero: gen.value, calendario: true, manual: true }, {}); // a mano: al calendario por defecto
        const st2 = santosDeCumples().lista.find(x => x.clave === clave);
        if (!st2 || !st2.personas.length) toast('Guardado y puesto en el calendario. Nadie de los que sigues en Cumples se llama ' + n + '.');
        else toast(santoTitulo(st2) + ' (en el calendario): ' + st2.personas.map(c => c.nombre).join(', '));
      } else guardarSanto(st, { nombre: st.manual ? n : st.nombre, fecha, genero: gen.value });
      close();
      renderCumpledias();
    };
    const quitar = () => {
      const rest = Object.assign({}, S.datos.colecciones.santos);
      delete rest[st.clave];
      S.datos.colecciones.santos = rest;
      saveDatos();
      close();
      renderCumpledias();
    };
    const fld = (label, ...els) => h('div', { class: 'field' }, h('span', { class: 'field-label' }, label), ...els);
    const body = h('div', { class: 'form' },
      nuevo ? h('p', { class: 'hint' }, 'Para nombres de tus contactos que no están en el santoral. Se busca por el nombre de pila (sin tildes).') : null,
      nuevo || st.manual ? fld('Nombre', nombre) : null,
      fld('Título', h('div', { class: 'santo-gen' }, gen, h('span', { class: 'muted' }, nuevo ? 'y el nombre' : st.nombre))),
      fld('Fecha', h('div', { class: 'date-parts two' }, dia, mes),
        st && st.fechaSantoral ? h('p', { class: 'hint' }, 'En el santoral: ' + santoFechaTxt(st.fechaSantoral) + '.') : null),
      h('div', { class: 'row-actions modal-foot' },
        st && st.manual ? h('button', { type: 'button', class: 'btn danger small', onclick: quitar }, 'Borrar') : null,
        st && st.cambiado ? h('button', { type: 'button', class: 'btn subtle small', onclick: () => { dia.value = String(+st.fechaSantoral.slice(3)); mes.value = String(+st.fechaSantoral.slice(0, 2)); } }, 'Fecha del santoral') : null,
        h('span', { class: 'spacer' }),
        h('button', { type: 'button', class: 'btn subtle small', onclick: () => close() }, 'Cancelar'),
        h('button', { type: 'button', class: 'btn primary small', onclick: save }, 'Guardar')));
    close = openModal(nuevo ? 'Añadir santo' : santoTitulo(st), body);
  }

  // Panel del santoral en Cumples
  function santosPanel() {
    const { lista, sinSanto } = santosDeCumples();
    const rows = lista.map(st => {
      const tog = h('button', { type: 'button', class: 'pick-box' + (st.calendario ? ' on' : ''), 'aria-pressed': st.calendario ? 'true' : 'false',
        'aria-label': (st.calendario ? 'Quitar del calendario: ' : 'Poner en el calendario: ') + santoTitulo(st), title: st.calendario ? 'En el calendario' : 'Poner en el calendario',
        onclick: () => { guardarSanto(st, { calendario: !st.calendario }); renderCumpledias(); } }, st.calendario ? ICON.check() : null);
      return h('div', { class: 'santo-row' + (st.calendario ? ' on' : '') }, tog,
        h('button', { type: 'button', class: 'ev-main as-btn', onclick: () => openSanto(st) },
          h('span', { class: 'ev-name' }, santoTitulo(st)),
          h('span', { class: 'ev-what' }, santoFechaTxt(st.fecha) + (st.cambiado ? ' (cambiada)' : '') + ' · ' + (st.personas.length ? st.personas.map(c => c.nombre).join(', ') : 'nadie de Cumples se llama así'))),
        h('button', { type: 'button', class: 'icon-btn mini', 'aria-label': 'Editar ' + santoTitulo(st), onclick: () => openSanto(st) }, ICON.edit()));
    });
    return h('section', { class: 'panel santos-panel' },
      h('div', { class: 'panel-head' }, h('h2', null, 'Santos'),
        h('button', { type: 'button', class: 'btn subtle small', onclick: () => openSanto(null) }, ICON.plus(), 'Añadir santo')),
      h('p', { class: 'hint' }, 'Los santos de los nombres de las personas que sigues, uno por nombre. Marca los que quieras en el calendario.'),
      rows.length ? h('div', { class: 'santos-list' }, rows) : h('p', { class: 'muted empty-note' }, 'Ninguna de las personas que sigues tiene un nombre del santoral.'),
      sinSanto.length ? h('p', { class: 'hint' }, 'Sin santo en el santoral: ' + sinSanto.map(c => c.nombre).join(', ') + '. Puedes añadirlo con «Añadir santo».') : null);
  }

  const MESES_LARGOS_CT = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'];

  function cumpleNodes(today) {
    const people = cumplePeople();
    // Santos elegidos para el calendario: uno por nombre
    const santos = santosDeCumples().lista.filter(st => st.calendario).map(st => {
      const date = proximaFecha(st.fecha, today);
      return { kind: 'santo', st, p: { name: santoTitulo(st) }, value: null, date, until: Math.round((date - today) / DAY) };
    });
    const all = people.flatMap(p => personEvents(p, today)).concat(santos).sort((a, b) => a.date - b.date || a.p.name.localeCompare(b.p.name, 'es'));
    const events = all.filter(e => cdFilter === 'todo' || e.kind === cdFilter);

    const t = new Date(today), ty = t.getUTCFullYear(), tm = t.getUTCMonth();
    const inMonth = events.filter(e => { const d = new Date(e.date); return d.getUTCFullYear() === ty && d.getUTCMonth() === tm; }).length;
    const inYear = events.filter(e => new Date(e.date).getUTCFullYear() === ty).length;
    const next = events[0];
    const stat = (label, value, sub, cls) => h('div', { class: 'stat' + (cls ? ' ' + cls : '') },
      h('span', { class: 'stat-label' }, label), h('span', { class: 'stat-value' }, value), h('span', { class: 'stat-sub' }, sub));

    const stats = h('div', { class: 'stats' },
      stat('Próximo', next ? (next.until === 0 ? 'Hoy' : fmtNum(next.until)) : '—', next ? (next.until === 0 ? next.p.name : (next.until === 1 ? 'día · ' : 'días · ') + next.p.name) : 'sin personas', 'accent'),
      stat('Este mes', String(inMonth), inMonth === 1 ? 'evento' : 'eventos'),
      stat('Este año', String(inYear), inYear === 1 ? 'evento' : 'eventos'),
      stat('Personas', String(people.length), people.length === 1 ? 'en la lista' : 'en la lista'));

    const filters = h('div', { class: 'seg', role: 'group', 'aria-label': 'Filtrar' },
      [['todo', 'Todo'], ['cumple', 'Cumpleaños'], ['dias', 'Días'], ['santo', 'Santos']].map(([k, label]) =>
        h('button', { type: 'button', class: cdFilter === k ? 'on' : '', 'aria-pressed': cdFilter === k ? 'true' : 'false', onclick: () => { cdFilter = k; renderCumpledias(); } }, label)));

    const list = h('div', { class: 'ev-list' });
    for (const e of events.slice(0, 20)) {
      const redondo = e.kind === 'dias' && e.value % 5000 === 0;
      const badge = e.kind === 'dias' ? fmtNum(e.value / 1000) + 'k' : e.value === null ? '' : String(e.value);
      const what = e.kind === 'santo' ? (e.st.personas.length ? 'Santo de ' + e.st.personas.map(c => c.nombre).join(', ') : 'Santo') : e.kind === 'dias' ? 'Cumple ' + fmtNum(e.value) + ' días de vida' : e.value === null ? 'Cumpleaños' : 'Cumple ' + e.value + (e.value === 1 ? ' año' : ' años');
      const kind = e.kind === 'santo' ? 'santo' : e.kind === 'cumple' ? 'cumple' : redondo ? 'redondo' : 'dias';
      list.append(h('div', { class: 'ev cd-' + kind + (e.until === 0 ? ' today' : ''), onclick: e.kind === 'santo' ? () => openSanto(e.st) : null },
        h('span', { class: 'ev-badge ' + kind, title: kind === 'santo' ? 'Santo' : kind === 'cumple' ? 'Cumpleaños' : kind === 'redondo' ? 'Cumpledías redondo (múltiplo de 5.000)' : 'Cumpledías' }, kind === 'santo' ? ICON.halo() : badge || ICON.cake()),
        h('div', { class: 'ev-main' }, h('span', { class: 'ev-name' }, e.p.name), h('span', { class: 'ev-what' }, what)),
        h('div', { class: 'ev-when' },
          h('span', { class: 'ev-date' }, fmtDay(e.date)),
          h('span', { class: 'ev-until' + (e.until === 0 ? ' now' : e.until <= 30 ? ' soon' : '') }, untilText(e.until)))));
    }
    if (!events.length) list.append(h('p', { class: 'muted empty-note' }, people.length ? 'No hay eventos con este filtro.' : 'Elige contactos (con cumpleaños) para ver sus próximos cumpledías y cumpleaños.'));

    const plist = h('div', { class: 'people' });
    for (const p of people) {
      const full = isYmd(p.birth);
      const sub = full ? fmtDay(utcDay(p.birth)) + ' · ' + fmtNum(Math.round((today - utcDay(p.birth)) / DAY)) + ' días' : 'Sin año de nacimiento';
      plist.append(h('button', { type: 'button', class: 'person', onclick: () => p.src === 'google' ? openContacto(p.id) : openPerson(p.id) },
        h('span', { class: 'person-name' }, p.name, p.src === 'manual' ? h('span', { class: 'src-tag' }, 'a mano') : null),
        h('span', { class: 'person-sub' }, sub)));
    }
    if (!people.length) plist.append(h('p', { class: 'muted empty-note' }, 'Todavía no hay nadie: pulsa «Elegir».'));

    return [stats,
      h('div', { class: 'cd-grid' },
        h('section', { class: 'panel' },
          h('div', { class: 'panel-head' }, h('h2', null, 'Próximos'), filters),
          h('div', { class: 'legend cd-legend' },
            h('span', { class: 'lg', style: '--c:#E68AC4' }, 'Cumpleaños'),
            h('span', { class: 'lg', style: '--c:' + SANTO_COLOR }, 'Santos'),
            h('span', { class: 'lg', style: '--c:#F2B35B' }, 'Cada 5.000 días'),
            h('span', { class: 'lg', style: '--c:#7FA2E0' }, 'Cada 1.000 días')),
          list),
        h('div', { class: 'cd-side' },
          h('section', { class: 'panel' },
            h('div', { class: 'panel-head' }, h('h2', null, 'Personas'),
              h('button', { type: 'button', class: 'btn subtle small', onclick: openCdPicker }, ICON.plus(), 'Elegir')),
            plist),
          santosPanel()))];
  }

  function openPerson(id) {
    const cur = id ? (S.datos.colecciones.personas || {})[id] : null;
    const name = h('input', { class: 'input', id: 'pName', type: 'text', maxlength: '60', value: cur ? cur.name : '', placeholder: 'Nombre', autocomplete: 'off' });
    const birth = h('input', { class: 'input', id: 'pBirth', type: 'date', value: cur ? cur.birth : '', max: new Date().toISOString().slice(0, 10), min: '1900-01-01' });
    let close = null;
    const save = () => {
      const n = name.value.trim(), b = birth.value;
      if (!n) { toast('Escribe un nombre.', 'error'); name.focus(); return; }
      if (!isYmd(b) || utcDay(b) > todayUtc() || b < '1900-01-01') { toast('Pon una fecha de nacimiento válida.', 'error'); birth.focus(); return; }
      const rec = { id: cur ? cur.id : 'p-' + uid(), name: n, birth: b };
      S.datos.colecciones.personas = Object.assign({}, S.datos.colecciones.personas, { [rec.id]: Object.assign({}, cur, rec) });
      saveDatos();
      close();
      renderCumpledias();
    };
    name.addEventListener('keydown', e => { if (e.key === 'Enter') save(); });
    const body = h('div', { style: 'display:flex;flex-direction:column;gap:14px' },
      h('div', { class: 'field' }, h('label', { class: 'field-label', for: 'pName' }, 'Nombre'), name),
      h('div', { class: 'field' }, h('label', { class: 'field-label', for: 'pBirth' }, 'Fecha de nacimiento'), birth),
      h('div', { class: 'row-actions modal-foot' },
        cur ? h('button', {
          type: 'button', class: 'btn danger small',
          onclick: () => {
            if (!confirm('¿Borrar a ' + cur.name + '?')) return;
            const rest = Object.assign({}, S.datos.colecciones.personas);
            delete rest[cur.id];
            S.datos.colecciones.personas = rest;
            saveDatos();
            close();
            renderCumpledias();
          }
        }, 'Borrar') : null,
        h('span', { class: 'spacer' }),
        h('button', { type: 'button', class: 'btn subtle small', onclick: () => close() }, 'Cancelar'),
        h('button', { type: 'button', class: 'btn primary small', onclick: save }, cur ? 'Guardar' : 'Añadir')));
    close = openModal(cur ? 'Editar persona' : 'Nueva persona', body);
    setTimeout(() => name.focus(), 50);
  }

  // ---------- gastos y pagos ----------
  // Colecciones: "gastos" (recurrentes) y "pagos" (historial). Cada pago guarda copia del concepto y
  // la categoría para que el historial se conserve aunque se borre el gasto.
  const CATEGORIAS = ['Seguros', 'Impuestos', 'Comunidad', 'Inversiones', 'Suscripciones', 'Consumos', 'Préstamos', 'Alquileres', 'Streaming', 'Otros'];
  const CAT_COLOR = { Seguros: '#7FA2E0', Impuestos: '#F0857A', Comunidad: '#F2B35B', Inversiones: '#8BD17C', Suscripciones: '#B39DF0',
    Consumos: '#F5D76E', 'Préstamos': '#E68AC4', Alquileres: '#D9A77A', Streaming: '#6FC3E8', Otros: '#9AA4B5' };
  const PERIODOS = { mensual: 1, bimestral: 2, trimestral: 3, semestral: 6, anual: 12 };
  const PERIODO_NOMBRE = { mensual: 'Mensual', bimestral: 'Bimestral', trimestral: 'Trimestral', semestral: 'Semestral', anual: 'Anual', personalizado: 'Meses elegidos' };
  // Color de un gasto por cada cuánto se cobra (decisión del usuario): verde mensual, amarillo cada 3-4 meses, rojo anual.
  // Por los meses de cobro al año, así vale también para «Meses elegidos».
  const PER_COLORES = [[12, '#5FCB86', 'Mensual'], [6, '#B9DA6B', 'Bimestral'], [3, '#F5D76E', 'Trimestral o cuatrimestral'], [2, '#F2A65A', 'Semestral'], [1, '#F0857A', 'Anual']];
  const perColor = g => {
    const n = Array.isArray(g.meses) && g.meses.length ? g.meses.length : 12 / (PERIODOS[g.periodicidad] || 1);
    return (PER_COLORES.find(([m]) => n >= m) || PER_COLORES[PER_COLORES.length - 1])[1];
  };
  const perLeyenda = () => h('div', { class: 'legend per-legend' }, PER_COLORES.map(([, c, l]) => h('span', { class: 'lg', style: '--c:' + c }, l)));
  // Desplegable de categorías (antes, fichas de colores)
  const catSelect = cats => {
    const sel = h('select', { class: 'select g-cat', 'aria-label': 'Categoría' }, cats.map(c => h('option', { value: c, selected: gCat === c }, c === 'Todas' ? 'Todas las categorías' : c)));
    sel.addEventListener('change', () => { gCat = sel.value; renderGastos(); });
    return sel;
  };
  const MESES_CORTOS = ['Ene', 'Feb', 'Mar', 'Abr', 'May', 'Jun', 'Jul', 'Ago', 'Sep', 'Oct', 'Nov', 'Dic'];
  const TOL_ANTES = 15, GRACIA = 20; // días: un pago cubre un vencimiento si cae entre 15 días antes y 20 después
  let gTab = 'proximos';   // proximos | historial | resumen
  let rYear = null;        // año del resumen (null: el actual)
  let gChart = null;
  let gCat = 'Todas';
  let gQ = ''; // buscador de Gastos (Próximos e Historial)
  // Campo de búsqueda que vuelve a pintar la pantalla al escribir sin perder el foco ni la posición del cursor
  function campoBuscar(valor, set, repintar, cls, placeholder) {
    const inp = h('input', { class: 'input buscar ' + cls, type: 'search', placeholder: placeholder || 'Buscar', 'aria-label': placeholder || 'Buscar', value: valor, autocomplete: 'off' });
    inp.addEventListener('input', () => {
      set(inp.value);
      const pos = inp.selectionStart;
      repintar();
      const b = document.querySelector('input.' + cls);
      if (b) { b.focus(); try { b.setSelectionRange(pos, pos); } catch (e) { /* algunos navegadores no lo admiten en type=search */ } }
    });
    return inp;
  }
  const coincide = (q, ...textos) => { const n = normName(q); return !n || n.split(' ').every(w => normName(textos.filter(Boolean).join(' ')).includes(w)); };
  let gPer = 'todos'; // todos | mensuales | periodicos
  // Mensual: se cobra todos los meses; periódico: el resto (trimestral, anual…)
  const esMensual = g => (Array.isArray(g.meses) && g.meses.length ? g.meses.length === 12 : (g.periodicidad || 'mensual') === 'mensual');
  let hYear = 'Todos';

  const gastos = () => Object.values(S.datos.colecciones.gastos || {});
  const pagos = () => Object.values(S.datos.colecciones.pagos || {});
  const fmtEur = n => (Number(n) || 0).toLocaleString('es-ES', { style: 'currency', currency: 'EUR' });
  const catColor = c => CAT_COLOR[c] || CAT_COLOR.Otros;
  // Importes escritos a mano: admite coma o punto decimal ("25,40", "25.4", "1.250,00")
  const fmtNumInput = n => (Math.round((Number(n) || 0) * 100) / 100).toFixed(2).replace('.', ',');
  function parseAmount(v) {
    let t = String(v || '').trim().replace(/\s|€/g, '');
    if (t.includes(',')) t = t.replace(/\./g, '').replace(',', '.');
    return /^\d+(\.\d+)?$/.test(t) ? parseFloat(t) : NaN;
  }
  const todayYmd = () => { const n = new Date(); return n.getFullYear() + '-' + String(n.getMonth() + 1).padStart(2, '0') + '-' + String(n.getDate()).padStart(2, '0'); };
  const mesesPara = (periodo, desde) => {
    const step = PERIODOS[periodo] || 1;
    if (step === 1) return [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12];
    const out = [];
    for (let m = ((desde - 1) % step) + 1; m <= 12; m += step) out.push(m);
    return out;
  };

  // Vencimientos (días UTC) entre dos años; el día se ajusta al último del mes si no existe (30 en febrero → 28/29)
  function vencimientos(g, y1, y2) {
    const meses = Array.isArray(g.meses) && g.meses.length ? g.meses.slice().sort((a, b) => a - b) : mesesPara(g.periodicidad, 1);
    const out = [];
    for (let y = y1; y <= y2; y++) {
      for (const m of meses) {
        const last = new Date(Date.UTC(y, m, 0)).getUTCDate();
        out.push(Date.UTC(y, m - 1, Math.min(g.dia || 1, last)));
      }
    }
    return out;
  }

  const lastPago = id => pagos().filter(p => p.gastoId === id && isYmd(p.fecha)).map(p => utcDay(p.fecha)).sort((a, b) => b - a)[0] || null;

  // Próximo vencimiento: el último pago cubre su vencimiento y toca el siguiente; sin pago, el primero desde hoy.
  // La fecha fija (proximoPago) manda mientras no haya un pago que la cubra.
  function nextDue(g, today) {
    const last = lastPago(g.id);
    if (isYmd(g.proximoPago) && !(last && last >= utcDay(g.proximoPago) - TOL_ANTES * DAY)) return utcDay(g.proximoPago);
    const y = new Date(today).getUTCFullYear();
    const v = vencimientos(g, y - 1, y + 1);
    if (!v.length) return null;
    if (last) {
      let cubierto = null;
      for (const d of v) if (last >= d - TOL_ANTES * DAY && last <= d + GRACIA * DAY) cubierto = d;
      if (cubierto !== null) {
        const sig = v.find(d => d > cubierto);
        if (sig !== undefined) return sig;
      }
    }
    const fut = v.find(d => d >= today);
    return fut !== undefined ? fut : v[v.length - 1];
  }

  // Fecha corta: sin el año si es el actual
  const shortDay = t => new Date(t).getUTCFullYear() === new Date(todayUtc()).getUTCFullYear() ? fmtDay(t).replace(/ \d{4}$/, '') : fmtDay(t);

  function dueText(n) {
    if (n < 0) return n === -1 ? 'venció ayer' : 'vencido hace ' + (-n) + ' días';
    if (n === 0) return 'hoy';
    if (n === 1) return 'mañana';
    return 'en ' + n + ' días';
  }

  function renderGastos() {
    const root = document.getElementById('viewGastos');
    const today = todayUtc();
    root.dataset.day = String(today);
    const activos = gastos().filter(g => g.activo !== false).map(g => {
      const due = nextDue(g, today);
      return { g, due, until: due === null ? null : Math.round((due - today) / DAY) };
    });
    const t = new Date(today);
    const finMes = Date.UTC(t.getUTCFullYear(), t.getUTCMonth() + 1, 0);
    const hastaFin = activos.filter(x => x.until !== null && x.until >= 0 && x.due <= finMes);
    const vencidos = activos.filter(x => x.until !== null && x.until < 0);
    // Mes que viene: todos los vencimientos de ese mes a partir del próximo de cada gasto
    // (un gasto mensual que toca este mes cuenta también su cuota del mes siguiente)
    const ini = Date.UTC(t.getUTCFullYear(), t.getUTCMonth() + 1, 1), fin = Date.UTC(t.getUTCFullYear(), t.getUTCMonth() + 2, 0);
    const mesQueViene = [];
    for (const x of activos) {
      if (x.due === null) continue;
      const y = t.getUTCFullYear();
      const fechas = new Set(vencimientos(x.g, y, y + 1).filter(d => d >= x.due));
      fechas.add(x.due);
      for (const d of fechas) if (d >= ini && d <= fin) mesQueViene.push(x);
    }
    const nombreMes = new Date(ini).toLocaleDateString('es-ES', { month: 'long', timeZone: 'UTC' });
    const sum = arr => arr.reduce((a, x) => a + (Number(x.g.importe) || 0), 0);
    const stat = (label, value, sub, cls) => h('div', { class: 'stat' + (cls ? ' ' + cls : '') },
      h('span', { class: 'stat-label' }, label), h('span', { class: 'stat-value' }, value), h('span', { class: 'stat-sub' }, sub));

    const tabs = h('div', { class: 'seg', role: 'group', 'aria-label': 'Vista' },
      [['proximos', 'Próximos'], ['historial', 'Historial'], ['resumen', 'Resumen']].map(([k, label]) =>
        h('button', { type: 'button', class: gTab === k ? 'on' : '', 'aria-pressed': gTab === k ? 'true' : 'false', onclick: () => { gTab = k; renderGastos(); } }, label)));

    const head = h('div', { class: 'g-toolbar' }, tabs,
      h('button', { type: 'button', class: 'btn ghost small', onclick: () => openPago(null) }, ICON.plus(), 'Registrar pago'));

    if (gChart) { gChart.destroy(); gChart = null; }
    if (gTab === 'resumen') {
      root.replaceChildren(head, ...resumenPanels());
      return;
    }
    if (gTab === 'historial') {
      root.replaceChildren(head, historialPanel());
      return;
    }

    const cats = ['Todas'].concat(CATEGORIAS.filter(c => gastos().some(g => g.categoria === c)));
    if (!cats.includes(gCat)) gCat = 'Todas';

    const inCat = x => (gCat === 'Todas' || x.g.categoria === gCat) && (gPer === 'todos' || (gPer === 'mensuales') === esMensual(x.g)) &&
      coincide(gQ, x.g.concepto, x.g.proveedor, x.g.categoria, x.g.notas, PERIODO_NOMBRE[x.g.periodicidad], COBROS[cobroDe(x.g)]);
    const perSeg = h('div', { class: 'seg', role: 'group', 'aria-label': 'Periodicidad' },
      [['todos', 'Todos'], ['mensuales', 'Mensuales'], ['periodicos', 'Periódicos']].map(([k, label]) =>
        h('button', { type: 'button', class: gPer === k ? 'on' : '', 'aria-pressed': gPer === k ? 'true' : 'false', onclick: () => { gPer = k; renderGastos(); } }, label)));
    const list = h('div', { class: 'ev-list' });
    const rows = activos.filter(inCat).sort((a, b) => (a.due ?? Infinity) - (b.due ?? Infinity) || a.g.concepto.localeCompare(b.g.concepto, 'es'));
    for (const x of rows) list.append(gastoRow(x.g, x.due, x.until));
    const pausados = gastos().filter(g => g.activo === false).filter(g => inCat({ g }));
    if (pausados.length) {
      list.append(h('p', { class: 'list-sep' }, 'Pausados'));
      for (const g of pausados.sort((a, b) => a.concepto.localeCompare(b.concepto, 'es'))) list.append(gastoRow(g, null, null, true));
    }
    if (!rows.length && !pausados.length) list.append(h('p', { class: 'muted empty-note' }, gastos().length ? (gQ ? 'Ningún gasto coincide con la búsqueda.' : 'No hay gastos en esta categoría.') : 'Crea tu primer gasto recurrente con «Nuevo gasto».'));

    root.replaceChildren(
      h('div', { class: 'stats three' },
        stat('Hasta fin de mes', fmtEur(sum(hastaFin)), hastaFin.length + (hastaFin.length === 1 ? ' gasto' : ' gastos'), 'accent'),
        stat('Mes que viene', fmtEur(sum(mesQueViene)), mesQueViene.length + (mesQueViene.length === 1 ? ' cobro' : ' cobros') + ' en ' + nombreMes),
        stat('Vencidos', String(vencidos.length), vencidos.length ? fmtEur(sum(vencidos)) + ' sin registrar' : 'todo al día', vencidos.length ? 'danger' : '')),
      head,
      h('section', { class: 'panel' }, h('div', { class: 'g-filtros' }, perSeg, catSelect(cats), campoBuscar(gQ, v => { gQ = v; }, renderGastos, 'g-buscar', 'Buscar gasto'), perLeyenda()), list));
  }

  // Forma de pago de un gasto ('automatico' = domiciliado, como guardaban las versiones anteriores; sin dato, domiciliado)
  const COBROS = { automatico: 'Domiciliado', debito: 'Débito', credito: 'Crédito', paypal: 'PayPal', manual: 'Manual', otros: 'Otros' };
  const cobroDe = g => COBROS[g.cobro] ? g.cobro : 'automatico';
  // Cuándo se cobra: «día 16» si es mensual; si no, día y meses («16 ene, abr, jul y oct»)
  function cuandoTxt(g) {
    const d = g.dia || 1;
    if (esMensual(g)) return 'día ' + d;
    const ms = (Array.isArray(g.meses) && g.meses.length ? g.meses : mesesPara(g.periodicidad, 1)).slice().sort((a, b) => a - b).map(m => MESES_CORTOS[m - 1].toLowerCase());
    return d + ' ' + (ms.length > 1 ? ms.slice(0, -1).join(', ') + ' y ' + ms[ms.length - 1] : ms[0]);
  }
  function gastoRow(g, due, until, paused) {
    const sub = [g.categoria || 'Otros', PERIODO_NOMBRE[g.periodicidad] || 'Mensual', cuandoTxt(g)];
    if (g.proveedor) sub.push(g.proveedor);
    const cobro = cobroDe(g);
    const cobroTxt = cobro === 'paypal' ? 'PayPal' : COBROS[cobro].toLowerCase();
    const chipCls = until === null ? '' : until < 0 ? ' late' : until === 0 ? ' now' : until <= 7 ? ' soon' : '';
    return h('div', { class: 'ev gasto' + (paused ? ' paused' : '') + (until !== null && until < 0 ? ' late' : '') },
      h('span', { class: 'cat-dot', style: '--c:' + perColor(g), title: PERIODO_NOMBRE[g.periodicidad] || 'Mensual' }),
      h('button', { type: 'button', class: 'ev-main as-btn', onclick: () => openGasto(g.id), title: 'Editar' },
        h('span', { class: 'ev-name' }, g.concepto, g.calendario ? h('span', { class: 'g-cal', title: 'En el calendario', 'aria-label': 'En el calendario' }, ICON.calendar()) : null),
        // «manual» en rojo: ese hay que pagarlo a mano
        h('span', { class: 'ev-what' }, sub.join(' · ') + ' · ', cobro === 'manual' ? h('span', { class: 'g-manual' }, 'manual') : cobroTxt)),
      h('div', { class: 'ev-when' },
        h('span', { class: 'ev-amount' }, fmtEur(g.importe)),
        paused ? h('span', { class: 'ev-until' }, 'pausado')
          : h('span', { class: 'ev-until' + chipCls, title: due ? fmtDay(due) : '' }, due ? dueText(until) + ' · ' + shortDay(due) : 'sin fecha')),
      paused ? h('span') : h('button', { type: 'button', class: 'btn ghost small', onclick: () => openPago(g.id) }, 'Pagar'));
  }

  // Resumen anual: lo pagado (historial) por mes y categoría, y previsión hasta fin de año
  function resumenPanels() {
    const today = todayUtc(), yNow = new Date(today).getUTCFullYear();
    const all = pagos().filter(p => isYmd(p.fecha));
    const years = [...new Set(all.map(p => +p.fecha.slice(0, 4)).concat(yNow))].sort((a, b) => b - a);
    if (!years.includes(rYear)) rYear = yNow;
    const y = rYear;
    const delAno = all.filter(p => +p.fecha.slice(0, 4) === y);
    const pagado = delAno.reduce((a, p) => a + (Number(p.importe) || 0), 0);
    const meses = y < yNow ? 12 : y === yNow ? new Date(today).getUTCMonth() + 1 : 0;
    // Pendiente hasta el 31 de diciembre: los vencimientos de cada gasto activo desde su próximo (vencidos incluidos)
    let pendiente = 0, nPend = 0;
    if (y === yNow) {
      const fin = Date.UTC(y, 11, 31);
      for (const g of gastos().filter(x => x.activo !== false)) {
        const due = nextDue(g, today);
        if (due === null) continue;
        const fechas = new Set(vencimientos(g, y, y).filter(d => d >= due));
        if (due <= fin) fechas.add(due);
        for (const d of fechas) if (d <= fin) { pendiente += Number(g.importe) || 0; nPend++; }
      }
    }
    const stat = (label, value, sub, cls) => h('div', { class: 'stat' + (cls ? ' ' + cls : '') },
      h('span', { class: 'stat-label' }, label), h('span', { class: 'stat-value' }, value), h('span', { class: 'stat-sub' }, sub));

    const yearChips = h('div', { class: 'chips' }, years.map(yr => h('button', {
      type: 'button', class: 'chip' + (yr === y ? ' on' : ''), style: '--c:#C9D0DC', 'aria-pressed': yr === y ? 'true' : 'false',
      onclick: () => { rYear = yr; renderGastos(); }
    }, String(yr))));

    const stats = h('div', { class: 'stats three' },
      stat('Pagado en ' + y, fmtEur(pagado), delAno.length + (delAno.length === 1 ? ' pago' : ' pagos'), 'accent'),
      stat('Media mensual', meses ? fmtEur(pagado / meses) : '—', meses ? 'en ' + meses + (meses === 1 ? ' mes' : ' meses') : 'año sin empezar'),
      y === yNow
        ? stat('Previsión del año', fmtEur(pagado + pendiente), 'quedan ' + fmtEur(pendiente) + ' en ' + nPend + (nPend === 1 ? ' cobro' : ' cobros'))
        : stat('Previsión del año', fmtEur(pagado), y < yNow ? 'año cerrado' : 'sin datos'));

    // Por categoría
    const porCat = {};
    for (const p of delAno) porCat[p.categoria || 'Otros'] = (porCat[p.categoria || 'Otros'] || 0) + (Number(p.importe) || 0);
    const cats = Object.entries(porCat).sort((a, b) => b[1] - a[1]);
    const max = cats.length ? cats[0][1] : 0;
    const catList = h('div', { class: 'cat-list' }, cats.map(([c, v]) => h('div', { class: 'cat-row' },
      h('span', { class: 'cat-dot', style: '--c:' + catColor(c) }),
      h('span', { class: 'cat-name' }, c),
      h('span', { class: 'cat-bar' }, h('span', { style: 'width:' + (max ? Math.max(2, v / max * 100) : 0).toFixed(1) + '%;--c:' + catColor(c) })),
      h('span', { class: 'cat-pct' }, (pagado ? Math.round(v / pagado * 100) : 0) + ' %'),
      h('span', { class: 'ev-amount' }, fmtEur(v)))));
    if (!cats.length) catList.append(h('p', { class: 'muted empty-note' }, 'No hay pagos registrados en ' + y + '.'));

    // Gráfico: barras apiladas por categoría y línea con el total mensual del año anterior
    const porMes = cat => Array.from({ length: 12 }, (_, m) => {
      const v = delAno.filter(p => (p.categoria || 'Otros') === cat && +p.fecha.slice(5, 7) === m + 1).reduce((a, p) => a + (Number(p.importe) || 0), 0);
      return v ? Math.round(v * 100) / 100 : null;
    });
    const prevTotals = Array.from({ length: 12 }, (_, m) => {
      const v = all.filter(p => +p.fecha.slice(0, 4) === y - 1 && +p.fecha.slice(5, 7) === m + 1).reduce((a, p) => a + (Number(p.importe) || 0), 0);
      return v ? Math.round(v * 100) / 100 : null;
    });
    const hasPrev = prevTotals.some(v => v !== null);
    const canvas = h('canvas', { 'aria-label': 'Gasto por mes en ' + y + ' por categoría' });
    const chartPanel = h('section', { class: 'panel' },
      h('div', { class: 'panel-head' }, h('h2', null, 'Por mes · ' + y),
        hasPrev ? h('div', { class: 'legend' }, h('span', { class: 'lg line' }, 'Total ' + (y - 1))) : null),
      cats.length ? h('div', { class: 'chart-box' }, canvas) : h('p', { class: 'muted empty-note' }, 'Sin datos para el gráfico.'));
    if (cats.length) {
      loadChart().then(() => {
        if (!canvas.isConnected) return;
        if (gChart) gChart.destroy();
        const datasets = cats.map(([c]) => ({ type: 'bar', label: c, data: porMes(c), backgroundColor: catColor(c), stack: 'pagos', borderRadius: 3, order: 2 }));
        if (hasPrev) datasets.push({ type: 'line', label: 'Total ' + (y - 1), data: prevTotals, borderColor: 'rgba(201, 208, 220, 0.75)', backgroundColor: 'rgba(201, 208, 220, 0.75)', borderDash: [5, 4], borderWidth: 1.5, pointRadius: 2, tension: 0.25, spanGaps: true, order: 1 });
        gChart = new Chart(canvas, {
          data: { labels: MESES_CORTOS, datasets },
          options: {
            responsive: true, maintainAspectRatio: false, animation: false,
            interaction: { mode: 'index', intersect: false },
            plugins: { legend: { display: false }, tooltip: {
              filter: it => it.raw !== null,
              callbacks: { label: ctx => ctx.dataset.label + ': ' + fmtEur(ctx.raw), footer: items => { const t = items.filter(i => i.dataset.type === 'bar').reduce((a, i) => a + (i.raw || 0), 0); return t ? 'Total ' + y + ': ' + fmtEur(t) : ''; } }
            } },
            scales: {
              x: { stacked: true, ticks: { color: '#8A94A6', font: { family: 'Manrope', size: 11 } }, grid: { display: false }, border: { display: false } },
              y: { stacked: true, beginAtZero: true, ticks: { color: '#8A94A6', font: { family: 'Manrope', size: 11 }, maxTicksLimit: 5, callback: v => v + ' €' }, grid: { color: 'rgba(255, 255, 255, 0.06)' }, border: { display: false } }
            }
          }
        });
      }).catch(e => toast(e.message, 'error'));
    }

    return [yearChips, stats, chartPanel,
      h('section', { class: 'panel' }, h('div', { class: 'panel-head' }, h('h2', null, 'Por categoría · ' + y), h('span', { class: 'panel-total' }, fmtEur(pagado))), catList)];
  }

  function historialPanel() {
    const all = pagos().filter(p => isYmd(p.fecha)).sort((a, b) => b.fecha.localeCompare(a.fecha) || a.concepto.localeCompare(b.concepto, 'es'));
    const years = ['Todos'].concat([...new Set(all.map(p => p.fecha.slice(0, 4)))].sort().reverse());
    if (!years.includes(hYear)) hYear = 'Todos';
    const cats = ['Todas'].concat(CATEGORIAS.filter(c => all.some(p => p.categoria === c)));
    if (!cats.includes(gCat)) gCat = 'Todas';
    const shown = all.filter(p => (hYear === 'Todos' || p.fecha.startsWith(hYear)) && (gCat === 'Todas' || p.categoria === gCat) && coincide(gQ, p.concepto, p.categoria, p.notas));
    const total = shown.reduce((a, p) => a + (Number(p.importe) || 0), 0);

    const chips = h('div', { class: 'chips' },
      catSelect(cats),
      campoBuscar(gQ, v => { gQ = v; }, renderGastos, 'h-buscar', 'Buscar pago'),
      h('span', { class: 'chips-sep' }),
      years.map(y => h('button', {
        type: 'button', class: 'chip' + (hYear === y ? ' on' : ''), style: '--c:#C9D0DC', 'aria-pressed': hYear === y ? 'true' : 'false',
        onclick: () => { hYear = y; renderGastos(); }
      }, y)));

    const list = h('div', { class: 'ev-list' });
    for (const p of shown) {
      list.append(h('div', { class: 'ev pago' },
        h('span', { class: 'cat-dot', style: '--c:' + catColor(p.categoria), title: p.categoria || 'Otros' }),
        h('div', { class: 'ev-main' },
          h('span', { class: 'ev-name' }, p.concepto),
          h('span', { class: 'ev-what' }, [fmtDay(utcDay(p.fecha)), p.categoria || 'Otros'].concat(p.notas ? [p.notas] : []).join(' · '))),
        h('span', { class: 'ev-amount' }, fmtEur(p.importe)),
        h('button', {
          type: 'button', class: 'icon-btn mini', 'aria-label': 'Borrar pago',
          onclick: () => {
            if (!confirm('¿Borrar el pago de «' + p.concepto + '» del ' + fmtDay(utcDay(p.fecha)) + '?')) return;
            const rest = Object.assign({}, S.datos.colecciones.pagos);
            delete rest[p.id];
            S.datos.colecciones.pagos = rest;
            saveDatos();
            renderGastos();
          }
        }, ICON.trash())));
    }
    if (!shown.length) list.append(h('p', { class: 'muted empty-note' }, all.length ? 'No hay pagos con estos filtros.' : 'Aún no hay pagos registrados.'));

    return h('section', { class: 'panel' }, chips,
      h('div', { class: 'panel-head' }, h('h2', null, shown.length + (shown.length === 1 ? ' pago' : ' pagos')), h('span', { class: 'panel-total' }, fmtEur(total))),
      list);
  }

  function putRecord(col, rec) {
    S.datos.colecciones[col] = Object.assign({}, S.datos.colecciones[col], { [rec.id]: rec });
    saveDatos();
  }

  function openGasto(id, alDia) {
    if (!id && !alDia) return conDatosAlDia(() => openGasto(null, true));
    const cur = id ? (S.datos.colecciones.gastos || {})[id] : null;
    const st = {
      periodicidad: cur && (PERIODOS[cur.periodicidad] || cur.periodicidad === 'personalizado') ? cur.periodicidad : 'mensual',
      meses: cur && Array.isArray(cur.meses) && cur.meses.length ? cur.meses.slice() : mesesPara('mensual', 1),
      cobro: cur ? cobroDe(cur) : 'automatico'
    };
    const inp = (idAttr, attrs) => h('input', Object.assign({ class: 'input', id: idAttr, autocomplete: 'off' }, attrs));
    const concepto = inp('gConcepto', { type: 'text', maxlength: '80', value: cur ? cur.concepto : '', placeholder: 'Por ejemplo: Seguro del coche' });
    const proveedor = inp('gProveedor', { type: 'text', maxlength: '80', value: cur ? cur.proveedor || '' : '', placeholder: 'Opcional' });
    const importe = inp('gImporte', { type: 'text', inputmode: 'decimal', value: cur ? fmtNumInput(cur.importe) : '', placeholder: '0,00' });
    const dia = inp('gDia', { type: 'number', min: '1', max: '31', step: '1', inputmode: 'numeric', value: String(cur ? cur.dia || 1 : new Date().getDate()) });
    const categoria = h('select', { class: 'select', id: 'gCategoria' }, CATEGORIAS.map(c => h('option', { value: c, selected: (cur ? cur.categoria : 'Otros') === c }, c)));
    const periodo = h('select', { class: 'select', id: 'gPeriodo' }, Object.entries(PERIODO_NOMBRE).map(([k, v]) => h('option', { value: k, selected: st.periodicidad === k }, v)));
    const proximo = inp('gProximo', { type: 'date', value: cur && isYmd(cur.proximoPago) ? cur.proximoPago : '' });
    const notas = h('textarea', { class: 'input textarea', id: 'gNotas', rows: '2', maxlength: '500' });
    notas.value = cur ? cur.notas || '' : '';
    const pausado = h('input', { type: 'checkbox', id: 'gPausado', checked: cur ? cur.activo === false : false });
    const enCal = h('input', { type: 'checkbox', id: 'gCal', checked: cur ? !!cur.calendario : false });

    const mesesBox = h('div', { class: 'months' });
    const drawMeses = () => mesesBox.replaceChildren(...MESES_CORTOS.map((n, i) => {
      const m = i + 1, on = st.meses.includes(m);
      return h('button', {
        type: 'button', class: 'month' + (on ? ' on' : ''), 'aria-pressed': on ? 'true' : 'false',
        onclick: () => { st.meses = on ? st.meses.filter(x => x !== m) : st.meses.concat(m).sort((a, b) => a - b); drawMeses(); }
      }, n);
    }));
    periodo.addEventListener('change', () => {
      st.periodicidad = periodo.value;
      if (st.periodicidad !== 'personalizado') st.meses = mesesPara(st.periodicidad, st.meses[0] || new Date().getMonth() + 1);
      drawMeses();
    });
    drawMeses();
    const cobroSeg = h('select', { class: 'select', id: 'gCobro', 'aria-label': 'Forma de pago' }, Object.entries(COBROS).map(([k, v]) => h('option', { value: k, selected: st.cobro === k }, v)));
    cobroSeg.addEventListener('change', () => { st.cobro = cobroSeg.value; });

    let close = null;
    const save = () => {
      const c = concepto.value.trim();
      const imp = parseAmount(importe.value);
      const d = parseInt(dia.value, 10);
      if (!c) { toast('Escribe el concepto.', 'error'); concepto.focus(); return; }
      if (!(imp >= 0)) { toast('Pon un importe válido.', 'error'); importe.focus(); return; }
      if (!(d >= 1 && d <= 31)) { toast('El día debe estar entre 1 y 31.', 'error'); dia.focus(); return; }
      if (!st.meses.length) { toast('Marca al menos un mes de cobro.', 'error'); return; }
      const igual = !cur && gastos().find(g => normName(g.concepto) === normName(c));
      if (igual && !confirm('Ya tienes un gasto «' + igual.concepto + '»' + (igual.activo === false ? ' (pausado)' : '') + '. ¿Crear otro igual?')) return;
      const rec = Object.assign({}, cur, {
        id: cur ? cur.id : 'g-' + uid(), concepto: c, proveedor: proveedor.value.trim(), categoria: categoria.value,
        importe: Math.round(imp * 100) / 100, periodicidad: st.periodicidad, meses: st.meses.slice(), dia: d,
        proximoPago: isYmd(proximo.value) ? proximo.value : null, cobro: st.cobro, notas: notas.value.trim(),
        activo: !pausado.checked, calendario: enCal.checked
      });
      if (!cur) rec.creado = Date.now();
      putRecord('gastos', rec);
      close();
      renderGastos();
    };
    const field = (label, forId, el, hint) => h('div', { class: 'field' }, h('label', { class: 'field-label', for: forId }, label), el, hint ? h('p', { class: 'hint' }, hint) : null);
    const body = h('div', { class: 'form' },
      field('Concepto', 'gConcepto', concepto),
      h('div', { class: 'form-row' }, field('Importe (€)', 'gImporte', importe), field('Categoría', 'gCategoria', categoria)),
      h('div', { class: 'form-row' }, field('Periodicidad', 'gPeriodo', periodo), field('Día de cobro', 'gDia', dia)),
      h('div', { class: 'field' }, h('span', { class: 'field-label' }, 'Meses de cobro'), mesesBox,
        h('p', { class: 'hint' }, 'Se marcan según la periodicidad; pulsa un mes para cambiarlo.')),
      field('Próximo pago fijo', 'gProximo', proximo, 'Opcional. Úsalo si te han cambiado la fecha de cobro; deja de aplicarse al registrar el pago.'),
      h('div', { class: 'form-row' }, field('Proveedor', 'gProveedor', proveedor), h('div', { class: 'field' }, h('label', { class: 'field-label', for: 'gCobro' }, 'Forma de pago'), cobroSeg)),
      field('Notas', 'gNotas', notas),
      h('label', { class: 'check-line', for: 'gCal' }, enCal, 'Mostrar en el calendario (un evento en cada vencimiento)'),
      h('label', { class: 'check-line', for: 'gPausado' }, pausado, 'Pausado (no cuenta en vencimientos ni totales)'),
      h('div', { class: 'row-actions modal-foot' },
        cur ? h('button', {
          type: 'button', class: 'btn danger small',
          onclick: () => {
            if (!confirm('¿Borrar «' + cur.concepto + '»? Los pagos ya registrados se quedan en el historial.')) return;
            const rest = Object.assign({}, S.datos.colecciones.gastos);
            delete rest[cur.id];
            S.datos.colecciones.gastos = rest;
            saveDatos();
            close();
            renderGastos();
          }
        }, 'Borrar') : null,
        h('span', { class: 'spacer' }),
        h('button', { type: 'button', class: 'btn subtle small', onclick: () => close() }, 'Cancelar'),
        h('button', { type: 'button', class: 'btn primary small', onclick: save }, cur ? 'Guardar' : 'Crear gasto')));
    close = openModal(cur ? 'Editar gasto' : 'Nuevo gasto', body);
    if (!cur) setTimeout(() => concepto.focus(), 50);
  }

  function openPago(gastoId, alDia) {
    if (!alDia) return conDatosAlDia(() => openPago(gastoId, true));
    const lista = gastos().sort((a, b) => a.concepto.localeCompare(b.concepto, 'es'));
    if (!lista.length) { toast('Primero crea un gasto.', 'error'); return; }
    const sel = h('select', { class: 'select', id: 'pgGasto' }, lista.map(g => h('option', { value: g.id, selected: g.id === gastoId }, g.concepto + (g.activo === false ? ' (pausado)' : ''))));
    const g0 = () => (S.datos.colecciones.gastos || {})[sel.value];
    const importe = h('input', { class: 'input', id: 'pgImporte', type: 'text', inputmode: 'decimal', autocomplete: 'off', value: fmtNumInput(g0().importe) });
    const fecha = h('input', { class: 'input', id: 'pgFecha', type: 'date', value: todayYmd() });
    const notas = h('input', { class: 'input', id: 'pgNotas', type: 'text', maxlength: '200', placeholder: 'Opcional', autocomplete: 'off' });
    // Si el importe no es el del gasto: ¿solo esta vez o es el importe nuevo a partir de ahora?
    let alcance = 'temporal';
    const alcanceSeg = h('div', { class: 'seg' });
    const drawAlcance = () => alcanceSeg.replaceChildren(...[['temporal', 'Solo este pago'], ['fijo', 'Nuevo importe fijo']].map(([k, v]) =>
      h('button', { type: 'button', class: alcance === k ? 'on' : '', 'aria-pressed': alcance === k ? 'true' : 'false', onclick: () => { alcance = k; drawAlcance(); } }, v)));
    drawAlcance();
    const alcanceHint = h('p', { class: 'hint' });
    const alcanceBox = h('div', { class: 'field', hidden: true }, h('span', { class: 'field-label' }, 'Este importe es distinto del habitual'), alcanceSeg, alcanceHint);
    const checkImporte = () => {
      const g = g0(), imp = parseAmount(importe.value);
      const distinto = g && imp >= 0 && Math.abs(imp - (Number(g.importe) || 0)) >= 0.005;
      alcanceBox.hidden = !distinto;
      if (distinto) alcanceHint.textContent = 'Importe habitual de «' + g.concepto + '»: ' + fmtEur(g.importe) + '. Con «Nuevo importe fijo» se actualiza el gasto para los próximos cobros.';
    };
    importe.addEventListener('input', checkImporte);
    sel.addEventListener('change', () => { importe.value = fmtNumInput(g0().importe); alcance = 'temporal'; drawAlcance(); checkImporte(); });
    let close = null;
    const save = () => {
      const g = g0();
      const imp = parseAmount(importe.value);
      if (!g) return;
      if (!(imp >= 0)) { toast('Pon un importe válido.', 'error'); importe.focus(); return; }
      if (!isYmd(fecha.value)) { toast('Pon una fecha válida.', 'error'); fecha.focus(); return; }
      const cantidad = Math.round(imp * 100) / 100;
      // ¿Ya está pagado este vencimiento? (un pago del mismo gasto a menos de 20 días)
      const dia = f => Date.parse(f + 'T00:00:00Z') / 86400000;
      const ya = Object.values(S.datos.colecciones.pagos || {}).find(p => p.gastoId === g.id && isYmd(p.fecha) && Math.abs(dia(p.fecha) - dia(fecha.value)) < 20);
      if (ya && !confirm('Ya hay un pago de «' + g.concepto + '» el ' + fmtDay(Date.parse(ya.fecha + 'T00:00:00Z')) + ' (' + fmtEur(ya.importe) + '). ¿Registrar otro?')) return;
      putRecord('pagos', { id: 'pg-' + uid(), gastoId: g.id, concepto: g.concepto, categoria: g.categoria || 'Otros', fecha: fecha.value, importe: cantidad, notas: notas.value.trim() });
      const fijo = !alcanceBox.hidden && alcance === 'fijo';
      if (fijo) putRecord('gastos', Object.assign({}, g, { importe: cantidad }));
      close();
      renderGastos();
      toast('Pago registrado: ' + g.concepto + (fijo ? '. Nuevo importe: ' + fmtEur(cantidad) : ''));
    };
    notas.addEventListener('keydown', e => { if (e.key === 'Enter') save(); });
    const field = (label, forId, el) => h('div', { class: 'field' }, h('label', { class: 'field-label', for: forId }, label), el);
    const body = h('div', { class: 'form' },
      field('Gasto', 'pgGasto', sel),
      h('div', { class: 'form-row' }, field('Fecha', 'pgFecha', fecha), field('Importe (€)', 'pgImporte', importe)),
      alcanceBox,
      field('Notas', 'pgNotas', notas),
      h('div', { class: 'row-actions modal-foot' },
        h('span', { class: 'spacer' }),
        h('button', { type: 'button', class: 'btn subtle small', onclick: () => close() }, 'Cancelar'),
        h('button', { type: 'button', class: 'btn primary small', onclick: save }, 'Registrar pago')));
    close = openModal('Registrar pago', body);
  }

  // ---------- consumos: luz, gas y agua ----------
  // Colección "consumos": un registro por factura, id "<tipo>-<fin>". Cada factura cuenta en el mes
  // en que termina el consumo (anio/mes = mes de "fin"). Los PDF van a OneDrive: facturas/AAAA/<tipo>_<fin>.pdf
  const TIPOS = {
    luz: { nombre: 'Luz', unidad: 'kWh', campo: 'kwh', color: '#F5D76E' },
    gas: { nombre: 'Gas', unidad: 'kWh', campo: 'kwh', color: '#8BD17C' },
    agua: { nombre: 'Agua', unidad: 'm³', campo: 'm3', color: '#6FC3E8' }
  };
  const MESES_LARGOS = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'];
  let cTipo = 'luz';
  let cMetric = 'coste'; // coste | consumo
  let chartObj = null;
  let chartLoading = null;
  let pdfLoading = null;

  const consumos = () => Object.values(S.datos.colecciones.consumos || {});
  const fmtCant = (n, u) => n === null || n === undefined ? '—' : (Math.round(n * 100) / 100).toLocaleString('es-ES') + ' ' + u;
  const cap = s => s.charAt(0).toUpperCase() + s.slice(1);

  // ---- lectores de facturas (texto extraído con pdf.js; se quitan los espacios antes de buscar) ----
  // Número en formato español: "1.234,56" -> 1234.56
  function numEs(s) {
    if (s === undefined || s === null) return null;
    let t = String(s).trim();
    if (t.includes(',')) t = t.replace(/\./g, '').replace(',', '.');
    const n = parseFloat(t);
    return isFinite(n) ? n : null;
  }
  const dmyToYmd = s => { const m = /^(\d{1,2})\/(\d{1,2})\/(\d{2,4})$/.exec(s || ''); if (!m) return null; const y = m[3].length === 2 ? '20' + m[3] : m[3]; return y + '-' + m[2].padStart(2, '0') + '-' + m[1].padStart(2, '0'); };
  const grab = (re, t, i = 1) => { const m = re.exec(t); return m ? m[i] : undefined; };
  // En los patrones, # es un número ("1.234,56")
  const R = s => new RegExp(s.replace(/#/g, '([\\d.]+(?:,\\d+)?)'));

  function parseFactura(text) {
    const t = text.replace(/\s+/g, '');
    const emision = dmyToYmd(grab(/Fechaemisiónfactura:?(\d{1,2}\/\d{1,2}\/\d{4})/, t) || grab(/FechaEmisión:?(\d{1,2}\/\d{1,2}\/\d{4})/, t));
    let d = null;
    if (/DATOSDELAFACTURADEELECTRICIDAD|INFORMACIÓNDELCONSUMOELÉCTRICO|RESUMENDELAFACTURADEELECTRICIDAD/.test(t)) {
      const per = /del(\d{2}\/\d{2}\/\d{4})a(\d{2}\/\d{2}\/\d{4})/.exec(t);
      d = { tipo: 'luz', inicio: per && dmyToYmd(per[1]), fin: per && dmyToYmd(per[2]),
        kwh: numEs(grab(R('ConsumoTotal#kWh'), t)),
        precioKwh: numEs(grab(R('Consumo#kWhx#Eur\\/kWh'), t, 2)),
        costeEnergia: numEs(grab(R('FacturadeElectricidad#€'), t)),
        costeServicios: numEs(grab(R('Facturadeservicios#€'), t)),
        coste: numEs(grab(R('Totalimporteapagar#€'), t) || grab(R('TOTAL#€'), t)) };
      // Formato antiguo sin factura de servicios: todo es energía
      if (d.costeEnergia === null && d.costeServicios === null && !/FACTURADESERVICIOS/.test(t)) d.costeEnergia = d.coste;
    } else if (/DATOSDELAFACTURADEGAS|RESUMENDELAFACTURADEGAS|INFORMACIÓNDELCONSUMOGAS|GASNATURA/.test(t)) {
      const per = /del(\d{2}\/\d{2}\/\d{4})al(\d{2}\/\d{2}\/\d{4})/.exec(t);
      d = { tipo: 'gas', inicio: per && dmyToYmd(per[1]), fin: per && dmyToYmd(per[2]),
        kwh: numEs(grab(R('ConsumoTotal#kWh'), t)),
        m3: numEs(grab(R('Consumo#m[³3]'), t)),
        precioKwh: numEs(grab(R('TérminoEnergíaGas#kWhx#Eur\\/kWh'), t, 2)),
        costeEnergia: numEs(grab(R('FacturadeGas#€'), t) || grab(R('TOTALIMPORTEFACTURADEGAS#€'), t) || grab(R('TOTALIMPORTEFACTURA#€'), t)),
        costeServicios: numEs(grab(R('Facturadeservicios#€'), t)),
        coste: numEs(grab(R('(?:Totalimporteapagar|TOTALAPAGAR)#€'), t)) };
    } else if (/EMIVASA|FACTURASERVICIOSMEDIOAMBIENTALES/.test(t)) {
      const per = /Lecturaanterior.*?Lecturaactual.*?(\d{2}\/\d{2}\/\d{4})(\d{2}\/\d{2}\/\d{4})/.exec(t);
      const corto = /CUOTADECONSUMOAGUA(\d{2}\/\d{2}\/\d{2})-(\d{2}\/\d{2}\/\d{2})/.exec(t);
      d = { tipo: 'agua', inicio: per ? dmyToYmd(per[1]) : corto && dmyToYmd(corto[1]), fin: per ? dmyToYmd(per[2]) : corto && dmyToYmd(corto[2]),
        m3: numEs(grab(R('Consumo#m3'), t)),
        precioM3: numEs(grab(R('CUOTADECONSUMOAGUA[\\d\\/-]+#M3x#€\\/M3'), t, 2)),
        costeEnergia: numEs(grab(R('AGUAPOTABLESubtotal:#'), t)),
        coste: numEs(grab(R('Totalfactura:?#€'), t) || grab(R('TotalFactura:?#€'), t)) };
    }
    if (!d) return null;
    // Sin resumen de servicios: se suman las facturas de servicios detalladas
    if (d.tipo !== 'agua' && d.costeServicios === null) {
      const sv = [...t.matchAll(/DETALLEDELAFACTURADESERVICIOS.*?TOTALIMPORTEFACTURA([\d.]+(?:,\d+)?)€/g)].map(m => numEs(m[1]));
      if (sv.length) d.costeServicios = Math.round(sv.reduce((a, b) => a + b, 0) * 100) / 100;
    }
    if (d.costeEnergia === null && d.coste !== null && d.costeServicios !== null) d.costeEnergia = Math.round((d.coste - d.costeServicios) * 100) / 100;
    if (d.coste === null && (d.costeEnergia !== null || d.costeServicios !== null)) d.coste = Math.round(((d.costeEnergia || 0) + (d.costeServicios || 0)) * 100) / 100;
    d.emision = emision;
    return d;
  }

  // Librerías bajo demanda (incluidas en el repo): Chart.js para gráficos, pdf.js para leer facturas
  function loadChart() {
    if (window.Chart) return Promise.resolve();
    if (!chartLoading) {
      chartLoading = new Promise((resolve, reject) => {
        const sc = document.createElement('script');
        sc.src = 'chart.umd.min.js';
        sc.onload = resolve;
        sc.onerror = () => { chartLoading = null; reject(new Error('No se pudo cargar la librería de gráficos.')); };
        document.head.append(sc);
      });
    }
    return chartLoading;
  }
  function loadPdf() {
    if (!pdfLoading) {
      pdfLoading = import('./pdf.min.mjs').then(lib => {
        lib.GlobalWorkerOptions.workerSrc = new URL('pdf.worker.min.mjs', location.href).href;
        return lib;
      });
      pdfLoading.catch(() => { pdfLoading = null; });
    }
    return pdfLoading;
  }
  async function pdfText(file) {
    const lib = await loadPdf();
    const task = lib.getDocument({ data: new Uint8Array(await file.arrayBuffer()), isEvalSupported: false });
    try {
      const doc = await task.promise;
      let out = '';
      for (let i = 1; i <= doc.numPages; i++) {
        const tc = await (await doc.getPage(i)).getTextContent();
        for (const it of tc.items) out += it.str + (it.hasEOL ? '\n' : ' ');
        out += '\n';
      }
      return out;
    } finally {
      task.destroy();
    }
  }

  // Ficheros en la carpeta de la app de OneDrive
  const graphPath = path => 'https://graph.microsoft.com/v1.0/me/drive/special/approot:/' + path.split('/').map(encodeURIComponent).join('/');
  async function odPutFile(path, blob) {
    const token = await odToken();
    const r = await graphFetch(graphPath(path) + ':/content', { method: 'PUT', headers: { Authorization: 'Bearer ' + token, 'Content-Type': 'application/pdf' }, body: blob });
    if (r.status === 401) throw new OdError('login', 'La sesión de OneDrive ha caducado. Vuelve a conectar.');
    if (!r.ok) throw new OdError('http', 'OneDrive no aceptó el fichero (' + r.status + ').');
  }
  async function odOpenFile(path) {
    const w = window.open('', '_blank'); // se abre ya, con el clic, para que el navegador no la bloquee
    try {
      const token = await odToken();
      const r = await graphFetch(graphPath(path), { headers: { Authorization: 'Bearer ' + token } });
      if (r.status === 404) throw new OdError('http', 'La factura ya no está en OneDrive.');
      if (!r.ok) throw new OdError('http', 'No se pudo abrir la factura (' + r.status + ').');
      const url = (await r.json())['@microsoft.graph.downloadUrl'];
      const blob = await (await graphFetch(url)).blob();
      const obj = URL.createObjectURL(new Blob([blob], { type: 'application/pdf' }));
      if (w) w.location.href = obj; else location.href = obj;
      setTimeout(() => URL.revokeObjectURL(obj), 120000);
    } catch (e) {
      if (w) w.close();
      if (e.kind === 'login') pedirReconexion('OneDrive', 'La sesión de OneDrive ha caducado: reconecta para abrir la factura.', odConnect);
      else toast(e.message || 'No se pudo abrir la factura.', 'error');
    }
  }

  function pickFacturas() {
    const input = h('input', { type: 'file', accept: 'application/pdf,.pdf', multiple: true, hidden: true });
    input.addEventListener('change', () => { const fs = [...input.files]; input.remove(); if (fs.length) uploadFacturas(fs); });
    document.body.append(input);
    input.click();
  }

  async function uploadFacturas(files) {
    const nuevas = [], actualizadas = [], fallos = [];
    let sinPdf = 0;
    toast(files.length === 1 ? 'Leyendo la factura…' : 'Leyendo ' + files.length + ' facturas…');
    for (const file of files) {
      try {
        if (file.size > 4 * 1024 * 1024) throw new Error('ocupa más de 4 MB');
        const d = parseFactura(await pdfText(file));
        if (!d || !d.fin) throw new Error('no se reconoce el formato');
        const id = d.tipo + '-' + d.fin;
        const prev = (S.datos.colecciones.consumos || {})[id];
        const rec = Object.assign({ notas: '', factura: null }, prev, { id, tipo: d.tipo, anio: +d.fin.slice(0, 4), mes: +d.fin.slice(5, 7) });
        for (const [k, v] of Object.entries(d)) if (k !== 'tipo' && v !== null && v !== undefined) rec[k] = v;
        if (odConnected()) {
          const path = 'facturas/' + rec.anio + '/' + d.tipo + '_' + d.fin + '.pdf';
          try { await odPutFile(path, file); rec.factura = path; }
          catch (e) { sinPdf++; if (e.kind === 'login') S.odState = 'login'; }
        } else sinPdf++;
        S.datos.colecciones.consumos = Object.assign({}, S.datos.colecciones.consumos, { [id]: rec });
        (prev ? actualizadas : nuevas).push(rec);
      } catch (e) {
        fallos.push(file.name + ' (' + (e.message || 'error') + ')');
      }
    }
    if (nuevas.length || actualizadas.length) saveDatos();
    // Si todas las facturas son del mismo tipo, se muestra ese tipo
    const tipos = new Set(nuevas.concat(actualizadas).map(r => r.tipo));
    if (tipos.size === 1) cTipo = [...tipos][0];
    renderConsumos();
    const partes = [];
    if (nuevas.length) partes.push(nuevas.length + (nuevas.length === 1 ? ' factura añadida' : ' facturas añadidas'));
    if (actualizadas.length) partes.push(actualizadas.length + (actualizadas.length === 1 ? ' actualizada' : ' actualizadas'));
    if (partes.length) toast(cap(partes.join(', ')) + '.');
    if (sinPdf) toast(odConnected() ? 'No se pudieron guardar ' + sinPdf + ' PDF en OneDrive; los datos sí se han guardado.' : 'Datos guardados. Conecta OneDrive para guardar también los PDF.', 'error', null, 8000);
    if (fallos.length) toast('No se pudieron leer: ' + fallos.slice(0, 3).join(', ') + (fallos.length > 3 ? ' y ' + (fallos.length - 3) + ' más' : '') + '.', 'error', null, 10000);
  }

  // Próxima factura: fecha por la duración habitual del periodo; importe por el mismo periodo del año
  // pasado y por la media de las tres últimas
  function estimate(list) {
    const dated = list.filter(c => isYmd(c.fin)).sort((a, b) => a.fin.localeCompare(b.fin));
    if (dated.length < 2) return null;
    const last = dated[dated.length - 1];
    const gaps = dated.slice(-6).map((c, i, a) => i ? (utcDay(c.fin) - utcDay(a[i - 1].fin)) / DAY : null).filter(Boolean).sort((a, b) => a - b);
    const gap = gaps[Math.floor(gaps.length / 2)];
    const next = utcDay(last.fin) + gap * DAY;
    const yearAgo = next - 365 * DAY;
    const prevYear = dated.filter(c => c.coste !== null && Math.abs(utcDay(c.fin) - yearAgo) <= Math.min(25, gap / 2) * DAY)
      .sort((a, b) => Math.abs(utcDay(a.fin) - yearAgo) - Math.abs(utcDay(b.fin) - yearAgo))[0] || null;
    const last3 = dated.filter(c => c.coste !== null).slice(-3);
    const avg = last3.length ? last3.reduce((a, c) => a + c.coste, 0) / last3.length : null;
    const value = prevYear && avg !== null ? (prevYear.coste + avg) / 2 : prevYear ? prevYear.coste : avg;
    return { next, gap, prevYear, avg, n: last3.length, value };
  }

  // ---- coche: trayectos exportados de MyPeugeot (CSV) ----
  // Colección "trayectos": un registro por trayecto, id "AAAA-MM-DD-HHMM" (fecha y hora de salida; el CSV
  // no trae identificador). Reimportar periodos que se solapan no duplica nada.
  const COCHE = { nombre: 'Coche', color: '#B79CF0' };
  let kMetric = 'gasto'; // gasto | repostado | km | l100
  let kAbiertos = null;  // meses desplegados en el historial ("AAAA-MM"); null: el más reciente
  const trayectos = () => Object.values(S.datos.colecciones.trayectos || {});
  const fmtKm = n => (Math.round((n || 0) * 10) / 10).toLocaleString('es-ES') + '\u00a0km';
  const fmtL100 = (l, km) => km > 0 && l > 0 ? (Math.round(l / km * 1000) / 10).toLocaleString('es-ES', { minimumFractionDigits: 1 }) + '\u00a0l/100\u00a0km' : null;
  const fmtMin = m => m === null || m === undefined ? '' : m < 60 ? m + ' min' : Math.floor(m / 60) + ' h ' + String(m % 60).padStart(2, '0') + ' min';

  // Número con punto o coma decimal ("6.9", "6,9", "1.234,5")
  function numFlex(v) {
    let t = String(v || '').trim().replace(/\s|€/g, '');
    if (!t) return null;
    if (t.includes(',') && t.includes('.')) t = t.replace(/\./g, '').replace(',', '.');
    else t = t.replace(',', '.');
    return /^-?\d+(\.\d+)?$/.test(t) ? parseFloat(t) : null;
  }
  // Línea de CSV con comillas ("a;b" cuenta como un campo)
  function csvLine(line, sep) {
    const out = [];
    let cur = '', q = false;
    for (let i = 0; i < line.length; i++) {
      const ch = line[i];
      if (q) {
        if (ch === '"' && line[i + 1] === '"') { cur += '"'; i++; }
        else if (ch === '"') q = false;
        else cur += ch;
      } else if (ch === '"') q = true;
      else if (ch === sep) { out.push(cur); cur = ''; }
      else cur += ch;
    }
    out.push(cur);
    return out.map(x => x.trim());
  }
  const normCab = s => String(s || '').normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().replace(/\s+/g, ' ').trim();
  const horaHm = v => { const m = /^(\d{1,2}):(\d{2})/.exec(String(v || '').trim()); return m && +m[1] < 24 && +m[2] < 60 ? m[1].padStart(2, '0') + ':' + m[2] : null; };
  function fechaYmd(v) {
    const t = String(v || '').trim();
    let m = /^(\d{1,2})[/.-](\d{1,2})[/.-](\d{4})$/.exec(t);
    const ymd = m ? m[3] + '-' + m[2].padStart(2, '0') + '-' + m[1].padStart(2, '0') : (/^\d{4}-\d{2}-\d{2}/.exec(t) || [''])[0];
    return isYmd(ymd) ? ymd : null;
  }
  function coords(v) {
    const m = /(-?\d{1,3}(?:\.\d+)?)\s*[,;]\s*(-?\d{1,3}(?:\.\d+)?)/.exec(String(v || ''));
    return m ? [Math.round(+m[1] * 1e5) / 1e5, Math.round(+m[2] * 1e5) / 1e5] : null;
  }

  // Lee el CSV de MyPeugeot. Las columnas se buscan por su nombre, no por su posición.
  function parseTrayectos(text) {
    const lines = text.replace(/^﻿/, '').split(/\r?\n/).filter(l => l.trim());
    const hi = lines.findIndex(l => { const n = normCab(l); return n.includes('fecha') && n.includes('distancia'); });
    if (hi < 0) throw new Error('no parece un fichero de trayectos de MyPeugeot');
    const head = lines[hi];
    const sep = head.includes('\t') ? '\t' : head.split(';').length > 2 ? ';' : ',';
    const cab = csvLine(head, sep).map(normCab);
    const col = (...claves) => cab.findIndex(c => claves.some(k => c.startsWith(k)));
    const ix = {
      fecha: col('fecha'), salida: col('hora de salida'), llegada: col('hora de llegada'), dur: col('duracion'),
      origen: col('direccion de origen', 'origen'), destino: col('direccion de destino', 'destino'),
      km: col('distancia'), consumo: col('consumo'), precio: col('precio'), coste: col('coste')
    };
    if (ix.fecha < 0 || ix.salida < 0 || ix.km < 0) throw new Error('faltan la fecha, la hora de salida o la distancia');
    const out = [];
    for (const line of lines.slice(hi + 1)) {
      const f = csvLine(line, sep);
      const val = k => ix[k] >= 0 ? f[ix[k]] : '';
      const fecha = fechaYmd(val('fecha')), salida = horaHm(val('salida')), km = numFlex(val('km'));
      if (!fecha || !salida || km === null) continue;
      const llegada = horaHm(val('llegada'));
      let min = null;
      const d = /^(\d+):(\d{2})/.exec(val('dur'));
      if (d) min = +d[1] * 60 + +d[2];
      else if (llegada) { const a = +salida.slice(0, 2) * 60 + +salida.slice(3), b = +llegada.slice(0, 2) * 60 + +llegada.slice(3); min = (b - a + 1440) % 1440; }
      const consumo = numFlex(val('consumo')), precio = numFlex(val('precio'));
      let coste = numFlex(val('coste'));
      const litros = consumo !== null ? Math.round(km * consumo / 100 * 1000) / 1000 : null;
      if (coste === null && litros !== null && precio !== null) coste = Math.round(litros * precio * 100) / 100;
      out.push({ id: fecha + '-' + salida.replace(':', ''), fecha, salida, llegada, min, km, consumo, litros, precio, coste,
        origen: coords(val('origen')), destino: coords(val('destino')) });
    }
    return out;
  }
  // Texto del fichero: UTF-8 y, si no lo es, Windows-1252
  async function leerTexto(file) {
    const buf = await file.arrayBuffer();
    try { return new TextDecoder('utf-8', { fatal: true }).decode(buf); }
    catch (e) { return new TextDecoder('windows-1252').decode(buf); }
  }

  function pickTrayectos() {
    const input = h('input', { type: 'file', accept: '.csv,text/csv,text/plain', multiple: true, hidden: true });
    input.addEventListener('change', () => { const fs = [...input.files]; input.remove(); if (fs.length) importTrayectos(fs); });
    document.body.append(input);
    input.click();
  }
  async function importTrayectos(files) {
    const cols = Object.assign({}, S.datos.colecciones.trayectos);
    let nuevos = 0, cambiados = 0, iguales = 0;
    const fallos = [];
    for (const file of files) {
      try {
        if (file.size > 10 * 1024 * 1024) throw new Error('ocupa más de 10 MB');
        const lista = parseTrayectos(await leerTexto(file));
        if (!lista.length) throw new Error('no trae trayectos');
        for (const t of lista) {
          const prev = cols[t.id];
          if (!prev) nuevos++;
          else if (JSON.stringify(prev) === JSON.stringify(t)) { iguales++; continue; }
          else cambiados++;
          cols[t.id] = t;
        }
      } catch (e) {
        fallos.push(file.name + ' (' + (e.message || 'error') + ')');
      }
    }
    if (nuevos || cambiados) {
      S.datos.colecciones.trayectos = cols;
      saveDatos();
    }
    cTipo = 'coche';
    kAbiertos = null;
    kHist = 'trayectos';
    if (S.ui.view === 'consumos') applyView();
    const partes = [];
    if (nuevos) partes.push(plural(nuevos, 'trayecto nuevo', 'trayectos nuevos'));
    if (cambiados) partes.push(plural(cambiados, 'actualizado', 'actualizados'));
    if (iguales) partes.push(iguales + ' ya estaban');
    if (partes.length) toast(cap(partes.join(', ')) + '.');
    if (fallos.length) toast('No se pudieron leer: ' + fallos.slice(0, 3).join(', ') + (fallos.length > 3 ? ' y ' + (fallos.length - 3) + ' más' : '') + '.', 'error', null, 10000);
  }

  // Suma de una lista de trayectos (el consumo medio sale de litros entre km, solo de los que tienen consumo)
  function sumaTray(list) {
    const r = { n: list.length, km: 0, coste: 0, litros: 0, kmL: 0 };
    for (const t of list) {
      r.km += t.km || 0;
      r.coste += t.coste || 0;
      if (t.litros !== null && t.litros !== undefined) { r.litros += t.litros; r.kmL += t.km || 0; }
    }
    return r;
  }

  // ---- coche: repostajes apuntados a mano ----
  // Colección "repostajes": {id, fecha, litros, importe, lleno, km (cuentakilómetros) | null, gasolinera, notas}.
  // Sin llenar el depósito, el consumo de un repostaje suelto no es fiable; el de un periodo largo, sí:
  // entre el primer repostaje A y el último B del periodo, litros = los echados después de A hasta B incluido,
  // km = cuentakilómetros (B - A) o, si falta, los trayectos importados entre las dos fechas.
  // El error es la diferencia de nivel del depósito entre A y B (cero si los dos fueron a lleno).
  const repostajes = () => Object.values(S.datos.colecciones.repostajes || {});
  const ordRep = (a, b) => a.fecha.localeCompare(b.fecha) || (a.km || 0) - (b.km || 0) || a.id.localeCompare(b.id);
  const fmtLitros = l => (Math.round((l || 0) * 10) / 10).toLocaleString('es-ES') + ' l';
  const fmtEurL = n => n.toLocaleString('es-ES', { minimumFractionDigits: 3, maximumFractionDigits: 3 }) + ' €/l';
  let kHist = 'trayectos'; // trayectos | repostajes

  function consumoReal(reps, desde) {
    const list = reps.filter(r => !desde || r.fecha >= desde).sort(ordRep);
    if (list.length < 2) return null;
    const a = list[0], b = list[list.length - 1];
    const litros = list.slice(1).reduce((s, r) => s + (r.litros || 0), 0);
    const pagado = list.slice(1).reduce((s, r) => s + (r.importe || 0), 0);
    let km = null, fuente = 'cuentakilómetros';
    if (a.km && b.km && b.km > a.km) km = b.km - a.km;
    else {
      const tr = trayectos().filter(t => t.fecha > a.fecha && t.fecha <= b.fecha);
      if (tr.length) { km = sumaTray(tr).km; fuente = 'trayectos importados'; }
    }
    if (!km || !litros) return null;
    const tr = trayectos().filter(t => t.fecha > a.fecha && t.fecha <= b.fecha);
    const sp = sumaTray(tr);
    return { l100: litros / km * 100, km, litros, pagado, eurKm: pagado / km, exacto: !!(a.lleno && b.lleno), fuente, desde: a.fecha, hasta: b.fecha,
      peugeot: sp.kmL > 0 && sp.litros > 0 ? sp.litros / sp.kmL * 100 : null };
  }

  // Lo gastado del depósito (no lo repostado): litros de cada trayecto según MyPeugeot, corregidos con el
  // consumo real (real / MyPeugeot), al precio medio pagado en los repostajes de alrededor (60 días antes y
  // 30 después). Sin repostajes, el coste de MyPeugeot (con el precio por litro puesto en su app).
  function gastoCtx() {
    const reps = repostajes().sort(ordRep);
    const cr = consumoReal(reps, new Date(todayUtc() - 91 * DAY).toISOString().slice(0, 10)) || consumoReal(reps, null);
    let factor = cr && cr.peugeot ? cr.l100 / cr.peugeot : 1;
    if (!(factor > 0.6 && factor < 1.6)) factor = 1;
    return { reps, factor, precios: new Map() };
  }
  function precioEn(fecha, ctx) {
    if (ctx.precios.has(fecha)) return ctx.precios.get(fecha);
    const t = utcDay(fecha);
    const cerca = ctx.reps.filter(r => { const d = (utcDay(r.fecha) - t) / DAY; return d >= -60 && d <= 30; });
    const l = cerca.reduce((a, r) => a + r.litros, 0);
    const p = l > 0 ? cerca.reduce((a, r) => a + r.importe, 0) / l : null;
    ctx.precios.set(fecha, p);
    return p;
  }
  function gastoDe(list, ctx) {
    let litros = 0, coste = 0;
    for (const t of list) {
      if (t.litros === null || t.litros === undefined) { coste += t.coste || 0; continue; }
      const l = t.litros * ctx.factor;
      const p = precioEn(t.fecha, ctx);
      litros += l;
      coste += p !== null ? l * p : (t.coste || 0) * ctx.factor;
    }
    return { litros, coste };
  }

  function openRepostaje(id, alDia) {
    if (!id && !alDia) return conDatosAlDia(() => openRepostaje(null, true));
    const cur = id ? (S.datos.colecciones.repostajes || {})[id] : null;
    const inp = (idAttr, attrs) => h('input', Object.assign({ class: 'input', id: idAttr, autocomplete: 'off' }, attrs));
    const fecha = inp('rFecha', { type: 'date', value: cur ? cur.fecha : todayYmd(), max: todayYmd() });
    const litros = inp('rLitros', { type: 'text', inputmode: 'decimal', placeholder: '0,00', value: cur ? String(cur.litros).replace('.', ',') : '' });
    const importe = inp('rImporte', { type: 'text', inputmode: 'decimal', placeholder: '0,00', value: cur ? fmtNumInput(cur.importe) : '' });
    const km = inp('rKm', { type: 'text', inputmode: 'numeric', placeholder: 'Opcional', value: cur && cur.km ? String(cur.km) : '' });
    const gasolinera = inp('rGasolinera', { type: 'text', maxlength: '80', placeholder: 'Opcional', value: cur ? cur.gasolinera || '' : '' });
    const notas = inp('rNotas', { type: 'text', maxlength: '200', placeholder: 'Opcional', value: cur ? cur.notas || '' : '' });
    const lleno = h('input', { type: 'checkbox', id: 'rLleno' });
    lleno.checked = !!(cur && cur.lleno);
    const precio = h('p', { class: 'hint' });
    const calc = () => {
      const l = parseAmount(litros.value), e = parseAmount(importe.value);
      precio.textContent = l > 0 && e > 0 ? 'Precio: ' + fmtEurL(e / l) : 'El precio por litro se calcula solo.';
    };
    litros.addEventListener('input', calc);
    importe.addEventListener('input', calc);
    calc();
    let close = null;
    const save = () => {
      if (!isYmd(fecha.value)) { toast('Pon la fecha del repostaje.', 'error'); fecha.focus(); return; }
      const l = parseAmount(litros.value), e = parseAmount(importe.value);
      if (!(l > 0)) { toast('Pon los litros.', 'error'); litros.focus(); return; }
      if (!(e > 0)) { toast('Pon el importe.', 'error'); importe.focus(); return; }
      const kmTxt = km.value.trim().replace(/[.\s]/g, '');
      if (kmTxt && !/^\d+$/.test(kmTxt)) { toast('Los km del cuentakilómetros, sin decimales.', 'error'); km.focus(); return; }
      const k = kmTxt ? +kmTxt : null;
      const recId = cur ? cur.id : 'r' + Date.now().toString(36) + Math.random().toString(36).slice(2, 5);
      if (k) {
        const otros = repostajes().filter(r => r.id !== recId && r.km);
        if (otros.some(r => (r.fecha < fecha.value && r.km > k) || (r.fecha > fecha.value && r.km < k))) {
          toast('Esos km no cuadran con los de otros repostajes: revisa la fecha o los km.', 'error'); km.focus(); return;
        }
      }
      const igual = !cur && repostajes().find(r => r.fecha === fecha.value && Math.abs((r.importe || 0) - e) < 0.005);
      if (igual && !confirm('Ya hay un repostaje el ' + fmtDay(Date.parse(igual.fecha + 'T00:00:00Z')) + ' de ' + fmtEur(igual.importe) + '. ¿Apuntar otro?')) return;
      const rec = { id: recId, fecha: fecha.value, litros: Math.round(l * 100) / 100, importe: Math.round(e * 100) / 100, lleno: lleno.checked, km: k,
        gasolinera: gasolinera.value.trim(), notas: notas.value.trim() };
      S.datos.colecciones.repostajes = Object.assign({}, S.datos.colecciones.repostajes, { [recId]: rec });
      saveDatos();
      cTipo = 'coche';
      kHist = 'repostajes';
      close();
      if (S.ui.view === 'consumos') applyView();
      if (!cur) toast('Repostaje apuntado.');
    };
    const borrar = () => {
      if (!confirm('¿Borrar el repostaje del ' + fmtDay(utcDay(cur.fecha)) + '?')) return;
      const rest = Object.assign({}, S.datos.colecciones.repostajes);
      delete rest[cur.id];
      S.datos.colecciones.repostajes = rest;
      saveDatos();
      close();
      renderConsumos();
    };
    const fld = (label, forId, el) => h('div', { class: 'field' }, h('label', { class: 'field-label', for: forId }, label), el);
    const body = h('div', { class: 'form' },
      h('div', { class: 'form-row' }, fld('Fecha', 'rFecha', fecha), fld('Km del cuentakilómetros', 'rKm', km)),
      h('p', { class: 'hint' }, 'Los km los ves en el cuadro o en MyPeugeot. Si los apuntas, el consumo real sale más exacto.'),
      h('div', { class: 'form-row' }, fld('Litros', 'rLitros', litros), fld('Importe (€)', 'rImporte', importe)),
      precio,
      h('label', { class: 'check-line', for: 'rLleno' }, lleno, 'Depósito lleno'),
      fld('Gasolinera', 'rGasolinera', gasolinera),
      fld('Notas', 'rNotas', notas),
      h('div', { class: 'row-actions modal-foot' },
        cur ? h('button', { type: 'button', class: 'btn danger small', onclick: borrar }, 'Borrar') : null,
        h('span', { class: 'spacer' }),
        h('button', { type: 'button', class: 'btn subtle small', onclick: () => close() }, 'Cancelar'),
        h('button', { type: 'button', class: 'btn primary small', onclick: save }, cur ? 'Guardar' : 'Apuntar')));
    close = openModal(cur ? 'Editar repostaje' : 'Repostaje', body);
    if (!cur) setTimeout(() => litros.focus(), 50);
  }

  function renderCoche(root, cards) {
    const all = trayectos();
    const reps = repostajes();
    const ctx = gastoCtx();
    const hoy = new Date(todayUtc());
    const y = hoy.getUTCFullYear(), mHoy = hoy.getUTCMonth() + 1;
    const mesKey = t => t.fecha.slice(0, 7);
    const deMes = (yr, m) => all.filter(t => +t.fecha.slice(0, 4) === yr && +t.fecha.slice(5, 7) === m);
    const repMes = (yr, m) => reps.filter(r => +r.fecha.slice(0, 4) === yr && (!m || +r.fecha.slice(5, 7) === m));

    // Resumen: este mes, lo que va de año y consumo real
    const bloque = (label, list, rlist) => {
      const sm = sumaTray(list), g = gastoDe(list, ctx);
      const pag = rlist.reduce((a, r) => a + r.importe, 0), lit = rlist.reduce((a, r) => a + r.litros, 0);
      return h('div', { class: 'est-main' },
        h('span', { class: 'stat-label' }, label),
        h('span', { class: 'est-value' }, sm.n ? fmtEur(g.coste) : '—'),
        h('span', { class: 'stat-sub' }, sm.n ? [fmtKm(sm.km), plural(sm.n, 'trayecto'), g.litros ? fmtLitros(g.litros) + ' gastados' : null].filter(Boolean).join(' · ') : 'sin trayectos importados'),
        reps.length ? h('span', { class: 'stat-sub' }, rlist.length ? 'Repostado: ' + [fmtEur(pag), plural(rlist.length, 'vez', 'veces'), fmtEurL(pag / lit)].join(' · ') : 'Repostado: nada') : null);
    };
    const hace3 = new Date(todayUtc() - 91 * DAY).toISOString().slice(0, 10);
    let cr = consumoReal(reps, hace3), periodo = 'últimos 3 meses';
    if (!cr) { cr = consumoReal(reps, null); periodo = 'desde el primer repostaje'; }
    let realBlock = null;
    if (reps.length) {
      const partes = [];
      if (cr) {
        partes.push(periodo + ', ' + fmtKm(cr.km) + ' (' + cr.fuente + ')');
        if (cr.peugeot) {
          const dif = Math.round((cr.l100 / cr.peugeot - 1) * 100);
          partes.push('MyPeugeot ' + (Math.round(cr.peugeot * 10) / 10).toLocaleString('es-ES') + ' (' + (dif > 0 ? '+' : '') + dif + ' %)');
        }
        partes.push(cr.eurKm.toLocaleString('es-ES', { maximumFractionDigits: 3 }) + ' €/km');
      }
      realBlock = h('div', { class: 'est-main' },
        h('span', { class: 'stat-label' }, 'Consumo real'),
        h('span', { class: 'est-value' }, cr ? (Math.round(cr.l100 * 10) / 10).toLocaleString('es-ES', { minimumFractionDigits: 1 }) + ' l/100 km' : '—'),
        h('span', { class: 'stat-sub' }, cr ? partes.join(' · ') : 'Hace falta otro repostaje, con los km del cuentakilómetros o con los trayectos importados.'),
        cr && !cr.exacto && cr.km < 3000 ? h('span', { class: 'stat-sub' }, 'Orientativo: con pocos km pesa cómo estaba el depósito.') : null);
    }
    const resumen = all.length || reps.length ? h('section', { class: 'panel estimate car-sum' },
      bloque(cap(MESES_LARGOS[mHoy - 1]) + ' ' + y, deMes(y, mHoy), repMes(y, mHoy)),
      bloque('Año ' + y, all.filter(t => +t.fecha.slice(0, 4) === y), repMes(y)),
      realBlock) : null;

    // Gráfico: este año frente al anterior, por mes
    const serie = yr => Array.from({ length: 12 }, (_, m) => {
      if (kMetric === 'repostado') {
        const rl = repMes(yr, m + 1);
        return rl.length ? Math.round(rl.reduce((a, r) => a + r.importe, 0) * 100) / 100 : null;
      }
      const list = deMes(yr, m + 1);
      if (!list.length) return null;
      const s = sumaTray(list);
      if (kMetric === 'l100') return s.kmL > 0 && s.litros > 0 ? Math.round(s.litros / s.kmL * 1000) / 10 : null;
      return Math.round((kMetric === 'km' ? s.km : gastoDe(list, ctx).coste) * 100) / 100;
    });
    const cur = serie(y), prev = serie(y - 1);
    const hasData = cur.some(v => v !== null) || prev.some(v => v !== null);
    const metricSeg = h('div', { class: 'seg', role: 'group', 'aria-label': 'Ver' },
      [['gasto', 'Gasto'], ['repostado', 'Repostado'], ['km', 'Km'], ['l100', 'L/100 km']].map(([k, label]) => h('button', { type: 'button', class: kMetric === k ? 'on' : '', 'aria-pressed': kMetric === k ? 'true' : 'false', onclick: () => { kMetric = k; renderConsumos(); } }, label)));
    const canvas = h('canvas', { 'aria-label': 'Gráfico del coche: ' + y + ' frente a ' + (y - 1) });
    const vacio = { repostado: 'No hay repostajes de estos dos años.', gasto: 'No hay trayectos de estos dos años.', km: 'No hay trayectos de estos dos años.', l100: 'No hay trayectos de estos dos años.' };
    const chartPanel = h('section', { class: 'panel' },
      h('div', { class: 'panel-head' }, h('h2', null, 'Coche · ' + (y - 1) + ' y ' + y),
        h('div', { class: 'legend' }, h('span', { class: 'lg prev' }, String(y - 1)), h('span', { class: 'lg cur', style: '--c:' + COCHE.color }, String(y))),
        metricSeg),
      kMetric === 'gasto' ? h('p', { class: 'hint' }, reps.length ? 'Lo gastado del depósito: km × consumo real × precio pagado al repostar.' : 'Con el precio por litro puesto en MyPeugeot; apunta tus repostajes para usar el real.') : null,
      kMetric === 'l100' ? h('p', { class: 'hint' }, 'Consumo según MyPeugeot.') : null,
      hasData ? h('div', { class: 'chart-box' }, canvas) : h('p', { class: 'muted empty-note' }, vacio[kMetric]));

    // Historial: trayectos (por meses desplegables) o repostajes
    const rows = h('div', { class: 'ev-list' });
    if (kHist === 'trayectos') {
      const meses = [...new Set(all.map(mesKey))].sort().reverse();
      if (!kAbiertos) kAbiertos = new Set(meses.slice(0, 1));
      const borrar = ids => {
        const rest = Object.assign({}, S.datos.colecciones.trayectos);
        for (const id of ids) delete rest[id];
        S.datos.colecciones.trayectos = rest;
        saveDatos();
        renderConsumos();
      };
      for (const mk of meses) {
        const list = all.filter(t => mesKey(t) === mk).sort((a, b) => b.id.localeCompare(a.id));
        const s = sumaTray(list);
        const abierto = kAbiertos.has(mk);
        const nombre = cap(MESES_LARGOS[+mk.slice(5, 7) - 1]) + ' ' + mk.slice(0, 4);
        const toggle = () => { if (abierto) kAbiertos.delete(mk); else kAbiertos.add(mk); renderConsumos(); };
        rows.append(h('div', { class: 'ev consumo car-mes' + (abierto ? ' open' : '') },
          h('button', { type: 'button', class: 'ev-main as-btn', 'aria-expanded': abierto ? 'true' : 'false', onclick: toggle },
            h('span', { class: 'ev-name' }, nombre),
            h('span', { class: 'ev-what' }, [plural(s.n, 'trayecto'), fmtKm(s.km), fmtL100(s.litros, s.kmL)].filter(Boolean).join(' · '))),
          h('span', { class: 'ev-amount' }, fmtEur(gastoDe(list, ctx).coste)),
          h('div', { class: 'row-tools' },
            h('button', { type: 'button', class: 'icon-btn mini car-chev', 'aria-label': abierto ? 'Ocultar trayectos' : 'Ver trayectos', title: abierto ? 'Ocultar trayectos' : 'Ver trayectos', onclick: toggle }, ICON.right()),
            h('button', { type: 'button', class: 'icon-btn mini', 'aria-label': 'Borrar el mes', title: 'Borrar el mes',
              onclick: () => { if (confirm('¿Borrar los ' + plural(s.n, 'trayecto') + ' de ' + nombre.toLowerCase() + '? Puedes volver a importarlos.')) borrar(list.map(t => t.id)); } }, ICON.trash()))));
        if (!abierto) continue;
        const sub = h('div', { class: 'car-trips' });
        for (const t of list) {
          const dia = new Date(utcDay(t.fecha)).toLocaleDateString('es-ES', { weekday: 'short', day: 'numeric', month: 'short', timeZone: 'UTC' });
          sub.append(h('div', { class: 'ev consumo car-trip' },
            h('div', { class: 'ev-main' },
              h('span', { class: 'ev-name' }, cap(dia) + ' · ' + t.salida + (t.llegada ? ' → ' + t.llegada : '')),
              h('span', { class: 'ev-what' }, [fmtMin(t.min), fmtKm(t.km), t.consumo !== null && t.consumo !== undefined ? t.consumo.toLocaleString('es-ES') + ' l/100 km' : null].filter(Boolean).join(' · '))),
            h('span', { class: 'ev-amount' }, t.litros !== null && t.litros !== undefined || t.coste ? fmtEur(gastoDe([t], ctx).coste) : '—'),
            h('div', { class: 'row-tools' },
              h('button', { type: 'button', class: 'icon-btn mini', 'aria-label': 'Borrar trayecto', title: 'Borrar trayecto',
                onclick: () => { if (confirm('¿Borrar el trayecto del ' + dia + ' a las ' + t.salida + '?')) borrar([t.id]); } }, ICON.trash()))));
        }
        rows.append(sub);
      }
      if (!meses.length) rows.append(h('p', { class: 'muted empty-note' },
        'En la app MyPeugeot: Conducción → Gestionar tus trayectos → los tres puntos de arriba → Exportar, en CSV. Guárdalo en Archivos o en OneDrive y pulsa Importar trayectos.'));
    } else {
      const ord = reps.slice().sort(ordRep);
      for (let i = ord.length - 1; i >= 0; i--) {
        const r = ord[i], ant = ord[i - 1];
        const det = [fmtLitros(r.litros), fmtEurL(r.importe / r.litros)];
        if (r.km) det.push(r.km.toLocaleString('es-ES') + ' km');
        if (r.lleno) det.push('lleno');
        // Consumo del tramo: solo exacto de lleno a lleno con los km de los dos
        if (ant && r.lleno && ant.lleno && r.km && ant.km && r.km > ant.km) det.push('tramo ' + (Math.round(r.litros / (r.km - ant.km) * 1000) / 10).toLocaleString('es-ES') + ' l/100 km');
        if (r.gasolinera) det.push(r.gasolinera);
        rows.append(h('div', { class: 'ev consumo' },
          h('button', { type: 'button', class: 'ev-main as-btn', onclick: () => openRepostaje(r.id) },
            h('span', { class: 'ev-name' }, cap(new Date(utcDay(r.fecha)).toLocaleDateString('es-ES', { weekday: 'short', day: 'numeric', month: 'short', year: 'numeric', timeZone: 'UTC' }))),
            h('span', { class: 'ev-what' }, det.join(' · '))),
          h('span', { class: 'ev-amount' }, fmtEur(r.importe)),
          h('div', { class: 'row-tools' },
            h('button', { type: 'button', class: 'icon-btn mini', 'aria-label': 'Editar', title: 'Editar', onclick: () => openRepostaje(r.id) }, ICON.edit()))));
      }
      if (!ord.length) rows.append(h('p', { class: 'muted empty-note' },
        'Apunta cada repostaje con el botón Repostar: litros e importe del tique y, si puedes, los km del cuadro.'));
    }

    const histSeg = h('div', { class: 'seg', role: 'group', 'aria-label': 'Historial' },
      [['trayectos', 'Trayectos'], ['repostajes', 'Repostajes']].map(([k, label]) => h('button', { type: 'button', class: kHist === k ? 'on' : '', 'aria-pressed': kHist === k ? 'true' : 'false', onclick: () => { kHist = k; renderConsumos(); } }, label)));
    const toolbar = h('div', { class: 'g-toolbar' }, histSeg,
      h('div', { class: 'row-actions' },
        kHist === 'trayectos'
          ? h('button', { type: 'button', class: 'btn ghost small', onclick: pickTrayectos }, ICON.file(), 'Importar trayectos')
          : h('button', { type: 'button', class: 'btn ghost small', onclick: () => openRepostaje(null) }, ICON.plus(), 'Repostar')));

    root.replaceChildren(...[cards, resumen, chartPanel,
      h('section', { class: 'panel' }, h('div', { class: 'panel-head' }, h('h2', null, 'Historial · Coche')), toolbar, rows)].filter(Boolean));

    if (chartObj) { chartObj.destroy(); chartObj = null; }
    if (hasData) {
      const fmt = v => kMetric === 'km' ? fmtKm(v) : kMetric === 'l100' ? v.toLocaleString('es-ES') + ' l/100 km' : fmtEur(v);
      drawBars(canvas, prev, cur, y, COCHE.color, fmt, v => kMetric === 'gasto' || kMetric === 'repostado' ? v + ' €' : v);
    }
  }

  // Barras por mes: año anterior en gris y este año en el color del tipo
  function drawBars(canvas, prev, cur, y, color, fmt, tick) {
    loadChart().then(() => {
      if (!canvas.isConnected) return;
      chartObj = new Chart(canvas, {
        type: 'bar',
        data: { labels: MESES_CORTOS, datasets: [
          { label: String(y - 1), data: prev, backgroundColor: 'rgba(154, 164, 181, 0.32)', borderRadius: 4 },
          { label: String(y), data: cur, backgroundColor: color, borderRadius: 4 }
        ] },
        options: {
          responsive: true, maintainAspectRatio: false, animation: false,
          interaction: { mode: 'index', intersect: false },
          plugins: { legend: { display: false }, tooltip: { callbacks: { label: ctx => ctx.dataset.label + ': ' + (ctx.raw === null ? '—' : fmt(ctx.raw)) } } },
          scales: {
            x: { ticks: { color: '#8A94A6', font: { family: 'Manrope', size: 11 } }, grid: { display: false }, border: { display: false } },
            y: { beginAtZero: true, ticks: { color: '#8A94A6', font: { family: 'Manrope', size: 11 }, maxTicksLimit: 5, callback: tick }, grid: { color: 'rgba(255, 255, 255, 0.06)' }, border: { display: false } }
          }
        }
      });
    }).catch(e => toast(e.message, 'error'));
  }

  // kWh medidos por el Homey (vía Heima, solo en casa) en el periodo de cada factura de luz, para comprobarla.
  // Se piden como mucho cada 10 minutos; fuera de casa no sale nada.
  let homeyKwh = { url: '', ts: 0, datos: {}, pidiendo: false };
  function pedirHomeyKwh(lista) {
    const url = heimaUrl();
    if (!url || homeyKwh.pidiendo) return;
    const per = lista.filter(c => isYmd(c.inicio) && isYmd(c.fin) && c.inicio <= c.fin).map(c => c.inicio + '_' + c.fin).slice(0, 60);
    if (!per.length) return;
    if (homeyKwh.url === url && Date.now() - homeyKwh.ts < 10 * 60000 && per.every(p => p in homeyKwh.datos)) return;
    homeyKwh.pidiendo = true;
    const ctl = new AbortController();
    const t = setTimeout(() => ctl.abort(), 5000);
    fetch(url + 'api/domotica/kwh?p=' + per.join(','), { cache: 'no-store', signal: ctl.signal })
      .then(r => r.ok ? r.json() : null).catch(() => null)
      .then(j => {
        clearTimeout(t);
        const datos = {};
        for (const p of per) datos[p] = j && j.periodos && j.periodos[p] && typeof j.periodos[p].kwh === 'number' ? j.periodos[p] : null;
        const habia = homeyKwh.url === url && JSON.stringify(per.map(p => homeyKwh.datos[p] || null)) === JSON.stringify(per.map(p => datos[p]));
        homeyKwh = { url, ts: Date.now(), datos, pidiendo: false };
        if (!habia && S.ui.view === 'consumos' && cTipo === 'luz') renderConsumos();
      });
  }
  function homeyChip(c) {
    if (cTipo !== 'luz' || !isYmd(c.inicio) || !isYmd(c.fin)) return null;
    const d = homeyKwh.url === heimaUrl() ? homeyKwh.datos[c.inicio + '_' + c.fin] : null;
    if (!d) return null;
    const completo = d.dias_con_datos >= d.dias;
    let txt = 'Homey: ' + fmtCant(d.kwh, 'kWh') + (completo ? '' : ' (' + d.dias_con_datos + ' de ' + d.dias + ' días)');
    let cls = 'homey-kwh';
    if (completo && typeof c.kwh === 'number' && c.kwh > 0) {
      const dif = (c.kwh - d.kwh) / d.kwh;
      if (Math.abs(dif) >= 0.05) { cls += ' descuadre'; txt += ' · factura ' + (dif > 0 ? '+' : '') + Math.round(dif * 100) + ' %'; }
      else { cls += ' cuadra'; txt += ' · cuadra'; }
    }
    return h('span', { class: cls, title: 'Lo que midió el Homey (contador general) en el periodo de la factura' }, txt);
  }

  function renderConsumos() {
    const root = document.getElementById('viewConsumos');
    root.dataset.day = String(todayUtc());
    const all = consumos();
    const byTipo = t => all.filter(c => c.tipo === t);
    const latest = t => byTipo(t).filter(c => isYmd(c.fin)).sort((a, b) => b.fin.localeCompare(a.fin))[0] || null;

    const pick = (k, color, nombre, valor, sub) => h('button', { type: 'button', class: 'stat tipo-pick' + (cTipo === k ? ' on' : ''), style: '--c:' + color, 'aria-pressed': cTipo === k ? 'true' : 'false',
      onclick: () => { cTipo = k; applyView(); } },
      h('span', { class: 'stat-label' }, nombre),
      h('span', { class: 'stat-value' }, valor),
      h('span', { class: 'stat-sub' }, sub));
    const cards = h('div', { class: 'stats picks' }, Object.entries(TIPOS).map(([k, T]) => {
      const l = latest(k);
      return pick(k, T.color, T.nombre, l && l.coste !== null ? fmtEur(l.coste) : '—', l ? MESES_CORTOS[l.mes - 1].toLowerCase() + ' ' + l.anio : 'sin datos');
    }));
    // Coche: lo gastado del depósito el último mes con trayectos (no lo repostado)
    const tray = trayectos();
    const mk = tray.reduce((m, t) => t.fecha.slice(0, 7) > m ? t.fecha.slice(0, 7) : m, '');
    const tMes = mk ? tray.filter(t => t.fecha.startsWith(mk)) : [];
    cards.append(pick('coche', COCHE.color, COCHE.nombre, mk ? fmtEur(gastoDe(tMes, gastoCtx()).coste) : '—',
      mk ? MESES_CORTOS[+mk.slice(5, 7) - 1].toLowerCase() + ' ' + mk.slice(0, 4) + ' · ' + fmtKm(sumaTray(tMes).km) : 'sin trayectos'));
    if (cTipo === 'coche') return renderCoche(root, cards);

    const T = TIPOS[cTipo];
    const list = byTipo(cTipo);
    const est = estimate(list);
    const estPanel = est && est.value !== null ? h('section', { class: 'panel estimate' },
      h('div', { class: 'est-main' },
        h('span', { class: 'stat-label' }, 'Próxima factura (estimada)'),
        h('span', { class: 'est-value' }, '≈ ' + fmtEur(est.value)),
        h('span', { class: 'stat-sub' }, 'Consumo hasta ~' + fmtDay(est.next).replace(/ \d{4}$/, '') + ' · periodo habitual de ' + Math.round(est.gap) + ' días')),
      h('div', { class: 'est-parts' },
        h('span', null, 'Mismo periodo del año pasado: ', h('strong', null, est.prevYear ? fmtEur(est.prevYear.coste) : '—')),
        h('span', null, 'Media de las ' + est.n + ' últimas: ', h('strong', null, est.avg !== null ? fmtEur(est.avg) : '—')))) : null;

    // Gráfico: este año frente al anterior, por mes
    const y = new Date(todayUtc()).getUTCFullYear();
    const field = cMetric === 'coste' ? 'coste' : T.campo;
    const serie = yr => Array.from({ length: 12 }, (_, m) => {
      const vals = list.filter(c => c.anio === yr && c.mes === m + 1 && c[field] !== null && c[field] !== undefined).map(c => c[field]);
      return vals.length ? Math.round(vals.reduce((a, b) => a + b, 0) * 100) / 100 : null;
    });
    const cur = serie(y), prev = serie(y - 1);
    const hasData = cur.some(v => v !== null) || prev.some(v => v !== null);
    const metricSeg = h('div', { class: 'seg', role: 'group', 'aria-label': 'Ver' },
      [['coste', 'Coste'], ['consumo', 'Consumo']].map(([k, label]) => h('button', { type: 'button', class: cMetric === k ? 'on' : '', 'aria-pressed': cMetric === k ? 'true' : 'false', onclick: () => { cMetric = k; renderConsumos(); } }, label)));
    const canvas = h('canvas', { 'aria-label': 'Gráfico de ' + T.nombre.toLowerCase() + ': ' + y + ' frente a ' + (y - 1) });
    const chartPanel = h('section', { class: 'panel' },
      h('div', { class: 'panel-head' }, h('h2', null, T.nombre + ' · ' + (y - 1) + ' y ' + y),
        h('div', { class: 'legend' }, h('span', { class: 'lg prev' }, String(y - 1)), h('span', { class: 'lg cur', style: '--c:' + T.color }, String(y))),
        metricSeg),
      hasData ? h('div', { class: 'chart-box' }, canvas) : h('p', { class: 'muted empty-note' }, cMetric === 'coste' ? 'No hay importes de estos dos años.' : 'No hay datos de consumo de estos dos años.'));

    // Historial
    const rows = h('div', { class: 'ev-list' });
    const sorted = list.slice().sort((a, b) => (b.fin || '').localeCompare(a.fin || '') || b.anio - a.anio || b.mes - a.mes);
    for (const c of sorted) {
      const periodo = isYmd(c.inicio) && isYmd(c.fin)
        ? fmtDay(utcDay(c.inicio)).replace(/ \d{4}$/, '') + ' → ' + fmtDay(utcDay(c.fin)) + ' · ' + Math.round((utcDay(c.fin) - utcDay(c.inicio)) / DAY) + ' días'
        : isYmd(c.fin) ? 'Hasta el ' + fmtDay(utcDay(c.fin)) : '';
      const detalle = [];
      if (c[T.campo] !== null && c[T.campo] !== undefined) detalle.push(fmtCant(c[T.campo], T.unidad));
      const precio = cTipo === 'agua' ? c.precioM3 : c.precioKwh;
      if (precio) detalle.push(precio.toLocaleString('es-ES', { maximumFractionDigits: 6 }) + ' €/' + T.unidad);
      rows.append(h('div', { class: 'ev consumo' },
        h('div', { class: 'ev-main' },
          h('span', { class: 'ev-name' }, cap(MESES_LARGOS[c.mes - 1]) + ' ' + c.anio),
          h('span', { class: 'ev-what' }, [periodo].concat(detalle).filter(Boolean).join(' · ') || '—'),
          homeyChip(c)),
        h('span', { class: 'ev-amount' }, c.coste !== null && c.coste !== undefined ? fmtEur(c.coste) : '—'),
        h('div', { class: 'row-tools' },
          c.factura ? h('button', { type: 'button', class: 'icon-btn mini', 'aria-label': 'Ver factura', title: 'Ver factura', onclick: () => { if (!odConnected()) return toast('Conecta OneDrive para ver la factura.', 'error'); odOpenFile(c.factura); } }, ICON.file()) : null,
          h('button', { type: 'button', class: 'icon-btn mini', 'aria-label': 'Editar', title: 'Editar', onclick: () => openConsumo(c.id) }, ICON.edit()),
          h('button', {
            type: 'button', class: 'icon-btn mini', 'aria-label': 'Borrar', title: 'Borrar',
            onclick: () => {
              if (!confirm('¿Borrar el registro de ' + T.nombre.toLowerCase() + ' de ' + MESES_LARGOS[c.mes - 1] + ' de ' + c.anio + '?' + (c.factura ? ' El PDF se queda en OneDrive.' : ''))) return;
              const rest = Object.assign({}, S.datos.colecciones.consumos);
              delete rest[c.id];
              S.datos.colecciones.consumos = rest;
              saveDatos();
              renderConsumos();
            }
          }, ICON.trash()))));
    }
    if (!sorted.length) rows.append(h('p', { class: 'muted empty-note' }, 'Sube tus facturas en PDF o añade un consumo a mano.'));
    if (cTipo === 'luz') pedirHomeyKwh(sorted);

    const toolbar = h('div', { class: 'g-toolbar' }, h('span'),
      h('div', { class: 'row-actions' },
        h('button', { type: 'button', class: 'btn ghost small', onclick: () => openConsumo(null) }, ICON.plus(), 'Añadir a mano'),
        h('button', { type: 'button', class: 'btn ghost small', onclick: pickFacturas }, ICON.file(), 'Subir facturas')));

    root.replaceChildren(...[cards, estPanel, chartPanel,
      h('section', { class: 'panel' }, h('div', { class: 'panel-head' }, h('h2', null, 'Historial · ' + T.nombre), toolbar), rows)].filter(Boolean));

    if (chartObj) { chartObj.destroy(); chartObj = null; }
    if (hasData) {
      const unit = cMetric === 'coste' ? '€' : T.unidad;
      drawBars(canvas, prev, cur, y, T.color, v => cMetric === 'coste' ? fmtEur(v) : fmtCant(v, unit), v => cMetric === 'coste' ? v + ' €' : v);
    }
  }

  function openConsumo(id) {
    const cur = id ? (S.datos.colecciones.consumos || {})[id] : null;
    const st = { tipo: cur ? cur.tipo : TIPOS[cTipo] ? cTipo : 'luz' };
    const inp = (idAttr, attrs) => h('input', Object.assign({ class: 'input', id: idAttr, autocomplete: 'off' }, attrs));
    const fin = inp('cFin', { type: 'date', value: cur && isYmd(cur.fin) ? cur.fin : '' });
    const inicio = inp('cInicio', { type: 'date', value: cur && isYmd(cur.inicio) ? cur.inicio : '' });
    const coste = inp('cCoste', { type: 'text', inputmode: 'decimal', placeholder: '0,00', value: cur && cur.coste !== null && cur.coste !== undefined ? fmtNumInput(cur.coste) : '' });
    const cantidad = inp('cCantidad', { type: 'text', inputmode: 'decimal', placeholder: 'Opcional' });
    const notas = inp('cNotas', { type: 'text', maxlength: '200', placeholder: 'Opcional', value: cur ? cur.notas || '' : '' });
    const cantLabel = h('label', { class: 'field-label', for: 'cCantidad' });
    const setCant = () => {
      const T = TIPOS[st.tipo];
      cantLabel.textContent = 'Consumo (' + T.unidad + ')';
      const v = cur && cur.tipo === st.tipo ? cur[T.campo] : null;
      cantidad.value = v !== null && v !== undefined ? String(v).replace('.', ',') : '';
    };
    const seg = h('div', { class: 'seg' });
    const drawSeg = () => seg.replaceChildren(...Object.entries(TIPOS).map(([k, T]) => h('button', {
      type: 'button', class: st.tipo === k ? 'on' : '', 'aria-pressed': st.tipo === k ? 'true' : 'false',
      onclick: () => { st.tipo = k; drawSeg(); setCant(); }
    }, T.nombre)));
    drawSeg(); setCant();
    let close = null;
    const save = () => {
      if (!isYmd(fin.value)) { toast('Pon la fecha en que termina el consumo.', 'error'); fin.focus(); return; }
      if (inicio.value && (!isYmd(inicio.value) || inicio.value >= fin.value)) { toast('El inicio debe ser anterior al fin.', 'error'); inicio.focus(); return; }
      const c = coste.value.trim() ? parseAmount(coste.value) : null;
      const q = cantidad.value.trim() ? parseAmount(cantidad.value) : null;
      if (Number.isNaN(c) || Number.isNaN(q)) { toast('Revisa los números.', 'error'); return; }
      const newId = st.tipo + '-' + fin.value;
      const cols = Object.assign({}, S.datos.colecciones.consumos);
      if (newId !== (cur && cur.id) && cols[newId] && !confirm('Ya hay un registro de ' + TIPOS[st.tipo].nombre.toLowerCase() + ' que termina ese día. ¿Sustituirlo?')) return;
      if (cur && cur.id !== newId) delete cols[cur.id];
      const T = TIPOS[st.tipo];
      const rec = Object.assign({ kwh: null, m3: null, costeEnergia: null, costeServicios: null, precioKwh: null, precioM3: null, factura: null }, cur && cur.tipo === st.tipo ? cur : {}, {
        id: newId, tipo: st.tipo, anio: +fin.value.slice(0, 4), mes: +fin.value.slice(5, 7),
        inicio: inicio.value || null, fin: fin.value, coste: c, notas: notas.value.trim()
      });
      rec[T.campo] = q;
      cols[newId] = rec;
      S.datos.colecciones.consumos = cols;
      saveDatos();
      cTipo = st.tipo;
      close();
      renderConsumos();
    };
    const fld = (label, forId, el) => h('div', { class: 'field' }, h('label', { class: 'field-label', for: forId }, label), el);
    const body = h('div', { class: 'form' },
      h('div', { class: 'field' }, h('span', { class: 'field-label' }, 'Tipo'), seg),
      h('div', { class: 'form-row' }, fld('Inicio del consumo', 'cInicio', inicio), fld('Fin del consumo', 'cFin', fin)),
      h('p', { class: 'hint' }, 'El registro cuenta en el mes en que termina el consumo.'),
      h('div', { class: 'form-row' }, fld('Importe total (€)', 'cCoste', coste), h('div', { class: 'field' }, cantLabel, cantidad)),
      fld('Notas', 'cNotas', notas),
      h('div', { class: 'row-actions modal-foot' },
        h('span', { class: 'spacer' }),
        h('button', { type: 'button', class: 'btn subtle small', onclick: () => close() }, 'Cancelar'),
        h('button', { type: 'button', class: 'btn primary small', onclick: save }, cur ? 'Guardar' : 'Añadir')));
    close = openModal(cur ? 'Editar consumo' : 'Añadir consumo', body);
  }

  // ---------- pantalla Notas (notas de reuniones del trabajo) ----------
  // Se guardan en el OneDrive del TRABAJO (carpeta de la app, notas/AAAA-MM.json, un fichero por mes), con la
  // misma cuenta que Planner; nunca en el OneDrive personal. Copia local en «mp.notas» (todos los dispositivos).
  // Nota: {id, creado, cambiado, fecha 'AAAA-MM-DD', hora 'HH:MM', fin, titulo, reunion: {id, organizador,
  // asistentes: [...], lugar} | null, lineas: [{id, texto, tipo: 'nota'|'tarea'|'recordatorio', hecho?, plannerId?, planId?, pasada?}]}.
  const NT_KEY = 'mp.notas';
  const NT_SCOPES = ['Files.ReadWrite.AppFolder', 'Tasks.ReadWrite', 'User.Read'];
  const NT_CAL_SCOPES = ['Calendars.Read', 'Tasks.ReadWrite', 'User.Read'];
  const NT_DIR = GRAPH + '/me/drive/special/approot:/notas';
  const NT_NEXT = 'mp.notas.next'; // qué hacer al volver del login (sessionStorage)
  const NT_TIPOS = {
    nota: { label: 'Nota', icon: () => svg([{ tag: 'circle', cx: '12', cy: '12', r: '2.6' }]) },
    tarea: { label: 'Tarea', icon: () => svg([{ tag: 'rect', x: '4', y: '4', width: '16', height: '16', rx: '4' }, { d: 'M8.5 12.5l2.5 2.5 4.5-5' }]) },
    recordatorio: { label: 'Recordatorio', icon: () => svg([{ d: 'M6 16V11a6 6 0 0 1 12 0v5l1.5 2h-15z' }, { d: 'M10 20.5a2 2 0 0 0 4 0' }]) }
  };
  const NT_ORDEN = ['nota', 'tarea', 'recordatorio'];
  S.nt = Object.assign({ notas: {}, meses: {}, syncedAt: null }, store.get(NT_KEY, {}));
  S.ntState = 'idle';
  let ntAbierta = null;          // id de la nota abierta en el editor
  let ntQ = '', ntFiltro = 'todas';
  let ntTimer = null, ntOtra = false;
  const saveNt = () => store.set(NT_KEY, { notas: S.nt.notas, meses: S.nt.meses, syncedAt: S.nt.syncedAt });
  const ntNorm = s => String(s || '').normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase();
  const ntMes = n => String(n.fecha || '').slice(0, 7);
  const ntLista = () => Object.values(S.nt.notas).sort((a, b) => (b.fecha + (b.hora || '')).localeCompare(a.fecha + (a.hora || '')) || b.creado - a.creado);

  class NtError extends Error { constructor(kind, message, status) { super(message); this.kind = kind; this.status = status; } }
  async function ntToken(scopes) {
    if (!msalApp) await loadMsal();
    const acc = plAccount();
    if (!acc) throw new NtError('login', 'Conecta tu cuenta del trabajo.');
    try {
      const r = await msalApp.acquireTokenSilent({ scopes, account: acc, authority: 'https://login.microsoftonline.com/' + (acc.tenantId || 'organizations') });
      return r.accessToken;
    } catch (e) {
      const t = (e && [e.errorCode, e.subError, e.errorMessage, e.message].join(' ')) || '';
      if (/consent_required|AADSTS65001/.test(t)) throw new NtError('permiso', 'Falta dar permiso a Visir.');
      if (e instanceof msal.InteractionRequiredAuthError || /interaction_required|login_required|no_tokens_found|invalid_grant/.test(t)) throw new NtError('login', 'La sesión del trabajo ha caducado. Vuelve a conectar.');
      throw new NtError('network', 'No se pudo conectar con Microsoft. Revisa la conexión.');
    }
  }
  async function ntFetch(url, opts, scopes) {
    const token = await ntToken(scopes || NT_SCOPES);
    const o = Object.assign({}, opts);
    o.headers = Object.assign({ Authorization: 'Bearer ' + token }, o.headers || {});
    let r;
    try { r = await fetch(url, o); } catch (e) { throw new NtError('network', 'No se pudo conectar con OneDrive del trabajo. Revisa la conexión.'); }
    if (r.status === 401) throw new NtError('login', 'La sesión del trabajo ha caducado. Vuelve a conectar.');
    if (r.status === 403) throw new NtError('permiso', 'Microsoft no deja a Visir hacer esto (403): falta el permiso o lo bloquea tu organización.', 403);
    return r;
  }
  async function ntError(r, que) {
    let m = '';
    try { const j = await r.json(); m = j && j.error && j.error.message ? ': ' + j.error.message : ''; } catch (e) { /* sin cuerpo */ }
    return new NtError('http', que + ' (' + r.status + ')' + m + '.', r.status);
  }

  // Conectar o dar permiso: login de la cuenta del trabajo pidiendo también el permiso de las notas
  // (o el de las reuniones). Al volver lo recoge plLoggedIn y sigue ntTrasLogin.
  function ntConectar(siguiente, reuniones) {
    if (!S.od.clientId) { toast('Primero pon el Id. de aplicación de Microsoft en Ajustes → OneDrive.', 'error'); return; }
    try { sessionStorage.setItem(NT_NEXT, JSON.stringify({ a: siguiente || 'sync', t: Date.now() })); } catch (e) { /* sin sessionStorage */ }
    msLogin(reuniones ? 'reuniones' : 'notas').catch(e => toast('No se pudo conectar con Microsoft: ' + (e.errorMessage || e.message || e.errorCode), 'error', null, 10000));
  }
  function ntTrasLogin() {
    let n = null;
    try { n = JSON.parse(sessionStorage.getItem(NT_NEXT) || 'null'); sessionStorage.removeItem(NT_NEXT); } catch (e) { /* nada */ }
    if (S.ntState === 'login' || S.ntState === 'permiso') S.ntState = 'idle';
    ntSync();
    if (n && Date.now() - n.t < 600000 && n.a === 'nueva') { S.ui.view = 'notas'; saveUi(); applyView(); setTimeout(ntNueva, 300); }
  }

  // ----- sincronización con el OneDrive del trabajo -----
  function ntMerge(base, local, remote) {
    const out = {};
    for (const id of new Set([...Object.keys(base), ...Object.keys(local), ...Object.keys(remote)])) {
      const sb = stable(base[id]), sl = stable(local[id]), sr = stable(remote[id]);
      const pick = sl === sb ? remote[id] : local[id]; // solo cambió el otro lado → el suyo; si no, este dispositivo
      if (pick !== undefined) out[id] = pick;
    }
    return out;
  }
  async function ntLeerMes(m) {
    const r = await ntFetch(NT_DIR + '/' + m + '.json');
    if (r.status === 404) return null;
    if (!r.ok) throw await ntError(r, 'OneDrive del trabajo respondió con un error');
    const meta = await r.json();
    const url = meta['@microsoft.graph.downloadUrl'];
    if (!url) throw new NtError('http', 'OneDrive del trabajo no devolvió el fichero de notas.');
    let c;
    try { c = await fetch(url); } catch (e) { throw new NtError('network', 'No se pudo descargar el fichero de notas.'); }
    if (!c.ok) throw new NtError('http', 'No se pudo descargar el fichero de notas (' + c.status + ').');
    let j;
    try { j = await c.json(); } catch (e) { throw new NtError('format', 'El fichero de notas ' + m + ' está dañado.'); }
    return { etag: meta.eTag, notas: (j && typeof j.notas === 'object' && j.notas) || {} };
  }
  async function ntEscribirMes(m, notas, etag) {
    const headers = { 'Content-Type': 'application/json' };
    if (etag) headers['If-Match'] = etag; else headers['If-None-Match'] = '*';
    const body = JSON.stringify({ app: 'visir-notas', version: 1, mes: m, guardado: new Date().toISOString(), notas });
    const r = await ntFetch(NT_DIR + '/' + m + '.json:/content', { method: 'PUT', headers, body });
    if (r.status === 412 || r.status === 409) return { conflict: true };
    if (!r.ok) throw await ntError(r, 'OneDrive del trabajo no aceptó las notas');
    return { etag: (await r.json()).eTag };
  }
  async function ntListarMeses() {
    const out = {};
    let next = NT_DIR + ':/children?$select=name,eTag&$top=200';
    while (next) {
      const r = await ntFetch(next);
      if (r.status === 404) return out; // la carpeta aún no existe
      if (!r.ok) throw await ntError(r, 'No se pudo leer la carpeta de notas de OneDrive del trabajo');
      const j = await r.json();
      for (const f of j.value || []) { const m = /^(\d{4}-\d{2})\.json$/.exec(f.name || ''); if (m) out[m[1]] = f.eTag; }
      next = j['@odata.nextLink'] || null;
    }
    return out;
  }
  async function ntSync(opts = {}) {
    if (!plConnected()) return null;
    if (S.ntState === 'syncing') { ntOtra = true; return null; }
    clearTimeout(ntTimer);
    S.ntState = 'syncing';
    renderSyncState();
    let res = null;
    const detalle = [];
    try {
      const remotos = await ntListarMeses();
      const meses = new Set([...Object.keys(remotos), ...Object.keys(S.nt.meses), ...Object.values(S.nt.notas).map(ntMes)].filter(Boolean));
      for (const m of [...meses].sort()) {
        for (let intento = 0; intento < 4; intento++) {
          const reg = S.nt.meses[m] || { etag: null, base: {} };
          const base = reg.base || {};
          const local = {};
          for (const n of Object.values(S.nt.notas)) if (ntMes(n) === m) local[n.id] = n;
          let remoto = base, etag = reg.etag;
          if ((remotos[m] || null) !== reg.etag) {
            const leido = await ntLeerMes(m);
            remoto = leido ? leido.notas : {};
            etag = leido ? leido.etag : null;
          }
          const unido = ntMerge(base, local, remoto);
          // Lo que llega de otro dispositivo (sin títulos: la Auditoría va al OneDrive personal)
          for (const id of new Set([...Object.keys(remoto), ...Object.keys(base)])) {
            if (stable(remoto[id]) === stable(base[id]) || stable(local[id]) !== stable(base[id])) continue;
            detalle.push(!base[id] ? 'Nota nueva de otro dispositivo' : !remoto[id] ? 'Nota borrada en otro dispositivo' : 'Nota cambiada en otro dispositivo');
          }
          let nuevoEtag = etag;
          if (stable(unido) !== stable(remoto)) {
            if (!Object.keys(unido).length && !etag) { nuevoEtag = null; }
            else {
              const w = await ntEscribirMes(m, unido, etag);
              if (w.conflict) { remotos[m] = '?'; continue; } // alguien escribió entretanto: se vuelve a leer y fusionar
              nuevoEtag = w.etag;
            }
          }
          for (const id of Object.keys(local)) delete S.nt.notas[id];
          Object.assign(S.nt.notas, unido);
          if (nuevoEtag || Object.keys(unido).length) S.nt.meses[m] = { etag: nuevoEtag, base: unido }; else delete S.nt.meses[m];
          break;
        }
      }
      S.nt.syncedAt = Date.now();
      saveNt();
      S.ntState = 'idle';
      res = finSync('notas', opts, detalle);
      if (opts.notify) toast('Notas sincronizadas');
    } catch (e) {
      S.ntState = e.kind === 'login' ? 'login' : e.kind === 'permiso' ? 'permiso' : 'error';
      S.ntError = e.message;
      res = finSync('notas', opts, null, e.message, e.kind === 'permiso' ? 'login' : e.kind);
      if (e.kind === 'login') pedirReconexion('Notas', 'La sesión del trabajo ha caducado: reconecta para guardar tus notas en el OneDrive del trabajo (las de este dispositivo no se pierden).', () => ntConectar('sync'), { auto: !opts.manual });
      else if (e.kind !== 'permiso' && opts.manual) toast(e.message, 'error', null, 10000);
    } finally {
      renderSyncState();
      if (S.ui.view === 'notas') renderNotas();
      if (ntOtra) { ntOtra = false; ntProgramar(); }
    }
    return res;
  }
  function ntProgramar() {
    clearTimeout(ntTimer);
    if (!plConnected() || S.ntState === 'login' || S.ntState === 'permiso') { renderSyncState(); return; }
    ntTimer = setTimeout(() => ntSync(), 1500);
  }
  // Se guarda en el navegador al momento y se sube al OneDrive del trabajo al poco
  function ntGuardar(n) {
    n.cambiado = Date.now();
    S.nt.notas[n.id] = n;
    saveNt();
    ntProgramar();
  }
  function ntBorrar(n) {
    delete S.nt.notas[n.id];
    saveNt();
    audit('notas', 'cambio', 'Nota de reunión borrada');
    ntProgramar();
  }
  const ntEnUso = () => !!(S.nt.syncedAt || Object.keys(S.nt.notas).length || Object.keys(S.nt.meses).length);
  const ntVacia = n => !String(n.titulo || '').trim() && !n.reunion && !(n.lineas || []).some(l => String(l.texto || '').trim());

  // ----- reuniones de hoy (Outlook del trabajo) -----
  let ntReuniones = null; // { fecha, lista, error, kind }
  async function ntLeerReuniones() {
    const d0 = new Date(); d0.setHours(0, 0, 0, 0);
    const d1 = new Date(d0); d1.setDate(d1.getDate() + 1);
    const tz = Intl.DateTimeFormat().resolvedOptions().timeZone || 'UTC';
    const url = GRAPH + '/me/calendarView?startDateTime=' + encodeURIComponent(d0.toISOString()) + '&endDateTime=' + encodeURIComponent(d1.toISOString()) +
      '&$select=id,subject,start,end,organizer,attendees,location,isAllDay,isCancelled&$orderby=start/dateTime&$top=60';
    const r = await ntFetch(url, { headers: { Prefer: 'outlook.timezone="' + tz + '"' } }, NT_CAL_SCOPES);
    if (!r.ok) throw await ntError(r, 'No se pudieron leer tus reuniones');
    const j = await r.json();
    const hora = x => String((x && x.dateTime) || '').slice(11, 16);
    return (j.value || []).filter(e => !e.isCancelled).map(e => {
      const org = (e.organizer && e.organizer.emailAddress && e.organizer.emailAddress.name) || '';
      return {
        id: e.id, titulo: e.subject || '(Sin asunto)', todoElDia: !!e.isAllDay, hora: e.isAllDay ? '' : hora(e.start), fin: e.isAllDay ? '' : hora(e.end),
        organizador: org, lugar: (e.location && e.location.displayName) || '',
        asistentes: (e.attendees || []).map(a => (a.emailAddress && (a.emailAddress.name || a.emailAddress.address)) || '').filter(x => x && x !== org)
      };
    });
  }

  // ----- crear -----
  function ntNueva() {
    const hoy = localYmd(new Date());
    const lista = h('div', { class: 'nt-reus' });
    const crear = reu => {
      close();
      const ahora = new Date();
      if (reu) {
        const ya = Object.values(S.nt.notas).find(n => n.reunion && n.reunion.id === reu.id && n.fecha === hoy);
        if (ya) { ntAbrir(ya.id); toast('Esa reunión ya tenía nota: la abro.'); return; }
      }
      const n = {
        id: 'n' + Date.now().toString(36) + Math.random().toString(36).slice(2, 6), creado: Date.now(), cambiado: Date.now(),
        fecha: hoy, hora: reu ? reu.hora : String(ahora.getHours()).padStart(2, '0') + ':' + String(ahora.getMinutes()).padStart(2, '0'), fin: reu ? reu.fin : '',
        titulo: reu ? reu.titulo : '',
        reunion: reu ? { id: reu.id, organizador: reu.organizador, asistentes: reu.asistentes.slice(0, 80), lugar: reu.lugar } : null,
        lineas: [{ id: uid(), texto: '', tipo: 'nota' }]
      };
      S.nt.notas[n.id] = n;
      saveNt();
      audit('notas', 'cambio', 'Nota de reunión creada');
      ntAbrir(n.id, reu ? 'linea' : 'titulo');
    };
    const pintar = () => {
      const nodos = [];
      if (!plConnected()) nodos.push(h('p', { class: 'muted' }, 'Conecta tu cuenta del trabajo (Ajustes → Planner) para ver aquí tus reuniones de hoy.'));
      else if (!ntReuniones || ntReuniones.fecha !== hoy) nodos.push(h('p', { class: 'muted' }, 'Leyendo tus reuniones de hoy…'));
      else if (ntReuniones.kind === 'permiso' || ntReuniones.kind === 'login') nodos.push(h('div', { class: 'nt-aviso' },
        h('p', { class: 'muted' }, ntReuniones.kind === 'login' ? 'La sesión del trabajo ha caducado.' : 'Para ver tus reuniones de hoy, Visir necesita permiso para leer tu calendario del trabajo (Calendars.Read).'),
        h('button', { type: 'button', class: 'btn primary small', onclick: () => { close(); ntConectar('nueva', ntReuniones.kind === 'permiso'); } }, ntReuniones.kind === 'login' ? 'Reconectar' : 'Dar permiso')));
      else if (ntReuniones.error) nodos.push(h('p', { class: 'error' }, ntReuniones.error));
      else if (!ntReuniones.lista.length) nodos.push(h('p', { class: 'muted' }, 'Hoy no tienes reuniones en el calendario del trabajo.'));
      else for (const r of ntReuniones.lista) {
        const ya = Object.values(S.nt.notas).some(n => n.reunion && n.reunion.id === r.id && n.fecha === hoy);
        nodos.push(h('button', { type: 'button', class: 'nt-reu', onclick: () => crear(r) },
          h('span', { class: 'nt-reu-hora' }, r.todoElDia ? 'Todo el día' : r.hora + (r.fin ? '–' + r.fin : '')),
          h('span', { class: 'nt-reu-main' }, h('span', { class: 'nt-reu-tit' }, r.titulo),
            h('span', { class: 'nt-reu-meta' }, [r.organizador, r.asistentes.length ? plural(r.asistentes.length, 'asistente') : '', ya ? 'ya tiene nota' : ''].filter(Boolean).join(' · ')))));
      }
      lista.replaceChildren(...nodos);
    };
    const body = h('div', { class: 'form' },
      h('p', { class: 'hint' }, '¿Es una de tus reuniones de hoy? Toma de ella el título, la hora y los asistentes.'),
      lista,
      h('div', { class: 'row-actions modal-foot' }, h('span', { class: 'spacer' }),
        h('button', { type: 'button', class: 'btn primary small', onclick: () => crear(null) }, ICON.plus(), 'Reunión aparte')));
    const close = openModal('Nueva nota', body);
    pintar();
    if (plConnected() && (!ntReuniones || ntReuniones.fecha !== hoy || ntReuniones.error || Date.now() - ntReuniones.ts > 120000)) {
      ntReuniones = null;
      ntLeerReuniones().then(lista2 => { ntReuniones = { fecha: hoy, lista: lista2, ts: Date.now() }; })
        .catch(e => { ntReuniones = { fecha: hoy, lista: [], error: e.message, kind: e.kind, ts: Date.now() }; })
        .finally(() => { if (document.body.contains(lista)) pintar(); });
    }
  }

  // ----- pasar a Planner (a la primera columna del plan, arriba del todo) -----
  async function ntAPlanner(n, lineas) {
    if (!plConnected()) { toast('Conecta tu cuenta del trabajo para pasar tareas a Planner.', 'error'); return; }
    if (S.plState === 'login') { pedirReconexion('Planner', 'La sesión del trabajo ha caducado: reconecta y vuelve a pulsar «→ Planner».', plConnect); return; }
    const col = plColumns()[0];
    if (!col) { toast('No encuentro las columnas de Planner: pulsa Sincronizar.', 'error'); return; }
    let ok = 0;
    for (const l of lineas) {
      const titulo = String(l.texto || '').trim().slice(0, 255);
      if (!titulo || l.plannerId) continue;
      const cols = plColumns()[0];
      const first = cols ? cols.items.find(t => !String(t.id).startsWith('tmp-')) : null;
      try {
        // Sin cola de pendientes: si falla, la línea se queda sin pasar y se puede volver a pulsar (sin duplicados)
        const created = await plCallRaw('POST', '/planner/tasks', { planId: S.pl.planId, bucketId: col.key, title: titulo, orderHint: ' ' + (first ? first.orderHint : '') + '!' });
        audit('planner', 'cambio', describePl('POST', '/planner/tasks', { title: titulo }) + ' (desde una nota de reunión)');
        plReplace(plTaskFrom(created));
        l.plannerId = created.id; l.planId = S.pl.planId; l.pasada = Date.now();
        ok++;
      } catch (e) {
        if (e.kind === 'login') { S.plState = 'login'; renderSyncState(); pedirReconexion('Planner', 'La sesión del trabajo ha caducado: reconecta y vuelve a pulsar «→ Planner».', plConnect); break; }
        toast(e.message || 'Planner no aceptó la tarea.', 'error');
        break;
      }
    }
    if (ok) { ntGuardar(n); toast(ok === 1 ? 'Tarea creada en Planner (' + col.name + ')' : ok + ' tareas creadas en Planner (' + col.name + ')'); }
    if (S.ui.view === 'notas') renderNotas(true);
  }
  // Estado en Planner de una línea pasada: pendiente, o hecha (ya no está entre las pendientes del plan)
  function ntEstadoPlanner(l) {
    if (!l.plannerId) return null;
    if (plTask(l.plannerId)) return 'pendiente';
    if (l.planId === S.pl.planId && S.pl.syncedAt && S.pl.syncedAt > (l.pasada || 0)) return 'hecha';
    return 'pendiente';
  }
  function ntIrATarea(l) {
    if (!plTask(l.plannerId)) { toast(ntEstadoPlanner(l) === 'hecha' ? 'Esa tarea ya está completada (o borrada) en Planner.' : 'No encuentro la tarea: pulsa Sincronizar.'); return; }
    showView('trabajo');
    setTimeout(() => openEdit(l.plannerId), 50);
  }

  // ----- pantalla -----
  function ntAbrir(id, foco) {
    ntAbierta = id;
    if (S.ui.view !== 'notas') { S.ui.view = 'notas'; saveUi(); applyView(); }
    renderNotas(true, foco);
  }
  function ntCerrar() {
    const n = S.nt.notas[ntAbierta];
    if (n && ntVacia(n)) { delete S.nt.notas[n.id]; saveNt(); ntProgramar(); }
    ntAbierta = null;
    renderNotas(true);
  }
  function renderNotas(forzar, foco) {
    const root = document.getElementById('viewNotas');
    root.dataset.day = String(todayUtc());
    // Escribiendo en una nota: no se rehace el editor (perdería el foco); solo el estado
    if (!forzar && ntAbierta && root.contains(document.activeElement) && /^(INPUT|TEXTAREA)$/.test(document.activeElement.tagName)) {
      const st = root.querySelector('.nt-estado');
      if (st) st.replaceWith(ntEstadoLinea());
      return;
    }
    if (ntAbierta && !S.nt.notas[ntAbierta]) ntAbierta = null;
    // Al abrir la pantalla se ponen al día las notas si hace más de 2 minutos (decisión del usuario: verlas en todos sus dispositivos)
    if (!forzar && plConnected() && S.ntState === 'idle' && (!S.nt.syncedAt || Date.now() - S.nt.syncedAt > 120000)) setTimeout(() => ntSync(), 0);
    if (ntAbierta) return ntEditor(root, S.nt.notas[ntAbierta], foco);
    ntListado(root);
  }
  function ntEstadoLinea() {
    let txt, cls = 'hint nt-estado';
    if (!plConnected()) { txt = 'Sin cuenta del trabajo conectada: las notas se quedan en este navegador hasta que la conectes en Ajustes → Planner.'; cls += ' warn'; }
    else if (S.ntState === 'syncing') txt = 'Guardando en tu OneDrive del trabajo…';
    else if (S.ntState === 'permiso') { txt = 'Falta dar permiso a Visir para guardar las notas en tu OneDrive del trabajo. Mientras, se quedan en este navegador.'; cls += ' warn'; }
    else if (S.ntState === 'login') { txt = 'La sesión del trabajo ha caducado: las notas se quedan en este navegador hasta que reconectes.'; cls += ' warn'; }
    else if (S.ntState === 'error') { txt = 'No se pudo guardar en OneDrive del trabajo: ' + (S.ntError || 'error') + ' Se reintenta en el próximo cambio o al sincronizar.'; cls += ' warn'; }
    else txt = S.nt.syncedAt ? 'Guardadas en tu OneDrive del trabajo · sincronizadas ' + relTime(S.nt.syncedAt) + '.' : 'Se guardarán en tu OneDrive del trabajo.';
    const p = h('p', { class: cls }, txt);
    if (S.ntState === 'permiso' || S.ntState === 'login') p.append(' ', h('button', { type: 'button', class: 'btn subtle small', onclick: () => ntConectar('sync') }, S.ntState === 'permiso' ? 'Dar permiso' : 'Reconectar'));
    return p;
  }
  const ntDiaTxt = ymd => {
    const t0 = localYmd(new Date());
    const ay = new Date(); ay.setDate(ay.getDate() - 1);
    if (ymd === t0) return 'Hoy';
    if (ymd === localYmd(ay)) return 'Ayer';
    const [y, m, d] = ymd.split('-').map(Number);
    const x = new Date(y, m - 1, d);
    return cap(x.toLocaleDateString('es-ES', { weekday: 'long', day: 'numeric', month: 'long', year: y === new Date().getFullYear() ? undefined : 'numeric' }));
  };
  // Texto con las palabras buscadas resaltadas (sin tildes ni mayúsculas; sin innerHTML)
  function ntResaltar(texto, q) {
    const palabras = ntNorm(q).split(/\s+/).filter(Boolean);
    if (!palabras.length) return [texto];
    let norm = '';
    const idx = [];
    for (let i = 0; i < texto.length; i++) { const c = ntNorm(texto[i]); for (let k = 0; k < c.length; k++) { norm += c[k]; idx.push(i); } }
    const marcas = new Array(texto.length).fill(false);
    for (const w of palabras) {
      let p = norm.indexOf(w);
      while (p >= 0) { for (let k = p; k < p + w.length; k++) marcas[idx[k]] = true; p = norm.indexOf(w, p + w.length); }
    }
    const out = [];
    let i = 0;
    while (i < texto.length) {
      let j = i;
      while (j < texto.length && marcas[j] === marcas[i]) j++;
      out.push(marcas[i] ? h('mark', null, texto.slice(i, j)) : texto.slice(i, j));
      i = j;
    }
    return out;
  }
  function ntResumen(n) {
    const ls = (n.lineas || []).filter(l => String(l.texto || '').trim());
    const tareas = ls.filter(l => l.tipo === 'tarea'), pasadas = tareas.filter(l => l.plannerId);
    const recs = ls.filter(l => l.tipo === 'recordatorio'), abiertos = recs.filter(l => !l.hecho);
    const out = [];
    out.push(h('span', { class: 'nt-chip' }, plural(ls.length, 'línea')));
    if (tareas.length) out.push(h('span', { class: 'nt-chip tarea' + (pasadas.length < tareas.length ? ' pend' : '') }, plural(tareas.length, 'tarea') + (pasadas.length ? ' · ' + pasadas.length + ' en Planner' : '')));
    if (recs.length) out.push(h('span', { class: 'nt-chip rec' + (abiertos.length ? ' pend' : '') }, abiertos.length ? plural(abiertos.length, 'recordatorio abierto', 'recordatorios abiertos') : plural(recs.length, 'recordatorio hecho', 'recordatorios hechos')));
    return out;
  }
  function ntListado(root) {
    const todas = ntLista();
    const seg = h('div', { class: 'seg', role: 'group', 'aria-label': 'Filtro' },
      [['todas', 'Todas'], ['tareas', 'Tareas sin pasar'], ['recordatorios', 'Recordatorios abiertos']].map(([k, l]) =>
        h('button', { type: 'button', class: ntFiltro === k ? 'on' : '', 'aria-pressed': ntFiltro === k ? 'true' : 'false', onclick: () => { ntFiltro = k; renderNotas(true); } }, l)));
    const buscar = campoBuscar(ntQ, v => { ntQ = v; }, () => renderNotas(true), 'nt-buscar', 'Buscar en las notas');
    const textoNota = n => [n.titulo, n.reunion && n.reunion.organizador, n.reunion && (n.reunion.asistentes || []).join(' '), n.reunion && n.reunion.lugar].filter(Boolean).join(' ');
    const lista = todas.filter(n => {
      const ls = n.lineas || [];
      if (ntFiltro === 'tareas' && !ls.some(l => l.tipo === 'tarea' && !l.plannerId && String(l.texto || '').trim())) return false;
      if (ntFiltro === 'recordatorios' && !ls.some(l => l.tipo === 'recordatorio' && !l.hecho && String(l.texto || '').trim())) return false;
      return coincide(ntQ, textoNota(n), ls.map(l => l.texto).join(' '));
    });
    const nodos = [];
    let dia = null;
    for (const n of lista) {
      if (n.fecha !== dia) { dia = n.fecha; nodos.push(h('h3', { class: 'aud-day' }, ntDiaTxt(n.fecha))); }
      const meta = [n.reunion && n.reunion.organizador, n.reunion && (n.reunion.asistentes || []).length ? plural(n.reunion.asistentes.length, 'asistente') : '', n.reunion ? '' : 'Reunión aparte'].filter(Boolean).join(' · ');
      // Con búsqueda: las líneas que coinciden (o las tareas / recordatorios del filtro)
      let lineas = [];
      if (ntQ.trim()) lineas = (n.lineas || []).filter(l => String(l.texto || '').trim() && coincide(ntQ, l.texto));
      else if (ntFiltro === 'tareas') lineas = (n.lineas || []).filter(l => l.tipo === 'tarea' && !l.plannerId && String(l.texto || '').trim());
      else if (ntFiltro === 'recordatorios') lineas = (n.lineas || []).filter(l => l.tipo === 'recordatorio' && !l.hecho && String(l.texto || '').trim());
      nodos.push(h('button', { type: 'button', class: 'nt-item', onclick: () => ntAbrir(n.id) },
        h('span', { class: 'nt-hora' }, n.hora || ''),
        h('span', { class: 'nt-main' },
          h('span', { class: 'nt-tit' }, ...ntResaltar(n.titulo || 'Sin título', ntQ)),
          meta ? h('span', { class: 'nt-meta' }, ...ntResaltar(meta, ntQ)) : null,
          h('span', { class: 'nt-chips' }, ntResumen(n)),
          lineas.length ? h('span', { class: 'nt-coinc' }, lineas.slice(0, 4).map(l => h('span', { class: 'nt-coinc-l t-' + l.tipo }, NT_TIPOS[l.tipo] ? NT_TIPOS[l.tipo].icon() : null, h('span', null, ...ntResaltar(l.texto, ntQ))))) : null)));
    }
    if (!lista.length) nodos.push(h('p', { class: 'muted empty-note' }, todas.length ? 'Nada coincide con la búsqueda o el filtro.' : 'Aún no tienes notas. Pulsa «Nueva nota» al empezar una reunión: Visir te ofrece tus reuniones de hoy para tomar sus datos.'));
    root.replaceChildren(
      h('section', { class: 'panel' },
        h('div', { class: 'g-toolbar' }, buscar, seg),
        h('div', { class: 'aud-list' }, nodos),
        ntEstadoLinea()));
  }

  // Editor: cabecera (título, fecha, hora, reunión) y líneas sueltas. Intro crea una línea; cada línea es nota, tarea o recordatorio.
  function ntEditor(root, n, foco) {
    const guardar = () => ntGuardar(n);
    const titulo = h('input', { class: 'input nt-titulo', type: 'text', value: n.titulo || '', placeholder: 'Título de la reunión', 'aria-label': 'Título', maxlength: '200' });
    titulo.addEventListener('input', () => { n.titulo = titulo.value; guardar(); });
    titulo.addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); enfocar(n.lineas[0] && n.lineas[0].id, 0); } });
    const fecha = h('input', { class: 'input nt-fecha', type: 'date', value: n.fecha, 'aria-label': 'Fecha' });
    fecha.addEventListener('change', () => { if (/^\d{4}-\d{2}-\d{2}$/.test(fecha.value)) { n.fecha = fecha.value; guardar(); } });
    const hora = h('input', { class: 'input nt-horain', type: 'time', value: n.hora || '', 'aria-label': 'Hora' });
    hora.addEventListener('change', () => { n.hora = hora.value; guardar(); });
    const r = n.reunion;
    let verAsis = false;
    const asis = h('div', { class: 'nt-asis' });
    const pintarAsis = () => {
      const a = (r && r.asistentes) || [];
      asis.replaceChildren(...[
        r && r.organizador ? h('span', { class: 'nt-org' }, 'Organiza ', h('strong', null, r.organizador)) : null,
        r && r.lugar ? h('span', { class: 'nt-org' }, r.lugar) : null,
        a.length ? h('button', { type: 'button', class: 'btn subtle small', 'aria-expanded': verAsis ? 'true' : 'false', onclick: () => { verAsis = !verAsis; pintarAsis(); } }, verAsis ? 'Ocultar asistentes' : plural(a.length, 'asistente')) : null,
        verAsis ? h('div', { class: 'nt-asis-lista' }, a.map(x => h('span', { class: 'nt-chip' }, x))) : null].filter(Boolean));
    };
    pintarAsis();

    const lineasBox = h('div', { class: 'nt-lineas' });
    const tareasSin = () => n.lineas.filter(l => l.tipo === 'tarea' && !l.plannerId && String(l.texto || '').trim());
    const pie = h('div', { class: 'nt-pie' });
    const pintarPie = () => {
      const sin = tareasSin();
      pie.replaceChildren(...[
        h('button', { type: 'button', class: 'btn ghost small', onclick: () => { n.lineas.push({ id: uid(), texto: '', tipo: 'nota' }); guardar(); pintar(n.lineas[n.lineas.length - 1].id, 0); } }, ICON.plus(), 'Línea'),
        sin.length > 1 ? h('button', { type: 'button', class: 'btn primary small', onclick: () => ntAPlanner(n, sin) }, 'Pasar ' + sin.length + ' tareas a Planner') : null,
        h('span', { class: 'hint' }, 'Intro: línea nueva · empieza por «[]» para tarea o por «!» para recordatorio')].filter(Boolean));
    };
    const autoalto = ta => { ta.style.height = 'auto'; ta.style.height = ta.scrollHeight + 'px'; };
    function enfocar(id, pos) {
      const ta = lineasBox.querySelector('textarea[data-id="' + id + '"]');
      if (!ta) return;
      ta.focus();
      const p = pos === undefined || pos === null ? ta.value.length : Math.min(pos, ta.value.length);
      try { ta.setSelectionRange(p, p); } catch (e) { /* nada */ }
    }
    function pintar(focoId, pos) {
      lineasBox.replaceChildren(...n.lineas.map((l, i) => {
        const t = NT_TIPOS[l.tipo] || NT_TIPOS.nota;
        const ta = h('textarea', { class: 'nt-texto', rows: '1', dataset: { id: l.id }, placeholder: i === 0 && n.lineas.length === 1 ? 'Escribe aquí…' : '', 'aria-label': t.label });
        ta.value = l.texto || '';
        ta.addEventListener('input', () => {
          // Atajos al principio de la línea: «[]» tarea, «!» recordatorio
          const m = /^(\[\s?\]|!)\s/.exec(ta.value);
          if (m) { l.tipo = m[1] === '!' ? 'recordatorio' : 'tarea'; l.texto = ta.value.slice(m[0].length); guardar(); pintar(l.id, 0); return; }
          l.texto = ta.value; autoalto(ta); guardar(); pintarPie();
        });
        ta.addEventListener('paste', e => {
          const txt = (e.clipboardData && e.clipboardData.getData('text/plain')) || '';
          if (!/\n/.test(txt)) return;
          e.preventDefault();
          const partes = txt.replace(/\r/g, '').split('\n');
          const a = ta.selectionStart, b = ta.selectionEnd, resto = ta.value.slice(b);
          l.texto = ta.value.slice(0, a) + partes[0];
          const nuevas = partes.slice(1).map(p => ({ id: uid(), texto: p, tipo: 'nota' }));
          nuevas[nuevas.length - 1].texto += resto;
          n.lineas.splice(i + 1, 0, ...nuevas);
          guardar();
          pintar(nuevas[nuevas.length - 1].id, nuevas[nuevas.length - 1].texto.length - resto.length);
        });
        ta.addEventListener('keydown', e => {
          if (e.key === 'Enter' && !e.shiftKey && !e.isComposing) {
            e.preventDefault();
            const a = ta.selectionStart;
            const nueva = { id: uid(), texto: ta.value.slice(ta.selectionEnd), tipo: 'nota' };
            l.texto = ta.value.slice(0, a);
            n.lineas.splice(i + 1, 0, nueva);
            guardar();
            pintar(nueva.id, 0);
          } else if (e.key === 'Backspace' && ta.selectionStart === 0 && ta.selectionEnd === 0 && i > 0 && !l.plannerId) {
            // Al principio de la línea: se junta con la anterior
            e.preventDefault();
            const prev = n.lineas[i - 1];
            const pos2 = (prev.texto || '').length;
            prev.texto = (prev.texto || '') + (l.texto || '');
            n.lineas.splice(i, 1);
            guardar();
            pintar(prev.id, pos2);
          } else if (e.key === 'ArrowUp' && ta.selectionStart === 0 && i > 0) { e.preventDefault(); enfocar(n.lineas[i - 1].id); }
          else if (e.key === 'ArrowDown' && ta.selectionStart === ta.value.length && i < n.lineas.length - 1) { e.preventDefault(); enfocar(n.lineas[i + 1].id, 0); }
        });
        // Marcador: nota → tarea → recordatorio (una tarea ya pasada a Planner no cambia)
        const tipoBtn = h('button', { type: 'button', class: 'nt-tipo t-' + l.tipo, title: t.label + (l.plannerId ? '' : ' · pulsa para cambiar'), 'aria-label': t.label + (l.plannerId ? '' : ': cambiar'), disabled: !!l.plannerId,
          onclick: () => { l.tipo = NT_ORDEN[(NT_ORDEN.indexOf(l.tipo) + 1) % NT_ORDEN.length]; if (l.tipo !== 'recordatorio') delete l.hecho; guardar(); pintar(l.id); } }, t.icon());
        let accion = null;
        if (l.tipo === 'tarea') {
          const st = ntEstadoPlanner(l);
          accion = st ? h('button', { type: 'button', class: 'nt-pl ' + st, title: st === 'hecha' ? 'Completada en Planner' : 'Abrir en Trabajo', onclick: () => ntIrATarea(l) }, st === 'hecha' ? ICON.check() : null, st === 'hecha' ? 'Hecha' : 'En Planner')
            : h('button', { type: 'button', class: 'btn subtle small nt-apl', disabled: !String(l.texto || '').trim(), title: 'Crear en Planner, en la primera columna', onclick: () => ntAPlanner(n, [l]) }, '→ Planner');
        } else if (l.tipo === 'recordatorio') {
          accion = h('button', { type: 'button', class: 'nt-hecho' + (l.hecho ? ' on' : ''), 'aria-pressed': l.hecho ? 'true' : 'false', title: l.hecho ? 'Hecho: pulsa para reabrir' : 'Marcar como hecho',
            onclick: () => { l.hecho = !l.hecho; guardar(); pintar(l.id); } }, ICON.check());
        }
        const quitar = h('button', { type: 'button', class: 'icon-btn mini nt-quitar', 'aria-label': 'Quitar línea', title: 'Quitar línea',
          onclick: () => { n.lineas.splice(i, 1); if (!n.lineas.length) n.lineas.push({ id: uid(), texto: '', tipo: 'nota' }); guardar(); pintar(); pintarPie(); } }, ICON.close());
        return h('div', { class: 'nt-linea t-' + l.tipo + (l.hecho ? ' hecho' : '') }, tipoBtn, ta, accion, quitar);
      }));
      lineasBox.querySelectorAll('textarea').forEach(autoalto);
      pintarPie();
      if (focoId) enfocar(focoId, pos);
    }

    const borrar = h('button', { type: 'button', class: 'btn danger small', onclick: () => {
      if (!ntVacia(n) && !confirm('¿Borrar esta nota? Se borra también de tu OneDrive del trabajo (las tareas pasadas a Planner se quedan).')) return;
      ntBorrar(n); ntAbierta = null; renderNotas(true);
    } }, ICON.trash(), 'Borrar');
    root.replaceChildren(
      h('div', { class: 'nt-bar' },
        h('button', { type: 'button', class: 'btn ghost small', onclick: ntCerrar }, ICON.left(), 'Notas'),
        h('span', { class: 'spacer' }), borrar),
      h('section', { class: 'panel nt-editor' },
        titulo,
        h('div', { class: 'nt-cab' }, fecha, hora, r ? h('span', { class: 'nt-chip reu' }, ICON.calendar(), 'Reunión del calendario') : h('span', { class: 'nt-chip' }, 'Reunión aparte')),
        r ? asis : null,
        lineasBox,
        pie),
      ntEstadoLinea());
    pintar();
    pintarAsis();
    if (foco === 'titulo') titulo.focus();
    else if (foco === 'linea') enfocar(n.lineas[n.lineas.length - 1].id);
    else requestAnimationFrame(() => lineasBox.querySelectorAll('textarea').forEach(autoalto));
  }

  // Las líneas de una nota cambian de alto si cambia el ancho (girar el iPad, redimensionar la ventana)
  window.addEventListener('resize', () => { document.querySelectorAll('.nt-texto').forEach(ta => { ta.style.height = 'auto'; ta.style.height = ta.scrollHeight + 'px'; }); });

  // ---------- menú lateral ----------
  function toggleSidebar(show) {
    const app = document.getElementById('app');
    if (SMALL.matches) {
      app.classList.toggle('sb-open', show);
      document.getElementById('sidebarScrim').hidden = !show;
    } else {
      S.ui.sidebarHidden = !show;
      saveUi();
      applyLayout();
    }
  }

  // ---------- arranque ----------
  function bind() {
    document.getElementById('hideSidebar').addEventListener('click', () => toggleSidebar(false));
    document.getElementById('showSidebar').addEventListener('click', () => toggleSidebar(true));
    document.getElementById('sidebarScrim').addEventListener('click', () => toggleSidebar(false));
    document.getElementById('drawerScrim').addEventListener('click', closeDrawer);
    document.getElementById('syncBtn').addEventListener('click', () => {
      // Se ponen al día todas las fuentes, pero solo avisa de que ha ido bien la de la pantalla activa
      // (los errores se avisan siempre)
      const v = S.ui.view;
      const trabajos = [];
      // Todoist primero: el calendario se pone al día con sus fechas ya leídas
      const todoistP = doSync({ silent: v !== 'personal' && v !== 'compra', manual: true });
      // Si la sesión de OneDrive caducó, este clic lleva al login de Microsoft
      if (odConnected() && S.odState === 'login') odConnect();
      else trabajos.push(syncDatos({ notify: v === 'gastos' || v === 'consumos', manual: true }));
      // Contactos de Google: solo si el permiso sigue vigente (no se sale de la página sin pedirlo)
      if (ggConnected() && ggTokenOk()) trabajos.push(syncContactos({ notify: v === 'contactos', manual: true }).then(async r => { await todoistP.catch(() => null); return [r, await calSync({ notify: v === 'calendario', manual: true })]; }));
      // Sin permiso vigente no se sale de la página, pero se avisa de que Google se queda sin actualizar
      else if (ggConnected()) {
        pedirReconexion('Google', 'El permiso de Google ha caducado (dura una hora): ' + (calReady() ? 'el calendario y los contactos' : 'los contactos') + ' no se han actualizado.', ggLogin);
        trabajos.push(Promise.resolve({ fuente: 'google', detalle: [], error: null, reconectar: true, texto: 'Google: hay que reconectar (permiso caducado)' }));
      }
      // Planner: si la sesión del trabajo caducó, este clic lleva a reconectar
      if (plConnected()) { if (S.plState === 'login') plConnect(); else trabajos.push(plSync({ notify: v === 'trabajo', manual: true })); }
      // Notas de reuniones (OneDrive del trabajo): si falta permiso o caducó la sesión, este clic lleva a darlo
      if (plConnected() && (ntEnUso() || v === 'notas') && S.plState !== 'login') {
        if (S.ntState === 'login' || S.ntState === 'permiso') ntConectar('sync');
        else trabajos.push(ntSync({ notify: v === 'notas', manual: true }));
      }
      trabajos.push(todoistP);
      // Una sola entrada de auditoría con el resultado de cada fuente (se registra siempre, aunque no haya cambios)
      Promise.all(trabajos.map(p => p.catch(() => null))).then(rs => {
        const res = rs.flat().filter(Boolean);
        if (!res.length) return;
        const n = res.reduce((a, r) => a + (r.error || r.reconectar ? 0 : r.detalle.length), 0), err = res.filter(r => r.error).length;
        const rec = [...new Set(res.filter(r => r.reconectar).map(r => r.fuente === 'contactos' || r.fuente === 'calendario' ? 'Google' : AUD_FUENTES[r.fuente][0]))];
        const detalle = [];
        for (const r of res) { detalle.push(r.texto); for (const d of r.detalle.slice(0, 50)) detalle.push('· ' + d); }
        audit('visir', err ? 'error' : 'sync', 'Sincronización manual: ' + (n ? plural(n, 'cambio') : 'sin cambios') + (err ? ' · ' + plural(err, 'fuente') + ' con error' : '') + (rec.length ? ' · hay que reconectar ' + rec.join(' y ') : ''),
          { detalle, fuentes: res.map(r => r.fuente) });
      });
    });
    document.getElementById('addBtn').addEventListener('click', () => {
      const cfg = VIEWS[S.ui.view];
      if (cfg && cfg.onAdd) return cfg.onAdd();
      const cols = columns();
      if (cols.length) openNew(cols[0].key, true);
    });
    document.querySelectorAll('.nav-item[data-view]').forEach(a => a.addEventListener('click', e => {
      e.preventDefault();
      showView(a.dataset.view);
    }));
    document.getElementById('openSettings').addEventListener('click', () => { if (SMALL.matches) toggleSidebar(false); openSettings(); });
    document.getElementById('projectSelect').addEventListener('change', e => {
      S.filter.clear();
      if (isWork()) {
        S.pl.planId = e.target.value;
        savePl();
        plSync();
        return;
      }
      S.ui.projectId = e.target.value;
      saveUi();
      renderAll();
    });
    document.addEventListener('keydown', e => {
      if (e.key === 'Escape' && S.editing && !document.querySelector('.modal-wrap')) closeDrawer();
    });
    SMALL.addEventListener('change', applyLayout);
    setInterval(() => {
      renderSyncState();
      // Al cambiar de día se recalculan los cumpledías
      const cfg = VIEWS[S.ui.view];
      const el = cfg && cfg.el && document.getElementById(cfg.el);
      const escribiendo = el && el.contains(document.activeElement) && /^(INPUT|TEXTAREA|SELECT)$/.test(document.activeElement.tagName);
      if (el && !el.hidden && !escribiendo && el.dataset.day !== String(todayUtc())) cfg.render();
    }, 60000);
  }

  // ---------- pantalla Compra ----------
  // Lista simple del proyecto «Compra» de Todoist (donde también apunta Alexa a través de Homey).
  // Añadir crea la tarea en ese proyecto; marcar la completa (comprado), con deshacer.
  const compraProyecto = () => S.data && S.data.projects.find(p => normName(p.name) === 'compra');
  const compraItems = () => { const p = compraProyecto(); return p ? S.data.items.filter(i => i.project_id === p.id && !i.parent_id).sort((a, b) => a.child_order - b.child_order) : []; };
  function renderCompra() {
    const root = document.getElementById('viewCompra');
    root.dataset.day = String(todayUtc()); // si no, el repaso de cada minuto la repintaba (y borraba lo que estuvieras escribiendo)
    const nota = (msg, label, fn) => root.replaceChildren(h('section', { class: 'panel' }, h('p', { class: 'muted empty-note' }, msg),
      label ? h('div', { class: 'row-actions' }, h('button', { type: 'button', class: 'btn primary small', onclick: fn }, label)) : null));
    if (!S.token) return nota('Conecta Todoist para ver aquí tu lista de la compra.', 'Ir a Ajustes', openSettings);
    if (!S.data) return nota('Cargando tus tareas de Todoist…');
    const pr = compraProyecto();
    if (!pr) return nota('Crea en Todoist un proyecto llamado «Compra» y pulsa Sincronizar: aquí verás su lista. Es donde apunta Alexa lo que le dices.', 'Sincronizar', () => doSync());
    const items = compraItems();
    const input = h('input', { class: 'input', id: 'compraInput', type: 'text', maxlength: '200', placeholder: 'Añadir a la compra…', 'aria-label': 'Añadir a la compra', autocomplete: 'off', enterkeyhint: 'done' });
    const add = () => { const v = input.value.trim(); if (!v) return; input.value = ''; compraAnadir(v); };
    input.addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); add(); } });
    const lista = h('div', { class: 'compra-list' }, items.map(i => {
      const pend = String(i.id).startsWith('tmp-');
      return h('div', { class: 'compra-item' + (pend ? ' pending' : '') },
        h('button', { type: 'button', class: 'check compra-check', 'aria-label': 'Comprado: ' + cleanTitle(i.content), disabled: pend, onclick: () => compraComprado(i.id) }),
        h('span', { class: 'compra-name' }, cleanTitle(i.content)));
    }));
    root.replaceChildren(h('section', { class: 'panel compra-panel' },
      h('div', { class: 'compra-add' }, input, h('button', { type: 'button', class: 'btn primary small', onclick: add }, ICON.plus(), 'Añadir')),
      h('div', { class: 'panel-head' }, h('h2', null, items.length ? plural(items.length, 'cosa', 'cosas') + ' por comprar' : 'Nada por comprar')),
      items.length ? lista : h('p', { class: 'muted empty-note' }, 'La lista está vacía. Añade algo aquí o díselo a Alexa: «Alexa, apunta leche».'),
      h('p', { class: 'hint' }, 'Es el proyecto «Compra» de Todoist. Lo que apuntas con Alexa llega en un minuto; pulsa Sincronizar para verlo.')));
  }
  async function compraAnadir(texto) {
    const pr = compraProyecto();
    if (!pr) return;
    const nombre = texto.charAt(0).toUpperCase() + texto.slice(1);
    if (compraItems().some(i => normName(cleanTitle(i.content)) === normName(nombre))) { toast('«' + nombre + '» ya está en la lista.'); return; }
    const tempId = 'tmp-' + uid();
    const item = { id: tempId, content: nombre, project_id: pr.id, section_id: null, parent_id: null, child_order: compraItems().reduce((m, i) => Math.max(m, i.child_order), 0) + 1, recurring: false };
    S.data.items.push(item);
    renderCompra();
    try {
      const map = await runCommands([{ type: 'item_add', temp_id: tempId, uuid: uid(), args: { content: nombre, project_id: pr.id } }]);
      if (!map[tempId]) throw new ApiError('command', 'Todoist no devolvió el identificador.');
      item.id = map[tempId];
      saveCache();
      if (S.ui.view === 'compra') renderCompra();
    } catch (e) {
      S.data.items = S.data.items.filter(i => i.id !== tempId);
      await recover(e);
    }
  }
  async function compraComprado(id) {
    const idx = S.data.items.findIndex(i => i.id === id);
    if (idx < 0) return;
    const [item] = S.data.items.splice(idx, 1);
    saveCache();
    renderCompra();
    toast('Comprado: ' + cleanTitle(item.content), 'ok', { label: 'Deshacer', fn: async () => {
      S.data.items.push(item);
      saveCache();
      if (S.ui.view === 'compra') renderCompra();
      try { await runCommands([{ type: 'item_uncomplete', uuid: uid(), args: { id: item.id } }]); } catch (e) { await recover(e); }
    } });
    try { await runCommands([{ type: 'item_close', uuid: uid(), args: { id } }]); } catch (e) { await recover(e); }
  }

  // ---------- pantalla Auditoría ----------
  const audF = { tipo: 'todo', fuente: null, disp: '', q: '', ver: 200 };
  const audAbiertos = new Set();
  const audFiltradas = () => {
    const q = normName(audF.q);
    return Object.values(S.datos.colecciones.auditoria || {}).sort((a, b) => b.ts - a.ts).filter(r =>
      (audF.tipo === 'todo' || r.tipo === audF.tipo) &&
      (!audF.fuente || r.fuente === audF.fuente || (r.fuentes || []).includes(audF.fuente)) &&
      (!audF.disp || r.disp === audF.disp) &&
      (!q || normName(r.texto + ' ' + (r.detalle || []).join(' ') + ' ' + r.disp).includes(q)));
  };
  function renderAuditoria() {
    const root = document.getElementById('viewAuditoria');
    setTimeout(audVigilar, 0);
    const todas = Object.values(S.datos.colecciones.auditoria || {});
    const hoy0 = new Date(); hoy0.setHours(0, 0, 0, 0);
    const sem = Date.now() - 7 * 86400000;
    const stat = (label, value, sub, cls) => h('div', { class: 'stat' + (cls ? ' ' + cls : '') },
      h('span', { class: 'stat-label' }, label), h('span', { class: 'stat-value' }, value), h('span', { class: 'stat-sub' }, sub));
    const nHoy = todas.filter(r => r.ts >= hoy0.getTime()).length;
    const nCamb = todas.filter(r => r.ts >= sem && r.tipo === 'cambio').length;
    const nErr = todas.filter(r => r.ts >= sem && r.tipo === 'error').length;
    const ultSync = todas.filter(r => r.tipo === 'sync' && !r.auto).sort((a, b) => b.ts - a.ts)[0];
    const stats = h('div', { class: 'stats' },
      stat('Hoy', String(nHoy), nHoy === 1 ? 'entrada' : 'entradas', 'accent'),
      stat('Cambios', String(nCamb), 'últimos 7 días'),
      stat('Errores', String(nErr), 'últimos 7 días', nErr ? 'aud-err' : ''),
      stat('Última sincronización', ultSync ? new Date(ultSync.ts).toLocaleTimeString('es-ES', { hour: '2-digit', minute: '2-digit' }) : '—', ultSync ? (new Date(ultSync.ts).toDateString() === new Date().toDateString() ? 'hoy' : new Date(ultSync.ts).toLocaleDateString('es-ES', { day: 'numeric', month: 'short' })) + ' · ' + ultSync.disp : 'manual'));

    const seg = h('div', { class: 'seg aud-seg', role: 'group', 'aria-label': 'Tipo' },
      [['todo', 'Todo'], ['cambio', 'Cambios'], ['sync', 'Sincronizaciones'], ['error', 'Errores'], ['conexion', 'Conexiones']].map(([k, l]) =>
        h('button', { type: 'button', class: audF.tipo === k ? 'on' : '', 'aria-pressed': audF.tipo === k ? 'true' : 'false', onclick: () => { audF.tipo = k; audF.ver = 200; renderAuditoria(); } }, l)));
    const presentes = new Set(todas.flatMap(r => [r.fuente].concat(r.fuentes || [])));
    const chip = (k, label, color) => h('button', { type: 'button', class: 'chip' + (audF.fuente === k ? ' on' : ''), style: '--c:' + color, 'aria-pressed': audF.fuente === k ? 'true' : 'false',
      onclick: () => { audF.fuente = audF.fuente === k ? null : k; audF.ver = 200; renderAuditoria(); } }, k === null ? null : h('span', { class: 'dot' }), label);
    const chips = h('div', { class: 'chips' }, chip(null, 'Todas', '#C9D0DC'),
      Object.entries(AUD_FUENTES).filter(([k]) => presentes.has(k)).map(([k, [l, c]]) => chip(k, l, c)));
    const disps = [...new Set(todas.map(r => r.disp))].sort((a, b) => a.localeCompare(b, 'es'));
    if (audF.disp && !disps.includes(audF.disp)) audF.disp = '';
    const dsel = disps.length > 1 ? h('select', { class: 'select aud-disp', 'aria-label': 'Dispositivo' }, h('option', { value: '' }, 'Todos los dispositivos'), disps.map(d => h('option', { value: d, selected: d === audF.disp }, d))) : null;
    if (dsel) dsel.addEventListener('change', () => { audF.disp = dsel.value; audF.ver = 200; draw(); });
    const search = h('input', { class: 'input search', type: 'search', placeholder: 'Buscar en el historial', value: audF.q, 'aria-label': 'Buscar en el historial', autocomplete: 'off' });
    search.addEventListener('input', () => { audF.q = search.value; audF.ver = 200; draw(); });
    const count = h('span', { class: 'panel-total' });
    const list = h('div', { class: 'aud-list' });

    const diaTxt = d => {
      const t0 = new Date(); t0.setHours(0, 0, 0, 0);
      const x = new Date(d); x.setHours(0, 0, 0, 0);
      const diff = Math.round((t0 - x) / 86400000);
      return diff === 0 ? 'Hoy' : diff === 1 ? 'Ayer' : cap(x.toLocaleDateString('es-ES', { weekday: 'long', day: 'numeric', month: 'long', year: x.getFullYear() === t0.getFullYear() ? undefined : 'numeric' }));
    };
    const fila = r => {
      const [fl, fc] = AUD_FUENTES[r.fuente] || [r.fuente, '#9AA4B5'];
      const abierto = audAbiertos.has(r.id);
      const det = (r.detalle || []).length;
      const meta = [fl, r.disp, r.auto ? 'automático' : ''].filter(Boolean).join(' · ');
      return h('div', { class: 'aud-row aud-' + r.tipo + (abierto ? ' open' : '') },
        h('span', { class: 'aud-time' }, new Date(r.ts).toLocaleTimeString('es-ES', { hour: '2-digit', minute: '2-digit' })),
        h('span', { class: 'cat-dot', style: '--c:' + (isHex(fc) ? fc : '#9AA4B5') }),
        h('div', { class: 'aud-main' },
          h('span', { class: 'aud-text' }, r.tipo === 'error' ? h('span', { class: 'aud-tag err' }, 'Error') : r.tipo === 'conexion' ? h('span', { class: 'aud-tag' }, 'Conexión') : r.tipo === 'sync' ? h('span', { class: 'aud-tag' }, 'Sincronización') : null, r.texto),
          h('span', { class: 'aud-meta' }, meta),
          det ? h('button', { type: 'button', class: 'btn subtle small aud-more', 'aria-expanded': abierto ? 'true' : 'false',
            onclick: () => { if (abierto) audAbiertos.delete(r.id); else audAbiertos.add(r.id); draw(); } }, abierto ? 'Ocultar detalle' : 'Ver detalle (' + det + ')') : null,
          abierto ? h('ul', { class: 'aud-det' }, r.detalle.map(x => h('li', { class: /^· /.test(x) ? 'sub' : '' }, x.replace(/^· /, '')))) : null));
    };
    function draw() {
      const fl = audFiltradas();
      count.textContent = plural(fl.length, 'entrada');
      const nodes = [];
      let dia = null;
      for (const r of fl.slice(0, audF.ver)) {
        const d = diaTxt(r.ts);
        if (d !== dia) { nodes.push(h('h3', { class: 'aud-day' }, d)); dia = d; }
        nodes.push(fila(r));
      }
      if (!fl.length) nodes.push(h('p', { class: 'muted empty-note' }, todas.length ? 'Nada coincide con el filtro.' : 'Aún no hay nada registrado. Aquí irán apareciendo los cambios, sincronizaciones y conexiones.'));
      if (fl.length > audF.ver) nodes.push(h('div', { class: 'row-actions' }, h('button', { type: 'button', class: 'btn ghost small', onclick: () => { audF.ver += 300; draw(); } }, 'Ver más (' + (fl.length - audF.ver) + ')')));
      list.replaceChildren(...nodes);
    }
    draw();
    const nota = h('p', { class: 'hint aud-nota' }, odConnected()
      ? 'Se guardan los últimos ' + AUD_DIAS + ' días y se comparte entre tus dispositivos: lo que se registra se sube solo y, con esta pantalla abierta, se actualiza cada 2 minutos. Lo anterior se archiva solo en tu OneDrive, en la carpeta logs de la app (un fichero de texto por mes). Este dispositivo: ' + dispNombre() + '.'
      : 'Sin OneDrive conectado, el historial se queda en este navegador y no se archiva. Este dispositivo: ' + dispNombre() + '.');
    root.replaceChildren(stats,
      h('section', { class: 'panel' },
        h('div', { class: 'panel-head' }, search, dsel, count,
          odConnected() ? h('button', { type: 'button', class: 'btn ghost small', title: 'Lee y sube el historial de OneDrive (sin tocar lo demás)', onclick: () => audActualizar({ notify: true }) }, 'Actualizar') : null),
        h('div', { class: 'aud-filters' }, seg), chips, list, nota));
  }
  function exportarAuditoria() {
    const fl = audFiltradas();
    if (!fl.length) { toast('No hay nada que exportar con este filtro.', 'error'); return; }
    const q = x => '"' + String(x || '').replace(/"/g, '""') + '"';
    const filas = [['Fecha y hora', 'Dispositivo', 'Fuente', 'Tipo', 'Descripción', 'Detalle'].map(q).join(';')]
      .concat(fl.map(r => [fechaHora(r.ts), r.disp, (AUD_FUENTES[r.fuente] || [r.fuente])[0], (AUD_TIPOS[r.tipo] || r.tipo) + (r.auto ? ' (automático)' : ''), r.texto, (r.detalle || []).join(' | ')].map(q).join(';')));
    const blob = new Blob(['﻿' + filas.join('\r\n')], { type: 'text/csv;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = h('a', { href: url, download: 'visir-auditoria-' + fechaHora(Date.now()).slice(0, 10) + '.csv' });
    document.body.append(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  }

  function start() {
    // Versión publicada al pie del menú: el número anti-caché con que se ha cargado app.js
    const vSrc = (document.querySelector('script[src^="app.js"]') || {}).src || '';
    const vNum = (/[?&]v=(\d+)/.exec(vSrc) || [])[1];
    document.getElementById('appVersion').textContent = vNum ? 'v' + vNum : '';
    // Al pasar a ancho de móvil (o volver) con un filtro de etiquetas puesto, el tablero se repinta
    try { window.matchMedia('(max-width: 700px)').addEventListener('change', () => { if (S.filter.size && (S.ui.view === 'personal' || S.ui.view === 'trabajo')) renderBoard(); }); } catch (e) { /* navegador antiguo */ }
    audSnap = snapDatos(); // foto inicial: desde aquí se registran los cambios
    recordarNombres();
    bind();
    renderAll();
    ggHandleReturn();
    // MSAL se prepara al arrancar (sin conectar con nada) para que el login responda al primer clic
    if (S.od.clientId) loadMsal().catch(() => {});
    if (!S.token) openSetup();
    else if (!S.data) doSync({ silent: true });
    else tdAuto(); // al abrir la app, Todoist se pone al día solo
  }

  if (typeof Sortable === 'undefined') {
    document.body.textContent = 'Falta el fichero Sortable.min.js junto a index.html.';
    return;
  }
  start();
})();
