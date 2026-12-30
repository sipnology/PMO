// Reglas de la plataforma, sin red ni pantalla. Cada proyecto es un solo documento con sus tareas, OC, facturas, solicitudes e historial.
import { calendario, programar, orden } from './gantt.js';
export const COL = [['Pendiente', '#8a97a8'], ['En curso', '#2f6fc4'], ['En revisión', '#7b54b8'], ['Bloqueada', '#cf3f3f'], ['Terminada', '#2e9e6b']];
export const PRI = { Alta: 'g4', Media: 'g1', Baja: '' };
export const ROLES = ['Director', 'Líder PMO', 'PM', 'Participante'];
export const JEFES = ['Director', 'Líder PMO'];
export const MOD = [['ga', 'Cronograma', 'Gantt, dependencias y ruta crítica'], ['oc', 'OC y facturas', 'Montos, saldos y archivos'], ['ar', 'Archivos', 'Subcarpetas del proyecto'], ['mi', 'Fases', 'Agrupa tareas por etapa'], ['bi', 'Historial', 'Quién cambió qué y cuándo']];
export const SUB = ['01 Alcance y documentos', '02 OC del cliente', '03 OC a proveedores', '04 Facturas', '05 Tareas'];
export const PLANTILLAS = { 'Implementación': ['Kickoff con el cliente', 'Levantamiento técnico', 'Compra de equipo', 'Configuración', 'Instalación en sitio', 'Pruebas de aceptación', 'Memoria técnica', 'Cierre y entrega'], 'Póliza de soporte': ['Alta de la póliza', 'Calendario de mantenimientos', 'Reporte trimestral'] };
export const DIAS_PAPELERA = 30;
export const hoyMx = (d = new Date()) => new Intl.DateTimeFormat('en-CA', { timeZone: 'America/Mexico_City' }).format(d);
export const correo = (m) => String(m || '').trim().toLowerCase();
export const cerrada = (x) => x.e === 'Terminada' || x.e === 'Cancelada';
export const vencida = (x, hoy) => !cerrada(x) && !x.pz && !!x.f && x.f < hoy;
export const avance = (y) => { const l = y.T.filter((x) => x.e !== 'Cancelada'); return l.length ? Math.round(l.filter((x) => x.e === 'Terminada').length / l.length * 100) : 0; };
export const error = (m) => Object.assign(new Error(m), { validacion: true });
const cent = (n) => Math.round((+n + Number.EPSILON) * 100) / 100;

/** Nombre válido para carpeta o archivo de SharePoint. */
export const nombreSeguro = (n) => String(n || '').replace(/["*:<>?/\\|#%~]/g, ' ').replace(/\s+/g, ' ').trim().replace(/^[. ]+|[. ]+$/g, '').slice(0, 90).trim();

/** Ruta de fases de un grupo: «Implementación / Sitio 1». */
export const rutaG = (GR, id) => { const out = []; let g = GR.find((z) => z.id === id), n = 0; while (g && n++ < 30) { out.unshift(g.n); g = GR.find((z) => z.id === g.pa); } return out.join(' / '); };
export const nombreG = (n) => String(n || '').replace(/\s+\/\s+/g, ' - ').replace(/\s+/g, ' ').trim().slice(0, 150);
const sigG = (GR) => 'G' + (Math.max(0, ...GR.map((g) => +g.id.slice(1) || 0)) + 1);
const maxO = (d) => Math.max(0, ...d.GR.map((g) => g.o || 0), ...d.T.map((x) => x.o || 0));
/** Busca la fase por su ruta y crea lo que falte. Regresa su id, o '' si no hay ruta. */
export function grupoDe(d, ruta, o) { let pa = ''; for (const n of String(ruta || '').split(' / ').map(nombreG).filter(Boolean)) { let g = d.GR.find((z) => z.pa === pa && z.n.toLowerCase() === n.toLowerCase()); if (!g) { g = { id: sigG(d.GR), n, pa, o: o ?? maxO(d) + 1 }; d.GR.push(g); } pa = g.id; } return pa; }
/** Renglones del cronograma en orden, con su nivel: {g, niv} para fases y {x, niv} para tareas. */
export function esquema(d, T = d.T.filter((x) => x.e !== 'Cancelada')) {
  const ids = new Set(d.GR.map((g) => g.id)), H = new Map(), mete = (pa, z) => { const k = ids.has(pa) ? pa : ''; (H.get(k) || H.set(k, []).get(k)).push(z); }, out = [], ya = new Set();
  for (const g of d.GR) mete(g.pa === g.id ? '' : g.pa, { g, o: g.o || 0 }); for (const x of T) mete(x.gr, { x, o: x.o || 0 });
  const ve = (k, niv) => { for (const z of (H.get(k) || []).sort((a, b) => a.o - b.o)) { if (z.g) { if (ya.has(z.g.id)) continue; ya.add(z.g.id); out.push({ g: z.g, niv }); ve(z.g.id, niv + 1); } else out.push({ x: z.x, niv }); } };
  ve('', 1); for (const g of d.GR) if (!ya.has(g.id)) { g.pa = ''; ya.add(g.id); out.push({ g, niv: 1 }); ve(g.id, 2); } return out;
}
function ordena(o) {
  if (!Array.isArray(o.GR)) o.GR = []; let n = maxO(o);
  for (const x of o.T) { if (x.o === undefined) x.o = ++n; if (x.gr === undefined) x.gr = x.fa ? grupoDe(o, x.fa, x.o - .5) : ''; if (x.gr && !o.GR.some((g) => g.id === x.gr)) x.gr = ''; x.fa = x.gr ? rutaG(o.GR, x.gr) : ''; if (x.rx === undefined) x.rx = ''; }
}
export function normalizar(d) {
  const o = d && typeof d === 'object' ? d : {};
  for (const k of ['T', 'O', 'F', 'S', 'H', 'PA', 'g', 'm']) if (!Array.isArray(o[k])) o[k] = [];
  for (const x of [...o.T, ...o.PA]) for (const k of ['ck', 'no', 'ar', 'hi']) if (!Array.isArray(x[k])) x[k] = [];
  ordena(o); o.seq = +o.seq || 0; o.pm = correo(o.pm); o.g = o.g.map(correo); o.e = o.e || 'Activo';
  return o;
}

/** Saldos por moneda de una lista de OC: ordenado, facturado y pagado. Nunca mezcla monedas. */
export function saldos(oc, fa) {
  const r = {};
  for (const o of oc) { const x = r[o.mo] ??= { oc: 0, fa: 0, pa: 0 }; x.oc = cent(x.oc + o.m); for (const f of fa) if (f.o === o.id) { x.fa = cent(x.fa + f.m); if (f.pg) x.pa = cent(x.pa + f.m); } }
  return r;
}

/** Operaciones sobre un proyecto. `yo` = {m, jefe}. Se aplican sobre el documento recién leído, por eso validan otra vez. */
export function operaciones(d, yo, ahora = new Date().toISOString()) {
  const reg = (t) => { d.H.unshift({ c: ahora, q: yo.m, t }); d.H.length = Math.min(d.H.length, 1500); };
  const hi = (x, t) => x.hi.unshift({ c: ahora, q: yo.m, t });
  const tar = (id) => { const x = d.T.find((z) => z.id === id); if (!x) throw error('Esa tarea ya no existe. Actualiza la página.'); return x; };
  const oc = (id) => { const x = d.O.find((z) => z.id === id); if (!x) throw error('Esa OC ya no existe. Actualiza la página.'); return x; };
  const fac = (id) => { const x = d.F.find((z) => z.id === id); if (!x) throw error('Esa factura ya no existe. Actualiza la página.'); return x; };
  const abierto = () => { if (d.e === 'Cerrado') throw error('El proyecto está cerrado.'); };
  const jefe = () => { if (!yo.jefe) throw error('Esta acción la autoriza un jefe o director.'); };
  const monto = (m) => { const n = cent(m); if (!(n > 0)) throw error('Escribe un monto mayor a cero.'); return n; };
  const cabe = (o, m, menos) => { const su = d.F.filter((z) => z.o === o.id && z.id !== menos).reduce((a, z) => a + z.m, 0); if (cent(su + m) > o.m) throw error(`Rebasa la OC: solo quedan ${o.mo} ${cent(o.m - su).toLocaleString('es-MX', { minimumFractionDigits: 2 })} por facturar.`); };
  const nueva = (b) => { d.seq++; const x = { id: 'TAR-' + String(d.seq).padStart(3, '0'), ti: b.ti.trim(), e: 'Pendiente', r: correo(b.r), pr: b.pr in PRI ? b.pr : 'Media', f: b.f || '', fi: b.fi && b.f && b.fi <= b.f ? b.fi : b.f ? '' : b.fi || '', hito: !!b.hito, dep: b.dep || [], av: b.av || 0, gr: b.gr ?? grupoDe(d, b.fa), o: b.o ?? maxO(d) + 1, rx: (b.rx || '').trim().slice(0, 200), d: b.d || '', ck: b.ck || [], no: [], ar: [], hi: [], pz: false, c: ahora }; x.fa = x.gr ? rutaG(d.GR, x.gr) : ''; hi(x, b.origen || 'Creó la tarea'); d.T.push(x); return x; };

  const cal = () => calendario(yo.fes || []), vivas = () => d.T.filter((x) => x.e !== 'Cancelada');
  const recorre = (id) => { const an = new Map(d.T.map((x) => [x.id, x.f])), m = programar(vivas(), cal()).filter((i) => i !== id); for (const i of m) { const x = tar(i); hi(x, `Se recorrió por ${id}: ${an.get(i) || 'sin fecha'} a ${x.f}`); } return m.length; };
  /** Guarda el cronograma: solo toca los campos que cambiaron, sobre las tareas que siguen existiendo. */
  const aplicaPrograma = (v) => {
    const F = /^\d{4}-\d\d-\d\d$/, ids = new Set(d.T.map((x) => x.id)); let n = 0;
    for (const [id, c] of Object.entries(v.ch || {})) {
      if (!ids.has(id)) continue; const x = tar(id), a = x.f;
      if (c.fi !== undefined && F.test(c.fi)) x.fi = c.fi; if (c.f !== undefined && F.test(c.f)) x.f = c.f; if (c.hito !== undefined) x.hito = !!c.hito; if (c.av !== undefined && x.e !== 'Terminada') x.av = Math.max(0, Math.min(100, Math.trunc(+c.av) || 0));
      if (c.ti?.trim()) x.ti = c.ti.trim().slice(0, 250); if (c.rx !== undefined) x.rx = String(c.rx).trim().slice(0, 200);
      if (c.dep) x.dep = c.dep.filter((p) => ids.has(p.id) && p.id !== id).map((p) => ({ id: p.id, t: ['FC', 'CC', 'FF', 'CF'].includes(p.t) ? p.t : 'FC', l: Math.trunc(+p.l) || 0 }));
      if (x.f && x.fi > x.f) x.fi = x.f; hi(x, a !== x.f ? `Cronograma: ${a || 'sin fecha'} a ${x.f}` : 'Cambió su programación'); n++;
    }
    if (!orden(vivas())) throw error('Las dependencias forman un ciclo. Revísalas y vuelve a guardar.');
    if (v.est) { // fases y acomodo de los renglones
      const nu = v.est.GR.filter((g) => g.id && nombreG(g.n)).map((g) => ({ id: String(g.id), n: nombreG(g.n), pa: String(g.pa || ''), o: +g.o || 0 })), ig = new Set(nu.map((g) => g.id)); d.GR = nu;
      for (const [id, [gr, o]] of Object.entries(v.est.pos || {})) if (ids.has(id)) { const x = tar(id); x.gr = ig.has(gr) ? gr : ''; x.o = +o || 0; }
      for (const x of [...d.T, ...d.PA]) { if (x.gr && !ig.has(x.gr)) x.gr = ''; x.fa = x.gr ? rutaG(d.GR, x.gr) : ''; } esquema(d);
    } programar(vivas(), cal()); return n;
  };

  // Lo que un PM o participante debe pedir. Aquí solo entra un jefe, directo o al autorizar.
  const APLICA = {
    fecha: (id, v) => { const x = tar(id); if (!/^\d{4}-\d\d-\d\d$/.test(v || '')) throw error('Elige la fecha nueva.'); hi(x, `Fecha compromiso: ${x.f || 'sin fecha'} a ${v}`); x.f = v; if (x.fi > v || x.hito) x.fi = v; const n = recorre(id); if (n) hi(x, `Recorrió ${n} tarea${n > 1 ? 's' : ''} que dependen de esta`); },
    programa: (_, v) => aplicaPrograma(v),
    eliminar: (id) => { const x = tar(id); d.T.splice(d.T.indexOf(x), 1); for (const z of d.T) if (z.dep) z.dep = z.dep.filter((p) => p.id !== id); x.bo = ahora; d.PA.unshift(x); for (const s of d.S) if (s.e === 'Pendiente' && s.o === id) s.e = 'Sin efecto'; },
    pausar: (id, v, m) => { const x = tar(id); x.pm = m; if (v === 'Cancelar') { x.e = 'Cancelada'; x.pz = false; x.bl = ''; } else x.pz = true; hi(x, `${v === 'Cancelar' ? 'Cancelada' : 'Pausada'}: ${m}`); },
    cerrar: () => { d.e = 'Cerrado'; d.fc = ahora; },
    oc: (id, v) => { const x = oc(id), m = monto(v.m), fs = d.F.filter((z) => z.o === id); if (fs.reduce((a, z) => a + z.m, 0) > m + .004) throw error('El monto queda por debajo de lo ya facturado.'); if (fs.length && v.mo !== x.mo) throw error('No se puede cambiar la moneda: ya tiene facturas.'); Object.assign(x, { q: v.q, m, mo: v.mo, f: v.f }); },
    ocb: (id) => { const x = oc(id); if (d.F.some((z) => z.o === id)) throw error('Tiene facturas ligadas. Elimínalas primero.'); d.O.splice(d.O.indexOf(x), 1); },
    fac: (id, v) => { const x = fac(id), m = monto(v.m); cabe(oc(x.o), m, id); Object.assign(x, { m, f: v.f, v: v.v }); },
    facb: (id) => { const x = fac(id); d.F.splice(d.F.indexOf(x), 1); },
  };
  return {
    reg,
    crear(b) { abierto(); if (!b.ti?.trim()) throw error('Escribe el título de la tarea.'); const x = nueva(b); reg(`Creó ${x.id}: ${x.ti}`); return x; },
    editar(id, v) { abierto(); if (!v.ti?.trim()) throw error('El título es obligatorio.'); const x = tar(id), n = { ti: 'título', r: 'responsable', pr: 'prioridad', d: 'descripción', fa: 'fase', rx: 'recursos' }, c = Object.keys(n).filter((k) => v[k] !== undefined && v[k] !== (x[k] || '')); if (!c.length) return; for (const k of c) x[k] = v[k]; if (c.includes('fa')) { x.gr = grupoDe(d, v.fa); x.o = maxO(d) + 1; x.fa = x.gr ? rutaG(d.GR, x.gr) : ''; } const t = 'Cambió ' + c.map((k) => n[k]).join(', '); hi(x, t); reg(`${t} en ${id}`); },
    mover(id, e, m) { abierto(); const x = tar(id); if (x.e === e) return; if (x.pz) throw error('La tarea está pausada. Reanúdala primero.'); if (x.e === 'Cancelada') throw error('La tarea está cancelada. Reactívala primero.'); if (!COL.some((c) => c[0] === e)) throw error('Estado desconocido.'); if (e === 'Bloqueada' && !m?.trim()) throw error('Escribe qué la bloquea.'); x.bl = e === 'Bloqueada' ? m.trim() : ''; x.e = e; if (e === 'Terminada') x.ft = ahora; else delete x.ft; hi(x, `Pasó a ${e}${x.bl ? ': ' + x.bl : ''}`); reg(`Movió ${id} a ${e}`); },
    reanudar(id) { abierto(); const x = tar(id); if (x.e === 'Cancelada') { jefe(); x.e = 'Pendiente'; } x.pz = false; x.pm = ''; hi(x, 'Reanudó la tarea'); reg('Reanudó ' + id); },
    punto(id, t) { abierto(); if (t.trim()) tar(id).ck.push([t.trim(), 0]); },
    marcar(id, i, v, t) { abierto(); const c = tar(id).ck[i]; if (!c || c[0] !== t) throw error('La lista cambió. Actualiza la página.'); c[1] = v ? 1 : 0; },
    nota(id, t) { abierto(); if (!t.trim()) throw error('La nota está vacía.'); tar(id).no.push({ c: ahora, q: yo.m, t: t.trim() }); reg('Agregó una nota en ' + id); },
    adjunto(id, a) { tar(id).ar.push(a); reg(`Adjuntó ${a.n} en ${id}`); },
    oc(b) { abierto(); if (!b.id?.trim()) throw error('Escribe el folio.'); if (!b.q?.trim()) throw error('Escribe el cliente o proveedor.'); if (d.O.some((z) => z.id.toLowerCase() === b.id.trim().toLowerCase())) throw error('Ya existe una OC con ese folio.'); if (!['MXN', 'USD'].includes(b.mo)) throw error('Elige la moneda.'); d.O.push({ id: b.id.trim(), t: b.t, q: b.q.trim(), m: monto(b.m), mo: b.mo, f: b.f, a: b.a || null }); reg('Registró la OC ' + b.id.trim()); },
    factura(b) { abierto(); const o = oc(b.o), m = monto(b.m); if (!b.id?.trim()) throw error('Escribe el folio.'); if (d.F.some((z) => z.id.toLowerCase() === b.id.trim().toLowerCase() && oc(z.o).t === o.t && oc(z.o).q === o.q || b.u && z.u === b.u)) throw error('Esa factura ya está registrada.'); if (b.mx && b.mx !== o.mo) throw error(`La factura está en ${b.mx} y la OC en ${o.mo}.`); cabe(o, m); const id = d.F.some((z) => z.id === b.id.trim()) ? `${b.id.trim()} (${o.q})` : b.id.trim(); d.F.push({ id, o: o.id, m, f: b.f, v: b.v, u: b.u || '', a: b.a || null }); reg('Registró la factura ' + id); },
    pagar(id, f) { const x = fac(id); if (!f) throw error('Elige la fecha.'); if (f < x.f) throw error('La fecha de pago es anterior a la factura.'); x.pg = f; reg('Registró el pago de ' + id); },
    /** Un jefe aplica directo; los demás dejan la solicitud en espera. Regresa true si se aplicó. */
    pedir(k, o, ti, de, v, mo, tx) {
      if (k !== 'cerrar') abierto(); if (!APLICA[k]) throw error('Acción desconocida.'); if (!mo?.trim()) throw error('Escribe el motivo.');
      if (d.S.some((s) => s.e === 'Pendiente' && s.k === k && s.o === o)) throw error('Ya hay una solicitud igual en espera.');
      if (yo.jefe) { APLICA[k](o, v, mo.trim()); reg(`${ti}: ${de}. Motivo: ${mo.trim()}`); return true; }
      const copia = structuredClone({ ...d }); operaciones(copia, { ...yo, jefe: true }, ahora).probar(k, o, v, mo);
      d.S.unshift({ id: ahora + '-' + Math.random().toString(36).slice(2, 7), k, o, ti, de, v, tx: tx || '', q: yo.m, mo: mo.trim(), e: 'Pendiente', c: ahora }); reg(`Pidió ${ti.toLowerCase()}: ${de}`); return false;
    },
    programa(v) { abierto(); if (!yo.jefe && Object.entries(v.ch || {}).some(([i, c]) => c.f !== undefined && d.T.find((x) => x.id === i)?.f && c.f !== d.T.find((x) => x.id === i).f)) throw error('Mueve fechas compromiso: pide la autorización.'); aplicaPrograma(v); reg('Actualizó el cronograma'); },
    fechar(id, v) { abierto(); const x = tar(id); if (x.f) throw error('Ya tiene fecha compromiso.'); APLICA.fecha(id, v); reg(`Puso fecha a ${id}`); },
    base() { abierto(); jefe(); const T = {}; for (const x of vivas()) if (x.f) T[x.id] = [x.fi || x.f, x.f]; if (!Object.keys(T).length) throw error('Primero pon fechas en el cronograma.'); d.LB = { c: ahora, q: yo.m, T }; reg('Fijó la línea base'); },
    importar(l, ex = {}, de = 'archivo') { abierto(); const m = { ...ex }; for (const b of l) m[b.uid] = nueva({ ...b, gr: grupoDe(d, b.fa), dep: [], origen: `Importada de ${de}` }).id; for (const b of l) { const x = tar(m[b.uid]); x.dep = b.dep.filter((p) => m[p.uid] && p.uid !== b.uid).map((p) => ({ id: m[p.uid], t: p.t, l: p.l })); if (b.av === 100) { x.e = 'Terminada'; x.ft = ahora; } else if (b.av > 0) x.e = 'En curso'; } if (!orden(vivas())) throw error('El archivo tiene dependencias en ciclo.'); reg(`Importó ${l.length} tareas de ${de}`); return m; },
    probar: (k, o, v, m) => APLICA[k](o, v, m),
    resolver(id, ok, co) { jefe(); const s = d.S.find((z) => z.id === id); if (!s || s.e !== 'Pendiente') throw error('Alguien más ya respondió esa solicitud.'); if (ok) { APLICA[s.k](s.o, s.v, s.mo); s.e = 'Autorizada'; } else { if (!co?.trim()) throw error('Escribe el comentario.'); s.e = 'Rechazada'; s.co = co.trim(); } s.rq = yo.m; s.rc = ahora; reg(`${s.e}: ${s.ti}, ${s.de}`); },
    restaurar(id) { jefe(); const i = d.PA.findIndex((z) => z.id === id); if (i < 0) throw error('Ya no está en la papelera.'); const [x] = d.PA.splice(i, 1); delete x.bo; hi(x, 'Restauró la tarea'); d.T.push(x); reg('Restauró ' + id); },
    purgar(id) { jefe(); const i = d.PA.findIndex((z) => z.id === id); if (i < 0) throw error('Ya no está en la papelera.'); const [x] = d.PA.splice(i, 1); reg(`Eliminó definitivamente ${id}: ${x.ti}`); },
    reabrir() { jefe(); d.e = 'Activo'; delete d.fc; reg('Reabrió el proyecto'); },
    configurar(v) { jefe(); if (!v.n?.trim()) throw error('Escribe el nombre del proyecto.'); if (!v.pm) throw error('Elige el PM.'); if (!v.ff) throw error('Elige la fecha de fin.'); if (v.ff < v.fi) throw error('La fecha de fin es anterior al inicio.'); Object.assign(d, { n: v.n.trim(), pm: v.pm, g: v.g.filter((m) => m !== v.pm), fi: v.fi, ff: v.ff, m: v.m }); reg('Cambió la configuración'); },
    plantilla(l) { for (const ti of l) nueva({ ti, r: d.pm, origen: 'Creada desde la plantilla' }); },
    depurar() { const lim = new Date(Date.parse(ahora) - DIAS_PAPELERA * 864e5).toISOString(); d.PA = d.PA.filter((x) => (x.bo || ahora) > lim); },
  };
}

/** Datos de una factura CFDI. Regresa null si el XML no lo es. */
export function leerCfdi(texto) {
  const r = new DOMParser().parseFromString(texto, 'text/xml').documentElement, g = (k) => r.getAttribute(k) || '';
  if (r.localName !== 'Comprobante') return null;
  const t = [...r.getElementsByTagName('*')].find((e) => e.localName === 'TimbreFiscalDigital');
  return { id: [g('Serie'), g('Folio')].filter(Boolean).join('-') || (t?.getAttribute('UUID') || '').slice(0, 8), m: cent((+g('SubTotal') || 0) - (+g('Descuento') || 0)), f: g('Fecha').slice(0, 10), mx: g('Moneda'), u: (t?.getAttribute('UUID') || '').toUpperCase() };
}

export const REPORTES = [['ava', 'Avance', 'Estado de cada proyecto'], ['tar', 'Tareas', 'Detalle con responsable y fecha'], ['sal', 'OC y saldos', 'Facturado, pagado y pendiente'], ['cob', 'Cobranza y pagos', 'Facturas sin pagar'], ['per', 'Carga por persona', 'Abiertas, vencidas y terminadas']];
/** Arma un reporte: columnas [título, tipo] y filas con valores crudos. Tipos: t texto, n número, p porcentaje, d fecha, $ dinero. */
export function reporte(k, Y, { de = '', a = '', hoy, nom }) {
  const en = (f) => (!de || (f && f >= de)) && (!a || (f && f <= a)), dias = (f) => Math.round((Date.parse(hoy) - Date.parse(f)) / 864e5);
  if (k === 'ava') return { c: [['Proyecto', 't'], ['Cliente', 't'], ['PM', 't'], ['Estado', 't'], ['Avance', 'p'], ['Tareas', 'n'], ['Terminadas', 'n'], ['Vencidas', 'n'], ['Bloqueadas', 'n'], ['Fin', 'd']], f: Y.map((y) => { const l = y.T.filter((x) => x.e !== 'Cancelada'); return [`${y.id} ${y.n}`, y.c, nom(y.pm), y.e, avance(y) / 100, l.length, l.filter((x) => x.e === 'Terminada').length, l.filter((x) => vencida(x, hoy)).length, l.filter((x) => x.e === 'Bloqueada').length, y.ff]; }) };
  if (k === 'tar') return { c: [['Tarea', 't'], ['Proyecto', 't'], ['Cliente', 't'], ['Responsable', 't'], ['Estado', 't'], ['Prioridad', 't'], ['Compromiso', 'd'], ['Terminada', 'd']], f: Y.flatMap((y) => y.T.filter((x) => en(x.f)).map((x) => [`${x.id} ${x.ti}`, `${y.id} ${y.n}`, y.c, nom(x.r), x.pz ? 'Pausada' : vencida(x, hoy) ? `${x.e} (vencida)` : x.e, x.pr, x.f, x.ft ? hoyMx(new Date(x.ft)) : ''])) };
  if (k === 'sal') return { c: [['OC', 't'], ['Tipo', 't'], ['Proyecto', 't'], ['Cliente o proveedor', 't'], ['Fecha', 'd'], ['Moneda', 't'], ['Monto', '$'], ['Facturado', '$'], ['Por facturar', '$'], ['Pagado', '$'], ['Por pagar o cobrar', '$']], f: Y.flatMap((y) => y.O.filter((o) => en(o.f)).map((o) => { const s = saldos([o], y.F)[o.mo]; return [o.id, o.t, `${y.id} ${y.n}`, o.q, o.f, o.mo, o.m, s.fa, cent(o.m - s.fa), s.pa, cent(s.fa - s.pa)]; })) };
  if (k === 'cob') return { c: [['Factura', 't'], ['Movimiento', 't'], ['Proyecto', 't'], ['Cliente o proveedor', 't'], ['Emitida', 'd'], ['Vence', 'd'], ['Días vencida', 'n'], ['Moneda', 't'], ['Monto', '$']], f: Y.flatMap((y) => y.F.filter((f) => !f.pg && en(f.v)).map((f) => { const o = y.O.find((z) => z.id === f.o); return [f.id, o.t === 'Cliente' ? 'Por cobrar' : 'Por pagar', `${y.id} ${y.n}`, o.q, f.f, f.v, f.v && f.v < hoy ? dias(f.v) : 0, o.mo, f.m]; })).sort((p, q) => q[6] - p[6]) };
  const g = {}; for (const y of Y) for (const x of y.T) { if (x.e === 'Cancelada') continue; const r = g[x.r] ??= [nom(x.r), new Set(), 0, 0, 0, 0]; r[1].add(y.id); if (x.e === 'Terminada') { if (en(x.ft ? hoyMx(new Date(x.ft)) : '')) r[5]++; } else { r[2]++; if (vencida(x, hoy)) r[3]++; if (x.e === 'Bloqueada') r[4]++; } }
  return { c: [['Persona', 't'], ['Proyectos', 'n'], ['Abiertas', 'n'], ['Vencidas', 'n'], ['Bloqueadas', 'n'], ['Terminadas', 'n']], f: Object.values(g).map((r) => [r[0], r[1].size, ...r.slice(2)]).sort((p, q) => q[2] - p[2]) };
}
export function totales(rep) { const im = rep.c.findIndex((c) => c[0] === 'Moneda'), mov = rep.c.findIndex((c) => c[0] === 'Movimiento' || c[0] === 'Tipo'); if (im < 0) return []; const g = {}; for (const f of rep.f) { const r = g[`${f[mov]}|${f[im]}`] ??= rep.c.map((c, i) => c[1] === '$' ? 0 : i === 0 ? 'Total' : i === mov || i === im ? f[i] : ''); rep.c.forEach((c, i) => { if (c[1] === '$') r[i] = cent(r[i] + f[i]); }); } return Object.values(g); }
