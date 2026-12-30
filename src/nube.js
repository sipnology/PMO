// Datos en SharePoint: Cliente / Proyecto / subcarpetas. Cada proyecto guarda su documento en su propia carpeta,
// y esa carpeta tiene permisos únicos: SharePoint solo la muestra a los jefes, al PM asignado y a sus participantes.
import { normalizar, operaciones, nombreSeguro, correo, error, SUB, JEFES, PLANTILLAS } from './logica.js';

const SIS = '_sistema', CRO = '_cronogramas', DAT = '_datos', DOC = 'proyecto.json';
const enc = (p) => p.split('/').map(encodeURIComponent).join('/');

export function crearNube(g, { driveId, rolColaborador }) {
  const D = `/drives/${driveId}`, sel = '$select=id,name,folder,file,size,webUrl,lastModifiedDateTime,eTag';
  const hijos = (id) => g.todos(`${D}/items/${id}/children?$top=200&${sel}`);
  async function leer(ruta) {
    let meta; try { meta = await g.get(`${ruta}?${sel}`); } catch (e) { if (e.status === 404) return null; throw e; }
    return { id: meta.id, eTag: meta.eTag, datos: await g.get(`${D}/items/${meta.id}/content`) };
  }
  /** Lee, aplica y guarda solo si nadie cambió el archivo entretanto; si cambió, vuelve a leer y aplica otra vez. */
  async function actualizar(ruta, fn, vacio) {
    for (let i = 0; ; i++) {
      const a = await leer(ruta); if (!a && !vacio) throw error('No se encontró la información. Actualiza la página.');
      const d = a ? a.datos : vacio(), r = fn(d);
      try {
        const m = await g.put(a ? `${D}/items/${a.id}/content` : `${ruta}:/content?@microsoft.graph.conflictBehavior=fail`, new Blob([JSON.stringify(d)], { type: 'application/json' }), a ? { encabezados: { 'If-Match': a.eTag } } : {});
        return { datos: d, r, id: m.id };
      } catch (e) { if (![409, 412, 423].includes(e.status) || i >= 5) throw e; await new Promise((s) => setTimeout(s, 250 * (i + 1) + Math.random() * 300)); }
    }
  }
  const rCfg = `${D}/root:/${SIS}/plataforma.json`, rDoc = (y) => y.tipo === 'G' ? `${D}/items/${y._id}` : `${D}/items/${y._id}:/${DAT}/${DOC}`;
  const nuevoCfg = () => ({ v: 1, seq: 0, personas: [], clientes: [], plantillas: structuredClone(PLANTILLAS) });
  const carpeta = async (padre, name, existe = 'fail') => {
    try { return await g.post(`${D}/${padre ? `items/${padre}` : 'root'}/children`, { name, folder: {}, '@microsoft.graph.conflictBehavior': 'fail' }); }
    catch (e) { if (e.status !== 409 || existe === 'fail') throw e; return g.get(`${D}/${padre ? `items/${padre}` : 'root'}:/${enc(name)}?${sel}`); }
  };
  const base = (id) => id ? `${D}/items/${id}` : `${D}/root`;
  const quien = (p) => { const v = p.grantedToV2 || {}; return v.siteGroup || v.group ? '' : correo(v.user?.email || v.user?.userPrincipalName || String(v.siteUser?.loginName || '').split('|').pop()); };
  const esDueno = (p) => (p.roles || []).some((r) => r === 'owner' || r === 'sp.full control');
  async function dar(id, correos, rol, extra = {}) {
    if (!correos.length) return;
    const r = await g.post(`${base(id)}/invite`, { requireSignIn: true, sendInvitation: false, roles: [rol], recipients: correos.map((email) => ({ email })), ...extra });
    if ((r?.value || []).some((x) => x.error)) throw error('SharePoint no reconoció alguna de las cuentas.');
  }
  /** Deja en la carpeta exactamente a quien corresponde: jefes con control total, equipo con edición. */
  async function permisos(id, jefes, equipo, rolEq = rolColaborador) {
    const l = (await g.todos(`${base(id)}/permissions`)).filter((p) => !p.inheritedFrom && quien(p)), J = new Set(jefes), Q = new Set(equipo.filter((m) => !J.has(m)));
    const ya = (m, d) => l.some((p) => quien(p) === m && esDueno(p) === d);
    await dar(id, [...J].filter((m) => !ya(m, true)), 'sp.full control'); await dar(id, [...Q].filter((m) => !ya(m, false)), rolEq);
    for (const p of l) { const m = quien(p), d = esDueno(p); if (d ? !J.has(m) : !Q.has(m)) await g.borrar(`${base(id)}/permissions/${encodeURIComponent(p.id)}`).catch((e) => { if (e.status !== 404) throw e; }); }
  }
  const jefesDe = (c) => c.personas.filter((p) => JEFES.includes(p.r)).map((p) => p.m);

  return {
    async config() { const a = await leer(rCfg); return a?.datos || null; },
    async preparar(yo) { await carpeta('', SIS, 'usar'); return (await actualizar(rCfg, (c) => { if (!c.personas.length) c.personas.push({ ...yo, r: 'Director' }); }, nuevoCfg)).datos; },
    async guardarConfig(fn) { return (await actualizar(rCfg, fn)).datos; },
    async proyectos() {
      const cl = (await g.todos(`${D}/root/children?$top=200&${sel}`)).filter((x) => x.folder && x.name[0] !== '_'), car = [];
      for (let i = 0; i < cl.length; i += 20) {
        const r = await g.post('/$batch', { requests: cl.slice(i, i + 20).map((c, k) => ({ id: String(k), method: 'GET', url: `${D}/items/${c.id}/children?$top=200&${sel}` })) });
        for (const z of r.responses) { const c = cl[i + +z.id]; let v = z.body?.value || []; if (z.status !== 200 || z.body['@odata.nextLink']) v = await hijos(c.id); for (const x of v) if (x.folder) car.push({ x, c }); }
      }
      const out = []; let n = 0;
      await Promise.all(Array.from({ length: 6 }, async () => { while (n < car.length) { const { x, c } = car[n++], a = await leer(`${D}/items/${x.id}:/${DAT}/${DOC}`).catch((e) => { if (e.status === 403) return null; throw e; }); if (a) out.push(Object.assign(normalizar(a.datos), { _id: x.id, _url: x.webUrl, _cid: c.id })); } }));
      return out.sort((a, b) => a.id < b.id ? -1 : 1);
    },
    async mutar(y, yo, fn) {
      const { datos, r } = await actualizar(rDoc(y), (d) => { normalizar(d); const o = operaciones(d, yo); o.depurar(); return fn(o, d); });
      return { y: Object.assign(normalizar(datos), { _id: y._id, _url: y._url, _cid: y._cid }), r };
    },
    async crearProyecto(b, yo, cfg, tareas) {
      const cli = cfg.clientes.find((c) => c.id === b.cId), jefes = jefesDe(cfg); if (!cli) throw error('Elige el cliente.'); if (!jefes.includes(yo.m)) throw error('Los proyectos los crea un jefe o director.');
      const d = normalizar({ v: 1, cId: cli.id, c: cli.n, e: 'Activo' }), o = operaciones(d, yo); o.configurar(b); d.H = [];
      const c2 = await this.guardarConfig((c) => { c.seq++; }); d.id = 'PRY-' + String(c2.seq).padStart(3, '0');
      const cc = await carpeta('', cli.k, 'usar'), f = await carpeta(cc.id, `${d.id} ${nombreSeguro(d.n)}`);
      try {
        // Primero se cierra la carpeta; los datos entran después, cuando ya nadie más puede verla
        await dar(f.id, jefes, 'sp.full control', { retainInheritedPermissions: false });
        if ((await g.todos(`${base(f.id)}/permissions`)).some((p) => p.inheritedFrom && !esDueno(p))) throw error('SharePoint no separó los permisos del proyecto. No se creó.');
        await permisos(f.id, jefes, [d.pm, ...d.g]);
        const dd = await carpeta(f.id, DAT, 'usar'); for (const s of SUB) await carpeta(f.id, s, 'usar');
        o.plantilla(tareas); o.reg('Creó el proyecto');
        await g.put(`${D}/items/${dd.id}:/${DOC}:/content`, new Blob([JSON.stringify(d)], { type: 'application/json' }));
      } catch (e) { await g.borrar(`${D}/items/${f.id}`).catch(() => {}); throw e; }
      return Object.assign(d, { _id: f.id, _url: f.webUrl, _cid: cc.id });
    },
    /** Carpeta propia de cada persona para sus cronogramas independientes: solo la ven ella y los jefes. La prepara un jefe. */
    async carpetasG(cfg) {
      const jefes = jefesDe(cfg), base = (await carpeta('', CRO, 'usar')).id, ids = {};
      for (const p of cfg.personas) { let id = p.cf; if (!id) { const c = await carpeta(base, p.m, 'usar'); id = c.id; if ((await g.todos(`${D}/items/${id}/permissions`)).some((z) => z.inheritedFrom && !esDueno(z)) || !(c.eTag && c.folder?.childCount)) await dar(id, jefes, 'sp.full control', { retainInheritedPermissions: false }); } await permisos(id, jefes, [p.m]); ids[p.m] = id; }
      return this.guardarConfig((c) => { for (const p of c.personas) if (ids[p.m]) p.cf = ids[p.m]; });
    },
    async cerrarCarpetaG(id, cfg) { await permisos(id, jefesDe(cfg), []); },
    async cronos(cfg, yo) {
      const jefe = jefesDe(cfg).includes(yo.m), fs = []; let car = [cfg.personas.find((p) => p.m === yo.m)?.cf].filter(Boolean);
      if (jefe) { const b = await g.get(`${D}/root:/${CRO}?${sel}`).catch((e) => { if (e.status === 404) return null; throw e; }); car = b ? (await hijos(b.id)).filter((x) => x.folder).map((x) => x.id) : []; }
      fs.push(...(await Promise.all(car.map((id) => hijos(id).catch((e) => { if ([403, 404].includes(e.status)) return []; throw e; })))).flat().filter((x) => /\.json$/.test(x.name))); const out = []; let n = 0;
      await Promise.all(Array.from({ length: 6 }, async () => { while (n < fs.length) { const x = fs[n++], d = await g.get(`${D}/items/${x.id}/content`); out.push(Object.assign(normalizar(d), { _id: x.id })); } })); return out.sort((a, b) => (a.n || '').localeCompare(b.n || ''));
    },
    async crearG(cfg, yo, d) { const cf = cfg.personas.find((p) => p.m === yo.m)?.cf; if (!cf) throw error('Tu espacio de cronogramas todavía no está listo. Pide a un jefe que abra la PMO una vez.'); normalizar(d); const m = await g.put(`${D}/items/${cf}:/${encodeURIComponent(`${d.id}.json`)}:/content?@microsoft.graph.conflictBehavior=fail`, new Blob([JSON.stringify(d)], { type: 'application/json' })); return Object.assign(d, { _id: m.id }); },
    async renombrar(y, n) { await g.patch(`${D}/items/${y._id}`, { name: `${y.id} ${nombreSeguro(n)}` }); },
    permisosProyecto: (y, cfg, eq = [y.pm, ...y.g]) => permisos(y._id, jefesDe(cfg), eq),
    /** Biblioteca: los jefes administran, el resto solo recorre clientes. Las carpetas de proyecto no heredan de aquí. */
    permisosBase: (cfg) => permisos('', jefesDe(cfg), cfg.personas.filter((p) => !JEFES.includes(p.r)).map((p) => p.m), 'read'),
    async crearCliente(n) { const k = nombreSeguro(n); if (!k || k.startsWith('_')) throw error('Escribe un nombre válido.'); await carpeta('', k, 'usar'); return k; },
    hijos: async (id) => (await hijos(id)).filter((x) => x.name !== DAT).sort((a, b) => !!b.folder - !!a.folder || a.name.localeCompare(b.name, 'es')),
    carpeta: async (id, n) => { const k = nombreSeguro(n); if (!k || k.startsWith('_')) throw error('Escribe un nombre válido.'); try { return await carpeta(id, k); } catch (e) { if (e.status === 409) throw error('Ya existe una carpeta con ese nombre.'); throw e; } },
    borrarArchivo: (id) => g.borrar(`${D}/items/${id}`),
    /** Sube a una subcarpeta del proyecto (la crea si falta). Nunca reemplaza: si el nombre existe, SharePoint le agrega un número. */
    async subir(padre, ruta, archivo) {
      if (archivo.size > 200 * 1048576) throw error('El archivo pesa más de 200 MB.');
      let id = padre; for (const p of ruta) id = (await carpeta(id, nombreSeguro(p), 'usar')).id;
      const n = nombreSeguro(archivo.name) || 'archivo', u = `${D}/items/${id}:/${encodeURIComponent(n)}:`; let r;
      if (!archivo.size) throw error('El archivo está vacío.');
      if (archivo.size < 4e6) r = await g.put(`${u}/content?@microsoft.graph.conflictBehavior=rename`, archivo);
      else {
        const s = await g.post(`${u}/createUploadSession`, { item: { '@microsoft.graph.conflictBehavior': 'rename' } }), T = 327680 * 16;
        for (let i = 0; i < archivo.size; i += T) { const fin = Math.min(i + T, archivo.size), z = await fetch(s.uploadUrl, { method: 'PUT', headers: { 'Content-Range': `bytes ${i}-${fin - 1}/${archivo.size}` }, body: archivo.slice(i, fin) }); if (!z.ok) throw error('Se interrumpió la carga. Intenta de nuevo.'); if (fin === archivo.size) r = await z.json(); }
      }
      return { n: r.name, id: r.id, u: r.webUrl };
    },
    async buscarPersona(q) { const l = await g.get(`/users?$top=8&$select=displayName,mail,userPrincipalName&$search=${encodeURIComponent(`"displayName:${q.replace(/["\\]/g, '')}" OR "mail:${q.replace(/["\\]/g, '')}"`)}`, { encabezados: { ConsistencyLevel: 'eventual' }, scopes: ['User.ReadBasic.All'] }); return l.value.map((u) => ({ n: u.displayName, m: correo(u.mail || u.userPrincipalName) })); },
  };
}
