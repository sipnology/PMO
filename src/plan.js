// Convierte lo que traen los archivos (.mpp, .xml, .xlsx) en tareas y fases, y lo compara contra el cronograma actual.
import { nombreG } from './logica.js';
const TT = { FS: 'FC', SS: 'CC', FF: 'FF', SF: 'CF', FC: 'FC', CC: 'CC', CF: 'CF' }, dia = (f) => (f || '').slice(0, 10), nrm = (t) => String(t || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().replace(/\s+/g, ' ').trim();

export async function leerMpp(buf) { const m = await import('../assets/vendor/mpxj/lector.js'); try { return JSON.parse(m.leer(new Uint8Array(buf))); } catch (e) { console.error(e); const t = String(e?.message || ''); throw Object.assign(new Error(/password|protected|encrypt/i.test(t) ? 'El archivo tiene contraseña. Guárdalo sin contraseña y vuelve a intentar.' : 'No pude leer ese .mpp. En Project usa Archivo, Guardar como, Formato XML, e impórtalo así.'), { validacion: true }); } }

/** Los resúmenes se vuelven fases y lo demás tareas. Una dependencia con un resumen se pasa a sus tareas de orilla. */
export function aPlan({ titulo = '', T }) {
  const L = T.filter((t) => t.niv > 0 && t.act !== false).sort((a, b) => a.id - b.id), sin = L.filter((t) => !t.ti?.trim()).length, inact = T.filter((t) => t.act === false).length, pila = [], out = [], hojas = {}, nodo = {};
  L.forEach((t, i) => { pila.length = Math.max(0, t.niv - 1); const res = L[i + 1]?.niv > t.niv; if (res) { const n = nombreG(t.ti) || 'Sin nombre'; pila[t.niv - 1] = { n, uid: String(t.uid) }; hojas[t.uid] = []; nodo[t.uid] = t; return; } if (!t.ti?.trim()) return; const q = pila.filter(Boolean); for (const g of q) hojas[g.uid].push(String(t.uid));
    let fi = dia(t.fi), f = dia(t.f) || fi; if (f && !fi) fi = f; if (f < fi) f = fi; const hito = !!t.hito && !(t.dur > 0) || t.dur === 0 && !!f; if (hito) fi = f;
    out.push({ uid: String(t.uid), ti: t.ti.trim().slice(0, 250), fa: q.map((g) => g.n).join(' / '), fi, f, hito, av: Math.max(0, Math.min(100, Math.round(t.av || 0))), d: (t.d || '').trim(), rec: t.rec || [], rx: (t.rec || []).map((z) => z.n.trim()).filter(Boolean).join(', '), ext: (t.ext || '').trim(), pr: t.pri >= 600 ? 'Alta' : t.pri && t.pri < 400 ? 'Baja' : 'Media', dur: t.dur, dep: (t.dep || []).map((p) => ({ uid: String(p.uid), t: TT[p.t] || 'FC', l: Math.round(p.l || 0) })) }); });
  const M = new Map(out.map((x) => [x.uid, x])), orilla = (g, ult) => { const s = new Set(hojas[g]); return ult ? hojas[g].filter((u) => !hojas[g].some((v) => M.get(v).dep.some((p) => p.uid === u))) : hojas[g].filter((u) => !M.get(u).dep.some((p) => s.has(p.uid))); }, red = [];
  for (const g of Object.keys(hojas)) for (const p of nodo[g].dep || []) for (const u of orilla(g, 0)) red.push([u, { uid: String(p.uid), t: TT[p.t] || 'FC', l: Math.round(p.l || 0) }]); for (const [u, p] of red) M.get(u).dep.push(p);
  for (const x of out) { x.dep = x.dep.flatMap((p) => hojas[p.uid] ? (hojas[p.uid].includes(x.uid) ? [] : orilla(p.uid, p.t[0] === 'F').map((u) => ({ ...p, uid: u }))) : M.has(p.uid) && p.uid !== x.uid ? [p] : []); x.dep = x.dep.filter((p, i, a) => a.findIndex((q) => q.uid === p.uid) === i); }
  return { titulo, T: out, fases: Object.keys(hojas).length, sin, inact };
}
/** Recorre todo el plan para que inicie en otra fecha, conservando días hábiles. */
export function recorrer(P, ini, c) { const con = P.T.filter((x) => x.f); if (!con.length) return P; const d = c.idx(ini) - c.idx(con.map((x) => x.fi).sort()[0]); return { ...P, T: P.T.map((x) => x.f ? { ...x, f: c.dia(c.idx(c.ant(x.f)) + d), fi: c.dia(c.idx(x.hito ? c.ant(x.fi) : x.fi) + d) } : x) }; }

export function comparar(y, P, nom) {
  const viv = y.T.filter((x) => x.e !== 'Cancelada'), usada = new Set(), par = {}, k = (x) => nrm(x.fa) + '|' + nrm(x.ti), libre = (f) => { const l = viv.filter((x) => !usada.has(x.id) && f(x)); return l.length === 1 ? l[0] : l.length > 1 && l.every((z) => k(z) === k(l[0])) ? l[0] : null; }, pon = (p, x) => { if (x && !par[p.uid]) { par[p.uid] = x.id; usada.add(x.id); } };
  for (const p of P.T) if (p.ext) pon(p, viv.find((x) => x.id === p.ext && !usada.has(x.id))); for (const p of P.T) if (!par[p.uid]) pon(p, libre((x) => k(x) === k(p))); for (const p of P.T) if (!par[p.uid]) pon(p, libre((x) => nrm(x.ti) === nrm(p.ti)));
  const cam = [], nuevas = []; let iguales = 0;
  for (const p of P.T) {
    const x = viv.find((z) => z.id === par[p.uid]); if (!x) { nuevas.push(p); continue; } const c = {}, xi = x.fi || x.f || '';
    if (p.ti !== x.ti) c.ti = p.ti; if (p.f && x.e !== 'Terminada') { if (p.f !== x.f) c.f = p.f; if (p.fi !== xi) c.fi = p.fi; if (p.hito !== !!x.hito) c.hito = p.hito; if (c.f && !c.fi) c.fi = p.fi; if (c.fi && !c.f) c.f = p.f; } if (x.e !== 'Terminada' && p.av !== (x.av || 0)) c.av = p.av; const rA = x.rx || nom(x.r); if (p.rx && nrm(p.rx) !== nrm(rA)) c.rx = p.rx;
    const cv = (l) => l.map((q) => `${q.id}${q.t}${q.l}`).sort().join(), dn = p.dep.map((q) => ({ id: par[q.uid] || `nueva:${q.uid}`, t: q.t, l: q.l })); if (cv(dn) !== cv((x.dep || []).filter((q) => viv.some((z) => z.id === q.id)))) c.dep = dn;
    if (Object.keys(c).length) cam.push({ x, c }); else iguales++;
  }
  return { nuevas, cam, iguales, faltan: viv.filter((x) => !usada.has(x.id)), par };
}

/** Las tareas de un cronograma en el formato de importación, para ligarlo a un proyecto o copiarlo. */
export const planDe = (y) => y.T.filter((x) => x.e !== 'Cancelada').map((x) => ({ uid: x.id, ti: x.ti, fa: x.fa || '', fi: x.fi || x.f || '', f: x.f || '', hito: !!x.hito, av: x.e === 'Terminada' ? 100 : x.av || 0, d: x.d || '', rx: x.rx || '', r: x.r, pr: x.pr, ck: structuredClone(x.ck || []), dep: (x.dep || []).map((p) => ({ uid: p.id, t: p.t, l: p.l })) }));
