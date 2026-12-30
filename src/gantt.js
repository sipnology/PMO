// Motor del cronograma: calendario hábil, dependencias, ruta crítica e intercambio con MS Project. Sin red ni pantalla.
// Una tarea ocupa [S, F) en días hábiles; un hito dura 0 y cae al cierre de su día.
export const TIPOS = { FC: 'Fin a comienzo', CC: 'Comienzo a comienzo', FF: 'Fin a fin', CF: 'Comienzo a fin' };
const DIA = 864e5, ISO = (t) => new Date(t).toISOString().slice(0, 10), MS = (f) => Date.parse(f + 'T00:00:00Z');
export const masDias = (f, n) => ISO(MS(f) + n * DIA), entre = (a, b) => Math.round((MS(b) - MS(a)) / DIA);
const lunes = (a, m, n) => { const d = new Date(Date.UTC(a, m, 1)), x = (8 - d.getUTCDay()) % 7; return ISO(Date.UTC(a, m, 1 + x + 7 * (n - 1))); };
/** Descansos obligatorios de México (LFT, art. 74), sin los electorales. */
export const oficiales = (a) => [`${a}-01-01`, lunes(a, 1, 1), lunes(a, 2, 3), `${a}-05-01`, `${a}-09-16`, lunes(a, 10, 3), ...((a - 2024) % 6 === 0 ? [`${a}-10-01`] : []), `${a}-12-25`];

export function calendario(extra = []) {
  const X = new Set(extra), of = new Set(), ya = new Set();
  const habil = (f) => { const a = +f.slice(0, 4); if (!ya.has(a)) { ya.add(a); oficiales(a).forEach((d) => of.add(d)); } const d = new Date(MS(f)).getUTCDay(); return d > 0 && d < 6 && !of.has(f) && !X.has(f); };
  const sig = (f) => { while (!habil(f)) f = masDias(f, 1); return f; }, ant = (f) => { while (!habil(f)) f = masDias(f, -1); return f; };
  // Índices enteros de día hábil, con memoria a partir de una base fija
  const B = '2024-01-01', dias = [], pos = new Map(); let cur = B;
  const hasta = (f) => { while (cur <= f) { if (habil(cur)) { pos.set(cur, dias.length); dias.push(cur); } cur = masDias(cur, 1); } };
  const idx = (f) => { f = sig(f < B ? B : f); hasta(f); return pos.get(f); }, dia = (n) => { n = Math.max(0, n); while (dias.length <= n) hasta(masDias(cur, 60)); return dias[n]; };
  return { habil, sig, ant, idx, dia, dur: (a, b) => { const p = idx(a), q = idx(ant(b)); return Math.max(1, q - p + 1); }, fin: (a, n) => dia(idx(a) + Math.max(1, n) - 1) };
}
/** Posición de una tarea en días hábiles; null si no tiene fechas. */
export function lugar(x, c) { if (!x.f) return null; const F = c.idx(c.ant(x.f)) + 1; if (x.hito) return { S: F, F, d: 0 }; const S = Math.min(c.idx(x.fi || x.f), F - 1); return { S, F, d: F - S }; }
const pon = (x, S, d, c) => { if (x.hito) { x.f = x.fi = c.dia(S - 1); } else { x.fi = c.dia(S); x.f = c.dia(S + d - 1); } };
const deps = (x, M) => (x.dep || []).filter((p) => M.has(p.id));
/** Orden en que se calculan; null si hay un ciclo. */
export function orden(T) {
  const M = new Map(T.map((x) => [x.id, x])), est = new Map(), out = []; let ok = true;
  const ve = (x) => { const e = est.get(x.id); if (e === 2) return; if (e === 1) { ok = false; return; } est.set(x.id, 1); for (const p of deps(x, M)) ve(M.get(p.id)); est.set(x.id, 2); out.push(x); };
  T.forEach(ve); return ok ? out : null;
}
const pide = (p, a, d) => p.t === 'CC' ? a.S + p.l : p.t === 'FF' ? a.F + p.l - d : p.t === 'CF' ? a.S + p.l - d : a.F + p.l;
/** Recorre a las que quedan antes de lo que permiten sus predecesoras. `compacta` además adelanta al primer día posible. No mueve lo terminado. */
export function programar(T, c, compacta = '') {
  const o = orden(T); if (!o) throw Object.assign(new Error('Esa dependencia crea un ciclo: la tarea terminaría dependiendo de sí misma.'), { validacion: true });
  const M = new Map(T.map((x) => [x.id, x])), mov = [];
  for (const x of o) {
    const P = deps(x, M).map((p) => [p, lugar(M.get(p.id), c)]).filter((z) => z[1]); let l = lugar(x, c);
    if (!l) { if (!P.length) continue; l = { S: 0, d: x.hito ? 0 : 1 }; }
    if (x.e === 'Terminada' || !P.length && !compacta) continue;
    const min = P.length ? Math.max(...P.map(([p, a]) => pide(p, a, l.d))) : c.idx(compacta) + (x.hito ? 1 : 0);
    if (l.S < min || compacta && l.S !== min && x.e === 'Pendiente') { pon(x, Math.max(min, x.hito ? 1 : 0), l.d, c); mov.push(x.id); }
  }
  return mov;
}
/** Holgura total en días hábiles por tarea. Crítica = holgura 0 y sin terminar. */
export function ruta(T, c) {
  const o = orden(T) || T, L = new Map(o.map((x) => [x.id, lugar(x, c)])), M = new Map(T.map((x) => [x.id, x])), fin = Math.max(...[...L.values()].map((l) => l?.F ?? 0)), LF = new Map(), H = {};
  const suc = new Map(); for (const x of T) for (const p of deps(x, M)) (suc.get(p.id) || suc.set(p.id, []).get(p.id)).push([p, x]);
  for (const x of [...o].reverse()) {
    const l = L.get(x.id); if (!l) continue; let m = fin;
    for (const [p, s] of suc.get(x.id) || []) { const a = L.get(s.id); if (!a) continue; const sf = LF.get(s.id) ?? fin, ss = sf - a.d; m = Math.min(m, p.t === 'CC' ? ss - p.l + l.d : p.t === 'FF' ? sf - p.l : p.t === 'CF' ? sf - p.l + l.d : ss - p.l); }
    LF.set(x.id, m); H[x.id] = m - l.F;
  }
  return H;
}
export const textoDep = (x, num) => (x.dep || []).filter((p) => num[p.id]).map((p) => num[p.id] + (p.t === 'FC' && !p.l ? '' : p.t) + (p.l ? (p.l > 0 ? '+' : '') + p.l : '')).join('; ');
/** «3; 5CC+2» → dependencias. Los números son los del renglón, como en MS Project. */
export function leerDep(t, ids, propio) {
  const e = (m) => Object.assign(new Error(m), { validacion: true });
  return t.split(/[;,]/).map((z) => z.trim()).filter(Boolean).map((z) => { const m = /^(\d+)\s*(FC|CC|FF|CF|FS|SS|SF)?\s*([+-]\s*\d+)?\s*d?$/i.exec(z); if (!m) throw e(`No entiendo «${z}». Escribe el número de renglón, por ejemplo 3 o 3FC+2.`); const id = ids[+m[1] - 1]; if (!id) throw e(`No existe el renglón ${m[1]}.`); if (id === propio) throw e('Una tarea no puede depender de sí misma.'); return { id, t: { FS: 'FC', SS: 'CC', SF: 'CF' }[(m[2] || 'FC').toUpperCase()] || (m[2] || 'FC').toUpperCase(), l: +(m[3] || '0').replace(/\s/g, '') }; }).filter((p, i, a) => a.findIndex((q) => q.id === p.id) === i);
}

// ─── MS Project (XML) ───
const X = (v) => String(v ?? '').replace(/[&<>"]/g, (k) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[k])).replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g, '');
const TP = { FF: 0, FC: 1, CF: 2, CC: 3 };
export function aProject(y, grupos, c, nom, LB, festivos) {
  const uid = {}; let n = 0; const filas = []; for (const [fa, l] of grupos) { if (fa) filas.push({ sum: fa, id: ++n, l }); for (const x of l) { uid[x.id] = ++n; filas.push({ x, id: n, niv: fa ? 2 : 1 }); } }
  const gente = [...new Set(grupos.flatMap((g) => g[1].map((x) => x.r)).filter(Boolean))], h = (d) => `PT${d * 8}H0M0S`, con = grupos.flatMap((g) => g[1]).filter((x) => x.f), ini = con.map((x) => x.fi || x.f).sort()[0] || y.fi, fin = con.map((x) => x.f).sort().at(-1) || y.ff;
  const act = [...Array(5)].map((_, i) => i + 2), hor = '<WorkingTimes><WorkingTime><FromTime>09:00:00</FromTime><ToTime>13:00:00</ToTime></WorkingTime><WorkingTime><FromTime>14:00:00</FromTime><ToTime>18:00:00</ToTime></WorkingTime></WorkingTimes>';
  const fest = [...new Set([...[...Array(+fin.slice(0, 4) - +ini.slice(0, 4) + 1)].flatMap((_, i) => oficiales(+ini.slice(0, 4) + i)), ...festivos])].sort();
  const fila = (z) => { if (z.sum) { const q = z.l.filter((x) => x.f), a = q.map((x) => x.fi || x.f).sort()[0] || ini, b = q.map((x) => x.f).sort().at(-1) || a; return `<Task><UID>${z.id}</UID><ID>${z.id}</ID><Name>${X(z.sum)}</Name><OutlineLevel>1</OutlineLevel><Start>${a}T09:00:00</Start><Finish>${b}T18:00:00</Finish><Duration>${h(c.dur(a, b))}</Duration><Summary>1</Summary><Milestone>0</Milestone></Task>`; }
    const x = z.x, l = lugar(x, c), a = x.hito ? `${x.f || ini}T18:00:00` : `${x.fi || x.f || ini}T09:00:00`, d = l ? l.d : 1, b = `${x.f || x.fi || ini}T18:00:00`, bl = LB?.T[x.id];
    return `<Task><UID>${z.id}</UID><ID>${z.id}</ID><Name>${X(x.ti)}</Name><Manual>0</Manual><Type>1</Type><OutlineLevel>${z.niv}</OutlineLevel><Priority>${{ Alta: 700, Baja: 300 }[x.pr] || 500}</Priority><Start>${a}</Start><Finish>${b}</Finish><Duration>${h(d)}</Duration><DurationFormat>7</DurationFormat><Milestone>${x.hito ? 1 : 0}</Milestone><Summary>0</Summary><PercentComplete>${x.e === 'Terminada' ? 100 : x.av || 0}</PercentComplete><ConstraintType>${x.f ? 4 : 0}</ConstraintType>${x.f ? `<ConstraintDate>${a}</ConstraintDate>` : ''}${x.d ? `<Notes>${X(x.d)}</Notes>` : ''}${(x.dep || []).filter((p) => uid[p.id]).map((p) => `<PredecessorLink><PredecessorUID>${uid[p.id]}</PredecessorUID><Type>${TP[p.t]}</Type><CrossProject>0</CrossProject><LinkLag>${p.l * 4800}</LinkLag><LagFormat>7</LagFormat></PredecessorLink>`).join('')}${bl ? `<Baseline><Number>0</Number><Start>${bl[0]}T09:00:00</Start><Finish>${bl[1]}T18:00:00</Finish><Duration>${h(x.hito ? 0 : c.dur(bl[0], bl[1]))}</Duration></Baseline>` : ''}</Task>`; };
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Project xmlns="http://schemas.microsoft.com/project"><SaveVersion>14</SaveVersion><Name>${X(y.id)}</Name><Title>${X(y.n)}</Title><Company>Sipnology</Company><ScheduleFromStart>1</ScheduleFromStart><StartDate>${ini}T09:00:00</StartDate><FinishDate>${fin}T18:00:00</FinishDate><CalendarUID>1</CalendarUID><DefaultStartTime>09:00:00</DefaultStartTime><DefaultFinishTime>18:00:00</DefaultFinishTime><MinutesPerDay>480</MinutesPerDay><MinutesPerWeek>2400</MinutesPerWeek><DaysPerMonth>20</DaysPerMonth><Calendars><Calendar><UID>1</UID><Name>Sipnology</Name><IsBaseCalendar>1</IsBaseCalendar><BaseCalendarUID>-1</BaseCalendarUID><WeekDays><WeekDay><DayType>1</DayType><DayWorking>0</DayWorking></WeekDay>${act.map((d) => `<WeekDay><DayType>${d}</DayType><DayWorking>1</DayWorking>${hor}</WeekDay>`).join('')}<WeekDay><DayType>7</DayType><DayWorking>0</DayWorking></WeekDay></WeekDays><Exceptions>${fest.map((f) => `<Exception><EnteredByOccurrences>0</EnteredByOccurrences><TimePeriod><FromDate>${f}T00:00:00</FromDate><ToDate>${f}T23:59:00</ToDate></TimePeriod><Occurrences>1</Occurrences><Name>Descanso ${f}</Name><Type>1</Type><DayWorking>0</DayWorking></Exception>`).join('')}</Exceptions></Calendar></Calendars><Tasks>${filas.map(fila).join('')}</Tasks><Resources>${gente.map((m, i) => `<Resource><UID>${i + 1}</UID><ID>${i + 1}</ID><Name>${X(nom(m))}</Name><Type>1</Type><EmailAddress>${X(m)}</EmailAddress></Resource>`).join('')}</Resources><Assignments>${filas.filter((z) => z.x?.r).map((z, i) => `<Assignment><UID>${i + 1}</UID><TaskUID>${z.id}</TaskUID><ResourceUID>${gente.indexOf(z.x.r) + 1}</ResourceUID><Units>1</Units></Assignment>`).join('')}</Assignments></Project>`;
}
/** Tareas de un XML de MS Project. El resumen superior se vuelve la fase; los subresúmenes se anteponen al nombre. */
export function deProject(texto) {
  const r = new DOMParser().parseFromString(texto, 'text/xml').documentElement; if (r.localName !== 'Project') return null;
  const hijo = (e, n) => [...e.children].find((k) => k.localName === n), v = (e, n) => hijo(e, n)?.textContent || '', ts = [...(hijo(r, 'Tasks')?.children || [])], pila = [], T = [], mpd = +v(r, 'MinutesPerDay') || 480, min = (d) => { const m = /P(?:(\d+)D)?T?(?:(\d+)H)?(?:(\d+)M)?/.exec(d); return m ? (+m[1] || 0) * mpd + (+m[2] || 0) * 60 + (+m[3] || 0) : 0; };
  const rec = {}, asg = {}; for (const e of hijo(r, 'Resources')?.children || []) rec[v(e, 'UID')] = v(e, 'EmailAddress') || v(e, 'Name'); for (const e of hijo(r, 'Assignments')?.children || []) asg[v(e, 'TaskUID')] ??= rec[v(e, 'ResourceUID')];
  const nr = ts.filter((e) => v(e, 'OutlineLevel') === '0').length;
  for (const e of ts) { const n = +v(e, 'OutlineLevel') || 0, name = v(e, 'Name').trim(); if (v(e, 'IsNull') === '1' || !name || !n && nr) continue; pila.length = Math.max(0, n - 1); if (v(e, 'Summary') === '1') { pila[n - 1] = name; continue; } const q = pila.filter(Boolean), a = v(e, 'Start').slice(0, 10), b = v(e, 'Finish').slice(0, 10); T.push({ uid: v(e, 'UID'), ti: (q.slice(1).join(' / ') + (q.length > 1 ? ' / ' : '') + name).slice(0, 200), fa: q[0] || '', fi: a, f: b, hito: v(e, 'Milestone') === '1' || !min(v(e, 'Duration')) && a === b, av: Math.min(100, +v(e, 'PercentComplete') || 0), d: v(e, 'Notes'), r: asg[v(e, 'UID')] || '', dep: [...e.children].filter((k) => k.localName === 'PredecessorLink').map((k) => ({ uid: v(k, 'PredecessorUID'), t: Object.keys(TP).find((z) => TP[z] === +v(k, 'Type')) || 'FC', l: Math.round((+v(k, 'LinkLag') || 0) / 10 / mpd) })) }); }
  return T;
}
