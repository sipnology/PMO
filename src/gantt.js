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

/** Primer S posible según sus predecesoras, o null si no tiene. */
export function minimo(x, M, c) { const l = lugar(x, c), P = deps(x, M).map((p) => [p, lugar(M.get(p.id), c)]).filter((z) => z[1]); return l && P.length ? Math.max(...P.map(([p, a]) => pide(p, a, l.d))) : null; }

// ─── MS Project (XML) ───
const X = (v) => String(v ?? '').replace(/[&<>"]/g, (k) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[k])).replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g, '');
const TP = { FF: 0, FC: 1, CF: 2, CC: 3 }, CLAVE = '188744016'; // Texto30 guarda la clave TAR para reconocerla cuando el archivo regresa
export const recursos = (x, nom) => x.rx ? x.rx.split(/[;,]/).map((z) => z.trim()).filter(Boolean) : x.r ? [nom(x.r)] : [];
/** `filas`: renglones de esquema() con fechas ya calculadas. */
export function aProject(y, filas, c, nom, LB, festivos) {
  const uid = {}, T = filas.filter((r) => r.x).map((r) => r.x), M = new Map(T.map((x) => [x.id, x])); filas.forEach((r, i) => { r.n = i + 1; if (r.x) uid[r.x.id] = i + 1; });
  const gente = [...new Set(T.flatMap((x) => recursos(x, nom)))], corr = Object.fromEntries(T.filter((x) => !x.rx && x.r).map((x) => [nom(x.r), x.r])), h = (d) => `PT${d * 8}H0M0S`, con = T.filter((x) => x.f), ini = con.map((x) => x.fi).sort()[0] || y.fi, fin = con.map((x) => x.f).sort().at(-1) || y.ff;
  const hor = '<WorkingTimes><WorkingTime><FromTime>09:00:00</FromTime><ToTime>13:00:00</ToTime></WorkingTime><WorkingTime><FromTime>15:00:00</FromTime><ToTime>19:00:00</ToTime></WorkingTime></WorkingTimes>', a0 = +ini.slice(0, 4), a1 = +fin.slice(0, 4) + 1;
  const fest = [...new Set([...Array.from({ length: a1 - a0 + 1 }, (_, i) => oficiales(a0 + i)).flat(), ...festivos])].sort();
  const hijas = (i) => { const o = []; for (let k = i + 1; k < filas.length && filas[k].niv > filas[i].niv; k++) if (filas[k].x?.f) o.push(filas[k].x); return o; };
  const fila = (r, i) => {
    if (r.g) { const q = hijas(i), a = q.map((x) => x.fi).sort()[0] || ini, b = q.map((x) => x.f).sort().at(-1) || a; return `<Task><UID>${r.n}</UID><ID>${r.n}</ID><Name>${X(r.g.n)}</Name><Active>1</Active><Manual>0</Manual><Type>1</Type><OutlineLevel>${r.niv}</OutlineLevel><Priority>500</Priority><Start>${a}T09:00:00</Start><Finish>${b}T19:00:00</Finish><Duration>${h(c.dur(a, b))}</Duration><DurationFormat>7</DurationFormat><Milestone>0</Milestone><Summary>1</Summary></Task>`; }
    const x = r.x, l = lugar(x, c), a = x.hito ? `${x.f || ini}T19:00:00` : `${x.fi || x.f || ini}T09:00:00`, b = `${x.f || x.fi || ini}T19:00:00`, bl = LB?.T[x.id], mn = minimo(x, M, c), lib = !x.f || mn !== null && l.S <= mn, av = x.e === 'Terminada' ? 100 : x.av || 0;
    return `<Task><UID>${r.n}</UID><ID>${r.n}</ID><Name>${X(x.ti)}</Name><Active>1</Active><Manual>0</Manual><Type>1</Type><OutlineLevel>${r.niv}</OutlineLevel><Priority>${{ Alta: 700, Baja: 300 }[x.pr] || 500}</Priority><Start>${a}</Start><Finish>${b}</Finish><Duration>${h(l ? l.d : 1)}</Duration><DurationFormat>7</DurationFormat><EffortDriven>0</EffortDriven><Estimated>0</Estimated><Milestone>${x.hito ? 1 : 0}</Milestone><Summary>0</Summary><PercentComplete>${av}</PercentComplete>${av === 100 ? `<ActualStart>${a}</ActualStart><ActualFinish>${b}</ActualFinish>` : av ? `<ActualStart>${a}</ActualStart>` : ''}<ConstraintType>${lib ? 0 : 4}</ConstraintType>${lib ? '' : `<ConstraintDate>${a}</ConstraintDate>`}${x.d ? `<Notes>${X(x.d)}</Notes>` : ''}${(x.dep || []).filter((p) => uid[p.id]).map((p) => `<PredecessorLink><PredecessorUID>${uid[p.id]}</PredecessorUID><Type>${TP[p.t]}</Type><CrossProject>0</CrossProject><LinkLag>${p.l * 4800}</LinkLag><LagFormat>7</LagFormat></PredecessorLink>`).join('')}<ExtendedAttribute><FieldID>${CLAVE}</FieldID><Value>${x.id}</Value></ExtendedAttribute>${bl ? `<Baseline><Number>0</Number><Start>${bl[0]}T09:00:00</Start><Finish>${bl[1]}T19:00:00</Finish><Duration>${h(x.hito ? 0 : c.dur(bl[0], bl[1]))}</Duration><DurationFormat>7</DurationFormat></Baseline>` : ''}</Task>`;
  };
  let au = 0; const asg = filas.flatMap((r) => r.x ? recursos(r.x, nom).map((n) => `<Assignment><UID>${++au}</UID><TaskUID>${r.n}</TaskUID><ResourceUID>${gente.indexOf(n) + 1}</ResourceUID><Units>1</Units></Assignment>`) : []).join('');
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Project xmlns="http://schemas.microsoft.com/project"><SaveVersion>14</SaveVersion><Name>${X(y.id)}</Name><Title>${X(y.n)}</Title><Company>Sipnology</Company><Manager>${X(nom(y.pm))}</Manager><ScheduleFromStart>1</ScheduleFromStart><StartDate>${ini}T09:00:00</StartDate><FinishDate>${fin}T19:00:00</FinishDate><CalendarUID>1</CalendarUID><DefaultStartTime>09:00:00</DefaultStartTime><DefaultFinishTime>19:00:00</DefaultFinishTime><MinutesPerDay>480</MinutesPerDay><MinutesPerWeek>2400</MinutesPerWeek><DaysPerMonth>20</DaysPerMonth><DurationFormat>7</DurationFormat><WeekStartDay>1</WeekStartDay><ExtendedAttributes><ExtendedAttribute><FieldID>${CLAVE}</FieldID><FieldName>Text30</FieldName><Alias>Clave Sipnology</Alias></ExtendedAttribute></ExtendedAttributes><Calendars><Calendar><UID>1</UID><Name>Sipnology</Name><IsBaseCalendar>1</IsBaseCalendar><BaseCalendarUID>-1</BaseCalendarUID><WeekDays><WeekDay><DayType>1</DayType><DayWorking>0</DayWorking></WeekDay>${[2, 3, 4, 5, 6].map((d) => `<WeekDay><DayType>${d}</DayType><DayWorking>1</DayWorking>${hor}</WeekDay>`).join('')}<WeekDay><DayType>7</DayType><DayWorking>0</DayWorking></WeekDay></WeekDays><Exceptions>${fest.map((f) => `<Exception><EnteredByOccurrences>0</EnteredByOccurrences><TimePeriod><FromDate>${f}T00:00:00</FromDate><ToDate>${f}T23:59:00</ToDate></TimePeriod><Occurrences>1</Occurrences><Name>Descanso ${f}</Name><Type>1</Type><DayWorking>0</DayWorking></Exception>`).join('')}</Exceptions></Calendar></Calendars><Tasks>${filas.map(fila).join('')}</Tasks><Resources>${gente.map((n, i) => `<Resource><UID>${i + 1}</UID><ID>${i + 1}</ID><Name>${X(n)}</Name><Type>1</Type>${corr[n] ? `<EmailAddress>${X(corr[n])}</EmailAddress>` : ''}<MaxUnits>1</MaxUnits></Resource>`).join('')}</Resources><Assignments>${asg}</Assignments></Project>`;
}
/** Renglones de un XML de MS Project, en el mismo formato que entrega el lector de .mpp. */
export function deProject(texto) {
  const r = new DOMParser().parseFromString(texto, 'text/xml').documentElement; if (r.localName !== 'Project') return null;
  const hijo = (e, n) => [...e.children].find((k) => k.localName === n), v = (e, n) => hijo(e, n)?.textContent || '', de = (e, n) => [...e.children].filter((k) => k.localName === n), mpd = +v(r, 'MinutesPerDay') || 480, dias = (d) => { const m = /P(?:(\d+)D)?T?(?:(\d+)H)?(?:(\d+)M)?/.exec(d); return m ? (+m[1] || 0) + ((+m[2] || 0) * 60 + (+m[3] || 0)) / mpd : 0; };
  const rec = {}, asg = {}; for (const e of hijo(r, 'Resources')?.children || []) if (v(e, 'Name')) rec[v(e, 'UID')] = { n: v(e, 'Name'), m: v(e, 'EmailAddress') }; for (const e of hijo(r, 'Assignments')?.children || []) { const q = rec[v(e, 'ResourceUID')]; if (q) (asg[v(e, 'TaskUID')] ??= []).push(q); }
  return { titulo: v(r, 'Title') || v(r, 'Name'), T: [...(hijo(r, 'Tasks')?.children || [])].filter((e) => v(e, 'IsNull') !== '1').map((e) => ({ uid: v(e, 'UID'), id: +v(e, 'ID'), niv: +v(e, 'OutlineLevel') || 0, ti: v(e, 'Name'), sum: v(e, 'Summary') === '1', hito: v(e, 'Milestone') === '1', fi: v(e, 'Start'), f: v(e, 'Finish'), dur: dias(v(e, 'Duration')), av: +v(e, 'PercentComplete') || 0, d: v(e, 'Notes'), act: v(e, 'Active') !== '0', ext: de(e, 'ExtendedAttribute').filter((q) => v(q, 'FieldID') === CLAVE).map((q) => v(q, 'Value'))[0] || '', rec: asg[v(e, 'UID')] || [], dep: de(e, 'PredecessorLink').map((k) => ({ uid: v(k, 'PredecessorUID'), t: Object.keys(TP).find((z) => TP[z] === +v(k, 'Type')) || 'FC', l: (+v(k, 'LinkLag') || 0) / 10 / mpd })) })) };
}
