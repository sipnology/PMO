// Salidas a Excel y PDF. Las librerías se cargan solo cuando se usan.
import { totales } from './logica.js';
export const carga = (s) => new Promise((ok, no) => { if (document.querySelector(`script[src="${s}"]`)?.dataset.ok) return ok(); const e = document.createElement('script'); e.src = s; e.onload = () => { e.dataset.ok = 1; ok(); }; e.onerror = () => no(new Error('No se pudo cargar el generador. Revisa tu conexión.')); document.head.append(e); });
export const V = 'assets/vendor/';
export function bajar(blob, n) { const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = n; document.body.append(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 30000); }
const logo = async () => { const b = await (await fetch('assets/logo.png')).blob(); return new Promise((r) => { const f = new FileReader(); f.onload = () => r(f.result); f.readAsDataURL(b); }); };

export async function aExcel(rep, titulo, detalle, archivo) {
  await carga(V + 'exceljs.min.js');
  const wb = new window.ExcelJS.Workbook(), w = wb.addWorksheet(titulo.slice(0, 31), { views: [{ state: 'frozen', ySplit: 4 }], pageSetup: { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 } });
  w.getCell('A1').value = `SIPNOLOGY PMO · ${titulo}`; w.getCell('A1').font = { bold: true, size: 14, color: { argb: 'FFC04A16' } }; w.getCell('A2').value = detalle; w.getCell('A2').font = { color: { argb: 'FF5F6B7C' } };
  const val = (v, t) => t === 'd' ? (v ? new Date(v + 'T00:00:00Z') : null) : v, h = w.getRow(4); h.values = rep.c.map((c) => c[0]);
  h.eachCell((c) => { c.font = { bold: true, color: { argb: 'FFFFFFFF' } }; c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFC04A16' } }; c.alignment = { vertical: 'middle', wrapText: true }; });
  for (const f of rep.f) w.addRow(f.map((v, i) => val(v, rep.c[i][1])));
  if (rep.f.length) w.autoFilter = { from: { row: 4, column: 1 }, to: { row: 4 + rep.f.length, column: rep.c.length } };
  const tt = totales(rep); if (tt.length) { w.addRow([]); for (const f of tt) w.addRow(f.map((v) => v === '' ? null : v)).font = { bold: true }; }
  rep.c.forEach(([n, t], i) => { const c = w.getColumn(i + 1); c.width = t === 't' ? Math.min(46, Math.max(n.length + 3, ...rep.f.map((f) => String(f[i] ?? '').length + 2))) : t === '$' ? 17 : 13; const nf = { d: 'dd/mm/yyyy', $: '#,##0.00', p: '0%', n: '0' }[t]; if (nf) c.eachCell((z, r) => { if (r > 4) z.numFmt = nf; }); });
  bajar(new Blob([await wb.xlsx.writeBuffer()], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), archivo + '.xlsx');
}

export async function aPdf(rep, titulo, detalle, archivo, fmt) {
  await carga(V + 'jspdf.umd.min.js'); await carga(V + 'jspdf.plugin.autotable.min.js');
  const p = new window.jspdf.jsPDF({ orientation: 'landscape', unit: 'mm', format: 'letter' }), W = p.internal.pageSize.getWidth(), H = p.internal.pageSize.getHeight(), img = await logo(), ip = p.getImageProperties(img), der = {};
  rep.c.forEach((c, i) => { if ('n$p'.includes(c[1])) der[i] = { halign: 'right' }; });
  const num = (v, t) => t === '$' && v !== '' ? fmt(v, '$') : String(v), tt = totales(rep);
  p.autoTable({
    head: [rep.c.map((c) => c[0])], body: rep.f.length ? rep.f.map((f) => f.map((v, i) => fmt(v, rep.c[i][1]))) : [[{ content: 'Sin información para estos filtros.', colSpan: rep.c.length }]], foot: tt.map((f) => f.map((v, i) => num(v, rep.c[i][1]))), showFoot: 'lastPage',
    startY: 31, margin: { left: 12, right: 12, top: 31, bottom: 14 }, styles: { fontSize: 8, cellPadding: 1.9, textColor: [27, 36, 48], lineColor: [223, 227, 234], lineWidth: .1, overflow: 'linebreak' }, headStyles: { fillColor: [192, 74, 22], textColor: 255 }, footStyles: { fillColor: [238, 241, 245], textColor: [27, 36, 48] }, alternateRowStyles: { fillColor: [250, 250, 252] }, columnStyles: der,
    didParseCell: (c) => { if (c.section !== 'body' && der[c.column.index]) c.cell.styles.halign = 'right'; },
    didDrawPage: () => { const h = 12; p.addImage(img, 'PNG', 12, 9, h * ip.width / ip.height, h); const x = 15 + h * ip.width / ip.height; p.setFont('helvetica', 'bold'); p.setFontSize(14); p.setTextColor(27, 36, 48); p.text(titulo, x, 14); p.setFont('helvetica', 'normal'); p.setFontSize(8.5); p.setTextColor(95, 107, 124); p.text(p.splitTextToSize(detalle, W - x - 12).slice(0, 2), x, 19); p.setDrawColor(217, 85, 29); p.setLineWidth(.6); p.line(12, 26, W - 12, 26); },
  });
  const n = p.getNumberOfPages(); for (let i = 1; i <= n; i++) { p.setPage(i); p.setFontSize(8); p.setTextColor(95, 107, 124); p.text('Sipnology PMO', 12, H - 7); p.text(`Página ${i} de ${n}`, W - 12, H - 7, { align: 'right' }); }
  bajar(p.output('blob'), archivo + '.pdf');
}

/** Gantt en PDF, dibujado con líneas nítidas. La tabla va a la izquierda y el calendario se ajusta al ancho de la hoja. */
export async function ganttPdf(g, y, detalle, archivo, hoy, fe) {
  await carga(V + 'jspdf.umd.min.js');
  const p = new window.jspdf.jsPDF({ orientation: 'landscape', unit: 'mm', format: g.R.length > 60 ? 'tabloid' : 'letter' }), W = p.internal.pageSize.getWidth(), H = p.internal.pageSize.getHeight(), img = await logo(), ip = p.getImageProperties(img);
  const D = (f) => Date.parse(f + 'T00:00:00Z') / 864e5, con = g.T.filter((x) => x.f), fs = [...con.flatMap((x) => [x.fi, x.f]), ...(y.LB ? Object.values(y.LB.T).flat() : [])].sort(), a = D(fs[0] || y.fi) - 3, z = Math.max(a + 20, D(fs.at(-1) || y.ff) + 6), X0 = 118, k = (W - 10 - X0) / (z - a), X = (f) => X0 + (D(f) - a) * k, AL = 6, Y0 = 39, R = g.R, sang = (r) => Math.min(6, r.niv - 1) * 2.4; const pp = Math.floor((H - Y0 - 16) / AL), n = Math.max(1, Math.ceil(R.length / pp)), corta = (t, w) => { if (p.getTextWidth(t) <= w) return t; while (t.length > 1 && p.getTextWidth(t + '...') > w) t = t.slice(0, -1); return t + '...'; };
  for (let h = 0; h < n; h++) {
    if (h) p.addPage(); p.addImage(img, 'PNG', 10, 8, 11 * ip.width / ip.height, 11); const tx = 13 + 11 * ip.width / ip.height; p.setFont('helvetica', 'bold'); p.setFontSize(13); p.setTextColor(27, 36, 48); p.text(corta(y.n, W - tx - 10), tx, 13); p.setFont('helvetica', 'normal'); p.setFontSize(8.5); p.setTextColor(95, 107, 124); p.text(corta(detalle, W - tx - 10), tx, 18);
    const filas = R.slice(h * pp, h * pp + pp), Yf = Y0 + filas.length * AL; p.setFillColor(192, 74, 22); p.rect(10, Y0 - 11, W - 20, 11, 'F'); p.setTextColor(255); p.setFont('helvetica', 'bold'); p.setFontSize(7.5); [['#', 11], ['Tarea', 17], ['Días', 74], ['Inicio', 83], ['Fin', 99]].forEach(([t, x]) => p.text(t, x, Y0 - 4));
    const m0 = new Date(Math.ceil(a) * 864e5), m1 = Date.UTC(m0.getUTCFullYear(), m0.getUTCMonth() + 1, 1) / 864e5; if (m0.getUTCDate() > 1 && (m1 - a) * k > 14) p.text(m0.toLocaleDateString('es-MX', { month: 'short', year: '2-digit', timeZone: 'UTC' }), X0 + 1, Y0 - 7); let ux = -99; for (let d = Math.ceil(a); d <= z; d++) { const q = new Date(d * 864e5), x = X0 + (d - a) * k; if (q.getUTCDate() === 1) { p.text(q.toLocaleDateString('es-MX', { month: 'short', year: '2-digit', timeZone: 'UTC' }), x + 1, Y0 - 7); p.setDrawColor(200, 206, 216); p.setLineWidth(.15); p.line(x, Y0, x, Yf); } if (q.getUTCDay() === 1 && x - ux > 6) { ux = x; p.setFont('helvetica', 'normal'); p.text(String(q.getUTCDate()), x + .5, Y0 - 2); p.setFont('helvetica', 'bold'); p.setDrawColor(236, 239, 244); p.setLineWidth(.1); p.line(x, Y0, x, Yf); } }
    const pos = {}; filas.forEach((r, i) => { if (r.x) pos[r.x.id] = Y0 + i * AL; });
    filas.forEach((r, i) => {
      const t = Y0 + i * AL; p.setDrawColor(223, 227, 234); p.setLineWidth(.1); p.line(10, t + AL, W - 10, t + AL); p.setFontSize(7.5); p.setTextColor(27, 36, 48);
      if (r.g) { p.setFillColor(244, 245, 247); p.rect(10, t + .1, X0 - 11, AL - .2, 'F'); p.setFont('helvetica', 'bold'); p.text(String(r.n), 11, t + 4); p.text(corta(r.g.n, 54 - sang(r)), 17 + sang(r), t + 4); const q = r.l.filter((x) => x.f); if (q.length) { const a1 = q.map((x) => x.fi).sort()[0], b1 = q.map((x) => x.f).sort().at(-1); p.text(String(g.c.dur(a1, b1)), 74, t + 4); p.text(fe(a1), 83, t + 4); p.text(fe(b1), 99, t + 4); p.setFillColor(61, 73, 89); const i0 = X(q.map((x) => x.fi).sort()[0]), f0 = X(q.map((x) => x.f).sort().at(-1)) + k; p.rect(i0, t + 2, f0 - i0, 1.4, 'F'); } return; }
      const x = r.x, cr = x.f && g.H[x.id] <= 0 && x.e !== 'Terminada'; p.setFont('helvetica', 'normal'); p.text(String(g.num[x.id]), 11, t + 4); p.text(corta(x.ti, 54 - sang(r)), 17 + sang(r), t + 4); if (!x.f) return; p.text(String(x.hito ? 0 : g.c.dur(x.fi, x.f)), 74, t + 4); p.text(fe(x.fi), 83, t + 4); p.text(fe(x.f), 99, t + 4);
      const l = y.LB?.T[x.id]; if (l) { p.setFillColor(165, 173, 186); p.rect(X(l[0]), t + 4.9, Math.max(.6, X(l[1]) + k - X(l[0])), .7, 'F'); }
      const co = x.e === 'Terminada' ? [46, 158, 107] : cr ? [207, 63, 63] : [47, 111, 196], cl = co.map((c) => Math.round(c + (255 - c) * .55)), i0 = X(x.fi), f0 = X(x.f) + k; p.setFillColor(...co); if (x.hito) p.triangle(f0 - 1.6, t + 2.9, f0, t + 1.3, f0 + 1.6, t + 2.9, 'F'), p.triangle(f0 - 1.6, t + 2.9, f0, t + 4.5, f0 + 1.6, t + 2.9, 'F'); else { p.setFillColor(...cl); p.rect(i0, t + 1.4, Math.max(.6, f0 - i0), 3.1, 'F'); p.setFillColor(...co); const av = x.e === 'Terminada' ? 100 : x.av || 0; if (av) p.rect(i0, t + 1.4, Math.max(.3, (f0 - i0) * av / 100), 3.1, 'F'); }
      p.setDrawColor(...(cr ? [207, 63, 63] : [110, 120, 136])); p.setLineWidth(.2); for (const q of x.dep || []) { const o = g.T.find((v) => v.id === q.id), y1 = pos[q.id]; if (y1 === undefined || !o?.f) continue; const x1 = q.t[0] === 'F' ? X(o.f) + k : X(o.fi), x2 = q.t[1] === 'F' ? f0 : x.hito ? f0 : i0, m = x1 + 1; p.line(x1, y1 + 3, m, y1 + 3); p.line(m, y1 + 3, m, t + .7); p.line(m, t + .7, x2, t + .7); p.line(x2, t + .7, x2, t + 1.4); }
    });
    filas.forEach((r, i) => { const x = r.x; if (!x?.f || !x.rx) return; const f1 = X(x.f) + k + 1.5, w1 = W - 10 - f1; if (w1 > 12) { p.setFont('helvetica', 'normal'); p.setFontSize(6.5); p.setTextColor(95, 107, 124); p.text(corta(x.rx, w1), f1, Y0 + i * AL + 4); } });
    if (D(hoy) > a && D(hoy) < z) { p.setDrawColor(217, 85, 29); p.setLineWidth(.35); p.line(X(hoy), Y0, X(hoy), Yf); }
    let lx = 10; p.setFont('helvetica', 'normal'); p.setFontSize(7.5); for (const [c, t] of [[[207, 63, 63], 'Crítica'], [[47, 111, 196], 'Con holgura'], [[46, 158, 107], 'Terminada'], [[165, 173, 186], 'Línea base'], [[217, 85, 29], 'Hoy']]) { p.setFillColor(...c); p.rect(lx, H - 9, 4, 2.4, 'F'); p.setTextColor(95, 107, 124); p.text(t, lx + 5.5, H - 7); lx += 12 + p.getTextWidth(t); } p.text(`Página ${h + 1} de ${n}`, W - 10, H - 7, { align: 'right' });
  }
  bajar(p.output('blob'), archivo + '.pdf');
}
