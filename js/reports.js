// The seven reports plus the activity log. Each returns plain sections; screen, Excel and PDF all use the same data.
import { ymd, today, dayDiff, fd, ftFull, natural, HOUR, DAY } from './util.js';
import { isCast, sizeOf, keyOf, keyLabel, fits, colStatus, setFacts, stats } from './logic.js';
import { writeXlsx } from './xlsx.js';

export const REPORTS = [
  ['daily', 'Daily column casting report', 'Planned against actual casting for one day'],
  ['pour', 'Pour-wise progress report', 'Progress of each pour on this slab'],
  ['inventory', 'Shuttering inventory report', 'Sets by size, and every set with its status'],
  ['movement', 'Individual set movement register', 'Every column each set has served'],
  ['strip', 'De-shuttering pending report', 'Cast columns whose sets are not yet released'],
  ['idle', 'Idle shuttering report', 'Available sets waiting longer than the idle limit'],
  ['delay', 'Delay analysis report', 'Planned against actual dates, column by column'],
  ['log', 'Activity log', 'Complete record of actions'],
];
const T = (h, w, t) => ({ h, w, t });
const r1 = n => Math.round(n * 10) / 10;

export function delays(c, now = today()) {
  const g = (plan, act) => !plan ? null : act ? dayDiff(ymd(act), plan) : now > plan ? dayDiff(now, plan) : null;
  return { shutter: g(c.planShutter, c.times.shutterStart), cast: g(c.planCast, c.times.castDone) };
}

export function report(id, { cols, sets, pours, allocs, history, cfg }, opt = {}) {
  const now = Date.now(), P = new Map(pours.map(p => [p.id, p])), C = new Map(cols.map(c => [c.id, c]));
  const pn = c => P.get(c.pourId)?.name || '', sorted = [...cols].sort((a, b) => natural(a.code, b.code)), ss = [...sets].sort((a, b) => natural(a.code, b.code));
  const [, title] = REPORTS.find(r => r[0] === id);
  const R = { id, title, sections: [], summary: [], note: '' };
  if (id === 'daily') {
    const d = opt.date || today(), act = c => c.times.castDone && ymd(c.times.castDone);
    const rows = sorted.filter(c => c.planCast === d || act(c) === d);
    const pl = rows.filter(c => c.planCast === d), done = rows.filter(c => act(c) === d);
    R.title += ` – ${fd(d)}`;
    R.summary = [['Planned', pl.length], ['Cast on this day', done.length], ['Planned and cast', pl.filter(c => act(c) === d).length], ['Planned, not cast', pl.filter(c => act(c) !== d).length]];
    R.sections = [{ cols: [T('Column', 11), T('Pour', 10), T('Grid', 9), T('Size (mm)', 12), T('Set ID', 11), T('Planned casting', 15, 'date'), T('Casting started', 19, 'time'), T('Casting completed', 19, 'time'), T('Result', 26)],
      rows: rows.map(c => { const a = act(c), n = a && c.planCast ? dayDiff(a, c.planCast) : 0; return [c.code, pn(c), c.grid, sizeOf(c), c.setCode || '', c.planCast, c.times.castStart, c.times.castDone, !a ? (d < today() ? `Not cast, ${colStatus(c)}` : colStatus(c)) : a !== d ? `Cast on ${fd(a)}` : !c.planCast ? 'Cast, no plan date' : n > 0 ? `Cast, ${n} day${n > 1 ? 's' : ''} late` : n < 0 ? `Cast, ${-n} day${n < -1 ? 's' : ''} early` : 'Cast as planned']; }) }];
  }
  if (id === 'pour') {
    R.sections = [{ cols: [T('Pour', 12), T('Priority', 9, 'num'), T('Columns', 10, 'num'), T('Not started', 11, 'num'), T('Shuttering', 11, 'num'), T('Ready to cast / casting', 14, 'num'), T('Cast', 8, 'num'), T('Pending', 9, 'num'), T('Cast %', 9, 'pct'), T('Sets released', 11, 'num'), T('First planned casting', 15, 'date'), T('Last planned casting', 15, 'date')],
      rows: pours.map(p => { const k = cols.filter(c => c.pourId === p.id), n = (a, b) => k.filter(c => c.stage >= a && c.stage <= b).length, cast = n(5, 8), dts = k.map(c => c.planCast).filter(Boolean).sort(); return [p.name, p.priority, k.length, n(0, 0), n(1, 2), n(3, 4), cast, k.length - cast, k.length ? r1(cast / k.length * 100) : 0, n(8, 8), dts[0] || '', dts.at(-1) || '']; }) }];
    const s = stats(cols, sets, cfg); R.summary = [['Total columns', s.total], ['Cast', s.cast], ['Pending', s.pending], ['Completion', s.pct + '%']];
  }
  if (id === 'inventory') {
    const s = stats(cols, sets, cfg);
    R.summary = [['Total sets', s.sets], ['In use', s.inUse], ['Available', s.available], ['Under de-shuttering', s.strip], ['Repair / damaged', s.out]];
    R.sections = [{ title: 'Size-wise summary', cols: [T('Size (mm)', 12), T('Total', 10, 'num'), T('Available', 11, 'num'), T('Allocated', 11, 'num'), T('In use', 9, 'num'), T('De-shuttering', 13, 'num'), T('Repair / damaged', 12, 'num'), T('Idle', 8, 'num'), T('Overdue', 9, 'num'), T('Columns not yet cast', 13, 'num')], rows: bySize(cols, sets, cfg).map(z => [z.label, z.total, z.available, z.allocated, z.inUse, z.strip, z.out, z.idle, z.overdue, z.need]) },
      { title: 'Individual sets', cols: [T('Set ID', 12), T('Size (mm)', 11), T('Status', 16), T('Current column', 13), T('Pour', 10), T('Last column', 11), T('Available since', 19, 'time'), T('Approved for', 16), T('Remarks', 30)], rows: ss.map(x => { const c = C.get(x.columnId); return [x.code, sizeOf(x), x.status, c?.code || '', c ? pn(c) : '', x.lastCol || '', x.availableSince, (x.compat || []).map(k => keyLabel(k.size)).join(', '), x.remarks]; }) }];
  }
  if (id === 'movement') {
    const a = allocs.filter(a => a.decision === 'Approved' && (!opt.setId || a.setId === opt.setId)).sort((x, y) => natural(x.setCode, y.setCode) || x.at - y.at);
    R.sections = [{ cols: [T('Set ID', 10), T('Size (mm)', 11), T('From', 11), T('To column', 11), T('Pour', 9), T('Type', 15), T('Allocated', 18, 'time'), T('Approved by', 14), T('Shuttering started', 18, 'time'), T('Casting completed', 18, 'time'), T('De-shuttered', 18, 'time'), T('Released', 18, 'time'), T('Released by', 14), T('Cycle (days)', 9, 'num'), T('Outcome', 12)],
      rows: a.map(m => [m.setCode, m.size, m.fromCol || 'Store', m.colCode, m.pour, m.type, m.at, m.by, m.times.shutterStart, m.times.castDone, m.times.stripDone, m.times.released, m.releasedBy || '', m.times.released ? r1((m.times.released - m.times.shutterStart) / DAY) : null, m.outcome]) }];
    const cyc = a.filter(m => m.times.released); R.summary = [['Movements', a.length], ['Completed cycles', cyc.length], ['Average cycle', cyc.length ? r1(cyc.reduce((s, m) => s + m.times.released - m.times.shutterStart, 0) / cyc.length / DAY) + ' days' : '–']];
    R.note = 'Cycle runs from shuttering started to set released.';
  }
  if (id === 'strip') {
    const k = sorted.filter(c => c.stage >= 5 && c.stage < 8).map(c => ({ c, f: setFacts(sets.find(s => s.id === c.activeSetId), c, cfg, now) })).sort((a, b) => a.f.expected - b.f.expected);
    R.summary = [['Pending release', k.length], ['Overdue', k.filter(x => x.f.overdue).length]];
    R.sections = [{ cols: [T('Column', 11), T('Pour', 10), T('Size (mm)', 12), T('Set ID', 11), T('Casting completed', 19, 'time'), T('Hours since casting', 12, 'num'), T('Expected release', 19, 'time'), T('Current status', 24), T('Overdue by (hours)', 12, 'num')], rows: k.map(({ c, f }) => [c.code, pn(c), sizeOf(c), c.setCode, c.times.castDone, Math.floor((now - c.times.castDone) / HOUR), f.expected, colStatus(c), f.overdue ? Math.floor(f.overMs / HOUR) : null]) }];
    R.note = `Expected release = casting completed + ${cfg.stripHours} hours (Setup > Settings). It is a reminder only; sets are never released automatically.`;
  }
  if (id === 'idle') {
    const k = ss.filter(s => setFacts(s, null, cfg, now).idle), open = sorted.filter(c => !c.stage && !c.activeSetId);
    R.summary = [['Idle sets', k.length], ['Available sets', sets.filter(s => s.status === 'Available').length]];
    R.sections = [{ cols: [T('Set ID', 11), T('Size (mm)', 12), T('Available since', 19, 'time'), T('Idle days', 10, 'num'), T('Last column', 12), T('Compatible pending columns', 15, 'num'), T('Of these, front ready', 12, 'num'), T('Ready columns', 34)], rows: k.map(s => { const m = open.filter(c => fits(s, c)), rd = m.filter(c => c.frontReady); return [s.code, sizeOf(s), s.availableSince, r1((now - s.availableSince) / DAY), s.lastCol || '', m.length, rd.length, rd.map(c => c.code).join(', ')]; }) }];
    R.note = `Idle = available for ${cfg.idleDays} days or more (Setup > Settings).`;
  }
  if (id === 'delay') {
    const last = new Map(); for (const h of history) if (h.remarks && h.colId && !/^Correction|^Column/.test(h.action)) last.set(h.colId, h.remarks);
    const k = sorted.map(c => ({ c, d: delays(c) })), late = k.filter(x => x.d.shutter > 0 || x.d.cast > 0);
    const avg = a => a.length ? r1(a.reduce((x, y) => x + y, 0) / a.length) : null;
    R.summary = [['Columns with a delay', late.length], ['Cast late', k.filter(x => isCast(x.c) && x.d.cast > 0).length], ['Not cast, past plan', k.filter(x => !isCast(x.c) && x.d.cast > 0).length], ['Longest casting delay', Math.max(0, ...k.map(x => x.d.cast || 0)) + ' days']];
    R.sections = [{ title: 'By pour', cols: [T('Pour', 11), T('Columns', 10, 'num'), T('Cast', 9, 'num'), T('Cast late', 10, 'num'), T('Past plan, not cast', 13, 'num'), T('Average casting delay of late columns (days)', 18, 'num')], rows: pours.map(p => { const z = k.filter(x => x.c.pourId === p.id), l = z.filter(x => x.d.cast > 0); return [p.name, z.length, z.filter(x => isCast(x.c)).length, l.filter(x => isCast(x.c)).length, l.filter(x => !isCast(x.c)).length, avg(l.map(x => x.d.cast))]; }) },
      { title: 'Delayed columns', cols: [T('Column', 11), T('Pour', 10), T('Size (mm)', 11), T('Planned shuttering', 14, 'date'), T('Actual shuttering', 18, 'time'), T('Delay (days)', 9, 'num'), T('Planned casting', 14, 'date'), T('Actual casting', 18, 'time'), T('Delay (days)', 9, 'num'), T('Status', 22), T('Latest remark', 34)], rows: late.map(({ c, d }) => [c.code, pn(c), sizeOf(c), c.planShutter, c.times.shutterStart, d.shutter > 0 ? d.shutter : null, c.planCast, c.times.castDone, d.cast > 0 ? d.cast : null, colStatus(c), last.get(c.id) || c.remarks || '']) }];
    R.note = 'For work not yet done, the delay is counted up to today.';
  }
  if (id === 'log') {
    R.sections = [{ cols: [T('Actual time', 19, 'time'), T('Recorded at', 19, 'time'), T('Column', 11), T('Pour', 10), T('Set ID', 11), T('Action', 32), T('By', 16), T('Remarks', 40)], rows: [...history].sort((a, b) => b.at - a.at || b.loggedAt - a.loggedAt).map(h => [h.at, h.loggedAt, h.colCode || '', h.pour || '', h.setCode || '', h.action, h.by || '', h.remarks || '']) }];
    R.summary = [['Entries', history.length]];
  }
  return R;
}

export function bySize(cols, sets, cfg) {
  const C = new Map(cols.map(c => [c.id, c])), keys = [...new Set([...sets, ...cols].map(keyOf))].sort(natural);
  return keys.map(k => { const s = sets.filter(x => keyOf(x) === k), n = (...a) => s.filter(x => a.includes(x.status)).length, f = s.map(x => setFacts(x, C.get(x.columnId), cfg)); return { key: k, label: keyLabel(k), total: s.length, available: n('Available'), allocated: n('Allocated'), inUse: n('In Use'), strip: n('De-shuttering', 'Awaiting Release'), out: n('Under Repair', 'Damaged'), idle: f.filter(x => x.idle).length, overdue: f.filter(x => x.overdue).length, need: cols.filter(c => keyOf(c) === k && !isCast(c)).length }; });
}

export const show = (v, t) => v == null || v === '' ? '' : t === 'date' ? fd(v) : t === 'time' && typeof v === 'number' ? ftFull(v) : t === 'pct' ? `${v}%` : String(v);

export function toExcel(reps, head) {
  return writeXlsx(reps.map(r => ({ name: r.id === 'movement' ? 'Set movement register' : r.title.replace(/ report.*$/i, ''), title: r.title, meta: [...head, r.summary.map(([a, b]) => `${a}: ${b}`).join('   |   '), r.note].filter(Boolean), sections: r.sections })));
}

const script = src => new Promise((ok, no) => { const s = document.createElement('script'); s.src = src; s.onload = ok; s.onerror = () => no(new Error('PDF module could not load. Open the app once while online.')); document.head.append(s); });
let pdfLib;
const loadPdf = () => window.jspdf?.jsPDF?.API?.autoTable ? Promise.resolve() : pdfLib ||= script('vendor/jspdf.js').then(() => script('vendor/autotable.js')).catch(e => { pdfLib = null; throw e; });
// Built-in PDF fonts cover Latin text only.
const lat = s => String(s).replace(/[→›]/g, '>').replace(/≥/g, '>=').replace(/[\u2018\u2019]/g, "'").replace(/[\u201c\u201d]/g, '"').replace(/[^\u0000-\u00ff\u2013\u2014]/g, '?');

export async function toPdf(r, head) {
  await loadPdf();
  const doc = new window.jspdf.jsPDF({ orientation: 'landscape', unit: 'mm', format: 'a4' }), W = 297, M = 10;
  doc.setProperties({ title: r.title, creator: 'Column Set Tracker' });
  let y = 14;
  doc.setFont('helvetica', 'bold').setFontSize(14).setTextColor(20, 32, 48).text(lat(r.title), M, y);
  doc.setFont('helvetica', 'normal').setFontSize(9).setTextColor(80, 92, 108);
  for (const h of head) doc.text(lat(h), M, y += 5);
  if (r.summary.length) { doc.setFont('helvetica', 'bold').setTextColor(20, 32, 48).text(lat(r.summary.map(([a, b]) => `${a}: ${b}`).join('     ')), M, y += 6); }
  y += 4;
  for (const s of r.sections) {
    if (s.title) { if (y > 180) { doc.addPage(); y = 14; } doc.setFont('helvetica', 'bold').setFontSize(10.5).setTextColor(20, 32, 48).text(lat(s.title), M, y + 2); y += 5; }
    const tw = s.cols.reduce((a, c) => a + c.w, 0), k = Math.min((W - 2 * M) / tw, 3.2);
    doc.autoTable({ startY: y, margin: { left: M, right: M, bottom: 14 }, tableWidth: tw * k, head: [s.cols.map(c => lat(c.h))], body: s.rows.length ? s.rows.map(x => x.map((v, i) => lat(show(v, s.cols[i].t)))) : [[{ content: 'No records', colSpan: s.cols.length }]], theme: 'plain',
      styles: { font: 'helvetica', fontSize: s.cols.length > 12 ? 7 : 8, cellPadding: 1.4, textColor: [20, 32, 48], lineColor: [217, 223, 231], lineWidth: { bottom: 0.15 }, valign: 'top' }, headStyles: { fillColor: [29, 86, 184], textColor: 255, fontStyle: 'bold' },
      columnStyles: Object.fromEntries(s.cols.map((c, i) => [i, { cellWidth: c.w * k, halign: c.t === 'num' || c.t === 'pct' ? 'right' : 'left' }])), didParseCell: d => { if (d.section === 'head' && ['num', 'pct'].includes(s.cols[d.column.index]?.t)) d.cell.styles.halign = 'right'; } });
    y = doc.lastAutoTable.finalY + 9;
  }
  if (r.note) { if (y > 196) { doc.addPage(); y = 14; } doc.setFont('helvetica', 'normal').setFontSize(8.5).setTextColor(80, 92, 108).text(lat(r.note), M, y); }
  const n = doc.getNumberOfPages();
  for (let i = 1; i <= n; i++) { doc.setPage(i).setFont('helvetica', 'normal').setFontSize(8).setTextColor(110, 120, 135); doc.text('Column Set Tracker', M, 204); doc.text(`Page ${i} of ${n}`, W - M, 204, { align: 'right' }); }
  return doc.output('blob');
}
