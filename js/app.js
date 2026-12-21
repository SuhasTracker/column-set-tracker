// Screens and interaction.
import * as db from './db.js';
import * as L from './logic.js';
import { resetSample } from './sample.js';
import { REPORTS, report, bySize, show, toExcel, toPdf, delays } from './reports.js';
import { writeXlsx, readXlsx, toDate } from './xlsx.js';
import { esc, fd, fdShort, ft, ftFull, today, addDays, ymd, dayDiff, natural, by, dur, plural, localInput, HOUR } from './util.js';

const $ = (s, r = document) => r.querySelector(s);
const app = $('#app'), dlg = $('#dlg');
let D, V = {}, cfg, view = 'dash', installEvt = null, swWaiting = null;
const F = { trk: { q: '', pour: '', st: '' }, col: { q: '', pour: '', st: '' }, set: { q: '', size: '', st: '' }, rep: { id: 'daily', date: today(), setId: '' }, setup: 'proj', act: today() };

/* ---------- state ---------- */
async function load() {
  D = await db.loadAll();
  const m = D.meta.find(x => x.id === 'settings') || {};
  cfg = { ...L.DEFAULTS, who: '', ...m };
  const slab = D.slabs.find(s => s.id === cfg.slabId) || D.slabs[0];
  const f = slab && D.floors.find(x => x.id === slab.floorId), b = f && D.buildings.find(x => x.id === f.buildingId), p = b && D.projects.find(x => x.id === b.projectId);
  const on = s => slab ? D[s].filter(x => x.slabId === slab.id) : [];
  V = { slab, floor: f, bld: b, proj: p, cols: on('columns').sort(by(c => c.code)), sets: on('sets').sort(by(s => s.code)), pours: on('pours').sort((a, b) => a.no - b.no), allocs: on('allocs'), history: on('history').sort((a, b) => a.at - b.at || a.loggedAt - b.loggedAt), cfg };
  V.C = new Map(V.cols.map(c => [c.id, c])); V.S = new Map(V.sets.map(s => [s.id, s])); V.P = new Map(V.pours.map(p => [p.id, p]));
}
const chan = 'BroadcastChannel' in window ? new BroadcastChannel('column-set-tracker') : null;
if (chan) chan.onmessage = () => { if (dlg.open) return; refresh(false); };
async function refresh(tell = true) { await load(); render(); if (tell) chan?.postMessage(1); }
const saveMeta = p => db.commit(async t => t.put('meta', { ...(await t.get('meta', 'settings')), ...p, id: 'settings' }));
let tt; const toast = m => { const e = $('#toast'); e.textContent = m; e.classList.add('on'); clearTimeout(tt); tt = setTimeout(() => e.classList.remove('on'), 3800); };

/* ---------- small pieces ---------- */
const CH = { 'Available': 'g', 'Allocated': 'b1', 'In Use': 'b1', 'De-shuttering': 'v', 'Awaiting Release': 'v', 'Under Repair': 'a', 'Damaged': 'r' };
const chip = (t, k = '') => `<span class="chip ${k}">${esc(t)}</span>`;
const setChip = s => chip(s.status, CH[s.status]);
const phase = (c, a, b) => c.stage >= b ? 'Completed' : c.stage >= a ? 'In Progress' : 'Pending';
const phChip = p => chip(p, p === 'Completed' ? 'g' : p === 'In Progress' ? 'b1' : '');
const colChip = c => chip(L.colStatus(c), c.stage === 8 ? 'g' : c.stage >= 5 ? 'v' : c.stage || c.activeSetId ? 'b1' : c.frontReady ? 'a' : '');
const facts = s => L.setFacts(s, V.C.get(s.columnId), cfg);
const pn = c => V.P.get(c.pourId)?.name || '';
const B = (act, txt, o = {}) => `<button type="button" class="b ${o.k || ''}" data-act="${act}"${o.id ? ` data-id="${esc(o.id)}"` : ''}${o.v != null ? ` data-v="${esc(o.v)}"` : ''}${o.dis ? ' disabled' : ''}>${esc(txt)}</button>`;
const lnk = (act, id, t) => `<button type="button" class="lnk" data-act="${act}" data-id="${esc(id)}">${esc(t)}</button>`;
const cl = c => lnk('col', c.id, c.code), sl = s => lnk('set', s.id, s.code);
const opts = (a, sel) => a.map(o => { const [v, t] = Array.isArray(o) ? o : [o, o]; return `<option value="${esc(v)}"${String(v) === String(sel ?? '') ? ' selected' : ''}>${esc(t)}</option>`; }).join('');
const fld = (label, inner, hint) => `<label class="f"><span>${label}</span>${inner}${hint ? `<small>${hint}</small>` : ''}</label>`;
const inp = (n, v = '', a = '') => `<input name="${n}" value="${esc(v)}" autocomplete="off" ${a}>`;
const sel = (n, o, v, a = '') => `<select name="${n}" ${a}>${opts(o, v)}</select>`;
const head = (t, sub, acts = '') => `<div class="head"><div><h1>${t}</h1>${sub ? `<p>${sub}</p>` : ''}</div><div class="row">${acts}</div></div>`;
const card = (t, body, right = '') => `<section class="card"><header><h2>${t}</h2>${right}</header>${body}</section>`;
const empty = t => `<p class="empty">${t}</p>`;
const crumbs = () => [V.proj, V.bld, V.floor, V.slab].map(x => x?.name).join(' › ');

/* ---------- dialog ---------- */
let submitFn = null;
function openDlg({ title, sub = '', body, ok, okCls = 'p', wide, onOk, extra = '', close = 'Cancel' }) {
  dlg.className = wide ? 'wide' : '';
  dlg.innerHTML = `<form method="dialog" novalidate><div class="dh"><div><h2>${title}</h2>${sub ? `<p class="mut">${sub}</p>` : ''}</div><button type="button" class="x" data-act="close" aria-label="Close">×</button></div><div class="db"><div class="err" role="alert"></div>${body}</div><div class="df">${extra}<button type="button" class="b" data-act="close">${ok ? close : 'Close'}</button>${ok ? `<button class="b ${okCls}" type="submit">${ok}</button>` : ''}</div></form>`;
  submitFn = onOk || null;
  if (!dlg.open) dlg.showModal();
  $('.db', dlg).scrollTop = 0;
}
const closeDlg = () => { submitFn = null; if (dlg.open) dlg.close(); };
dlg.addEventListener('click', e => { if (e.target === dlg) closeDlg(); });
dlg.addEventListener('submit', async e => {
  e.preventDefault(); if (!submitFn) return closeDlg();
  const f = e.target, btn = $('button[type=submit]', f), d = Object.fromEntries(new FormData(f)), fn = submitFn;
  btn.disabled = true; $('.err', f).textContent = '';
  try {
    const next = await fn(d, f);
    if (submitFn === fn) closeDlg();
    await refresh();
    if (typeof next === 'function') next(); else if (next) toast(next);
  } catch (x) { console.warn(x); const er = $('.err', f); if (er) { er.textContent = x.message; er.scrollIntoView({ block: 'nearest' }); } btn.disabled = false; }
});
const confirmDlg = (title, text, ok, fn, danger = true, type = '') => openDlg({
  title, body: `<p>${text}</p>${type ? fld(`Type <b>${esc(type)}</b> to confirm`, inp('typed')) : ''}`, ok, okCls: danger ? 'd p' : 'p',
  onOk: async d => { if (type && d.typed.trim() !== type) throw new Error(`Type ${type} exactly to confirm.`); return fn(d); },
});
const remember = who => who?.trim() && who.trim() !== cfg.who ? saveMeta({ who: who.trim() }) : null;
const whoF = (label = 'Your name', req = true) => fld(label + (req ? '' : ' (optional)'), inp('who', cfg.who, 'placeholder="Engineer name"'));

/* ---------- files out ---------- */
async function saveFile(blob, name) {
  if (window.CST_HOST) return window.CST_HOST.save(blob, name);
  const file = new File([blob], name, { type: blob.type });
  const ios = /iPhone|iPad|iPod/.test(navigator.userAgent) || (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1);
  if (ios && navigator.canShare?.({ files: [file] })) {
    const go = () => navigator.share({ files: [file] });
    try { await go(); return true; } catch (e) {
      if (e.name === 'AbortError') return false;
      return new Promise(ok => { openDlg({ title: 'File is ready', body: `<p>${esc(name)}</p><p class="mut">Tap Save file, then choose Save to Files, Mail or WhatsApp.</p>`, ok: 'Save file', onOk: async () => { await go(); ok(true); } }); dlg.addEventListener('close', () => ok(false), { once: true }); });
    }
  }
  const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name; document.body.append(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 6e4);
  return true;
}
const fname = (t, ext) => `${t.replace(/[^\w]+/g, '-').replace(/^-|-$/g, '')}_${today()}.${ext}`;
const repHead = () => [`${crumbs()}${V.proj?.sample ? '   (SAMPLE DATA)' : ''}`, `Generated ${ftFull(Date.now())}`];

/* ---------- screens ---------- */
const NAV = [
  ['dash', 'Dashboard', '<path d="M4 13h6V4H4zM14 20h6V11h-6zM4 20h6v-3H4zM14 7h6V4h-6z"/>'],
  ['today', "Today's Action Plan", '<rect x="4" y="5" width="16" height="15" rx="2"/><path d="M4 10h16M8 3v4M16 3v4M9 15l2 2 4-4"/>', 'Today'],
  ['track', 'Daily Column Tracker', '<path d="M9 6h11M9 12h11M9 18h11M4 6l1 1 2-2M4 12l1 1 2-2M4 18l1 1 2-2"/>', 'Tracker'],
  ['alloc', 'Set Allocation', '<path d="M4 8h13l-3-3M20 16H7l3 3"/>', 'Allocate'],
  ['cols', 'Column Master', '<rect x="5" y="5" width="14" height="14"/><rect x="9" y="9" width="6" height="6"/>', '', 1],
  ['sets', 'Shuttering Inventory', '<path d="M4 4h12v4H8v12H4zM20 20H8M20 20V8h-4"/>', '', 1],
  ['reps', 'Reports', '<path d="M6 3h8l4 4v14H6zM14 3v4h4M9 12h6M9 16h6"/>', '', 1],
  ['setup', 'Project Setup', '<path d="M4 21V8l8-5 8 5v13zM9 21v-6h6v6"/>', '', 1],
];
function render() {
  const a = document.activeElement, fid = a && app.contains(a) && a.id, pos = fid && 'selectionStart' in a ? (() => { try { return a.selectionStart; } catch { return null; } })() : null;
  const slabs = D.projects.map(p => `<optgroup label="${esc(p.name)}${p.sample ? ' (SAMPLE DATA)' : ''}">` + D.buildings.filter(b => b.projectId === p.id).sort(by(b => b.name)).flatMap(b => D.floors.filter(f => f.buildingId === b.id).sort(by(f => f.name)).flatMap(f => D.slabs.filter(s => s.floorId === f.id).sort(by(s => s.name)).map(s => `<option value="${s.id}"${s.id === V.slab?.id ? ' selected' : ''}>${esc([p.name, b.name, f.name, s.name].join(' › '))}</option>`))).join('') + '</optgroup>').join('');
  const scr = !V.slab && view !== 'setup' ? noProject() : SCREENS[view]();
  const inMore = NAV.find(n => n[0] === view)?.[4];
  app.innerHTML = `<div class="top"><div class="brand"><img src="${window.CST_ICON || 'icons/icon-192.png'}" alt="">COLUMN SET TRACKER</div>${V.proj?.sample ? '<span class="sample">SAMPLE DATA</span>' : ''}${V.slab ? `<select id="slabsel" aria-label="Slab">${slabs}</select>` : ''}</div>
  <nav aria-label="Main"><div class="in">${NAV.map(([k, t, i, s, ex]) => `<button type="button" data-act="nav" data-v="${k}" class="${k === view ? 'on' : ''}${ex ? ' ex' : ''}"${k === view ? ' aria-current="page"' : ''}><svg viewBox="0 0 24 24" aria-hidden="true">${i}</svg><span>${window.innerWidth <= 760 && s ? s : t}</span></button>`).join('')}<button type="button" data-act="more" class="more${inMore ? ' on' : ''}"><svg viewBox="0 0 24 24" aria-hidden="true"><path d="M5 12h.01M12 12h.01M19 12h.01" stroke-width="3"/></svg><span>More</span></button></div></nav>
  <main>${banner()}${scr}</main>`;
  if (fid) { const e = document.getElementById(fid); if (e) { e.focus({ preventScroll: true }); if (pos != null) try { e.setSelectionRange(pos, pos); } catch {} } }
}
const go = v => { view = v; render(); scrollTo(0, 0); };

function unsaved() { // changes in the user's own projects since the last backup
  const own = new Set(D.projects.filter(p => !p.sample).flatMap(p => D.buildings.filter(b => b.projectId === p.id)).flatMap(b => D.floors.filter(f => f.buildingId === b.id)).flatMap(f => D.slabs.filter(s => s.floorId === f.id)).map(s => s.id));
  const n = D.history.filter(h => own.has(h.slabId) && h.loggedAt > (cfg.lastBackup || 0));
  return { n: n.length, first: n.reduce((a, h) => Math.min(a, h.loggedAt), Infinity) };
}
function banner() {
  let o = '';
  if (swWaiting) o += `<div class="note"><span>A new version of the app is ready.</span>${B('swgo', 'Update now', { k: 's p' })}</div>`;
  const u = unsaved();
  if (u.n && Date.now() - u.first > cfg.backupDays * 864e5 && Date.now() > (cfg.snooze || 0)) o += `<div class="note a"><span><b>Backup due.</b> ${plural(u.n, 'change')} recorded since ${cfg.lastBackup ? 'the last backup on ' + ft(cfg.lastBackup) : 'you started; no backup exists'}. Records are only on this device.</span><span class="row">${B('backup', 'Back up now', { k: 's p' })}${B('snooze', 'Remind me tomorrow', { k: 's' })}</span></div>`;
  return o;
}
const noProject = () => `<div class="card"><div class="pad prose"><h1>No project yet</h1><p>Create your project, or load the sample project to see how the app works.</p><div class="row">${B('newproj', 'Create project', { k: 'p' })}${B('sample', 'Load sample data')}${B('restore', 'Restore a backup')}</div></div></div>`;

const SCREENS = {
  dash() {
    const s = L.stats(V.cols, V.sets, cfg), left = V.slab.planDate ? dayDiff(V.slab.planDate, today()) : null;
    const tile = (t, n, v, f, w) => `<button type="button" class="tile${w && n ? ' warn' : ''}" data-act="tile" data-v="${v}" data-id="${f}"><span>${t}</span><b>${n}</b></button>`;
    const idle = V.sets.filter(x => facts(x).idle), strip = V.cols.filter(c => c.stage >= 5 && c.stage < 8).sort((a, b) => a.times.castDone - b.times.castDone);
    return head('Dashboard', esc(crumbs()), B('nav', "Today's Action Plan", { v: 'today' })) +
      `<div class="tiles">${tile('Total columns', s.total, 'track', '')}${tile('Columns cast', s.cast, 'track', 'cast')}${tile('Columns pending', s.pending, 'track', 'pend')}${tile('Total shuttering sets', s.sets, 'sets', '')}${tile('Sets in use', s.inUse, 'sets', '@use')}${tile('Sets available', s.available, 'sets', 'Available')}${tile('Sets under de-shuttering', s.strip, 'sets', '@strip')}${tile('Sets idle', s.idle, 'sets', '@idle')}${tile('Sets overdue', s.overdue, 'sets', '@over', 1)}</div>
      <p class="recon mut sm">${s.sets} sets = ${s.inUse} in use (${s.allocated} allocated, not started) + ${s.available} available + ${s.strip} under de-shuttering + ${s.out} repair or damaged. Idle sets are part of available. Overdue sets are cast more than ${cfg.stripHours} h ago and not released.</p>
      <div class="two">${card('Casting completion', `<div class="pad"><div class="row" style="justify-content:space-between;align-items:flex-end;margin-bottom:8px"><span class="big num">${s.pct}%</span><span class="mut">${s.cast} of ${s.total} columns${left == null ? '' : `<br>Slab completion ${fd(V.slab.planDate)} (${left < 0 ? plural(-left, 'day') + ' overdue' : left === 0 ? 'today' : plural(left, 'day') + ' left'})`}</span></div><div class="bar"><i style="width:${s.pct}%"></i></div>
        <div style="margin-top:14px">${V.pours.map(p => { const k = V.cols.filter(c => c.pourId === p.id), n = k.filter(L.isCast).length, pc = k.length ? Math.round(n / k.length * 100) : 0; return `<div class="pr"><span>${esc(p.name)}</span><div class="bar"><i style="width:${pc}%"></i></div><span class="num r">${n}/${k.length} <span class="mut">(${pc}%)</span></span></div>`; }).join('')}</div></div>`)}
      ${card('Daily planned vs actual casting', chart(), '<div class="legend"><span><i></i>Planned</span><span><i class="act"></i>Actual</span></div>')}</div>
      <div class="two">${card('De-shuttering pending', strip.length ? `<div class="tw"><table class="cards"><thead><tr><th>Column</th><th>Set</th><th>Cast</th><th>Expected release</th><th>Status</th></tr></thead><tbody>${strip.map(c => { const f = facts(V.S.get(c.activeSetId)); return `<tr><td>${cl(c)}</td><td data-l="Set" class="nw">${esc(c.setCode)}</td><td data-l="Cast" class="nw">${ft(c.times.castDone)}</td><td data-l="Expected release" class="nw">${ft(f.expected)}</td><td>${f.overdue ? chip('Overdue ' + dur(f.overMs), 'r') : colChip(c)}</td></tr>`; }).join('')}</tbody></table></div>` : empty('No cast column is holding a set.'))}
      ${card('Idle shuttering sets', idle.length ? idle.map(idleRow).join('') : empty(`No set has been available for ${plural(cfg.idleDays, 'day')} or more.`))}</div>
      ${card('Size-wise shuttering inventory', sizeTable())}
      ${card('Individual set status', V.sets.length ? `<div class="pad"><div class="setgrid">${V.sets.map(x => { const c = V.C.get(x.columnId); return `<button type="button" class="setb" data-act="set" data-id="${x.id}"><b>${esc(x.code)}</b><span class="sm mut">${L.sizeOf(x)}${c ? ' · ' + esc(c.code) : ''}</span>${setChip(x)}</button>`; }).join('')}</div></div>` : empty('No sets yet.'))}`;
  },

  today() {
    const T = today(), exact = V.cols.filter(c => c.planCast === T), back = V.cols.filter(c => c.planCast && c.planCast < T && !L.isCast(c));
    const avail = V.sets.filter(s => s.status === 'Available'), on = V.sets.filter(s => s.columnId).map(s => ({ s, c: V.C.get(s.columnId), f: facts(s) }));
    const exp = on.filter(x => x.f.expected && !x.f.overdue && ymd(x.f.expected) === T).sort((a, b) => a.f.expected - b.f.expected), over = on.filter(x => x.f.overdue).sort((a, b) => a.f.expected - b.f.expected);
    const idle = V.sets.filter(s => facts(s).idle), fronts = V.cols.filter(c => !c.stage && !c.activeSetId && c.frontReady), R = engine();
    const li = (l, r) => `<div class="li"><div>${l}</div><div class="row">${r}</div></div>`;
    const colLi = c => li(`${cl(c)} <span class="mut">${esc(pn(c))} · ${L.sizeOf(c)}${c.setCode ? ' · <span class="nw">' + esc(c.setCode) + '</span>' : ''}${c.planCast < T ? ` · planned ${fdShort(c.planCast)}` : ''}</span>`, colChip(c) + nextBtn(c));
    const rel = x => li(`${sl(x.s)} <span class="mut">on ${esc(x.c.code)} · ${esc(pn(x.c))} · ${L.sizeOf(x.s)}</span>`, (x.f.overdue ? chip('Overdue ' + dur(x.f.overMs), 'r') : `<span class="mut">by ${ft(x.f.expected)}</span>`) + nextBtn(x.c));
    const cnt = n => `<b class="num">${n}</b>`;
    return head("Today's Action Plan", `${fd(T)} · ${esc(crumbs())}`, B('pdf', 'PDF of today’s casting', { v: 'daily' })) +
      card('Recommended next allocation', R.recs.length ? R.recs.slice(0, 5).map(recRow).join('') + (R.recs.length > 5 ? `<div class="li">${B('nav', `See all ${R.recs.length}`, { v: 'alloc', k: 's' })}</div>` : '') : empty('No recommendation. ' + (avail.length ? 'Available sets have no compatible ready front.' : 'No set is available now.')), cnt(R.recs.length)) +
      `<div class="two"><div>${card('Columns planned for casting today', exact.length ? exact.map(colLi).join('') : empty('No column is planned for today.'), cnt(exact.length))}
      ${back.length ? card('Not cast, planned earlier', back.map(colLi).join(''), cnt(back.length)) : ''}
      ${card('Column fronts waiting for shuttering', fronts.length ? fronts.map(c => li(`${cl(c)} <span class="mut">${esc(pn(c))} · ${L.sizeOf(c)} · cast ${fdShort(c.planCast)}</span>`, B('manual', 'Allocate', { k: 's', v: c.id }))).join('') : empty('No ready front is waiting.'), cnt(fronts.length))}</div>
      <div>${card('Sets overdue for de-shuttering', over.length ? over.map(rel).join('') : empty('Nothing is overdue.'), cnt(over.length))}
      ${card('Sets expected to be released today', (exp.length ? exp.map(rel).join('') : empty('No release is expected today.')) + '<p class="empty sm" style="border-top:1px solid #eaeef3">Forecast only. These sets are not counted as available until release is recorded.</p>', cnt(exp.length))}
      ${card('Available shuttering sets', avail.length ? avail.map(s => li(`${sl(s)} <span class="mut">${L.sizeOf(s)} · since ${ft(s.availableSince)}</span>`, B('manual', 'Allocate', { k: 's', id: s.id }))).join('') : empty('No set is available.'), cnt(avail.length))}
      ${card('Idle shuttering sets', idle.length ? idle.map(idleRow).join('') : empty('No idle set.'), cnt(idle.length))}</div></div>`;
  },

  track() {
    const f = F.trk, q = f.q.toLowerCase();
    const ok = { '': () => 1, pend: c => c.stage < 5, act: c => c.activeSetId, cast: L.isCast, strip: c => c.stage >= 5 && c.stage < 8, done: c => c.stage === 8, wait: c => !c.stage && !c.activeSetId, today: c => c.planCast === today() }[f.st];
    const k = V.cols.filter(c => ok(c) && (!f.pour || c.pourId === f.pour) && (!q || `${c.code} ${c.setCode || ''} ${c.grid} ${L.sizeOf(c)}`.toLowerCase().includes(q)));
    return head('Daily Column Tracker', `${k.length} of ${plural(V.cols.length, 'column')}`) + `<section class="card"><div class="filters"><input type="search" id="tq" data-f="trk.q" value="${esc(f.q)}" placeholder="Search column, set, grid" aria-label="Search"><select id="tp" data-f="trk.pour" aria-label="Pour">${opts([['', 'All pours'], ...V.pours.map(p => [p.id, p.name])], f.pour)}</select><select id="ts" data-f="trk.st" aria-label="Status">${opts([['', 'All statuses'], ['act', 'With a set now'], ['today', 'Planned for today'], ['pend', 'Pending casting'], ['wait', 'No set allocated'], ['cast', 'Cast'], ['strip', 'De-shuttering pending'], ['done', 'Completed']], f.st)}</select></div>
      ${k.length ? `<div class="tw"><table class="cards t3"><thead><tr><th>Column</th><th>Size</th><th>Set ID</th><th>Shuttering</th><th>Casting</th><th>De-shuttering</th><th>Planned cast</th><th>Next step</th></tr></thead><tbody>${k.map(c => { const s = V.S.get(c.activeSetId), late = delays(c).cast > 0 && !L.isCast(c); return `<tr><td>${cl(c)} <span class="mut sm">${esc(pn(c))}</span></td><td data-l="Size" class="nw">${L.sizeOf(c)}</td><td data-l="Set ID" class="nw">${c.setCode ? esc(c.setCode) : '–'}${s ? `<div class="sm mut">${esc(s.status)}</div>` : ''}</td><td data-l="Shuttering">${phChip(phase(c, 1, 2))}${c.stage === 3 ? '<div class="sm mut">Inspected</div>' : ''}</td><td data-l="Casting">${phChip(phase(c, 4, 5))}</td><td data-l="De-shuttering">${c.stage < 5 ? '–' : phChip(phase(c, 6, 7))}${c.stage === 7 ? '<div class="sm mut">Release pending</div>' : ''}</td><td data-l="Planned cast" class="nw">${fdShort(c.planCast)}${late ? ' ' + chip('Late', 'r') : ''}</td><td class="full"><div class="row">${nextBtn(c, true)}</div></td></tr>`; }).join('')}</tbody></table></div>` : empty(V.cols.length ? 'No column matches these filters.' : 'No columns yet. Add them in Column Master.')}</section>`;
  },

  alloc() {
    const R = engine(), wait = V.cols.filter(c => c.activeSetId && !c.stage), rej = V.allocs.filter(a => a.decision === 'Rejected' && a.active), hist = [...V.allocs].sort((a, b) => b.at - a.at);
    return head('Set Allocation', 'Recommendations use only sets that are released and available now', B('manual', 'Manual allocation')) +
      card('Recommendations', (R.recs.length ? R.recs.map(recRow).join('') : empty('No recommendation right now. Release a set, or mark a column front ready.')) + (rej.length ? `<div class="li"><div class="mut">${plural(rej.length, 'rejected pair')} left out of the recommendations.</div>${B('reopen', 'Consider them again', { k: 's' })}</div>` : ''), `<b>${R.recs.length}</b>`) +
      (R.none.length ? card('Available sets without a recommendation', R.none.map(n => `<div class="li"><div>${sl(n.set)} <span class="mut">${L.sizeOf(n.set)}</span><br>${esc(n.why)}</div></div>`).join('')) : '') +
      card('Allocated, shuttering not started', wait.length ? wait.map(c => `<div class="li"><div><b>${esc(c.setCode)}</b> → ${cl(c)} <span class="mut">${esc(pn(c))} · ${L.sizeOf(c)} · cast ${fdShort(c.planCast)}</span></div><div class="row">${B('reshuffle', 'Reshuffle', { id: c.id, k: 's' })}${B('cancel', 'Cancel allocation', { id: c.id, k: 's' })}${B('step', 'Shuttering Started', { id: c.id, k: 's p' })}</div></div>`).join('') : empty('None. A set can be reshuffled only before its shuttering starts.')) +
      card('Allocation history', hist.length ? `<div class="tw"><table class="cards"><thead><tr><th>Set</th><th>Column</th><th>Pour</th><th>Date</th><th>Type</th><th>Decision</th><th>By</th><th>Reason</th></tr></thead><tbody>${hist.slice(0, F.histAll ? 1e9 : 15).map(a => `<tr><td><b>${esc(a.setCode)}</b></td><td data-l="Column">${esc(a.colCode)}</td><td data-l="Pour">${esc(a.pour)}</td><td data-l="Date" class="nw">${ft(a.at)}</td><td data-l="Type">${esc(a.type)}</td><td data-l="Decision">${a.decision === 'Rejected' ? chip('Rejected', 'r') : chip(a.outcome === 'Active' ? 'Approved' : a.outcome, a.outcome === 'Active' ? 'b1' : a.outcome === 'Released' ? 'g' : '')}</td><td data-l="By">${esc(a.by)}</td><td data-l="Reason">${esc(a.reason || '–')}</td></tr>`).join('')}</tbody></table></div>${hist.length > 15 && !F.histAll ? `<div class="li">${B('histall', `Show all ${hist.length}`, { k: 's' })}</div>` : ''}` : empty('No allocation yet.'));
  },

  cols() {
    const f = F.col, k = colFilter();
    const nr = k.filter(c => !c.stage && !c.activeSetId && !c.frontReady);
    return head('Column Master', `${k.length} of ${plural(V.cols.length, 'column')}`, B('colimp', 'Import from Excel') + B('colexp', 'Export to Excel') + B('coledit', 'Add column', { k: 'p' })) + `<section class="card"><div class="filters"><input type="search" id="cq" data-f="col.q" value="${esc(f.q)}" placeholder="Search column, grid, size" aria-label="Search"><select id="cp" data-f="col.pour" aria-label="Pour">${opts([['', 'All pours'], ...V.pours.map(p => [p.id, p.name])], f.pour)}</select>${nr.length ? B('fronts', `Mark ${plural(nr.length, 'front')} ready`) : ''}</div>
      ${k.length ? `<div class="tw"><table class="cards"><thead><tr><th>Column</th><th>Pour</th><th>Size (mm)</th><th>Grid</th><th>Planned shuttering</th><th>Planned casting</th><th>Priority</th><th>Front</th><th>Status</th><th>Remarks</th><th></th></tr></thead><tbody>${k.map(c => `<tr><td>${cl(c)}</td><td data-l="Pour" class="nw">${esc(pn(c))}</td><td data-l="Size (mm)" class="nw">${L.sizeOf(c)}</td><td data-l="Grid">${esc(c.grid || '–')}</td><td data-l="Planned shuttering" class="nw">${fd(c.planShutter)}</td><td data-l="Planned casting" class="nw">${fd(c.planCast)}</td><td data-l="Priority">${c.priority === 'High' ? chip('High', 'a') : esc(c.priority)}</td><td data-l="Front">${c.stage || c.activeSetId ? 'Ready' : B('front', c.frontReady ? 'Ready' : 'Not ready', { id: c.id, v: c.frontReady ? '' : '1', k: 's' })}</td><td data-l="Status">${colChip(c)}</td><td data-l="Remarks">${esc(c.remarks || '–')}</td><td class="full"><div class="row" style="flex-wrap:nowrap">${B('coledit', 'Edit', { id: c.id, k: 's' })}${B('coldel', 'Delete', { id: c.id, k: 's d' })}</div></td></tr>`).join('')}</tbody></table></div>` : empty(V.cols.length ? 'No column matches.' : 'No columns yet. Add one, or import the whole list from Excel.')}</section>`;
  },

  sets() {
    const f = F.set, q = f.q.toLowerCase(), sp = { '@use': s => ['In Use', 'Allocated'].includes(s.status), '@strip': s => ['De-shuttering', 'Awaiting Release'].includes(s.status), '@idle': s => facts(s).idle, '@over': s => facts(s).overdue };
    const k = V.sets.filter(s => (!q || s.code.toLowerCase().includes(q)) && (!f.size || L.keyOf(s) === f.size) && (!f.st || (sp[f.st] ? sp[f.st](s) : s.status === f.st)));
    const sizes = [...new Set(V.sets.map(L.keyOf))].sort(natural).map(z => [z, L.keyLabel(z)]);
    return head('Shuttering Inventory', `${plural(V.sets.length, 'set')} deployed on this slab`, B('setedit', 'Add shuttering set', { k: 'p' })) + card('Size-wise summary', sizeTable()) +
      `<section class="card"><header><h2>Set register</h2><span class="mut">${k.length} shown</span></header><div class="filters" style="padding-top:0"><input type="search" id="sq" data-f="set.q" value="${esc(f.q)}" placeholder="Search Set ID" aria-label="Search by Set ID"><select id="sz" data-f="set.size" aria-label="Size">${opts([['', 'All sizes'], ...sizes], f.size)}</select><select id="ss" data-f="set.st" aria-label="Status">${opts([['', 'All statuses'], ['@use', 'In use or allocated'], ['@strip', 'De-shuttering or awaiting release'], ['@idle', 'Idle'], ['@over', 'Overdue'], ...L.SET_STATUSES], f.st)}</select></div>
      ${k.length ? `<div class="tw"><table class="cards"><thead><tr><th>Set ID</th><th>Size</th><th>Status</th><th>Current column</th><th>Approved for</th><th>Remarks</th><th></th></tr></thead><tbody>${k.map(s => { const c = V.C.get(s.columnId), x = facts(s); return `<tr><td>${sl(s)}</td><td data-l="Size" class="nw">${L.sizeOf(s)}</td><td data-l="Status">${setChip(s)} ${x.overdue ? chip('Overdue', 'r') : x.idle ? chip('Idle ' + dur(x.idleMs), 'a') : ''}</td><td data-l="Current column">${c ? `${cl(c)} <span class="mut sm">${esc(pn(c))}</span>` : '–'}</td><td data-l="Approved for">${(s.compat || []).map(z => L.keyLabel(z.size)).join(', ') || 'Own size only'}</td><td data-l="Remarks">${esc(s.remarks || '–')}</td><td class="full"><div class="row">${B('setedit', 'Edit', { id: s.id, k: 's' })}${s.columnId ? '' : B('setcond', s.status === 'Available' ? 'Repair / damaged' : 'Return to service', { id: s.id, k: 's' })}</div></td></tr>`; }).join('')}</tbody></table></div>` : empty(V.sets.length ? 'No set matches.' : 'No sets yet. Add your first set; you can add a whole series in one go.')}</section>`;
  },

  reps() {
    const f = F.rep, r = rep(f.id), meta = REPORTS.find(x => x[0] === f.id);
    return head('Reports', esc(crumbs()), B('xlsall', 'Export all to Excel')) + `<section class="card"><div class="filters"><select id="rid" data-f="rep.id" aria-label="Report">${opts(REPORTS.map(x => [x[0], x[1]]), f.id)}</select>${f.id === 'daily' ? `<input type="date" id="rd" data-f="rep.date" value="${f.date}" aria-label="Date">` : ''}${f.id === 'movement' ? `<select id="rs" data-f="rep.setId" aria-label="Set">${opts([['', 'All sets'], ...V.sets.map(s => [s.id, s.code])], f.setId)}</select>` : ''}${B('xls', 'Excel', { v: f.id })}${B('pdf', 'PDF', { v: f.id })}</div>
      <div class="pad" style="padding-top:0"><h2>${esc(r.title)}</h2><p class="mut">${esc(meta[2])}${r.note ? '. ' + esc(r.note) : ''}</p>${r.summary.length ? `<p style="margin-top:6px">${r.summary.map(([a, b]) => `<span class="nw" style="margin-right:18px">${esc(a)}: <b class="num">${esc(b)}</b></span>`).join(' ')}</p>` : ''}</div>
      ${r.sections.map(s => `${s.title ? `<h3 style="padding:10px 14px 6px">${esc(s.title)}</h3>` : ''}${s.rows.length ? `<div class="tw"><table><thead><tr>${s.cols.map(c => `<th class="${c.t === 'num' || c.t === 'pct' ? 'r' : ''}">${esc(c.h)}</th>`).join('')}</tr></thead><tbody>${s.rows.slice(0, 500).map(x => `<tr>${x.map((v, i) => { const t = s.cols[i].t; return `<td class="${t === 'num' || t === 'pct' ? 'r' : t ? 'nw' : ''}">${esc(show(v, t))}</td>`; }).join('')}</tr>`).join('')}</tbody></table></div>${s.rows.length > 500 ? empty('First 500 rows shown. The export has them all.') : ''}` : empty('No records.')}`).join('')}</section>`;
  },

  setup() {
    const t = F.setup, tab = (k, n) => `<button type="button" data-act="tab" data-v="${k}" class="${t === k ? 'on' : ''}">${n}</button>`;
    return head('Project Setup', '', B('newproj', 'Create project', { k: 'p' })) + `<div class="tabs">${tab('proj', 'Projects')}${tab('data', 'Backup and data')}${tab('cfg', 'Settings')}${tab('help', 'Install and help')}</div>` + SETUP[t]();
  },
};

const SETUP = {
  proj() {
    if (!D.projects.length) return noProject();
    const acts = (st, x, kid, label) => `<span class="row">${kid ? B('nodeadd', 'Add ' + label, { v: kid, id: x.id, k: 's' }) : ''}${B('nodeedit', 'Edit', { v: st, id: x.id, k: 's' })}${B('nodedel', 'Delete', { v: st, id: x.id, k: 's d' })}</span>`;
    return D.projects.map(p => `<section class="card tree"><div class="nrow" style="border:0"><b style="font-size:17px">${esc(p.name)} ${p.sample ? '<span class="sample">SAMPLE DATA</span>' : ''}</b>${acts('projects', p, 'buildings', 'building')}</div>${D.buildings.filter(b => b.projectId === p.id).sort(by(b => b.name)).map(b => `<div class="nrow l1"><b>${esc(b.name)}</b>${acts('buildings', b, 'floors', 'floor')}</div>${D.floors.filter(f => f.buildingId === b.id).sort(by(f => f.name)).map(f => `<div class="nrow l2"><b>${esc(f.name)}</b>${acts('floors', f, 'slabs', 'slab')}</div>${D.slabs.filter(s => s.floorId === f.id).sort(by(s => s.name)).map(s => { const ps = D.pours.filter(x => x.slabId === s.id).sort((a, b) => a.no - b.no); return `<div class="nrow l3"><b>${esc(s.name)} <span class="mut sm" style="font-weight:400">${plural(ps.length, 'pour')} · ${plural(D.columns.filter(c => c.slabId === s.id).length, 'column')} · completion ${fd(s.planDate)}</span></b><span class="row">${s.id === V.slab?.id ? chip('Open now', 'b1') : B('slab', 'Open', { id: s.id, k: 's' })}</span>${acts('slabs', s, 'pours', 'pour')}</div><div class="nrow l3" style="border:0;padding-top:0">${ps.map(x => B('pour', `${x.name} · priority ${x.priority}`, { id: x.id, k: 's' })).join('')}</div>`; }).join('')}`).join('')}`).join('')}</section>`).join('');
  },
  data() {
    const u = unsaved();
    return `<div class="note a"><span><b>Data is stored only on this device, in this browser.</b> Another phone or laptop will not show it. Clearing browser data or removing the app can erase it for good if you have no backup.</span></div>
    ${card('Backup', `<div class="pad prose"><p>Last backup: <b>${cfg.lastBackup ? ftFull(cfg.lastBackup) : 'never'}</b>. ${u.n ? plural(u.n, 'change') + ' in your projects since then.' : 'No unsaved changes in your own projects.'}</p><div class="row">${B('backup', 'Download backup (JSON)', { k: 'p' })}${B('restore', 'Restore backup (JSON)')}${V.slab ? B('xlsall', 'Export this slab to Excel') : ''}</div><p class="mut sm">Keep the backup file outside this device, for example in email or a shared drive. To move to another device, back up here and restore there. Restore replaces everything on that device; it does not merge.</p></div>`)}
    ${card('Sample data', `<div class="pad prose"><p>Puts the demonstration project back to its original records, with dates set around today. Your own projects are not touched.</p><div>${B('sample', 'RESET SAMPLE DATA')}</div></div>`)}
    ${card('Clear all data', `<div class="pad prose"><p>Deletes every project, column, set and history record on this device.</p><div>${B('clear', 'Clear all data', { k: 'd' })}</div></div>`)}`;
  },
  cfg: () => card('Settings', `<div class="pad prose"><form id="cfgf" class="prose" style="max-width:460px"><div class="err"></div>${fld('Engineer name on this device', inp('who', cfg.who), 'Filled in automatically on approvals. You can change it each time.')}${fld('De-shuttering allowance after casting (hours)', inp('stripHours', cfg.stripHours, 'type="number" min="1" max="720" inputmode="numeric"'), 'Used for expected release and overdue alerts. Set it from your approved specification. It never releases a set.')}${fld('Set is idle after (days available)', inp('idleDays', cfg.idleDays, 'type="number" min="1" max="60" inputmode="numeric"'))}${fld('Remind me to back up after (days)', inp('backupDays', cfg.backupDays, 'type="number" min="1" max="60" inputmode="numeric"'))}<div>${B('cfgsave', 'Save settings', { k: 'p' })}</div></form></div>`),
  help: () => `${card('Install on this device', `<div class="pad prose">${installEvt ? `<div>${B('install', 'Install app', { k: 'p' })}</div>` : ''}<h3>iPhone (Safari)</h3><ol><li>Open the hosted application in Safari.</li><li>Tap the Share icon.</li><li>Select Add to Home Screen.</li><li>Tap Add.</li><li>Open Column Set Tracker from the iPhone home screen.</li></ol><p><b>Install before entering real data.</b> On iPhone, Safari and the home screen app can keep separate storage. If you already entered data in Safari, back it up there and restore it in the home screen app.</p><h3>Windows (Chrome or Edge)</h3><p>Open the application and click the Install icon in the address bar, or use the browser menu and choose Install app.</p><h3>Android (Chrome)</h3><p>Open the menu and choose Install app or Add to Home screen.</p><p class="mut">Open the app once while online. After that it works without internet.</p></div>`)}
    ${card('How a column moves', `<div class="pad prose"><ol><li>Mark the column front ready in Column Master.</li><li>Approve a recommended set, or allocate one manually.</li><li>In the tracker, press the next step each time work moves on. Date and time are filled in for you.</li><li>After de-shuttering, an authorised engineer releases the set. Only then does it become available.</li><li>The app recommends the next column for that set.</li></ol><p>Pressed the wrong step? Open the column and use Undo last step. The correction stays in the history.</p></div>`)}
    ${card('How recommendations are scored', `<div class="pad prose"><p>Only sets already released take part, and only for columns on the same slab with the same size or an approved compatibility, and a ready front.</p><ul><li>Planned casting date: 50 points for today, 5 fewer for each later day, 5 more for each late day, up to 70.</li><li>Pour priority: 30 points for priority 1, 5 fewer for each lower priority.</li><li>Column priority: High 15, Normal 5, Low 0.</li></ul><p>The highest-scoring column is served first. An exact size match is used before an approved compatible set.</p></div>`)}`,
};

/* ---------- shared fragments ---------- */
const engine = () => L.recommend({ cols: V.cols, sets: V.sets, pours: V.pours, rejected: V.allocs.filter(a => a.decision === 'Rejected' && a.active) });
const rep = (id, o = F.rep) => report(id, V, o);
const colFilter = () => { const f = F.col, q = f.q.toLowerCase(); return V.cols.filter(c => (!f.pour || c.pourId === f.pour) && (!q || `${c.code} ${c.grid} ${L.sizeOf(c)}`.toLowerCase().includes(q))); };
const nextBtn = (c, full) => c.stage === 8 ? (full ? '<span class="mut">Completed</span>' : '') : !c.activeSetId ? B('manual', 'Allocate set', { v: c.id, k: 's' }) : B('step', L.STAGES[c.stage + 1].btn, { id: c.id, k: 's p' });
const idleRow = s => { const n = V.cols.filter(c => !c.stage && !c.activeSetId && L.fits(s, c)); return `<div class="li"><div>${sl(s)} <span class="mut">${L.sizeOf(s)} · ${plural(n.length, 'compatible column')} pending, ${n.filter(c => c.frontReady).length} ready</span></div>${chip('Idle ' + dur(facts(s).idleMs), 'a')}</div>`; };
const recRow = r => `<div class="rec"><div><div class="route">${esc(r.set.code)}<span>→</span>${esc(r.col.code)}<span>→</span>${esc(r.pour?.name)}</div><ul class="why">${r.why.map(w => `<li>${esc(w)}</li>`).join('')}</ul><p class="mut sm" style="margin-top:4px">Score ${r.score.total} = date ${r.score.date} + pour ${r.score.pour} + column ${r.score.col}</p></div><div class="row">${B('approve', 'Approve', { id: r.set.id, v: r.col.id, k: 'p' })}${B('reject', 'Reject', { id: r.set.id, v: r.col.id })}</div></div>`;
const sizeTable = () => { const z = bySize(V.cols, V.sets, cfg); return z.length ? `<div class="tw"><table><thead><tr><th>Size (mm)</th>${['Total', 'Available', 'Allocated', 'In use', 'De-shuttering', 'Repair / damaged', 'Idle', 'Overdue', 'Columns not yet cast'].map(h => `<th class="r">${h}</th>`).join('')}</tr></thead><tbody>${z.map(x => `<tr><td class="nw"><b>${x.label}</b></td>${[x.total, x.available, x.allocated, x.inUse, x.strip, x.out, x.idle, x.overdue, x.need].map(n => `<td class="r">${n || '<span class="mut">0</span>'}</td>`).join('')}</tr>`).join('')}</tbody></table></div>` : empty('No sets yet.'); };
function chart() {
  const T = today(), days = Array.from({ length: 12 }, (_, i) => addDays(T, i - 6)), n = days.map(d => [V.cols.filter(c => c.planCast === d).length, V.cols.filter(c => c.times.castDone && ymd(c.times.castDone) === d).length]), max = Math.max(1, ...n.flat());
  const bar = (v, c) => `<i class="${c}" style="height:${v / max * 86}%">${v ? `<em>${v}</em>` : ''}</i>`;
  return `<div class="pad"><div class="chart">${days.map((d, i) => `<button type="button" class="day${d === T ? ' now' : ''}" data-act="day" data-v="${d}" title="${fd(d)}: planned ${n[i][0]}, actual ${n[i][1]}" aria-label="${fd(d)}: planned ${n[i][0]}, actual ${n[i][1]}"><span class="bars">${bar(n[i][0], '')}${bar(n[i][1], 'act')}</span><small>${d === T ? `<span>Today</span><b class="ph">${d.slice(8)}</b>` : `${d.slice(8)}<span> ${fdShort(d).slice(3)}</span>`}</small></button>`).join('')}</div><p class="mut sm" style="margin-top:6px">Columns per day. Select a day for its report.</p></div>`;
}
const histList = (h, n = 60) => h.length ? `<ul class="hist">${[...h].reverse().slice(0, n).map(x => `<li><b>${esc(x.action)}</b> <span class="mut">${[x.colCode, x.setCode].filter(Boolean).map(esc).join(' · ')}</span><br><span class="mut sm">${ftFull(x.at)}${x.loggedAt - x.at > 12e4 ? ` (recorded ${ft(x.loggedAt)})` : ''}${x.by ? ' · ' + esc(x.by) : ''}</span>${x.remarks ? `<br>${esc(x.remarks)}` : ''}</li>`).join('')}</ul>` : '<p class="mut">No activity yet.</p>';

/* ---------- dialogs ---------- */
function colDlg(id) {
  const c = V.C.get(id); if (!c) return;
  const s = V.S.get(c.activeSetId);
  openDlg({ wide: true, title: esc(c.code), sub: `${esc(pn(c))} · ${L.sizeOf(c)} mm${c.grid ? ' · Grid ' + esc(c.grid) : ''}`, body: `<dl><dt>Column status</dt><dd>${colChip(c)}</dd><dt>Shuttering set</dt><dd>${s ? `<b>${esc(s.code)}</b> ${setChip(s)}` : c.setCode ? `${esc(c.setCode)} (released)` : 'Not allocated'}</dd><dt>Planned</dt><dd>Shuttering ${fd(c.planShutter)}, casting ${fd(c.planCast)}</dd>${c.remarks ? `<dt>Remarks</dt><dd>${esc(c.remarks)}</dd>` : ''}</dl>
    ${!c.activeSetId && !c.stage ? `<div class="row">${B('manual', 'Allocate set', { v: c.id, k: 'p' })}${B('front', c.frontReady ? 'Mark front not ready' : 'Mark front ready', { id: c.id, v: c.frontReady ? '' : '1' })}</div>` : ''}${c.activeSetId && !c.stage ? `<div class="row">${B('reshuffle', 'Reshuffle', { id: c.id })}${B('cancel', 'Cancel allocation', { id: c.id })}</div>` : ''}
    <ol class="steps">${L.STAGES.slice(1).map((g, i) => { const n = i + 1, done = c.stage >= n, nx = c.stage === n - 1 && c.activeSetId; return `<li class="${done ? 'done' : nx ? 'next' : 'todo'}"><span class="n">${done ? '✓' : n}</span><div>${g.btn}${done ? `<br><span class="mut sm">${ftFull(c.times[g.key])}</span>` : ''}</div>${nx ? B('step', 'Record', { id: c.id, k: 's p' }) : ''}</li>`; }).join('')}</ol>
    <div class="row">${B('remark', 'Add remark', { id: c.id })}${c.stage ? B('undo', 'Undo last step', { id: c.id }) : ''}</div><h3>History</h3>${histList(V.history.filter(h => h.colId === c.id))}` });
}
function setDlg(id) {
  const s = V.S.get(id); if (!s) return; const c = V.C.get(s.columnId), f = facts(s);
  openDlg({ wide: true, title: esc(s.code), sub: `${L.sizeOf(s)} mm`, body: `<dl><dt>Status</dt><dd>${setChip(s)} ${f.overdue ? chip('Overdue ' + dur(f.overMs), 'r') : f.idle ? chip('Idle ' + dur(f.idleMs), 'a') : ''}</dd><dt>Current column</dt><dd>${c ? `${esc(c.code)}, ${esc(pn(c))}` : '–'}</dd>${f.expected ? `<dt>Expected release</dt><dd>${ftFull(f.expected)} (forecast)</dd>` : ''}<dt>Approved for</dt><dd>${(s.compat || []).map(z => `${L.keyLabel(z.size)}, approved by ${esc(z.by)}${z.note ? ' (' + esc(z.note) + ')' : ''}`).join('<br>') || 'Own size only'}</dd>${s.remarks ? `<dt>Remarks</dt><dd>${esc(s.remarks)}</dd>` : ''}</dl><div class="row">${s.status === 'Available' ? B('manual', 'Allocate', { id: s.id, k: 'p' }) : ''}${c ? B('col', 'Open ' + c.code, { id: c.id }) : B('setcond', s.status === 'Available' ? 'Repair / damaged' : 'Return to service', { id: s.id })}${B('setedit', 'Edit', { id: s.id })}${c ? '' : B('setdel', 'Delete', { id: s.id, k: 'd' })}</div><h3>History</h3>${histList(V.history.filter(h => h.setId === s.id))}` });
}
function stepDlg(id) {
  const c = V.C.get(id), n = c.stage + 1, g = L.STAGES[n];
  openDlg({ title: g.btn, sub: `${esc(c.code)} · ${esc(pn(c))} · ${esc(c.setCode)}`, ok: 'Confirm', body: `${n === 3 && c.remarks ? `<p class="mut">${esc(c.remarks)}</p>` : ''}${n === 8 ? `<p>Confirm that ${esc(c.setCode)} is fully removed, cleaned and fit for its next use.</p>${fld('Condition of the set', sel('condition', [['Good', 'Good, available for reuse'], ['Under Repair', 'Needs repair'], ['Damaged', 'Damaged']]))}` : ''}${fld('Actual date and time', `<input type="datetime-local" name="at" value="${localInput(Date.now())}" max="${localInput(Date.now())}" data-orig="${localInput(Date.now())}">`)}${whoF(g.auth || 'Recorded by', !!g.auth)}${fld('Remarks (optional)', '<textarea name="remarks"></textarea>')}`,
    onOk: async (d, f) => {
      const at = d.at === $('[name=at]', f).dataset.orig ? undefined : new Date(d.at).getTime();
      const st = await L.advance({ colId: id, stage: n, at, who: d.who.trim(), remarks: d.remarks.trim(), condition: d.condition }); await remember(d.who);
      if (n !== 8 || st !== 'Available') return `${c.code}: ${g.btn}`;
      return () => { const R = engine(), r = R.recs.find(x => x.set.id === c.activeSetId), no = R.none.find(x => x.set.id === c.activeSetId); openDlg({ title: `${esc(c.setCode)} released from ${esc(c.code)}`, body: r ? `<h3>Recommended next column</h3>${recRow(r).replace('class="rec"', 'class="rec" style="border:0;padding:0"')}` : `<p>${esc(no?.why || 'No recommendation.')}</p>` }); };
    } });
}
function approveDlg(sid, cid) {
  const s = V.S.get(sid), c = V.C.get(cid);
  openDlg({ title: 'Approve allocation', sub: `${esc(s.code)} → ${esc(c.code)} → ${esc(pn(c))}`, ok: 'Approve and allocate', body: `<p>${esc(s.code)} (${L.sizeOf(s)}) will be allocated to ${esc(c.code)} (${L.sizeOf(c)}).</p>${whoF('Approved by')}${fld('Remarks (optional)', inp('reason'))}`, onOk: async d => { await L.allocate({ setId: sid, colId: cid, who: d.who, reason: d.reason.trim(), type: 'Recommended' }); await remember(d.who); return `${s.code} allocated to ${c.code}`; } });
}
function manualDlg(sid, cid) {
  const free = V.sets.filter(s => s.status === 'Available'), open = V.cols.filter(c => !c.stage && !c.activeSetId);
  if (!free.length) return openDlg({ title: 'No set is available', body: '<p>Release a set after de-shuttering, or return a repaired set to service.</p>' });
  const build = () => {
    const c = V.C.get(cid), S = c ? free.filter(s => L.fits(s, c)) : free, s = V.S.get(sid), O = s ? open.filter(c => L.fits(s, c)) : open;
    return `${fld('Column', sel('col', [['', 'Choose column'], ...O.map(c => [c.id, `${c.code} · ${L.sizeOf(c)} · ${pn(c)}${c.frontReady ? '' : ' · front not ready'}`])], cid))}${fld('Available set', sel('set', [['', 'Choose set'], ...S.map(s => [s.id, `${s.code} · ${L.sizeOf(s)}${c && L.fits(s, c) === 'approved' ? ' · approved compatible' : ''}`])], sid), 'Only sets approved for the column size are listed.')}${c && !S.length ? `<p class="err">No available set fits ${esc(c.code)} (${L.sizeOf(c)}).</p>` : ''}${s && !O.length ? `<p class="err">No pending column fits ${esc(s.code)}.</p>` : ''}${c && !c.frontReady ? '<label class="ck"><input type="checkbox" name="fr" value="1"><span>This front is not marked ready. I confirm it is ready for shuttering.</span></label>' : ''}`;
  };
  openDlg({ title: 'Manual allocation', ok: 'Allocate', body: `<div id="mf" style="display:grid;gap:13px">${build()}</div>${whoF('Approved by')}${fld('Reason (optional)', inp('reason'))}`, onOk: async d => {
    const c = V.C.get(d.col), s = V.S.get(d.set); if (!c || !s) throw new Error('Choose a column and a set.');
    if (!c.frontReady && !d.fr) throw new Error('Confirm that the column front is ready.');
    await L.allocate({ setId: s.id, colId: c.id, who: d.who, reason: d.reason.trim() }); await remember(d.who); return `${s.code} allocated to ${c.code}`;
  } });
  $('#mf').addEventListener('change', e => { if (e.target.name === 'col') cid = e.target.value; else if (e.target.name === 'set') sid = e.target.value; else return; $('#mf').innerHTML = build(); });
}
function reshuffleDlg(id) {
  const a = V.C.get(id), s = V.S.get(a.activeSetId);
  const t = V.cols.filter(c => c.id !== id && !c.stage && L.fits(s, c) && (!c.activeSetId || L.fits(V.S.get(c.activeSetId), a)));
  openDlg({ title: 'Reshuffle allocation', sub: `${esc(s.code)} is now on ${esc(a.code)}`, ok: t.length ? 'Approve reshuffle' : '', body: t.length ? `${fld(`Move ${esc(s.code)} to`, sel('to', t.map(c => [c.id, `${c.code} · ${L.sizeOf(c)} · ${pn(c)}${c.activeSetId ? ` · swap with ${c.setCode}` : c.frontReady ? '' : ' · front not ready'}`])))}<label class="ck"><input type="checkbox" name="fr" value="1"><span>The front of the new column is ready for shuttering.</span></label>${fld('Reason', inp('reason'))}${whoF('Approved by')}` : '<p>No other column that has not started fits this set.</p>', onOk: async d => { if (!V.C.get(d.to).frontReady && !d.fr) throw new Error('Confirm that the new column front is ready.'); await L.reshuffle({ fromId: id, toId: d.to, who: d.who, reason: d.reason }); await remember(d.who); return 'Allocation reshuffled'; } });
}
const reasonDlg = (title, sub, ok, label, fn) => openDlg({ title, sub, ok, body: `${fld(label, inp('reason'))}${whoF()}`, onOk: async d => { const m = await fn(d); await remember(d.who); return m; } });
function colForm(id) {
  const c = V.C.get(id) || { priority: 'Normal', pourId: F.col.pour };
  openDlg({ title: id ? `Edit ${esc(c.code)}` : 'Add column', sub: esc(crumbs()), ok: 'Save column', body: `<div class="g2">${fld('Column ID', inp('code', c.code, 'placeholder="C-41"'))}${fld('Pour', sel('pourId', V.pours.map(p => [p.id, p.name]), c.pourId))}</div><div class="g3">${fld('Width (mm)', inp('width', c.width, 'type="number" min="1" inputmode="numeric"'))}${fld('Depth (mm)', inp('depth', c.depth, 'type="number" min="1" inputmode="numeric"'))}${fld('Location / grid', inp('grid', c.grid, 'placeholder="B3"'))}</div><div class="g2">${fld('Planned shuttering start', inp('planShutter', c.planShutter, 'type="date"'))}${fld('Planned casting', inp('planCast', c.planCast, 'type="date"'))}</div>${fld('Priority', sel('priority', L.PRIORITIES, c.priority))}${c.stage || c.activeSetId ? '' : `<label class="ck"><input type="checkbox" name="frontReady" value="1"${c.frontReady ? ' checked' : ''}><span>Column front is ready for shuttering</span></label>`}${fld('Remarks', `<textarea name="remarks">${esc(c.remarks)}</textarea>`)}`,
    onOk: async d => { await L.saveColumn({ ...d, id, slabId: V.slab.id }); return 'Column saved'; } });
}
function setForm(id) {
  const s = V.S.get(id) || {}, sizes = [...new Set([...V.cols.map(L.keyOf), ...(s.compat || []).map(c => c.size)])].sort(natural), has = new Map((s.compat || []).map(c => [c.size, c]));
  const slabs = D.slabs.filter(x => { const f = D.floors.find(f => f.id === x.floorId); return D.buildings.find(b => b.id === f.buildingId).projectId === V.proj.id; }).map(x => { const f = D.floors.find(f => f.id === x.floorId); return [x.id, `${D.buildings.find(b => b.id === f.buildingId).name} › ${f.name} › ${x.name}`]; });
  const last = V.sets.at(-1)?.code.match(/^(.*?)(\d+)$/), sug = last ? last[1] + String(+last[2] + 1).padStart(last[2].length, '0') : 'CS-001';
  openDlg({ title: id ? `Edit ${esc(s.code)}` : 'Add shuttering set', ok: 'Save', body: `<div class="${id ? '' : 'g2'}">${fld(id ? 'Set ID' : 'First Set ID', inp('code', s.code || sug))}${id ? '' : fld('Number of sets', inp('qty', 1, 'type="number" min="1" max="200" inputmode="numeric"'))}</div><div class="g2">${fld('Width (mm)', inp('width', s.width, 'type="number" min="1" inputmode="numeric"'))}${fld('Depth (mm)', inp('depth', s.depth, 'type="number" min="1" inputmode="numeric"'))}</div>${fld('Deployed on slab', sel('slabId', slabs, s.slabId || V.slab.id), 'The set can serve every pour of this slab.')}
    <div class="f"><span>Approved compatibility</span><small>The set always fits its own size. Tick other column sizes only if approved.</small><div class="row" style="gap:10px 18px;margin-top:4px">${sizes.map(z => `<label class="ck"><input type="checkbox" name="cp" value="${z}"${has.has(z) ? ' checked' : ''}><span>${L.keyLabel(z)}</span></label>`).join('') || '<span class="mut">Add columns first to see their sizes.</span>'}</div></div><div class="g2">${fld('Compatibility approved by', inp('cby', s.compat?.[0]?.by || ''))}${fld('Approval note', inp('cnote', s.compat?.[0]?.note || ''))}</div>${fld('Remarks', inp('remarks', s.remarks))}`,
    onOk: async (d, f) => { const compat = [...f.querySelectorAll('[name=cp]:checked')].map(x => { const o = has.get(x.value); return o && o.by === d.cby.trim() ? { ...o, note: d.cnote.trim() } : { size: x.value, by: d.cby.trim(), note: d.cnote.trim() }; }); const n = await L.saveSet({ ...d, id, projectId: V.proj.id, compat }); return id ? 'Set saved' : plural(n, 'set') + ' added'; } });
}
function newProject() {
  openDlg({ title: 'Create project', ok: 'Create project', body: `${fld('Project name', inp('project', '', 'placeholder="Hospital Project"'))}<div class="g3">${fld('Building / Tower', inp('building', '', 'placeholder="Tower A"'))}${fld('Floor', inp('floor', '', 'placeholder="Floor 05"'))}${fld('Slab number', inp('slab', '', 'placeholder="Slab 05"'))}</div><div class="g2">${fld('Total number of pours', inp('totalPours', 5, 'type="number" min="1" max="60" inputmode="numeric"'))}${fld('Planned slab completion', inp('planDate', '', 'type="date"'))}</div>`,
    onOk: async d => { const id = await L.createProject(d); await saveMeta({ slabId: id, seeded: true }); view = 'cols'; resetF(); return 'Project created. Now add its columns.'; } });
}
const NODE = { projects: 'project', buildings: 'building / tower', floors: 'floor', slabs: 'slab', pours: 'pour' };
function nodeForm(store, id, parent) {
  const x = D[store].find(n => n.id === id) || {}, pk = { buildings: 'projectId', floors: 'buildingId', slabs: 'floorId' }[store];
  openDlg({ title: `${id ? 'Edit' : 'Add'} ${NODE[store]}`, ok: 'Save', body: `${fld('Name', inp('name', x.name))}${store === 'slabs' ? `<div class="g2">${fld('Total number of pours', inp('totalPours', id ? D.pours.filter(p => p.slabId === id).length : 5, 'type="number" min="1" max="60" inputmode="numeric"'))}${fld('Planned slab completion', inp('planDate', x.planDate, 'type="date"'))}</div>` : ''}`, onOk: async d => { await L.saveNode(store, { ...x, ...d, ...(id ? {} : { [pk]: parent }) }); return 'Saved'; } });
}
const pourDlg = id => { const p = D.pours.find(x => x.id === id); openDlg({ title: `Edit ${esc(p.name)}`, ok: 'Save', extra: B('pourdel', 'Delete pour', { id, k: 'd' }), body: `<div class="g2">${fld('Name', inp('name', p.name))}${fld('Priority', inp('priority', p.priority, 'type="number" min="1" max="60" inputmode="numeric"'), '1 is the most urgent.')}</div>`, onOk: async d => { const n = +d.priority; if (!Number.isInteger(n) || n < 1) throw new Error('Priority must be 1 or more.'); await L.saveNode('pours', { ...p, name: d.name, priority: n }); return 'Pour saved'; } }); };
function nodeDel(store, id) {
  const x = D[store].find(n => n.id === id), down = (st, ids) => st === 'slabs' ? ids : down({ projects: 'buildings', buildings: 'floors', floors: 'slabs' }[st], D[{ projects: 'buildings', buildings: 'floors', floors: 'slabs' }[st]].filter(k => ids.includes(k[{ projects: 'projectId', buildings: 'buildingId', floors: 'floorId' }[st]])).map(k => k.id));
  const sl = new Set(down(store, [id])), n = s => D[s].filter(r => sl.has(r.slabId)).length;
  confirmDlg(`Delete ${esc(x.name)}?`, `This permanently deletes ${plural(sl.size, 'slab')}, ${plural(n('columns'), 'column')}, ${plural(n('sets'), 'shuttering set')} and their history. It cannot be undone. Take a backup first if in doubt.`, 'Delete', async () => { await L.deleteNode(store, id); return 'Deleted'; }, true, x.name);
}

/* ---------- Excel import of columns ---------- */
const IMP = [['Column ID', 12], ['Building', 13], ['Floor', 12], ['Slab', 12], ['Pour', 10], ['Width (mm)', 12, 'num'], ['Depth (mm)', 12, 'num'], ['Grid', 10], ['Planned shuttering start', 16, 'date'], ['Planned casting', 16, 'date'], ['Priority', 11], ['Front ready', 11], ['Remarks', 28]].map(([h, w, t]) => ({ h, w, t }));
const colRows = k => k.map(c => [c.code, V.bld.name, V.floor.name, V.slab.name, pn(c), c.width, c.depth, c.grid, c.planShutter, c.planCast, c.priority, c.frontReady ? 'Yes' : 'No', c.remarks]);
function importDlg() {
  openDlg({ title: 'Import columns from Excel', sub: esc(crumbs()), ok: 'Check file', body: `<p>Use the template so the headings match. Building, Floor and Slab may be left blank; the open slab is used. Dates can be Excel dates or DD-MM-YYYY.</p><div>${B('imptpl', 'Download template')}</div>${fld('Excel file (.xlsx)', '<input type="file" name="file" accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet">')}`,
    onOk: async d => { if (!d.file?.size) throw new Error('Choose an Excel file.'); const r = checkImport(readXlsx(await d.file.arrayBuffer())); return () => impPreview(r); } });
}
function checkImport(rows) {
  const norm = s => String(s ?? '').toLowerCase().replace(/\(.*?\)|[^a-z]/g, ''), al = { code: ['columnid', 'column', 'columnno', 'id'], bld: ['building', 'tower', 'buildingtower'], floor: ['floor'], slab: ['slab', 'slabnumber', 'slabno'], pour: ['pour', 'pournumber', 'pourno'], width: ['width', 'columnwidth'], depth: ['depth', 'columndepth'], grid: ['grid', 'location', 'locationgrid', 'columnlocationgrid', 'columnlocation'], planShutter: ['plannedshutteringstart', 'plannedshutteringstartdate', 'plannedshuttering'], planCast: ['plannedcasting', 'plannedcastingdate'], priority: ['priority'], front: ['frontready'], remarks: ['remarks', 'remark'] };
  const hi = rows.findIndex(r => r.some(c => al.code.includes(norm(c))) && r.some(c => al.width.includes(norm(c)))); if (hi < 0) throw new Error('Headings not found. The first sheet needs at least Column ID, Pour, Width and Depth.');
  const ix = {}; rows[hi].forEach((h, i) => { for (const k in al) if (ix[k] == null && al[k].includes(norm(h))) ix[k] = i; });
  for (const k of ['pour', 'depth']) if (ix[k] == null) throw new Error(`The "${k}" heading is missing.`);
  const good = [], bad = [], seen = new Set(), eq = (a, b) => String(a).trim().toLowerCase() === String(b).trim().toLowerCase();
  const places = D.slabs.map(s => { const f = D.floors.find(x => x.id === s.floorId), b = D.buildings.find(x => x.id === f.buildingId); return { s, f, b }; }).filter(p => p.b.projectId === V.proj.id);
  rows.slice(hi + 1).forEach((r, i) => {
    if (!r.some(v => v != null && String(v).trim() !== '')) return;
    const g = k => ix[k] == null || r[ix[k]] == null ? '' : typeof r[ix[k]] === 'string' ? r[ix[k]].trim() : r[ix[k]], er = [], code = String(g('code'));
    if (!code) er.push('Column ID is blank');
    let pl = { s: V.slab, f: V.floor, b: V.bld };
    if (g('bld') !== '' || g('floor') !== '' || g('slab') !== '') { const m = places.filter(p => (g('bld') === '' || eq(p.b.name, g('bld'))) && (g('floor') === '' || eq(p.f.name, g('floor'))) && (g('slab') === '' || eq(p.s.name, g('slab')))); pl = m.find(p => p.s.id === V.slab.id) || (m.length === 1 ? m[0] : null); if (!pl) er.push('Building / floor / slab not found in this project'); }
    const pt = String(g('pour')), pour = pl && D.pours.find(p => p.slabId === pl.s.id && (eq(p.name, pt) || String(p.no) === pt.replace(/^\D+/, ''))); if (pl && !pour) er.push(`Pour "${pt}" not found`);
    const w = +g('width'), h = +g('depth'); if (!(w > 0 && h > 0)) er.push('Width or depth is not a number');
    const ps = toDate(g('planShutter'), rows.offset), pc = toDate(g('planCast'), rows.offset); if (ps === null || pc === null) er.push('Date not readable'); else if (ps && pc && ps > pc) er.push('Shuttering start is after casting');
    const prv = g('priority'), pr = prv === '' ? 'Normal' : L.PRIORITIES.find(p => eq(p, prv)); if (!pr) er.push('Priority must be High, Normal or Low');
    const key = (pl?.s.id || '') + code.toLowerCase(); if (code && seen.has(key)) er.push('Column ID repeated in the file'); seen.add(key);
    if (er.length) bad.push([hi + i + 2, code, er.join('; ')]);
    else good.push({ code, slabId: pl.s.id, pourId: pour.id, width: w, depth: h, grid: String(g('grid')), planShutter: ps, planCast: pc, priority: pr, frontReady: /^(y|yes|1|true|ready)$/i.test(String(g('front'))), remarks: String(g('remarks')) });
  });
  if (!good.length && !bad.length) throw new Error('No column rows found under the headings.');
  const ex = good.filter(r => D.columns.some(c => c.slabId === r.slabId && c.code.toLowerCase() === r.code.toLowerCase()));
  return { good, bad, ex };
}
function impPreview({ good, bad, ex }) {
  const n = good.length - ex.length;
  openDlg({ title: 'Check before importing', ok: good.length ? 'Import' : '', body: `<p><b>${n}</b> new, <b>${ex.length}</b> already in the register, <b>${bad.length}</b> with errors.</p>${ex.length ? '<label class="ck"><input type="checkbox" name="upd" value="1"><span>Update the existing columns with the values in this file. Otherwise they are left as they are.</span></label>' : ''}${bad.length ? `<div class="tw"><table><thead><tr><th>Row</th><th>Column</th><th>Problem (row will be skipped)</th></tr></thead><tbody>${bad.slice(0, 60).map(b => `<tr><td>${b[0]}</td><td>${esc(b[1])}</td><td>${esc(b[2])}</td></tr>`).join('')}</tbody></table></div>` : ''}`,
    onOk: async d => { const k = d.upd ? good : good.filter(r => !ex.includes(r)); if (!k.length) throw new Error('Nothing to import. Tick the box to update existing columns.'); const r = await L.importColumns(k, V.slab.id); return `${r.added} added, ${r.updated} updated`; } });
}

/* ---------- backup ---------- */
async function backup() {
  const all = await db.loadAll(), data = Object.fromEntries(db.DATA_STORES.map(s => [s, all[s]])), { who, stripHours, idleDays, backupDays, slabId } = cfg;
  const ok = await saveFile(new Blob([JSON.stringify({ app: 'column-set-tracker', schema: 1, savedAt: new Date().toISOString(), settings: { who, stripHours, idleDays, backupDays, slabId }, data })], { type: 'application/json' }), fname('column-set-tracker-backup', 'json'));
  if (ok) { await saveMeta({ lastBackup: Date.now(), snooze: 0 }); await refresh(); toast('Backup file created. Keep a copy outside this device.'); }
}
function restore() {
  openDlg({ title: 'Restore backup', ok: 'Check file', body: fld('Backup file (.json)', '<input type="file" name="file" accept=".json,application/json">'), onOk: async d => {
    if (!d.file?.size) throw new Error('Choose a backup file.');
    let j; try { j = JSON.parse(await d.file.text()); } catch { throw new Error('This file is not readable JSON.'); }
    if (j?.app !== 'column-set-tracker' || j.schema !== 1 || !db.DATA_STORES.every(s => Array.isArray(j.data?.[s]) && j.data[s].every(r => r && typeof r.id === 'string'))) throw new Error('This is not a Column Set Tracker backup.');
    const bad = L.integrity(j.data); if (bad.length) throw new Error('The backup has inconsistent records and was not restored: ' + bad.slice(0, 3).join('; '));
    return () => confirmDlg('Replace all data on this device?', `Backup of ${esc(ftFull(new Date(j.savedAt).getTime()))}: ${plural(j.data.projects.length, 'project')}, ${plural(j.data.columns.length, 'column')}, ${plural(j.data.sets.length, 'set')}. Everything now on this device will be replaced.`, 'Restore', async () => {
      await db.commit(async t => { for (const s of db.DATA_STORES) { await t.clear(s); for (const r of j.data[s]) await t.put(s, r); } const st = j.settings || {}, n = (v, k) => +v > 0 ? +v : L.DEFAULTS[k]; await t.put('meta', { id: 'settings', seeded: true, who: String(st.who || ''), slabId: st.slabId, stripHours: n(st.stripHours, 'stripHours'), idleDays: n(st.idleDays, 'idleDays'), backupDays: n(st.backupDays, 'backupDays'), lastBackup: new Date(j.savedAt).getTime() }); });
      resetF(); return 'Backup restored';
    });
  } });
}
const resetF = () => { Object.assign(F.trk, { q: '', pour: '', st: '' }); Object.assign(F.col, { q: '', pour: '' }); Object.assign(F.set, { q: '', size: '', st: '' }); F.rep.setId = ''; F.histAll = false; };

/* ---------- events ---------- */
const ACT = {
  nav: b => { closeDlg(); if (b.dataset.v !== view) resetF(); go(b.dataset.v); },
  more: () => openDlg({ title: 'More', body: NAV.filter(n => n[4]).map(n => B('nav', n[1], { v: n[0] })).join('') }),
  tile: b => { resetF(); (b.dataset.v === 'sets' ? F.set : F.trk).st = b.dataset.id; go(b.dataset.v); },
  day: b => { F.rep.id = 'daily'; F.rep.date = b.dataset.v; go('reps'); }, tab: b => { F.setup = b.dataset.v; render(); }, close: closeDlg,
  col: b => colDlg(b.dataset.id), set: b => setDlg(b.dataset.id), step: b => stepDlg(b.dataset.id), histall: () => { F.histAll = true; render(); },
  approve: b => approveDlg(b.dataset.id, b.dataset.v), manual: b => manualDlg(b.dataset.id || '', b.dataset.v || ''), reshuffle: b => reshuffleDlg(b.dataset.id),
  reject: b => { const s = V.S.get(b.dataset.id), c = V.C.get(b.dataset.v); reasonDlg('Reject recommendation', `${esc(s.code)} → ${esc(c.code)}`, 'Reject', 'Reason', async d => { await L.rejectRec({ setId: s.id, colId: c.id, ...d }); return 'Rejected. The next best column is now considered.'; }); },
  reopen: async () => { await L.clearRejections(V.slab.id); await refresh(); },
  cancel: b => { const c = V.C.get(b.dataset.id); reasonDlg('Cancel allocation', `${esc(c.setCode)} on ${esc(c.code)}`, 'Cancel allocation', 'Reason', async d => { await L.cancelAllocation({ colId: c.id, ...d }); return `${c.setCode} is available again`; }); },
  undo: b => { const c = V.C.get(b.dataset.id); reasonDlg('Undo last step', `${esc(c.code)}: ${L.STAGES[c.stage].btn}`, 'Undo step', 'Reason for correction', async d => { await L.undoStep({ colId: c.id, ...d }); return 'Step undone and logged'; }); },
  remark: b => { const c = V.C.get(b.dataset.id); openDlg({ title: 'Add remark', sub: esc(c.code), ok: 'Save remark', body: fld('Remark', '<textarea name="remarks"></textarea>') + whoF('Your name', false), onOk: async d => { await L.addRemark({ colId: c.id, ...d }); await remember(d.who); return 'Remark saved'; } }); },
  front: async b => { await L.setFront([b.dataset.id], !!b.dataset.v); await refresh(); if (dlg.open) colDlg(b.dataset.id); },
  fronts: () => { const k = colFilter().filter(c => !c.stage && !c.activeSetId && !c.frontReady); confirmDlg(`Mark ${plural(k.length, 'front')} ready?`, `These columns will be considered for allocation: ${esc(k.slice(0, 20).map(c => c.code).join(', '))}${k.length > 20 ? ' and more' : ''}.`, 'Mark ready', async () => { await L.setFront(k.map(c => c.id), true); return 'Fronts marked ready'; }, false); },
  coledit: b => colForm(b.dataset.id), coldel: b => { const c = V.C.get(b.dataset.id); confirmDlg(`Delete ${esc(c.code)}?`, L.isCast(c) ? 'This column is already cast. Deleting it changes the casting count and progress reports. It cannot be undone.' : 'The column will be removed from the register. It cannot be undone.', 'Delete column', async () => { await L.deleteColumn(c.id); return 'Column deleted'; }); },
  colimp: importDlg, colexp: async () => { await saveFile(writeXlsx([{ name: 'Columns', sections: [{ cols: IMP, rows: colRows(V.cols) }] }]), fname('Column-Master', 'xlsx')); },
  imptpl: async () => { const T = today(), p = V.pours[0].name; await saveFile(writeXlsx([{ name: 'Columns', sections: [{ cols: IMP, rows: [] }] }, { name: 'Example', sections: [{ cols: IMP, rows: [['C-01', V.bld.name, V.floor.name, V.slab.name, p, 300, 600, 'A1', T, addDays(T, 2), 'Normal', 'Yes', ''], ['C-02', '', '', '', p, 450, 900, 'A2', T, addDays(T, 2), 'High', 'No', 'Corner column']] }] }]), 'Column-Import-Template.xlsx'); },
  setedit: b => setForm(b.dataset.id), setdel: b => { const s = V.S.get(b.dataset.id); confirmDlg(`Delete ${esc(s.code)}?`, 'The set is removed from inventory. Its past movements stay in the register.', 'Delete set', async () => { await L.deleteSet(s.id); return 'Set deleted'; }); },
  setcond: b => { const s = V.S.get(b.dataset.id); openDlg({ title: `Change condition of ${esc(s.code)}`, sub: `Now: ${s.status}`, ok: 'Save', body: `${fld('New status', sel('status', ['Under Repair', 'Damaged', ['Available', 'Available, inspected and fit for use']].filter(o => (o[1].length > 1 && Array.isArray(o) ? o[0] : o) !== s.status)))}${whoF('Authorised by')}${fld('Remarks', inp('remarks'))}`, onOk: async d => { await L.setCondition({ setId: s.id, ...d }); await remember(d.who); return `${s.code} updated`; } }); },
  xls: async b => { const r = rep(b.dataset.v); await saveFile(toExcel([r], repHead()), fname(r.title, 'xlsx')); }, xlsall: async () => { await saveFile(toExcel(REPORTS.map(r => rep(r[0], { date: today() })), repHead()), fname(`${V.slab.name}-all-reports`, 'xlsx')); },
  pdf: async b => { toast('Preparing PDF…'); const r = view === 'today' ? rep('daily', { date: today() }) : rep(b.dataset.v); await saveFile(await toPdf(r, repHead()), fname(r.title, 'pdf')); toast('PDF ready'); },
  newproj: newProject, nodeadd: b => b.dataset.v === 'pours' ? nodeForm('slabs', b.dataset.id) : nodeForm(b.dataset.v, '', b.dataset.id), nodeedit: b => nodeForm(b.dataset.v, b.dataset.id), nodedel: b => nodeDel(b.dataset.v, b.dataset.id), pour: b => pourDlg(b.dataset.id),
  pourdel: b => { const p = D.pours.find(x => x.id === b.dataset.id); confirmDlg(`Delete ${esc(p.name)}?`, 'Only a pour without columns can be deleted.', 'Delete pour', async () => { await L.deletePour(p.id); return 'Pour deleted'; }); },
  slab: async b => { await saveMeta({ slabId: b.dataset.id }); resetF(); await refresh(false); }, backup, restore,
  snooze: async () => { await saveMeta({ snooze: Date.now() + 864e5 }); await refresh(); },
  sample: () => { const run = async () => { await resetSample(); resetF(); view = 'dash'; return 'Sample data loaded'; }; D.projects.some(p => p.sample) ? confirmDlg('Reset sample data?', 'Changes you made in the sample project will be lost. Your own projects are not touched.', 'Reset sample data', run) : confirmDlg('Load sample data?', 'Adds the demonstration project. Your own projects are not touched.', 'Load', run, false); },
  clear: () => confirmDlg('Clear all data?', 'Every project, column, set and history record on this device will be deleted. This cannot be undone. Download a backup first if you may need them.', 'Clear all data', async () => { await db.commit(async t => { for (const s of db.STORES) await t.clear(s); await t.put('meta', { id: 'settings', seeded: true }); }); resetF(); view = 'dash'; return 'All data cleared'; }, true, 'CLEAR'),
  cfgsave: async () => { const f = $('#cfgf'), d = Object.fromEntries(new FormData(f)), n = k => { const v = +d[k]; if (!(v >= 1 && v <= 720)) throw new Error('Enter whole numbers of 1 or more.'); return Math.round(v); }; try { const m = { who: d.who.trim(), stripHours: n('stripHours'), idleDays: n('idleDays'), backupDays: n('backupDays') }; await saveMeta(m); await refresh(); toast('Settings saved'); } catch (e) { $('.err', f).textContent = e.message; } },
  install: async () => { const e = installEvt; installEvt = null; await e.prompt(); render(); }, swgo: () => swWaiting?.postMessage('update'),
};
let busy = false;
document.addEventListener('click', async e => {
  const b = e.target.closest('[data-act]'); if (!b || b.disabled || busy) return;
  busy = true;
  try { await ACT[b.dataset.act](b); } catch (x) { console.warn(x); const er = dlg.open && $('.err', dlg); if (er) er.textContent = x.message; else toast(x.message); } finally { busy = false; }
});
const onF = e => { const k = e.target.dataset.f; if (!k) return; const [a, b] = k.split('.'); if (F[a][b] === e.target.value) return; if (e.target.type === 'date' && !e.target.value) return; F[a][b] = e.target.value; render(); };
app.addEventListener('input', onF);
app.addEventListener('change', async e => { if (e.target.id === 'slabsel') { await saveMeta({ slabId: e.target.value }); resetF(); await refresh(false); } else onF(e); });
app.addEventListener('submit', e => { e.preventDefault(); ACT.cfgsave(); });

/* ---------- start ---------- */
addEventListener('beforeinstallprompt', e => { e.preventDefault(); installEvt = e; if (D && view === 'setup' && !dlg.open) render(); });
let wide = innerWidth > 760; addEventListener('resize', () => { if ((innerWidth > 760) !== wide) { wide = !wide; if (D) render(); } });
const typing = () => dlg.open || /INPUT|SELECT|TEXTAREA/.test(document.activeElement?.tagName);
setInterval(() => { if (D && !typing() && !document.hidden) render(); }, 6e4);
document.addEventListener('visibilitychange', () => { if (!document.hidden && D && !typing()) refresh(false); });

async function start() {
  try {
    await db.open(); await load();
    if (!cfg.seeded) { await resetSample(); await load(); }
    render();
    navigator.storage?.persist?.().catch(() => {});
  } catch (e) {
    console.error(e);
    app.innerHTML = `<div class="boot"><h1>Local storage is not available</h1><p>${esc(e.message)}</p><p>Turn off private browsing, or allow site data for this address, then reload.</p></div>`; return;
  }
  if ('serviceWorker' in navigator && !window.CST_HOST) {
    let had = !!navigator.serviceWorker.controller;
    navigator.serviceWorker.addEventListener('controllerchange', () => { if (had) location.reload(); had = true; });
    try {
      const r = await navigator.serviceWorker.register('sw.js');
      const w = () => { if (r.waiting && navigator.serviceWorker.controller) { swWaiting = r.waiting; if (!typing()) render(); } };
      w(); r.addEventListener('updatefound', () => r.installing?.addEventListener('statechange', w));
    } catch (e) { console.warn('Offline mode not available here', e); }
  }
}
start();
