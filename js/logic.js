// Business rules. No screen code in this file.
import { commit, uid } from './db.js';
import { HOUR, DAY, today, dayDiff, fd, ftFull, plural, natural } from './util.js';

export const STAGES = [null,
  { key: 'shutterStart', btn: 'Shuttering Started', col: 'Shuttering in progress', set: 'In Use' },
  { key: 'shutterDone', btn: 'Shuttering Completed', col: 'Shuttering completed', set: 'In Use' },
  { key: 'inspected', btn: 'Inspection Approved', col: 'Inspection approved', set: 'In Use', auth: 'Approved by' },
  { key: 'castStart', btn: 'Casting Started', col: 'Casting in progress', set: 'In Use' },
  { key: 'castDone', btn: 'Casting Completed', col: 'Cast', set: 'In Use' },
  { key: 'stripStart', btn: 'De-shuttering Started', col: 'Cast, de-shuttering', set: 'De-shuttering' },
  { key: 'stripDone', btn: 'De-shuttering Completed', col: 'Cast, de-shuttered', set: 'Awaiting Release' },
  { key: 'released', btn: 'Set Released for Reuse', col: 'Completed', set: 'Available', auth: 'Released by' },
];
export const SET_STATUSES = ['Available', 'Allocated', 'In Use', 'De-shuttering', 'Awaiting Release', 'Under Repair', 'Damaged'];
export const PRIORITIES = ['High', 'Normal', 'Low'];
export const DEFAULTS = { stripHours: 24, idleDays: 2, backupDays: 7 };

export const sizeOf = o => `${o.width}×${o.depth}`;
// 300×600 and 600×300 are the same box turned round, so they share one key.
export const sizeKey = (w, d) => { w = +w; d = +d; return w <= d ? `${w}x${d}` : `${d}x${w}`; };
export const keyOf = o => sizeKey(o.width, o.depth);
export const keyLabel = k => k.replace('x', '×');
export const fits = (set, col) => keyOf(set) === keyOf(col) ? 'exact' : (set.compat || []).some(c => c.size === keyOf(col)) ? 'approved' : null;
export const isCast = c => c.stage >= 5;
export const colStatus = c => c.stage ? STAGES[c.stage].col : c.activeSetId ? 'Set allocated' : c.frontReady ? 'Waiting for set' : 'Front not ready';

/* ---------- derived facts ---------- */
export function setFacts(s, col, cfg, now = Date.now()) {
  const f = { idle: false, overdue: false, expected: null };
  if (s.status === 'Available' && s.availableSince) {
    f.idleMs = now - s.availableSince;
    f.idle = f.idleMs >= cfg.idleDays * DAY;
  }
  if (col && col.stage >= 5 && col.stage < 8) {
    f.expected = col.times.castDone + cfg.stripHours * HOUR;
    f.overdue = now > f.expected;
    f.overMs = now - f.expected;
  }
  return f;
}

export function stats(cols, sets, cfg, now = Date.now()) {
  const byId = new Map(cols.map(c => [c.id, c]));
  const n = f => sets.filter(f).length, st = (...a) => n(s => a.includes(s.status));
  const cast = cols.filter(isCast).length;
  const facts = sets.map(s => setFacts(s, byId.get(s.columnId), cfg, now));
  return {
    total: cols.length, cast, pending: cols.length - cast,
    pct: cols.length ? Math.round(cast / cols.length * 1000) / 10 : 0,
    sets: sets.length, inUse: st('In Use', 'Allocated'), allocated: st('Allocated'), available: st('Available'),
    strip: st('De-shuttering', 'Awaiting Release'), out: st('Under Repair', 'Damaged'),
    idle: facts.filter(f => f.idle).length, overdue: facts.filter(f => f.overdue).length,
  };
}

/* ---------- recommendation engine ----------
   Only sets whose recorded status is Available take part. Forecast releases never do. */
export function scoreColumn(col, pour, now = today()) {
  const days = col.planCast ? dayDiff(col.planCast, now) : null;
  const date = days == null ? 0 : Math.max(0, Math.min(70, 50 - 5 * days));
  const pr = Math.max(0, 30 - 5 * ((pour?.priority || 1) - 1));
  const cp = { High: 15, Normal: 5, Low: 0 }[col.priority] ?? 5;
  return { days, date, pour: pr, col: cp, total: date + pr + cp };
}

export function recommend({ cols, sets, pours, rejected = [] }) {
  const P = new Map(pours.map(p => [p.id, p]));
  const no = new Set(rejected.map(r => r.setId + '|' + r.colId));
  const free = sets.filter(s => s.status === 'Available' && !s.columnId).sort((a, b) => (a.availableSince || 0) - (b.availableSince || 0) || natural(a.code, b.code));
  const open = cols.filter(c => c.stage === 0 && !c.activeSetId);
  const ready = open.filter(c => c.frontReady).map(c => ({ c, s: scoreColumn(c, P.get(c.pourId)) }))
    .sort((a, b) => b.s.total - a.s.total || natural(a.c.planCast || '9', b.c.planCast || '9') || natural(a.c.code, b.c.code));
  const ok = (s, c) => fits(s, c) && !no.has(s.id + '|' + c.id);
  // Columns are served strictly in score order; a set already matched may be moved
  // to another ready column if that lets one more column be served.
  const take = new Map();
  const assign = (item, seen) => {
    const opts = free.filter(s => ok(s, item.c) && !seen.has(s.id)).sort((a, b) => (fits(a, item.c) === 'exact' ? 0 : 1) - (fits(b, item.c) === 'exact' ? 0 : 1));
    for (const s of opts) if (!take.has(s.id)) { take.set(s.id, item); return true; }
    for (const s of opts) {
      if (seen.has(s.id)) continue;
      seen.add(s.id);
      if (assign(take.get(s.id), seen)) { take.set(s.id, item); return true; }
    }
    return false;
  };
  for (const item of ready) assign(item, new Set());

  const recs = [], none = [];
  for (const s of free) {
    const hit = take.get(s.id);
    if (hit) {
      const p = P.get(hit.c.pourId), d = hit.s.days, kind = fits(s, hit.c);
      const why = [
        kind === 'exact' ? `Set size matches column size ${sizeOf(hit.c)} mm` : `Set ${sizeOf(s)} has approved compatibility with ${sizeOf(hit.c)} mm`,
        'Column front is ready and no set is allocated',
        d == null ? 'No planned casting date entered' : `Planned casting ${fd(hit.c.planCast)} (${d < 0 ? plural(-d, 'day') + ' late' : d === 0 ? 'today' : 'in ' + plural(d, 'day')})`,
        `${p?.name || 'Pour'} has pour priority ${p?.priority ?? '–'}; column priority ${hit.c.priority}`,
      ];
      recs.push({ set: s, col: hit.c, pour: p, score: hit.s, kind, why });
    } else {
      const comp = open.filter(c => fits(s, c));
      const rdy = comp.filter(c => c.frontReady);
      const list = a => a.slice(0, 4).map(c => c.code).join(', ') + (a.length > 4 ? ` and ${a.length - 4} more` : '');
      const why = !comp.length ? 'No pending column on this slab matches this set size or its approved compatibility.'
        : !rdy.length ? `Compatible columns are pending but their fronts are not ready: ${list(comp)}.`
        : rdy.every(c => no.has(s.id + '|' + c.id)) ? `Recommendation was rejected for: ${list(rdy)}.`
        : `Every compatible ready front is already covered by another available set.`;
      none.push({ set: s, why });
    }
  }
  recs.sort((a, b) => b.score.total - a.score.total || natural(a.col.code, b.col.code));
  return { recs, none };
}

/* ---------- actions: each is one all-or-nothing transaction ---------- */
const fail = m => { throw new Error(m); };
const need = (v, m) => { v = String(v ?? '').trim(); return v || fail(m); };
export const log = (t, e) => { const n = Date.now(); return t.put('history', { id: uid(), at: n, loggedAt: n, ...e }); };
const tag = (c, s, p) => ({ slabId: c?.slabId || s?.slabId, colId: c?.id, colCode: c?.code, setId: s?.id, setCode: s?.code, pour: p?.name });

function checkFree(s, c) {
  if (!s) fail('Shuttering set not found.');
  if (!c) fail('Column not found.');
  if (s.columnId || s.status === 'Allocated' || s.status === 'In Use') fail(`Blocked: ${s.code} is already allocated to another column.`);
  if (s.status !== 'Available') fail(`${s.code} is "${s.status}". Only a released, available set can be allocated.`);
  checkTarget(s, c);
  if (c.activeSetId) fail(`${c.code} already has a shuttering set.`);
}
function checkTarget(s, c) {
  if (s.slabId !== c.slabId) fail(`${s.code} is not deployed on this slab.`);
  if (c.stage !== 0) fail(`${c.code} is already "${colStatus(c)}".`);
  if (!fits(s, c)) fail(`${s.code} (${sizeOf(s)}) is not approved for ${c.code} (${sizeOf(c)}).`);
}
async function attach(t, s, c, { type, who, reason, at, prev }) {
  const p = await t.get('pours', c.pourId), id = uid();
  const wasReady = c.frontReady;
  Object.assign(c, { activeSetId: s.id, setCode: s.code, allocId: id, frontReady: true });
  Object.assign(s, { columnId: c.id, status: 'Allocated' });
  await t.put('columns', c); await t.put('sets', s);
  await t.put('allocs', {
    id, decision: 'Approved', type, slabId: c.slabId, setId: s.id, setCode: s.code, size: sizeOf(s),
    colId: c.id, colCode: c.code, pour: p?.name, fromCol: prev || s.lastCol || '', fromPour: prev ? '' : s.lastPour || '',
    by: who, reason: reason || '', at, times: {}, outcome: 'Active',
  });
  if (!wasReady) await log(t, { ...tag(c, s, p), action: 'Front ready', by: who });
  await log(t, { ...tag(c, s, p), action: `Set allocated (${type})`, by: who, remarks: reason });
}

export const allocate = ({ setId, colId, who, reason, type = 'Manual' }) => commit(async t => {
  who = need(who, 'Enter the name of the approving engineer.');
  const s = await t.get('sets', setId), c = await t.get('columns', colId);
  checkFree(s, c);
  if (type === 'Recommended' && !c.frontReady) fail(`${c.code} front is no longer ready.`);
  await attach(t, s, c, { type, who, reason, at: Date.now() });
});

export const rejectRec = ({ setId, colId, who, reason }) => commit(async t => {
  who = need(who, 'Enter your name.'); reason = need(reason, 'Enter the reason for rejection.');
  const s = await t.get('sets', setId), c = await t.get('columns', colId), p = await t.get('pours', c?.pourId);
  if (!s || !c) fail('Record not found.');
  await t.put('allocs', { id: uid(), decision: 'Rejected', active: true, type: 'Recommended', slabId: c.slabId, setId, setCode: s.code, size: sizeOf(s), colId, colCode: c.code, pour: p?.name, by: who, reason, at: Date.now(), outcome: 'Rejected', times: {} });
  await log(t, { ...tag(c, s, p), action: 'Recommendation rejected', by: who, remarks: reason });
});

export const clearRejections = slabId => commit(async t => {
  for (const a of await t.all('allocs')) if (a.slabId === slabId && a.decision === 'Rejected' && a.active) await t.put('allocs', { ...a, active: false });
  await log(t, { slabId, action: 'Rejected recommendations reopened' });
});

async function closeAlloc(t, c, outcome) {
  const a = await t.get('allocs', c.allocId);
  if (a) await t.put('allocs', { ...a, outcome, closedAt: Date.now() });
}
const dropSet = c => { delete c.activeSetId; delete c.setCode; delete c.allocId; };

export const cancelAllocation = ({ colId, who, reason }) => commit(async t => {
  who = need(who, 'Enter your name.'); reason = need(reason, 'Enter a reason.');
  const c = await t.get('columns', colId), s = await t.get('sets', c?.activeSetId);
  if (!s) fail('This column has no active set.');
  if (c.stage) fail('Shuttering has started. Complete the cycle, or undo the step first.');
  await closeAlloc(t, c, 'Cancelled');
  await log(t, { ...tag(c, s, await t.get('pours', c.pourId)), action: 'Allocation cancelled', by: who, remarks: reason });
  dropSet(c); delete s.columnId; s.status = 'Available';
  await t.put('columns', c); await t.put('sets', s);
});

// Move an allocated, not-yet-started set to another column, or swap two such sets.
export const reshuffle = ({ fromId, toId, who, reason }) => commit(async t => {
  who = need(who, 'Enter the name of the approving engineer.'); reason = need(reason, 'Enter the reason for the reshuffle.');
  const a = await t.get('columns', fromId), b = await t.get('columns', toId);
  if (!a || !b || a.id === b.id) fail('Choose two different columns.');
  const sa = await t.get('sets', a.activeSetId), sb = await t.get('sets', b.activeSetId);
  if (!sa) fail(`${a.code} has no set to move.`);
  if (a.stage) fail(`Shuttering has started on ${a.code}; its set cannot be reshuffled.`);
  checkTarget(sa, b);
  if (sb) checkTarget(sb, a);
  await closeAlloc(t, a, 'Reshuffled'); if (sb) await closeAlloc(t, b, 'Reshuffled');
  dropSet(a); dropSet(b); delete sa.columnId; if (sb) delete sb.columnId;
  await t.put('columns', a); await t.put('columns', b); await t.put('sets', sa); if (sb) await t.put('sets', sb);
  const at = Date.now();
  await attach(t, sa, b, { type: 'Reshuffle', who, reason, at, prev: a.code });
  if (sb) await attach(t, sb, a, { type: 'Reshuffle', who, reason, at, prev: b.code });
});

export const advance = ({ colId, stage, at, who, remarks, condition = 'Good' }) => commit(async t => {
  const c = await t.get('columns', colId); if (!c) fail('Column not found.');
  const S = STAGES[stage], now = Date.now();
  if (c.stage !== stage - 1) fail(`Next step for ${c.code} is "${STAGES[c.stage + 1]?.btn || 'none'}". Steps cannot be skipped.`);
  const s = await t.get('sets', c.activeSetId);
  if (!s) fail(`Allocate a shuttering set to ${c.code} first.`);
  if (S.auth) who = need(who, `Enter "${S.auth}".`);
  at = at || now;
  if (Number.isNaN(at) || at > now + 6e4) fail('Actual time cannot be in the future.');
  const last = c.stage ? c.times[STAGES[c.stage].key] : 0;
  // The entry box has minute precision, so compare whole minutes.
  if (Math.floor(at / 6e4) < Math.floor(last / 6e4)) fail(`Actual time cannot be before the previous step (${ftFull(last)}).`);
  at = Math.max(at, last);
  c.stage = stage; c.times = { ...c.times, [S.key]: at };
  s.status = S.set;
  if (stage === 1) { s.prevAvailable = s.availableSince; delete s.availableSince; }
  const p = await t.get('pours', c.pourId), al = await t.get('allocs', c.allocId);
  await log(t, { ...tag(c, s, p), action: S.btn, at, by: who, remarks: [stage === 8 && condition !== 'Good' ? `Condition: ${condition}` : '', remarks].filter(Boolean).join('. ') });
  if (al) { al.times = { ...al.times, [S.key]: at }; }
  if (stage === 8) {
    s.status = condition === 'Good' ? 'Available' : condition;
    if (condition === 'Good') s.availableSince = at;
    s.lastCol = c.code; s.lastPour = p?.name; s.lastColId = c.id;
    delete s.columnId; delete c.activeSetId;
    if (al) Object.assign(al, { outcome: 'Released', releasedBy: who, condition });
  }
  if (al) await t.put('allocs', al);
  await t.put('columns', c); await t.put('sets', s);
  return s.status;
});

export const undoStep = ({ colId, who, reason }) => commit(async t => {
  who = need(who, 'Enter your name.'); reason = need(reason, 'Enter the reason for the correction.');
  const c = await t.get('columns', colId); if (!c?.stage) fail('Nothing to undo.');
  const al = await t.get('allocs', c.allocId), S = STAGES[c.stage];
  let s;
  if (c.stage === 8) {
    s = await t.get('sets', al?.setId);
    if (!s || s.columnId || s.lastColId !== c.id || s.slabId !== c.slabId) fail('The set has moved on since this release, so the release cannot be undone.');
    s.columnId = c.id; c.activeSetId = s.id; delete s.availableSince;
    if (al) { al.outcome = 'Active'; delete al.releasedBy; delete al.condition; }
  } else s = await t.get('sets', c.activeSetId);
  if (!s) fail('Set not found.');
  c.times = { ...c.times }; delete c.times[S.key]; c.stage--;
  if (al) { al.times = { ...al.times }; delete al.times[S.key]; await t.put('allocs', al); }
  s.status = c.stage ? STAGES[c.stage].set : 'Allocated';
  if (!c.stage) { s.availableSince = s.prevAvailable; }
  await log(t, { ...tag(c, s, await t.get('pours', c.pourId)), action: `Correction: "${S.btn}" undone`, by: who, remarks: reason });
  await t.put('columns', c); await t.put('sets', s);
});

export const addRemark = ({ colId, who, remarks }) => commit(async t => {
  const c = await t.get('columns', colId);
  await log(t, { ...tag(c, await t.get('sets', c.activeSetId), await t.get('pours', c.pourId)), action: 'Remark', by: who, remarks: need(remarks, 'Enter a remark.') });
});

export const setFront = (ids, ready) => commit(async t => {
  for (const id of ids) {
    const c = await t.get('columns', id);
    if (!c || !!c.frontReady === ready) continue;
    if (!ready && (c.activeSetId || c.stage)) fail(`${c.code} already has a set.`);
    c.frontReady = ready; await t.put('columns', c);
    await log(t, { ...tag(c, null, await t.get('pours', c.pourId)), action: ready ? 'Front ready' : 'Front marked not ready' });
  }
});

export const saveColumn = d => commit(async t => {
  const code = need(d.code, 'Enter the Column ID.'), old = await t.get('columns', d.id);
  const w = +d.width, h = +d.depth;
  if (!(w > 0 && h > 0)) fail('Enter column width and depth in mm.');
  const p = await t.get('pours', d.pourId); if (!p || p.slabId !== d.slabId) fail('Choose a pour.');
  if (d.planShutter && d.planCast && d.planShutter > d.planCast) fail('Planned shuttering start is after planned casting.');
  if ((await t.all('columns')).some(c => c.slabId === d.slabId && c.id !== d.id && c.code.toLowerCase() === code.toLowerCase())) fail(`${code} already exists on this slab.`);
  if (old && (old.stage || old.activeSetId) && keyOf(old) !== sizeKey(w, h)) fail('Size cannot change after a set is allocated.');
  if (old && old.stage && old.pourId !== d.pourId) fail('Pour cannot change after shuttering has started.');
  const c = { stage: 0, times: {}, ...(old || { id: uid() }), slabId: d.slabId, code, pourId: d.pourId, width: w, depth: h, grid: String(d.grid || '').trim(), planShutter: d.planShutter || '', planCast: d.planCast || '', priority: PRIORITIES.includes(d.priority) ? d.priority : 'Normal', remarks: String(d.remarks || '').trim() };
  if (!c.activeSetId && !c.stage) c.frontReady = !!d.frontReady;
  await t.put('columns', c);
  await log(t, { ...tag(c, null, p), action: old ? 'Column edited' : 'Column added' });
  return c;
});

export const deleteColumn = id => commit(async t => {
  const c = await t.get('columns', id);
  if (c.activeSetId) fail(`${c.code} has set ${c.setCode} on it. Release or cancel the set first.`);
  await t.del('columns', id);
  await log(t, { ...tag(c), action: 'Column deleted' });
});

export const importColumns = (rows, slabFallback) => commit(async t => {
  const all = await t.all('columns'); let added = 0, updated = 0;
  for (const r of rows) {
    const old = all.find(c => c.slabId === r.slabId && c.code.toLowerCase() === r.code.toLowerCase());
    if (old) {
      if ((old.stage || old.activeSetId) && (keyOf(old) !== sizeKey(r.width, r.depth) || old.pourId !== r.pourId)) fail(`${r.code}: size or pour cannot change once a set is allocated.`);
      const { frontReady, ...plan } = r;
      await t.put('columns', { ...old, ...plan, ...(old.stage || old.activeSetId ? {} : { frontReady }) }); updated++;
    } else { const c = { id: uid(), stage: 0, times: {}, ...r }; all.push(c); await t.put('columns', c); added++; }
  }
  await log(t, { slabId: rows[0]?.slabId || slabFallback, action: 'Columns imported from Excel', remarks: `${added} added, ${updated} updated` });
  return { added, updated };
});

export const saveSet = d => commit(async t => {
  const old = await t.get('sets', d.id), all = await t.all('sets'), w = +d.width, h = +d.depth;
  if (!(w > 0 && h > 0)) fail('Enter set width and depth in mm.');
  const code = need(d.code, 'Enter the Set ID.'), qty = old ? 1 : Math.min(200, Math.max(1, +d.qty || 1));
  const used = new Set(all.filter(s => s.projectId === d.projectId && s.id !== d.id).map(s => s.code.toLowerCase()));
  const compat = (d.compat || []).filter(c => c.size !== sizeKey(w, h));
  if (compat.some(c => !c.by)) fail('Enter who approved the compatibility.');
  const codes = [];
  if (qty === 1) codes.push(code);
  else { const m = code.match(/^(.*?)(\d+)$/) || fail('To add several sets, end the first Set ID with a number, e.g. CS-021.'); for (let i = 0; i < qty; i++) codes.push(m[1] + String(+m[2] + i).padStart(m[2].length, '0')); }
  for (const c of codes) if (used.has(c.toLowerCase())) fail(`Set ID ${c} already exists.`);
  if (old?.columnId) {
    if (keyOf(old) !== sizeKey(w, h)) fail('Size cannot change while the set is on a column.');
    if (old.slabId !== d.slabId) fail('Release the set before moving it to another slab.');
    const c = await t.get('columns', old.columnId);
    if (!fits({ width: w, depth: h, compat }, c)) fail(`Compatibility with ${sizeOf(c)} is in use on ${c.code}; it cannot be removed now.`);
  }
  for (const code of codes) {
    const s = { ...(old || { id: uid(), status: 'Available', availableSince: Date.now() }), projectId: d.projectId, slabId: d.slabId, code, width: w, depth: h, compat, remarks: String(d.remarks || '').trim() };
    await t.put('sets', s);
    const ch = JSON.stringify(old?.compat || []) !== JSON.stringify(compat);
    await log(t, { ...tag(null, s), action: !old ? 'Set added' : old.slabId !== d.slabId ? 'Set moved to this slab' : ch ? 'Set edited, compatibility changed' : 'Set edited', remarks: ch && compat.length ? 'Approved for ' + compat.map(c => `${keyLabel(c.size)} (by ${c.by})`).join(', ') : '' });
  }
  return codes.length;
});

export const setCondition = ({ setId, status, who, remarks }) => commit(async t => {
  const s = await t.get('sets', setId);
  if (s.columnId) fail(`${s.code} is on a column. Complete de-shuttering and record its condition at release.`);
  if (!['Available', 'Under Repair', 'Damaged'].includes(status) || s.status === status) fail('Choose a different status.');
  who = need(who, 'Enter your name.');
  if (status === 'Available') s.availableSince = Date.now(); else delete s.availableSince;
  const from = s.status; s.status = status;
  await t.put('sets', s);
  await log(t, { ...tag(null, s), action: status === 'Available' ? `Set returned to service (was ${from})` : `Set marked ${status}`, by: who, remarks });
});

export const deleteSet = id => commit(async t => {
  const s = await t.get('sets', id);
  if (s.columnId) fail(`${s.code} is on a column and cannot be deleted.`);
  await t.del('sets', id);
  await log(t, { ...tag(null, s), action: 'Set deleted' });
});

/* ---------- project structure ---------- */
const KIDS = { projects: ['buildings', 'projectId'], buildings: ['floors', 'buildingId'], floors: ['slabs', 'floorId'] };
export const saveNode = (store, d) => commit(async t => {
  const name = need(d.name, 'Enter a name.'), old = await t.get(store, d.id);
  const parent = { buildings: 'projectId', floors: 'buildingId', slabs: 'floorId', pours: 'slabId' }[store];
  if ((await t.all(store)).some(x => x.id !== d.id && (!parent || x[parent] === d[parent]) && x.name.toLowerCase() === name.toLowerCase())) fail(`"${name}" already exists here.`);
  const { totalPours, ...rest } = d, rec = { ...(old || { id: uid() }), ...rest, name };
  if (!rec.id) rec.id = uid();
  await t.put(store, rec);
  if (store === 'slabs') await syncPours(t, rec, totalPours);
  return rec;
});
async function syncPours(t, slab, total) {
  const n = +total; if (!Number.isInteger(n) || n < 1 || n > 60) fail('Total number of pours must be between 1 and 60.');
  const pours = (await t.all('pours')).filter(p => p.slabId === slab.id).sort((a, b) => a.no - b.no);
  const cols = await t.all('columns');
  while (pours.length > n) { const p = pours.pop(); if (cols.some(c => c.pourId === p.id)) fail(`${p.name} has columns. Move or delete them before reducing the pours.`); await t.del('pours', p.id); }
  let no = pours.at(-1)?.no || 0;
  for (let i = pours.length; i < n; i++) { no++; await t.put('pours', { id: uid(), slabId: slab.id, no, name: `Pour ${no}`, priority: no }); }
}
export const createProject = d => commit(async t => {
  const f = { project: 'project name', building: 'building / tower', floor: 'floor', slab: 'slab number' };
  for (const k in f) d[k] = need(d[k], `Enter the ${f[k]}.`);
  if ((await t.all('projects')).some(p => p.name.toLowerCase() === d.project.toLowerCase())) fail('A project with this name already exists.');
  const p = { id: uid(), name: d.project }, b = { id: uid(), projectId: p.id, name: d.building }, fl = { id: uid(), buildingId: b.id, name: d.floor }, s = { id: uid(), floorId: fl.id, name: d.slab, planDate: d.planDate || '' };
  await t.put('projects', p); await t.put('buildings', b); await t.put('floors', fl); await t.put('slabs', s);
  await syncPours(t, s, d.totalPours);
  await log(t, { slabId: s.id, action: 'Project created', remarks: p.name });
  return s.id;
});
export const deletePour = id => commit(async t => {
  const p = await t.get('pours', id);
  if ((await t.all('columns')).some(c => c.pourId === id)) fail(`${p.name} has columns. Move or delete them first.`);
  if ((await t.all('pours')).filter(x => x.slabId === p.slabId).length < 2) fail('A slab needs at least one pour.');
  await t.del('pours', id);
});
// Deletes a project / building / floor / slab with everything under it.
export async function wipeNode(t, store, id) {
  if (store !== 'slabs') {
    const [kid, fk] = KIDS[store];
    for (const k of await t.all(kid)) if (k[fk] === id) await wipeNode(t, kid, k.id);
  } else for (const s of ['pours', 'columns', 'sets', 'allocs', 'history']) for (const x of await t.all(s)) if (x.slabId === id) await t.del(s, x.id);
  if (store === 'projects') for (const s of await t.all('sets')) if (s.projectId === id) await t.del('sets', s.id);
  await t.del(store, id);
}
export const deleteNode = (store, id) => commit(t => wipeNode(t, store, id));

/* ---------- integrity check, used before restoring a backup and in tests ---------- */
export function integrity(d) {
  const e = [], C = new Map(d.columns.map(c => [c.id, c])), S = new Map(d.sets.map(s => [s.id, s])), seen = new Map();
  for (const c of d.columns) {
    if (!c.activeSetId) { if (c.stage > 0 && c.stage < 8) e.push(`${c.code}: in progress without a set`); continue; }
    if (seen.has(c.activeSetId)) e.push(`${c.setCode} is on two columns: ${seen.get(c.activeSetId)} and ${c.code}`);
    seen.set(c.activeSetId, c.code);
    if (S.get(c.activeSetId)?.columnId !== c.id) e.push(`${c.code}: set record does not match`);
  }
  for (const s of d.sets) {
    const c = C.get(s.columnId);
    if (s.columnId && c?.activeSetId !== s.id) e.push(`${s.code}: column record does not match`);
    const want = c ? (c.stage ? STAGES[c.stage].set : 'Allocated') : null;
    if (c ? s.status !== want : !['Available', 'Under Repair', 'Damaged'].includes(s.status)) e.push(`${s.code}: status "${s.status}" is not consistent`);
    if (c && !fits(s, c)) e.push(`${s.code}: incompatible with ${c.code}`);
  }
  for (const [s, k, up] of [['buildings', 'projectId', 'projects'], ['floors', 'buildingId', 'buildings'], ['slabs', 'floorId', 'floors'], ['pours', 'slabId', 'slabs'], ['columns', 'pourId', 'pours'], ['columns', 'slabId', 'slabs'], ['sets', 'slabId', 'slabs']]) {
    const ids = new Set(d[up].map(x => x.id)); const n = d[s].filter(x => !ids.has(x[k])).length;
    if (n) e.push(`${n} ${s} without a parent record`);
  }
  return e;
}
