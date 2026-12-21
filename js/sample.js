// Demonstration project. Dates are generated around today, so the picture always looks live.
import { commit, uid } from './db.js';
import { wipeNode, STAGES, sizeOf, sizeKey } from './logic.js';
import { addDays, today } from './util.js';

const SZ = { A: [300, 600], B: [300, 750], C: [450, 600], D: [450, 900], E: [600, 600] };
const WHO = ['R. Kulkarni', 'S. Patil', 'A. Mehta'];

export function build() {
  const now = Date.now(), T = today(), out = { projects: [], buildings: [], floors: [], slabs: [], pours: [], columns: [], sets: [], allocs: [], history: [] };
  // Day offset + clock time, but never later than `before` minutes ago.
  const at = (d, hhmm, before = 1) => { const [y, m, dd] = addDays(T, d).split('-').map(Number); return Math.min(new Date(y, m - 1, dd, Math.floor(hhmm / 100), hhmm % 100).getTime(), now - before * 6e4); };
  const pr = { id: uid(), name: 'Hospital Project', sample: true }, b = { id: uid(), projectId: pr.id, name: 'Tower A' }, f = { id: uid(), buildingId: b.id, name: 'Floor 05' },
    sl = { id: uid(), floorId: f.id, name: 'Slab 05', planDate: addDays(T, 8) };
  out.projects.push(pr); out.buildings.push(b); out.floors.push(f); out.slabs.push(sl);
  const pours = [1, 2, 3, 4, 5].map(n => ({ id: uid(), slabId: sl.id, no: n, name: `Pour ${n}`, priority: n }));
  out.pours.push(...pours);

  const sets = 'AAAAAABBBBCCCCDDDEEE'.split('').map((k, i) => ({ id: uid(), projectId: pr.id, slabId: sl.id, code: `CS-${String(i + 1).padStart(3, '0')}`, width: SZ[k][0], depth: SZ[k][1], compat: [], status: 'Available', availableSince: at(-6, 900), remarks: '' }));
  const approve = (n, [w, d], note) => sets[n - 1].compat.push({ size: sizeKey(w, d), by: 'A. Mehta', note });
  approve(7, SZ.A, 'Adjustable panel, 300×750 closed to 300×600'); approve(10, SZ.A, 'Adjustable panel, 300×750 closed to 300×600'); approve(16, SZ.C, 'Adjustable panel, 450×900 closed to 450×600');
  out.sets.push(...sets);

  const layout = ['AAABCCDE', 'AABBCDEE', 'AAABCCDE', 'AABBCDDE', 'AABBCCDE'], cast = [i => -4, i => i < 4 ? -2 : -1, i => i < 4 ? 0 : 1, i => 3, i => 5];
  layout.forEach((row, p) => [...row].forEach((k, i) => {
    const plan = addDays(T, cast[p](i));
    out.columns.push({ id: uid(), slabId: sl.id, pourId: pours[p].id, code: `C-${String(p * 8 + i + 1).padStart(2, '0')}`, width: SZ[k][0], depth: SZ[k][1], grid: `${'ABCDEFGH'[i]}${p + 1}`, planShutter: addDays(plan, -2), planCast: plan, priority: k === 'E' && p < 3 ? 'High' : p === 4 && i > 5 ? 'Low' : 'Normal', remarks: '', frontReady: false, stage: 0, times: {} });
  }));
  const C = n => out.columns[n - 1], S = n => sets[n - 1], P = c => pours.find(p => p.id === c.pourId);
  const h = (t, c, s, action, by, remarks) => out.history.push({ id: uid(), at: t, loggedAt: t, slabId: sl.id, colId: c?.id, colCode: c?.code, setId: s?.id, setCode: s?.code, pour: c && P(c).name, action, by, remarks });

  // [column, set, allocated at, stage times...]. The number of times gives the stage reached.
  const cycles = [
    [1, 1, at(-6, 930), at(-6, 1000), at(-5, 1500), at(-5, 1700), at(-4, 1000), at(-4, 1130), at(-3, 1100), at(-3, 1300), at(-3, 1500)],
    [2, 2, at(-6, 935), at(-6, 1030), at(-5, 1530), at(-5, 1710), at(-4, 1140), at(-4, 1300), at(-3, 1300), at(-3, 1500), at(-3, 1600)],
    [3, 3, at(-6, 940), at(-6, 1100), at(-5, 1600), at(-5, 1720), at(-4, 1310), at(-4, 1430), at(-3, 1500), at(-3, 1640), at(-3, 1730)],
    [4, 7, at(-6, 945), at(-6, 1130), at(-5, 1630), at(-5, 1730), at(-4, 1440), at(-4, 1600), at(-3, 1610), at(-3, 1740), at(-2, 900)],
    [5, 11, at(-6, 950), at(-6, 1200), at(-5, 1700), at(-4, 900), at(-4, 1610), at(-4, 1730), at(-3, 1730), at(-2, 1000), at(-2, 1100)],
    [6, 12, at(-6, 955), at(-6, 1400), at(-5, 1730), at(-4, 930), at(-4, 1740), at(-4, 1850), at(-2, 930), at(-2, 1130), at(-2, 1230)],
    [9, 4, at(-5, 900), at(-4, 900), at(-3, 1500), at(-3, 1700), at(-2, 900), at(-2, 1015), at(-1, 1030), at(-1, 1230), at(-1, 1700)],
    [13, 13, at(-5, 910), at(-4, 1000), at(-3, 1530), at(-3, 1730), at(-2, 1030), at(-2, 1145), at(-1, 1400), at(-1, 1600), at(0, 900, 200)],
    [8, 18, at(-6, 1000), at(-5, 900), at(-4, 1600), at(-4, 1730), at(-3, 1000), at(-3, 1130), at(-1, 1500), at(0, 930, 190)],
    [7, 15, at(-6, 1005), at(-5, 930), at(-4, 1630), at(-4, 1800), at(-3, 1500), at(-3, 1700)],
    [10, 5, at(-5, 920), at(-3, 900), at(-2, 1500), at(-2, 1700), at(-1, 1400), at(-1, 1530), at(0, 1000, 120)],
    [11, 8, at(-5, 925), at(-4, 1100), at(-3, 1600), at(-2, 900), at(-2, 1500), at(-2, 1620)],
    [12, 9, at(-5, 930), at(-3, 930), at(-2, 1530), at(-2, 1720), at(-1, 1500), at(-1, 1630), at(0, 1030, 90)],
    [14, 16, at(-5, 935), at(-3, 1000), at(-2, 1600), at(-1, 900), at(-1, 1640), at(-1, 1800)],
    [15, 19, at(-5, 940), at(-3, 1100), at(-2, 1630), at(-1, 930), at(-1, 1740), at(-1, 1900)],
    [16, 20, at(-5, 945), at(-2, 1000), at(-1, 1700), at(0, 930, 180)],
    [17, 1, at(-3, 1600), at(-2, 900), at(-1, 1500), at(-1, 1700), at(0, 1030, 45)],
    [18, 2, at(-3, 1700), at(-2, 1000), at(0, 1000, 60)],
    [19, 3, at(-2, 900), at(-1, 900)],
    [21, 11, at(-2, 1200), at(-1, 1000)],
    [20, 7, at(-2, 1000)],
    [22, 12, at(-1, 1600)],
  ];
  for (const n of [23, 24, 25, 26, 27, 30]) { C(n).frontReady = true; h(at(-1, 1000 + n), C(n), null, 'Front ready', WHO[1]); }
  const note = { 7: 'De-shuttering gang diverted to Pour 3.', 11: 'Awaiting instruction to strip.', 16: 'Rebar rectification delayed inspection.' };
  for (const [cn, sn, t0, ...ts] of cycles) {
    const c = C(cn), s = S(sn), stage = ts.length, id = uid(), times = {};
    h(t0, c, null, 'Front ready', WHO[1]); h(t0, c, s, 'Set allocated (Recommended)', WHO[2]);
    ts.forEach((t, i) => { const g = STAGES[i + 1]; times[g.key] = t; h(t, c, s, g.btn, g.auth ? WHO[2] : WHO[i % 2]); });
    if (note[cn]) h(Math.min(ts.at(-1) + 36e5, now - 6e4), c, s, 'Remark', WHO[1], note[cn]);
    Object.assign(c, { frontReady: true, stage, times, setCode: s.code, allocId: id });
    out.allocs.push({ id, decision: 'Approved', type: 'Recommended', slabId: sl.id, setId: s.id, setCode: s.code, size: sizeOf(s), colId: c.id, colCode: c.code, pour: P(c).name, fromCol: s.lastCol || '', fromPour: s.lastPour || '', by: WHO[2], reason: '', at: t0, times: { ...times }, outcome: stage === 8 ? 'Released' : 'Active', ...(stage === 8 ? { releasedBy: WHO[2], condition: 'Good', closedAt: ts[7] } : {}) });
    if (stage === 8) Object.assign(s, { availableSince: ts[7], lastCol: c.code, lastPour: P(c).name, lastColId: c.id });
    else {
      c.activeSetId = s.id; s.columnId = c.id; s.status = stage ? STAGES[stage].set : 'Allocated';
      if (stage) { s.prevAvailable = s.availableSince; delete s.availableSince; }
    }
  }
  for (const [n, st, why] of [[14, 'Under Repair', 'Panel hinge being welded.'], [17, 'Damaged', 'Corner panel bent during shifting.']]) { const s = S(n); s.status = st; s.remarks = why; delete s.availableSince; h(at(-5, 1100), null, s, `Set marked ${st}`, WHO[1], why); }
  out.history.sort((a, b) => a.at - b.at);
  return out;
}

export const resetSample = () => commit(async t => {
  for (const p of await t.all('projects')) if (p.sample) await wipeNode(t, 'projects', p.id);
  // A user's own project may already carry this name; keep both apart.
  const d = build(); if ((await t.all('projects')).some(p => p.name === d.projects[0].name)) d.projects[0].name += ' (sample)';
  for (const s in d) for (const r of d[s]) await t.put(s, r);
  await t.put('meta', { ...(await t.get('meta', 'settings')), id: 'settings', seeded: true, slabId: d.slabs[0].id });
});
