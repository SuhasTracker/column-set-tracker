// Small .xlsx writer and reader (an .xlsx file is a zip of XML files).
import { zipSync, unzipSync, strToU8, strFromU8 } from '../vendor/fflate.js';
import { pad } from './util.js';
const x = s => String(s ?? '').replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
const L = n => { let s = ''; for (n++; n; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + (n - 1) % 26) + s; return s; };
const dateSerial = s => { const [y, m, d] = s.split('-').map(Number); return Date.UTC(y, m - 1, d) / 864e5 + 25569; };
const timeSerial = t => { const d = new Date(t); return Date.UTC(d.getFullYear(), d.getMonth(), d.getDate(), d.getHours(), d.getMinutes()) / 864e5 + 25569; };
const ST = { title: 1, meta: 2, head: 3, text: 4, num: 5, date: 6, time: 7, pct: 8, sec: 9 };

/* sheets: [{name, title?, meta?:[string], sections:[{title?, cols:[{h,w,t}], rows:[[]]}]}]
   column type t: undefined text | num | date ('YYYY-MM-DD') | time (ms) | pct (0-100) */
export function writeXlsx(sheets) {
  const files = {}, used = new Set();
  const names = sheets.map(s => { let n = s.name.replace(/[\\/?*[\]:]/g, ' ').slice(0, 31), b = n, i = 2; while (used.has(n.toLowerCase())) n = `${b.slice(0, 27)} (${i++})`; used.add(n.toLowerCase()); return n; });
  const defs = [];
  sheets.forEach((sh, si) => {
    const rows = []; let r = 0, freeze = 0, filter = '';
    const cell = (c, v, st, t) => {
      const ref = L(c) + r;
      if (v == null || v === '') return `<c r="${ref}" s="${st}"/>`;
      if (typeof v === 'number' || t === 'date') { const n = t === 'date' ? dateSerial(v) : t === 'time' ? timeSerial(v) : t === 'pct' ? v / 100 : v; return `<c r="${ref}" s="${st}"><v>${n}</v></c>`; }
      return `<c r="${ref}" s="${st}" t="inlineStr"><is><t xml:space="preserve">${x(v)}</t></is></c>`;
    };
    const row = f => { r++; rows.push(`<row r="${r}">${f()}</row>`); };
    if (sh.title) row(() => cell(0, sh.title, ST.title));
    for (const m of sh.meta || []) row(() => cell(0, m, ST.meta));
    if (sh.title) row(() => '');
    const w = [];
    sh.sections.forEach((s, i) => {
      if (i) row(() => '');
      if (s.title) row(() => cell(0, s.title, ST.sec));
      row(() => s.cols.map((c, j) => cell(j, c.h, ST.head)).join(''));
      const h = r;
      s.cols.forEach((c, j) => w[j] = Math.max(w[j] || 0, c.w || 14));
      for (const d of s.rows) row(() => d.map((v, j) => { const t = s.cols[j].t; return cell(j, v, typeof v === 'string' && t !== 'date' ? ST.text : ST[t] || (typeof v === 'number' ? ST.num : ST.text), t); }).join(''));
      if (sh.sections.length === 1) { freeze = h; if (s.rows.length) { filter = `A${h}:${L(s.cols.length - 1)}${r}`; defs.push(`<definedName name="_xlnm._FilterDatabase" localSheetId="${si}" hidden="1">'${x(names[si]).replace(/'/g, "''")}'!$A$${h}:$${L(s.cols.length - 1)}$${r}</definedName>`); } }
    });
    files[`xl/worksheets/sheet${si + 1}.xml`] = strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><sheetViews><sheetView showGridLines="0" workbookViewId="0"${si ? '' : ' tabSelected="1"'}>${freeze ? `<pane ySplit="${freeze}" topLeftCell="A${freeze + 1}" activePane="bottomLeft" state="frozen"/>` : ''}</sheetView></sheetViews><cols>${w.map((v, i) => `<col min="${i + 1}" max="${i + 1}" width="${v}" customWidth="1"/>`).join('')}</cols><sheetData>${rows.join('')}</sheetData>${filter ? `<autoFilter ref="${filter}"/>` : ''}<pageMargins left="0.4" right="0.4" top="0.5" bottom="0.5" header="0.3" footer="0.3"/><pageSetup paperSize="9" orientation="landscape" fitToHeight="0"/></worksheet>`);
  });
  const hd = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>', R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships', PR = 'http://schemas.openxmlformats.org/package/2006/relationships', M = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main', CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml.';
  files['[Content_Types].xml'] = strToU8(`${hd}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="${CT}sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="${CT}styles+xml"/>${sheets.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="${CT}worksheet+xml"/>`).join('')}</Types>`);
  files['_rels/.rels'] = strToU8(`${hd}<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
  files['xl/workbook.xml'] = strToU8(`${hd}<workbook xmlns="${M}" xmlns:r="${R}"><sheets>${names.map((n, i) => `<sheet name="${x(n)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('')}</sheets>${defs.length ? `<definedNames>${defs.join('')}</definedNames>` : ''}</workbook>`);
  files['xl/_rels/workbook.xml.rels'] = strToU8(`${hd}<Relationships xmlns="${PR}">${sheets.map((_, i) => `<Relationship Id="rId${i + 1}" Type="${R}/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join('')}<Relationship Id="rId${sheets.length + 1}" Type="${R}/styles" Target="styles.xml"/></Relationships>`);
  const xf = (n, f, fi, b, al = '') => `<xf numFmtId="${n}" fontId="${f}" fillId="${fi}" borderId="${b}" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="top"${al}/></xf>`;
  files['xl/styles.xml'] = strToU8(`${hd}<styleSheet xmlns="${M}"><numFmts count="3"><numFmt numFmtId="164" formatCode="dd\\-mmm\\-yyyy"/><numFmt numFmtId="165" formatCode="dd\\-mmm\\-yyyy\\ hh:mm"/><numFmt numFmtId="166" formatCode="0.0%"/></numFmts><fonts count="5"><font><sz val="10"/><name val="Arial"/></font><font><b/><sz val="14"/><name val="Arial"/></font><font><sz val="10"/><color rgb="FF5B6675"/><name val="Arial"/></font><font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Arial"/></font><font><b/><sz val="11"/><name val="Arial"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF1D56B8"/></patternFill></fill></fills><borders count="2"><border/><border><left/><right/><top/><bottom style="thin"><color rgb="FFD9DFE7"/></bottom></border></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="10">${xf(0, 0, 0, 0)}${xf(0, 1, 0, 0)}${xf(0, 2, 0, 0)}${xf(0, 3, 2, 0, ' wrapText="1" horizontal="left" indent="1"')}${xf(0, 0, 0, 1, ' wrapText="1" horizontal="left" indent="1"')}${xf(0, 0, 0, 1)}${xf(164, 0, 0, 1, ' horizontal="left" indent="1"')}${xf(165, 0, 0, 1, ' horizontal="left" indent="1"')}${xf(166, 0, 0, 1)}${xf(0, 4, 0, 0)}</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`);
  return new Blob([zipSync(files)], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
}

// Returns the first visible sheet as an array of rows.
export function readXlsx(buf) {
  let z; try { z = unzipSync(new Uint8Array(buf), { filter: f => /\.(xml|rels)$/.test(f.name) && f.originalSize < 6e7 }); } catch { throw new Error('This is not a valid .xlsx file. In Excel use Save As > Excel Workbook (.xlsx).'); }
  const doc = p => z[p] && new DOMParser().parseFromString(strFromU8(z[p]), 'application/xml');
  const all = (n, t) => n ? [...n.getElementsByTagNameNS('*', t)] : [];
  const wb = doc('xl/workbook.xml'); if (!wb) throw new Error('This file is not an Excel workbook.');
  const sheet = all(wb, 'sheet').find(s => !/hidden/i.test(s.getAttribute('state') || ''));
  const rid = [...sheet.attributes].find(a => a.localName === 'id' && a.name !== 'sheetId')?.value;
  const target = all(doc('xl/_rels/workbook.xml.rels'), 'Relationship').find(r => r.getAttribute('Id') === rid)?.getAttribute('Target') || '';
  const ws = doc(target.startsWith('/') ? target.slice(1) : 'xl/' + target); if (!ws) throw new Error('The first worksheet could not be read.');
  const text = n => all(n, 't').filter(t => t.parentNode.localName !== 'rPh').map(t => t.textContent).join('');
  const shared = all(doc('xl/sharedStrings.xml'), 'si').map(text);
  const off = /^(1|true)$/.test(all(wb, 'workbookPr')[0]?.getAttribute('date1904') || '') ? 1462 : 0;
  const out = [];
  for (const r of all(ws, 'row')) {
    const row = [];
    let i = -1;
    for (const c of all(r, 'c')) {
      const ref = (c.getAttribute('r') || '').replace(/\d/g, ''); i = ref ? [...ref].reduce((a, ch) => a * 26 + ch.charCodeAt(0) - 64, 0) - 1 : i + 1;
      const t = c.getAttribute('t'), v = all(c, 'v')[0]?.textContent;
      row[i] = t === 's' ? shared[+v] : t === 'inlineStr' ? text(c) : t === 'str' || t === 'd' ? v : t === 'b' ? v === '1' : t === 'e' || v == null || v === '' ? undefined : +v;
    }
    out.push(row);
  }
  out.offset = off;
  return out;
}

const MON = 'janfebmaraprmayjunjulaugsepoctnovdec';
// Accepts Excel dates, 2026-12-31, 31/12/2026, 31-Dec-2026. Returns '' if empty, null if unreadable.
export function toDate(v, off = 0) {
  if (v == null || v === '') return '';
  let y, m, d;
  if (typeof v === 'number') { if (v < 20000 || v > 80000) return null; const t = new Date((Math.floor(v) + off - 25569) * 864e5); [y, m, d] = [t.getUTCFullYear(), t.getUTCMonth() + 1, t.getUTCDate()]; }
  else {
    const s = String(v).trim(); let a;
    if ((a = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/))) [y, m, d] = [+a[1], +a[2], +a[3]];
    else if ((a = s.match(/^(\d{1,2})[\/.\-](\d{1,2})[\/.\-](\d{4})$/))) [d, m, y] = [+a[1], +a[2], +a[3]];
    else if ((a = s.match(/^(\d{1,2})[ \-\/]([a-z]{3})[a-z]*[ \-\/,]+(\d{4}|\d{2})$/i))) { d = +a[1]; m = MON.indexOf(a[2].toLowerCase()) / 3 + 1; y = +a[3] < 100 ? 2000 + +a[3] : +a[3]; }
    else return null;
  }
  const t = new Date(Date.UTC(y, m - 1, d));
  return t.getUTCFullYear() === y && t.getUTCMonth() === m - 1 && t.getUTCDate() === d ? `${y}-${pad(m)}-${pad(d)}` : null;
}
