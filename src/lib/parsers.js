const Papa = require('papaparse');

// ---------- CSV (Form 3CEB annexures) ----------
function decode(buf) {
  try { return new TextDecoder('utf-8', { fatal: true }).decode(buf).replace(/^\uFEFF/, ''); }
  catch (e) { return new TextDecoder('windows-1252').decode(buf); }
}
function parseCSV(buf) {
  const txt = decode(buf);
  const r = Papa.parse(txt, { header: true, skipEmptyLines: 'greedy', transformHeader: h => h.trim() });
  const rows = r.data.filter(x => Object.values(x).some(v => String(v || '').trim() !== ''));
  return { rows, columns: r.meta.fields || [] };
}
function detectClause(name, columns) {
  const n = String(name).toUpperCase();
  const m = n.match(/CLAUSE[_ \-]*(10|11A|11B|11C|12|13|14|15|16|17|18|19|20|21|22A|22B|23|24|25|26)(?![0-9A-Z])/);
  if (m) return 'c' + m[1].toLowerCase();
  const c = (columns || []).join('|');
  if (/Nature of the relationship/i.test(c)) return 'c10';
  if (/Quantity/i.test(c) && /Description of the transaction/i.test(c)) return null;
  return null;
}

// ---------- Form 3CEB PDF ----------
async function parse3CEB(buf) {
  const pdfjs = require('pdfjs-dist/legacy/build/pdf.js');
  if (typeof window !== 'undefined' && pdfjs.GlobalWorkerOptions) pdfjs.GlobalWorkerOptions.workerSrc = 'pdf.worker.min.js';
  const doc = await pdfjs.getDocument({ data: new Uint8Array(buf), useSystemFonts: true, disableFontFace: true, verbosity: 0 }).promise;
  let text = '';
  for (let p = 1; p <= doc.numPages; p++) {
    const pg = await doc.getPage(p); const tc = await pg.getTextContent();
    let lastY = null; let line = '';
    for (const it of tc.items) { const y = it.transform[5]; if (lastY !== null && Math.abs(y - lastY) > 2) line += '\n'; line += it.str + (it.hasEOL ? '\n' : ' '); lastY = y; }
    text += line + '\n';
  }
  const t = text.replace(/[\u2010-\u2015\u2212]/g, '-').replace(/\s+/g, ' ');
  const g = (re, i = 1) => { const m = t.match(re); return m ? m[i].trim() : ''; };
  const F = {};
  F.ack = g(/Acknowledgement Number\s*-?\s*(\d{10,})/);
  F.name = g(/1\. Name of the assessee (.+?) 2\. Address/);
  F.address = g(/2\. Address (.+?) 3\. Permanent Account Number/);
  F.pan = g(/Permanent Account Number ([A-Z]{5}\d{4}[A-Z])/);
  const nat = g(/4\. Nature of business or activities of the assessee (.+?) 5\. Status/);
  const nm = nat.match(/^(?:Manufacturing|Trading|Service[s]?|Others?|Business)?\s*(.*?)\s*\((\d{4,5})\)\s*$/i); if (nm) nm[3] = nm[2], nm[2] = nm[1];
  F.natureRaw = nat; F.nature = nm ? nm[2].trim() : nat; F.nic = nm ? nm[3] : '';
  F.status = g(/5\. Status (.+?) 6\. Previous year/);
  F.pyEnd = g(/Previous year ended (\d{2}\s*-\s*[A-Za-z]{3}\s*-\s*\d{4})/).replace(/\s/g, '');
  F.ay = g(/Assessment year (\d{4}-\d{2})/);
  F.aggregate = parseFloat(g(/Aggregate value of international transactions as per books of accounts? (\d+)/)) || 0;
  F.sdt = parseFloat(g(/Aggregate value of specified domestic transactions as per books of accounts? (\d+)/)) || 0;
  F.ca = { name: g(/Name ([A-Z][A-Z .]+?) Membership No\./), membership: g(/Membership No\. (\d+)/), frn: g(/FRN \(Firm Registration Number\) (\w+)/), address: g(/FRN \(Firm Registration Number\) \w+ Address (.+?) Date of Audit Report/), auditDate: g(/Date of Audit Report (\d{2}\s*-\s*[A-Za-z]{3}\s*-\s*\d{4})/).replace(/\s/g, ''), place: g(/Place ([A-Za-z ]+?) IP Address/) };
  if (F.pyEnd) { const d = F.pyEnd.split('-'); const y = parseInt(d[2]); F.fyEnd = '31 March ' + y; F.fy = `${y - 1}-${String(y).slice(2)}`; F.pfy = `${y - 2}-${String(y - 1).slice(2)}`; }
  const ts = t.replace(/\s/g, '');
  const ans = (anchor) => { const i = ts.indexOf(anchor.replace(/\s/g, '')); if (i < 0) return null; const m = ts.slice(i).match(/\?(Yes|No)/); return m ? m[1] === 'Yes' : null; };
  F.clauses = { c11a: ans('purchase/sale of raw material'), c11b: ans('purchase/sale of traded/'), c11c: ans('other tangible property'), c12: ans('intangible property'), c13: ans('in respect of services including'), c14: ans('lending or borrowing of money'), c15: ans('in the nature of guarantee'), c16: ans('marketable securities or issue'), c17: ans('mutual agreement or arrangement for'), c18: ans('business restructuring or reorganization entered'), c19: ans('other international transaction(s) including'), c20: ans('with a person other than an AE'), c22a: ans('transferred any goods or services to any other business'), c22b: ans('acquired any goods or services from another business'), c23: ans('resulted in more than ordinary profits to an eligible business'), c24: ans('section 115BAB'), c25: ans('section 115BAE'), c26: ans('any other specified domestic transaction') };
  F.rawLen = t.length;
  return F;
}

// ---------- Benchmarking workbook (BenchVerse) ----------
async function parseBench(buf, progress) {
  const ExcelJS = require('exceljs');
  const { HyperFormula } = require('hyperformula');
  progress && progress('Reading workbook…');
  const wb = new ExcelJS.Workbook(); await wb.xlsx.load(buf);
  const sheets = {}; let cachedHits = 0, formulaCells = 0;
  wb.eachSheet(ws => {
    const rows = [];
    ws.eachRow({ includeEmpty: true }, (row, rn) => {
      const arr = [];
      row.eachCell({ includeEmpty: true }, (c, cn) => {
        let v = c.value;
        if (c.formula) { formulaCells++; if (c.result !== undefined && c.result !== null && typeof c.result !== 'object') { v = c.result; cachedHits++; } else v = '=' + c.formula.replace(/(^|[^A-Za-z_.])N\(/g, '$1(0+'); }
        else if (v && typeof v === 'object') { if (v.richText) v = v.richText.map(x => x.text).join(''); else if (v.result !== undefined) v = v.result; else if (!(v instanceof Date)) v = null; }
        arr[cn - 1] = v === undefined ? null : v;
      });
      rows[rn - 1] = arr;
    });
    for (let i = 0; i < rows.length; i++) if (!rows[i]) rows[i] = [];
    sheets[ws.name] = rows;
  });
  const need = ['Final Comparables', 'Summary', 'Search Criteria', 'Tested Party'];
  for (const n of need) if (!sheets[n]) throw new Error(`This does not look like a BenchVerse benchmarking workbook – sheet “${n}” is missing.`);
  progress && progress(cachedHits < formulaCells * 0.5 ? 'Recalculating benchmarking formulas (this can take ~10 seconds)…' : 'Reading calculated values…');
  const hf = HyperFormula.buildFromSheets(sheets, { licenseKey: 'gpl-v3' });
  const val = (sheet, r, c) => { const v = hf.getCellValue({ sheet: hf.getSheetId(sheet), row: r, col: c }); return (v && typeof v === 'object') ? null : v; };
  const dims = n => hf.getSheetDimensions(hf.getSheetId(n));
  const B = {};
  // Summary
  const sm = {}; for (let r = 0; r < dims('Summary').height; r++) { const k = val('Summary', r, 0); if (k) sm[String(k).trim()] = val('Summary', r, 1); }
  B.testedParty = sm['Tested party']; B.testPeriod = sm['Test period (FY ending)']; B.pliName = sm['Profit level indicator'] || 'OP/OC'; B.rangeMethod = sm['Range method'];
  B.years = String(sm['Comparable years (weighted avg.)'] || '').split(',').map(s => s.trim()).filter(Boolean);
  B.summary = { n: sm['Number of comparables'], min: sm['Minimum'], lower: sm['Lower bound of range'], median: sm['Median'], mean: sm['Arithmetic mean'], upper: sm['Upper bound of range'], max: sm['Maximum'], tested: sm['Tested party PLI (test period)'], result: sm['Result'] };
  B.reviewer = sm['Reviewed by']; B.reviewDate = sm['Date of review'];
  // Final comparables
  const fcN = 'Final Comparables'; const fd = dims(fcN); let hdr = -1;
  for (let r = 0; r < fd.height; r++) if (val(fcN, r, 0) === 'S.No') { hdr = r; break; }
  const yl = [2, 6, 10].map(c => val(fcN, hdr - 1, c)).filter(Boolean);
  if (!B.years.length) B.years = yl;
  B.comps = [];
  for (let r = hdr + 1; r < fd.height; r++) {
    const a = val(fcN, r, 0), nm = val(fcN, r, 1); if (typeof a !== 'number' || !nm) { if (B.comps.length) break; else continue; }
    const yrs = [0, 1, 2].map(k => { const b = 2 + 4 * k; return { label: yl[k], or: val(fcN, r, b), oc: val(fcN, r, b + 1), cogs: val(fcN, r, b + 2), ta: val(fcN, r, b + 3) }; }).filter(y => typeof y.or === 'number' && typeof y.oc === 'number');
    B.comps.push({ name: String(nm).trim(), years: yrs, sumOr: val(fcN, r, 14), sumOc: val(fcN, r, 15), opoc: val(fcN, r, 19), opor: val(fcN, r, 20), berry: val(fcN, r, 21), opta: val(fcN, r, 22) });
  }
  // Search criteria
  B.criteria = []; const sc = 'Search Criteria'; const sd = dims(sc);
  for (let r = 0; r < sd.height; r++) { const a = String(val(sc, r, 0) || ''); if (/^Criteria\s*\d+/i.test(a)) B.criteria.push({ sno: a, criteria: val(sc, r, 1), parameter: val(sc, r, 2), annexure: val(sc, r, 3), evaluated: val(sc, r, 4), accepted: val(sc, r, 5), rejected: val(sc, r, 6) }); }
  B.criteria.forEach((c, i) => { if (c.evaluated > 0 && !c.accepted && !c.rejected && B.criteria[i + 1]) { c.accepted = B.criteria[i + 1].evaluated; c.rejected = c.evaluated - c.accepted; } });
  // Qualitative
  const qn = 'A8 Qualitative'; B.qual = {};
  if (sheets[qn]) { const qd = dims(qn); for (let r = 0; r < qd.height; r++) { const nm = val(qn, r, 1), st = val(qn, r, 3); if (nm && (st === 'Accepted' || st === 'Rejected')) B.qual[String(nm).trim()] = { profile: String(val(qn, r, 2) || '').trim(), status: st, remarks: val(qn, r, 4) }; } }
  B.comps.forEach(c => { const q = B.qual[c.name]; c.profile = q ? q.profile : ''; });
  // Tested party sheet
  const tn = 'Tested Party'; const td = dims(tn); const rows = []; let yearsPL = [], unit = 1, section = '';
  unit = parseFloat(val(tn, 2, 1)) || 1;
  for (let r = 0; r < td.height; r++) { const k = val(tn, r, 0); if (!k) continue; const v1 = val(tn, r, 1), v2 = val(tn, r, 2); if (/^STATEMENT OF PROFIT/i.test(k)) { yearsPL = [v1, v2].filter(Boolean); section = 'pl'; continue; } if (/^BALANCE SHEET/i.test(k)) { section = 'bs'; continue; } if (/^CLIENT-SPECIFIC/i.test(k)) { section = 'cs'; continue; } rows.push({ label: String(k).trim(), v: [v1, v2], section }); }
  const row = re => rows.find(x => re.test(x.label));
  const vals = re => { const x = row(re); return x ? x.v.map(v => (typeof v === 'number' ? v : null)) : [null, null]; };
  const nY = yearsPL.length || 2;
  B.unitLabel = unit === 0.01 ? 'INR lakhs' : unit === 1 ? 'INR crore' : 'statement units';
  B.pl = { years: yearsPL, rows: rows.filter(x => x.section === 'pl').map(x => ({ label: x.label, v: x.v.slice(0, nY) })), or: vals(/^Operating revenue \(OR\)/).slice(0, nY), oc: vals(/^Operating cost \(OC\)/).slice(0, nY), op: vals(/^Operating profit \(OP\)/).slice(0, nY) };
  B.tested = { opoc: vals(/^OP \/ OC/)[0], opor: vals(/^OP \/ OR/)[0], oc: vals(/^Operating cost \(OC\)/)[0], or: vals(/^Operating revenue \(OR\)/)[0], op: vals(/^Operating profit \(OP\)/)[0], berry: vals(/^Berry/)[0], opta: vals(/^OP \/ Total assets/)[0] };
  const bsRow = re => { const x = rows.find(y => y.section === 'bs' && re.test(y.label)); return x ? { label: x.label, v: x.v.slice(0, nY) } : null; };
  B.assets = { years: yearsPL, tangible: [bsRow(/^Property, plant/), bsRow(/^Capital work/)].filter(Boolean), intangible: [bsRow(/^Intangible assets/)].filter(Boolean) };
  B.assets.tangible.push({ label: 'Total tangible assets', v: B.assets.tangible.map(x => x.v).reduce((a, b) => a.map((q, i) => q + (b[i] || 0)), Array(nY).fill(0)) });
  // Method & filters + control sheet
  B.defs = {}; if (sheets['Method & Filters']) { const md = dims('Method & Filters'); for (let r = 0; r < md.height; r++) { const k = val('Method & Filters', r, 0), v = val('Method & Filters', r, 1); if (k && v) B.defs[String(k).trim()] = String(v); } }
  // PLI matrix – indian range rows
  B.matrix = {}; if (sheets['PLI & Range Matrix']) { const mn = 'PLI & Range Matrix'; const mdm = dims(mn); let cur = ''; for (let r = 0; r < mdm.height; r++) { const a = String(val(mn, r, 0) || ''); if (val(mn, r, 1) === 'Lower') { cur = a; continue; } if (cur && /^Indian range/.test(a)) { B.matrix[cur] = { lower: val(mn, r, 1), median: val(mn, r, 2), upper: val(mn, r, 3), tested: val(mn, r, 4), result: val(mn, r, 5) }; cur = ''; } } }
  B.recalculated = cachedHits < formulaCells * 0.5;
  hf.destroy();
  return B;
}
module.exports = { parseCSV, parse3CEB, parseBench, detectClause };
