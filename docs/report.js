/* BenchVerse report engine - shared by the renderer (UI/preview) and main process (docx/pdf). */
(function (root, factory) { if (typeof module === 'object' && module.exports) module.exports = factory(); else root.Report = factory(); })(typeof self !== 'undefined' ? self : this, function () {

const CATS = {
  static:   { label: 'Static Library',       note: 'Rarely changes – same for every client', color: '#6C8CFF' },
  industry: { label: 'Industry Pack',        note: 'Changes by industry, constant within an industry', color: '#2DD4BF' },
  far:      { label: 'FAR Library',          note: 'Mostly constant when the Indian AE is the tested party', color: '#F5A524' },
  group:    { label: 'Group & AE Profile',   note: 'Constant for a group and its AEs', color: '#C084FC' },
  client:   { label: 'Engagement Data',      note: 'Changes for every client / year (auto-filled from uploads)', color: '#FB7185' },
};
const METHOD_MAP = [[/transactional net margin|tnmm/i, 'TNMM'], [/comparable uncontrolled|cup/i, 'CUP'], [/resale price|rpm/i, 'RPM'], [/cost plus|cpm/i, 'CPM'], [/profit split|psm/i, 'PSM'], [/other/i, 'Other Method']];
const mapMethod = s => { s = String(s || ''); for (const [r, m] of METHOD_MAP) if (r.test(s)) return m; return s || 'n/a'; };

// ---------- formatting ----------
const inr = (n, dp = 0) => (n === null || n === undefined || isNaN(n)) ? '-' : Number(n).toLocaleString('en-IN', { minimumFractionDigits: dp, maximumFractionDigits: dp });
const pct = (x, dp = 2) => (x === null || x === undefined || isNaN(x)) ? 'n/a' : (x * 100).toFixed(dp) + '%';
const esc = s => String(s ?? '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
const cell = s => String(s ?? '').replace(/\|/g, '/').replace(/\r?\n+/g, ' ').trim();
const tbl = (head, rows) => '| ' + head.map(cell).join(' | ') + ' |\n| ' + head.map(() => '---').join(' | ') + ' |\n' + rows.map(r => '| ' + r.map(cell).join(' | ') + ' |').join('\n') + '\n';
const getPath = (o, p) => p.reduce((a, k) => (a == null ? undefined : a[k]), o);
const setPath = (o, p, v) => { let a = o; for (let i = 0; i < p.length - 1; i++) { if (a[p[i]] == null || typeof a[p[i]] !== 'object') a[p[i]] = {}; a = a[p[i]]; } a[p[p.length - 1]] = v; };
const fill = (tpl, vars) => String(tpl || '').replace(/\{\{(\w+)\}\}/g, (m, k) => (vars[k] !== undefined && vars[k] !== null && vars[k] !== '') ? vars[k] : m);
const titleCase = s => String(s || '').toLowerCase().replace(/\b([a-z])/g, c => c.toUpperCase());

// ---------- AE name matching ----------
const normName = s => String(s || '').toLowerCase().replace(/\(.*?\)/g, ' ').replace(/[^a-z0-9 ]/g, ' ').replace(/\b(ltda|ltd|limited|llc|inc|sas|sarl|srl|sro|s r o|sa|spa|s p a|kk|a s|as|au|s a u|s a m|sam|unipessoal lda|lda|co|de cv|sa de cv)\b/g, ' ').replace(/\s+/g, ' ').trim();
const tokens = s => new Set(normName(s).split(' ').filter(Boolean));
function similarity(a, b) { const A = tokens(a), B = tokens(b); if (!A.size || !B.size) return 0; let i = 0; A.forEach(t => { if (B.has(t)) i++; }); return i / (A.size + B.size - i); }
function matchAE(name, canon) {
  const n = normName(name); let best = null, bs = 0;
  for (const c of canon) { if (normName(c) === n) return c; const s = similarity(c, name); if (s > bs) { bs = s; best = c; } }
  return bs >= 0.6 ? best : null;
}
const relClause = t => {
  t = String(t || '').toLowerCase();
  if (/^one enterprise holds[\s\S]*voting power in the other/.test(t)) return '92A(2)(a)';
  if (/any person or enterprise holds[\s\S]*each of such/.test(t)) return '92A(2)(b)';
  if (/loan|advanced/.test(t)) return '92A(2)(c)/(d)'; if (/guarantee/.test(t)) return '92A(2)(e)';
  if (/appoint|board|governing body/.test(t)) return '92A(2)(f)'; if (/90 per cent|raw materials/.test(t)) return '92A(2)(h)/(i)';
  return '92A(2)';
};

// ---------- model ----------
function addrOf(r) { return ['Flat / Door / Building', 'Road / Street / Block / Sector', 'Area / Locality', 'Post Office', 'District', 'State', 'PIN Code', 'ZIP Code'].map(k => (r[k] || '').toString().trim()).filter(x => x && !/^(na|n\/a|nil|-)$/i.test(x)).join(', '); }
function natureLabel(src, r, fyEnd) {
  const t = String(r.Type || '').toLowerCase(), d = String(r.Description || r['Description of the transaction'] || pick(r, /description|nature/i) || '').trim();
  if (src === 'c11a') return /debit/.test(t) ? 'Debit Note on Purchase of Raw Material' : /purchase/.test(t) ? 'Purchase of Raw Material' : d || r.Type;
  if (src === 'c11b') return /credit/.test(t) ? 'Credit Note on Sale of Finished Goods' : /sold|sale/.test(t) ? 'Sale of Finished Goods' : d || r.Type;
  if (src === 'c13') return /provided/.test(t) ? 'Provision of Services' : /availed/.test(t) ? 'Receiving of Services' : d || r.Type;
  if (src === 'c19') { const x = (d || r.Type || '').toLowerCase(); if (x === 'receivable') return `Closing Balance / Receivables as on ${fyEnd}`; if (x === 'payable') return `Closing Balance / Payables as on ${fyEnd}`; return titleCase(d || r.Type); }
  return d || r.Type || 'Transaction';
}
const pick = (r, re) => { const k = Object.keys(r).find(x => re.test(x)); return k ? r[k] : ''; };
const SRC_LABEL = { c11c: 'Clause 11C – Other tangible property', c12: 'Clause 12 – Intangible property', c14: 'Clause 14 – Lending / borrowing', c15: 'Clause 15 – Guarantees', c16: 'Clause 16 – Securities / equity', c17: 'Clause 17 – Cost contribution arrangements', c18: 'Clause 18 – Business restructuring', c20: 'Clause 20 – Deemed international transactions', c21: 'Clause 21 – AEs (SDT)', c22a: 'Clause 22A – Transfer of goods / services', c22b: 'Clause 22B – Acquisition of goods / services', c23: 'Clause 23 – Business transacted (80IA(10)/10AA)', c24: 'Clause 24 – Section 115BAB(6)', c25: 'Clause 25 – Section 115BAE(4)', c26: 'Clause 26 – Other SDT', c11a: 'Clause 11A – Raw material / consumables', c11b: 'Clause 11B – Traded / finished goods', c13: 'Clause 13 – Services', c19: 'Clause 19 – Other transactions' };
const num = v => { const n = parseFloat(String(v ?? '').replace(/,/g, '')); return isNaN(n) ? 0 : n; };

function buildModel(p, m) {
  const U = p.uploads || {}, I = p.inputs || {}, F = (U.form3ceb && U.form3ceb.data) || {}, B = (U.bench && U.bench.data) || null;
  const mod = { F, B, warnings: [] };
  mod.company = F.name || (B && B.testedParty) || 'The Company';
  mod.short = I.short || mod.company.replace(/\b(private|limited|pvt|ltd)\b\.?/gi, m2 => m2).split(/\s+/).filter(Boolean).map(w => w[0].toUpperCase()).join('');
  mod.fy = F.fy || ''; mod.pfy = F.pfy || ''; mod.ay = F.ay || ''; mod.fyEnd = F.fyEnd || '';
  mod.nature = F.nature || ''; mod.natureLower = (F.nature || 'its business').toLowerCase(); mod.nic = F.nic || '';
  mod.aggregate = F.aggregate || 0;
  mod.group = I.group || (mod.company.split(/\s+/)[0] ? titleCase(mod.company.split(/\s+/)[0]) + ' Group' : 'the Group');
  // AEs
  const c10 = (U.c10 && U.c10.rows) || [];
  const canon = c10.map(r => r[Object.keys(r)[0]]).filter(Boolean).map(s => s.replace(/\s+/g, ' ').trim());
  const aes = {}; const order = [];
  const ae = n => { if (!aes[n]) { aes[n] = { name: n, relText: '', business: '', countries: new Set(), addrs: [], ids: [], txns: {}, inC10: canon.includes(n) }; order.push(n); } return aes[n]; };
  c10.forEach(r => { const k = Object.keys(r); const n = (r[k[0]] || '').replace(/\s+/g, ' ').trim(); if (!n) return; const a = ae(n); a.relText = (r[k[1]] || '').replace(/;\s*or\s*$/i, '').trim(); a.business = (r[k[2]] || '').replace(/Enginnering/g, 'Engineering').trim(); a.inC10 = true; });
  let totalCsv = 0; mod.txnCount = 0; const methods = {}; const classesByMethod = {};
  ['c11a', 'c11b', 'c11c', 'c12', 'c13', 'c14', 'c15', 'c16', 'c17', 'c18', 'c19', 'c20'].forEach(src => {
    const rows = (U[src] && U[src].rows) || [];
    rows.forEach(r => {
      const raw = String(pick(r, /name of the associated enterprise/i) || pick(r, /^name/i) || '').replace(/\s+/g, ' ').trim(); if (!raw) return;
      const mt = matchAE(raw, canon); const a = ae(mt || raw); if (!mt) { a.inC10 = false; mod.warnings.push(`AE “${raw}” (${src.toUpperCase()}) is not listed in Clause 10.`); }
      if (r['Country/Region']) a.countries.add(String(r['Country/Region']).trim());
      const ad = addrOf(r); if (ad && !a.addrs.includes(ad)) a.addrs.push(ad);
      const id = r['Tax Identification Number'] || r['Permanent account number'] || r['Unique Identification Number']; if (id && !a.ids.includes(String(id))) a.ids.push(String(id));
      const amt = num(pick(r, /as per the books of account/i) || pick(r, /amount|value/i)); const meth = mapMethod(pick(r, /method/i));
      const nat = natureLabel(src, r, mod.fyEnd); const key = nat + '||' + meth;
      (a.txns[key] = a.txns[key] || { src, nature: nat, method: meth, amount: 0, amtType: r['Amount Type'] || '' }).amount += amt;
      totalCsv += amt; mod.txnCount++; methods[meth] = (methods[meth] || 0) + amt;
      const cls = { 'Purchase of Raw Material': 'purchase of raw materials', 'Debit Note on Purchase of Raw Material': 'purchase of raw materials', 'Sale of Finished Goods': 'sale of finished goods', 'Credit Note on Sale of Finished Goods': 'sale of finished goods', 'Provision of Services': 'provision of services to AEs', 'Receiving of Services': 'receipt of services from AEs' }[nat] || (src === 'c19' ? (/dividend/i.test(nat) ? 'dividend' : 'year-end receivable / payable balances') : nat.toLowerCase());
      (classesByMethod[meth] = classesByMethod[meth] || new Set()).add(cls);
    });
  });
  mod.aes = order.map(n => { const a = aes[n]; a.list = Object.values(a.txns); a.total = a.list.reduce((s, t) => s + t.amount, 0); a.country = [...a.countries][0] || ''; a.address = a.addrs[0] || ''; a.relClause = relClause(a.relText);
    const dir = (m.aeDir && (m.aeDir[normName(n)] || m.aeDir[n])) || {}; a.dirCountry = dir.country || ''; a.dirAddress = dir.address || ''; a.dirBusiness = dir.business || ''; a.dirNote = dir.note || '';
    if (a.countries.size > 1) mod.warnings.push(`${n}: inconsistent country across CSVs (${[...a.countries].join(' / ')}).`);
    return a; });
  mod.sdt = []; ['c22a', 'c22b', 'c23', 'c24', 'c25', 'c26'].forEach(src => { ((U[src] && U[src].rows) || []).forEach(r => { const k0 = Object.keys(r)[0]; const nm = String(pick(r, /name/i) || r[k0] || '').replace(/\s+/g, ' ').trim(); mod.sdt.push({ src, ae: nm || '—', nature: natureLabel(src, r, mod.fyEnd), amount: num(pick(r, /as per the books of account/i) || pick(r, /amount|value/i)), method: mapMethod(pick(r, /method/i)) }); }); });
  mod.sdtAEs = ((U.c21 && U.c21.rows) || []).map(r => { const k = Object.keys(r); return { name: String(r[k[0]] || '').replace(/\s+/g, ' ').trim(), relText: String(r[k[1]] || '').trim(), business: String(r[k[2]] || '').trim() }; }).filter(x => x.name);
  mod.transacting = mod.aes.filter(a => a.list.length);
  mod.totalCsv = totalCsv; mod.methods = methods; mod.classesByMethod = Object.fromEntries(Object.entries(classesByMethod).map(([k, v]) => [k, [...v]]));
  if (mod.aggregate && totalCsv && Math.abs(mod.aggregate - totalCsv) > 1) mod.warnings.push(`CSV transactions total INR ${inr(totalCsv)} vs Form 3CEB Clause 8 aggregate INR ${inr(mod.aggregate)} (difference INR ${inr(totalCsv - mod.aggregate)}).`);
  if (B && F.pyEnd && B.testPeriod && F.fyEnd && !String(B.testPeriod).includes(String(F.fyEnd).slice(-4))) mod.warnings.push(`Form 3CEB year (${F.fy}) differs from the benchmarking test period (${B.testPeriod}).`);
  // benchmarking
  if (B) {
    const c = B.comps || []; const n = c.length;
    const small = (arr, k) => [...arr].sort((a, b) => a - b)[Math.max(1, k) - 1];
    const calc = (vals, lo, hi) => n >= 6 ? { lower: small(vals, Math.ceil(lo * n - 1e-9)), upper: small(vals, Math.ceil(hi * n - 1e-9)) } : { lower: vals.reduce((a, b) => a + b, 0) / n, upper: vals.reduce((a, b) => a + b, 0) / n };
    const med = a => { const s = [...a].sort((x, y) => x - y), k = s.length >> 1; return s.length % 2 ? s[k] : (s[k - 1] + s[k]) / 2; };
    const ocs = c.map(x => x.opoc).filter(v => typeof v === 'number'), ors = c.map(x => x.opor).filter(v => typeof v === 'number');
    mod.range = { n, opoc: { ...calc(ocs, .35, .65), median: med(ocs), mean: ocs.reduce((a, b) => a + b, 0) / (ocs.length || 1) }, opor: { ...calc(ors, .35, .65), median: med(ors), mean: ors.reduce((a, b) => a + b, 0) / (ors.length || 1) } };
    if (B.summary && typeof B.summary.lower === 'number' && Math.abs(B.summary.lower - mod.range.opoc.lower) > 1e-6) mod.warnings.push('Computed arm’s length range differs from the workbook Summary – please verify.');
    mod.tp = B.tested || {};
    const pli = mod.tp.opoc; mod.result = typeof pli !== 'number' ? 'n/a' : pli < mod.range.opoc.lower ? 'below' : pli > mod.range.opoc.upper ? 'above' : 'within';
    if (n < 6) mod.warnings.push('Fewer than six comparables – arithmetic mean rule applies.');
  }
  mod.vars = { company: mod.company, short: mod.short, group: mod.group, parent: I.parent || (mod.aes.slice().sort((a, b) => b.total - a.total)[0] || {}).name || 'the parent AE', fy: mod.fy, pfy: mod.pfy, fyEnd: mod.fyEnd, ay: mod.ay, natureLower: mod.natureLower, database: I.database || (m.firm && m.firm.database) || 'CMIE Prowess', compYears: B ? (B.years || []).join(', ') : '', pliName: B ? B.pliName : 'OP/OC', characterisation: I.characterisation || ('a routine manufacturer of ' + mod.natureLower.replace(/^manufacture of /, '')), address: F.address || '', pan: F.pan || '' };
  return mod;
}

// ---------- sections ----------
function buildSections(p, m) {
  const mod = buildModel(p, m); const I = p.inputs || {}; const V = mod.vars; const B = mod.B; const S = (m.static || {}); const needs = [];
  const sec = []; const add = (id, title, cat, md, extra = {}) => sec.push({ id, title, cat, md, ...extra });
  const need = (o) => { const cur = getPath({ p, m }, o.path); if (cur === undefined || cur === null || String(cur).trim() === '') needs.push({ required: true, ...o }); };
  const F = (t, extra) => fill(t, { ...V, ...(extra || {}) });
  const TODO = t => `*[To be provided: ${t}]*`;

  add('glossary', 'Glossary', 'static', F(S.glossary).replace(/^\s*\|/, '|').trimEnd() + `\n| **${V.short}** | ${V.company} |\n`);
  add('introduction', 'Introduction', 'static', F(S.introduction));

  // Background
  let bg = `## ${V.company}\n\n`;
  const inc = I.incorporation ? ` incorporated on ${I.incorporation}${I.roc ? ' and registered at ' + I.roc : ''}` : '';
  bg += `${V.company} (‘${V.short}’) is a ${(mod.F.status || 'company').toLowerCase()}${inc}. The company is engaged in ${mod.nature ? 'the ' + mod.nature.toLowerCase() : 'its business'}${mod.nic ? ' (NIC code ' + mod.nic + ')' : ''}. The registered office of the company is located at ${V.address || TODO('registered address')}. The Permanent Account Number of the company is ${V.pan || TODO('PAN')}.\n\n`;
  if (I.companyOverview) bg += I.companyOverview + '\n\n';
  if (I.capital) bg += I.capital + '\n\n';
  if (I.shareholders) { const rows = I.shareholders.split(/\n/).map(l => l.split('|').map(x => x.trim())).filter(r => r[0]); bg += '**Details of shareholders:**\n\n' + tbl(['List of Shareholders', 'No. of Shares', 'Shareholding (% of shares held)'], rows.map(r => [r[0], r[1] || '', r[2] || ''])) + '\n'; }
  if (B && B.pl) {
    const g = (re) => (B.pl.rows.find(r => re.test(r.label)) || { v: [null, null] }).v;
    const rows = [['Revenue from operations (OR)', 'rev', /^I\. Revenue/], ['Cost of materials consumed', 'a', /Cost of materials/], ['Changes in inventories', 'b', /Changes in inventor/], ['Employee benefits expense', 'c', /Employee benefit/], ['Other expenses', 'd', /Other expenses/], ['Depreciation and amortisation expense', 'e', /Depreciation/]];
    const yrs = B.pl.years; const lines = rows.map(r => [r[0], ...g(r[2]).map(v => inr(v, 2))]);
    const oc = B.pl.oc, op = B.pl.op, orv = B.pl.or;
    lines.push(['**Total Operating Cost (OC)**', ...oc.map(v => '**' + inr(v, 2) + '**')]); lines.push(['**Operating Profit (OP)**', ...op.map(v => '**' + inr(v, 2) + '**')]);
    lines.push(['OP/OR %', ...op.map((v, i) => pct(v / orv[i]))]); lines.push(['OP/OC %', ...op.map((v, i) => pct(v / oc[i]))]);
    bg += `The financial performance of ${V.short} for the years ended ${yrs.join(' and ')} is summarised below (amounts in ${B.unitLabel}):\n\n` + tbl(['Particulars', ...yrs.map(y => y.replace('FY ', 'FY '))], lines);
  } else bg += TODO('financial summary – upload the benchmarking workbook');
  need({ id: 'inc', label: 'Date of incorporation', path: ['p', 'inputs', 'incorporation'], type: 'text', hint: 'e.g. 14 March 2012', section: 'Background' });
  need({ id: 'roc', label: 'ROC where registered', path: ['p', 'inputs', 'roc'], type: 'text', hint: 'e.g. ROC-Chennai', section: 'Background' });
  need({ id: 'cap', label: 'Share capital paragraph', path: ['p', 'inputs', 'capital'], type: 'area', hint: 'As on 31 March …, the authorised share capital of … is INR … comprising …', section: 'Background' });
  need({ id: 'sh', label: 'Shareholders (one per line: Name | No. of shares | %)', path: ['p', 'inputs', 'shareholders'], type: 'area', hint: 'Novares Group SAS | 1,98,090 | 100.00%', section: 'Background' });
  add('background', 'Background', 'client', bg);

  // Group
  const gkey = Object.keys(m.group || {}).find(k => k.toLowerCase().startsWith((I.group || V.group).toLowerCase().replace(/ group$/, '')));
  const G = (gkey && m.group[gkey]) || {};
  if (!G.overview) need({ id: 'grp', label: `Group overview for “${V.group}”`, path: ['m', 'group', V.group, 'overview'], type: 'area', hint: 'Who the group is, business lines, global footprint, headcount, key facts (saved to Master Data → Group & AE Profiles for reuse).', section: 'Group Structure', saveMaster: true });
  if (G.parent && !I.parent) V.parent = G.parent;
  add('group', 'Group Structure', 'group', `## ${V.group} – Overview\n\n` + (G.overview ? F(G.overview) : TODO('group overview – Master Data → Group & AE Profiles')) + (G.structure ? `\n\n## Group Structure\n\n${F(G.structure)}` : ''));

  // AEs
  let ae = `## Associated Enterprises (‘AE’)\n\n${V.short} is associated with the following ${mod.aes.length} enterprises as disclosed in Clause 10 of Form 3CEB. Of these, ${mod.transacting.length} entered into international transactions with ${V.short} during FY ${V.fy}.\n\n`;
  mod.aes.forEach((a, i) => {
    const country = a.dirCountry || a.country || TODO('country'); const addr = a.dirAddress || a.address || TODO('address – Master Data → AE Directory');
    const rel = a.relText ? `As per Section ${a.relClause} of the Act, ${a.relText.replace(/^one enterprise|^any person or enterprise/i, x => x.toLowerCase())}. Accordingly, ${a.name} is an associated enterprise of ${V.short}.` : TODO('nature of relationship');
    ae += `### ${i + 1}. ${a.name}\n\n` + tbl(['Particulars', 'Details'], [['**Name**', a.name], ['**Address**', addr], ['**Country of tax residence**', country], ['**Nature of business of AE**', a.dirBusiness || a.business || TODO('business')], [`**Relationship with ${V.short}**`, rel]]) + '\n';
  });
  add('aes', 'Associated Enterprises', 'group', ae);

  // ITs
  let its = `During the financial year ${V.fy}, ${V.short} had the following international transactions (‘ITs’) with its associated enterprises (‘AEs’). The aggregate value of all international transactions entered into by ${V.short} in FY ${V.fy} amounts to **INR ${inr(mod.aggregate)}/-** as reported in Clause 8 of Form 3CEB.\n\n## ITs with ${V.short}\n\n`;
  mod.transacting.forEach((a, i) => { its += `### ${i + 1}. ${a.name.toUpperCase()}\n\n` + tbl(['S. No', 'Nature of Transaction', 'Amount (INR)', 'Method'], [...a.list.map((t, j) => [j + 1, t.nature, inr(t.amount), t.method]), ['', '**TOTAL**', '**' + inr(a.total) + '**', '']]) + '\n'; });
  add('its', 'Identification and Analysis of International Transactions', 'client', its);

  if (mod.sdt.length || mod.sdtAEs.length) {
    let sd = `${V.short} has also reported specified domestic transactions (‘SDTs’) in Part C of Form 3CEB for FY ${V.fy}, as summarised below.\n\n`;
    if (mod.sdtAEs.length) sd += '## Associated enterprises (specified domestic transactions)\n\n' + tbl(['S. No', 'Associated enterprise', 'Nature of relationship', 'Business'], mod.sdtAEs.map((a, i) => [i + 1, a.name, a.relText, a.business])) + '\n';
    if (mod.sdt.length) sd += '## Specified domestic transactions\n\n' + tbl(['S. No', 'Form 3CEB clause', 'Counterparty', 'Nature of transaction', 'Amount (INR)', 'Method'], [...mod.sdt.map((t, i) => [i + 1, SRC_LABEL[t.src], t.ae, t.nature, inr(t.amount), t.method]), ['', '', '', '**TOTAL**', '**' + inr(mod.sdt.reduce((a, t) => a + t.amount, 0)) + '**', '']]);
    add('sdt', 'Specified Domestic Transactions', 'client', sd);
  }
  // Industry
  const iname = I.industry; const pack = iname && (m.industry || {})[iname];
  if (!pack) need({ id: 'ind', label: 'Industry Overview text', path: ['m', 'industry', iname || 'New Industry'], type: 'area', hint: 'Global & Indian industry overview, market size, growth drivers, key players (saved as an Industry Pack for reuse).', section: 'Industry Overview', saveMaster: true, pickIndustry: true });
  add('industry', 'Industry Overview', 'industry', `## TP Regulations\n\nAs per the TP Regulations, every person who has entered into an IT shall keep and maintain, inter alia, information and documents giving a broad description of the industry in which the assessee operates. The TP Regulations also prescribe that the comparability of an IT with an uncontrolled transaction shall be judged with reference to the conditions prevailing in the markets in which the respective parties to the transactions operate. Hence, an overview of the industry is essential for the transfer pricing analysis.\n\n` + (pack ? F(pack) : TODO('industry overview – select an Industry Pack or add one in Master Data')));

  // FAR
  const fname = I.farProfile || Object.keys(m.far || {})[0]; const farTpl = (m.far || {})[fname];
  if (!farTpl) need({ id: 'far', label: 'FAR analysis text', path: ['m', 'far', fname || 'New FAR profile'], type: 'area', hint: 'Functions, assets, risks, characterisation (use {{short}}, {{parent}}, {{group}}, {{assetsTable}}).', section: 'FAR Analysis', saveMaster: true });
  let assets = '';
  if (B && B.assets) assets = '### 1. Tangible Assets\n\n' + F(`The net block of tangible fixed assets of {{short}} as on the balance sheet date is summarised below (${B.unitLabel}):\n\n`) + tbl(['Particulars', ...B.assets.years], B.assets.tangible.map(r => [r.label, ...r.v.map(v => inr(v, 2))])) + '\n### 2. Intangible Assets\n\n' + tbl(['Particulars', ...B.assets.years], B.assets.intangible.map(r => [r.label, ...r.v.map(v => inr(v, 2))]));
  else assets = TODO('assets table – upload the benchmarking workbook');
  add('far', 'FAR Analysis', 'far', farTpl ? F(farTpl, { assetsTable: assets }) : TODO('FAR analysis'));

  // Economic analysis
  let ec = `## Summary of International Transactions\n\nThe summary of ITs entered into by ${V.short} with its AEs during FY ${V.fy} is as follows.\n\n### Summary by Associated Enterprise\n\n` + tbl(['S. No', 'Associated Enterprise', 'Country', 'No. of transactions', 'Amount (INR)', 'Method(s)'], [...mod.transacting.map((a, i) => [i + 1, a.name, a.dirCountry || a.country, a.list.length, inr(a.total), [...new Set(a.list.map(t => t.method))].join(' / ')]), ['', '**TOTAL**', '', '**' + mod.txnCount + '**', '**' + inr(mod.totalCsv) + '**', '']]);
  const byNat = {}; mod.transacting.forEach(a => a.list.forEach(t => { const k = t.nature.replace(/ as on .*$/, '') + '||' + t.method + '||' + t.src; byNat[k] = byNat[k] || { n: t.nature.replace(/ as on .*$/, ''), m: t.method, s: t.src, v: 0, c: 0 }; byNat[k].v += t.amount; byNat[k].c++; }));
  ec += `\n### Summary by Nature of Transaction and Method Used\n\n` + tbl(['Form 3CEB Clause', 'Nature of Transaction', 'No. of entries', 'Amount (INR)', '% of total', 'Method used (Form 3CEB)'], Object.values(byNat).sort((a, b) => a.s.localeCompare(b.s) || b.v - a.v).map(r => [SRC_LABEL[r.s], r.n, r.c, inr(r.v), pct(mod.totalCsv ? r.v / mod.totalCsv : 0, 1), r.m]));
  ec += `\n### Most Appropriate Method (MAM) Applied\n\n` + tbl(['Method', 'Amount (INR)', '% of total', 'Transactions covered'], Object.entries(mod.methods).sort((a, b) => b[1] - a[1]).map(([k, v]) => [k, inr(v), pct(mod.totalCsv ? v / mod.totalCsv : 0, 1), (mod.classesByMethod[k] || []).join('; ')]));
  add('economic', 'Economic Analysis', 'client', ec);

  add('mam', 'Most Appropriate Method', 'static', F(S.mam_general) + '\n\n' + F(S.guidance));

  // Applicability
  const used = Object.keys(mod.methods);
  const rowsM = [['CUP', 'CUP'], ['RPM', 'RPM'], ['Cost Plus', 'CPM'], ['Profit Split', 'PSM'], ['TNMM', 'TNMM'], ['Other Method as per Rule 10AB', 'Other Method']];
  const mlib = m.mam || {};
  const mj = I.mamJust || {}; rowsM.forEach(([lbl, k]) => { if (used.includes(k) && !(mj[k] || '').trim()) needs.push({ required: true, id: 'mam_' + k, label: `Justification of MAM – ${lbl}`, path: ['p', 'inputs', 'mamJust', k], type: 'area', prefill: mlib[k] || '', hint: `Confirm or edit why ${lbl} is the most appropriate method for: ${(mod.classesByMethod[k] || []).join('; ')}. Pre-filled from your Master Data library.`, section: 'Applicability of Method' }); });
  const txc = k => (mod.classesByMethod[k] || []).join(', ');
  let ap = `## Applicability of Transfer Pricing Method\n\nThis section considers the strengths and weaknesses of the possible transfer pricing methods and concludes whether each method is applicable to the international transactions of ${V.short} with its AEs, being: ${Object.keys(mod.classesByMethod).map(k => `${[...new Set(mod.classesByMethod[k])].join(', ')} (${k})`).join('; ') || '—'}.\n\n`;
  ap += tbl(['Method', 'Reason', 'Conclusion'], rowsM.map(([lbl, k]) => [`**${lbl}**`, F(mj[k] || mlib[k] || TODO('justification'), { txnClasses: txc(k) || 'the above transactions' }), used.includes(k) ? '**Accepted**' : '**Rejected**']));
  const tpp = I.testedPartyPara || `As ascertained from the FAR analysis, ${V.short} is characterised as ${V.characterisation} and bears normal risks. ${V.short} does not own any significant or unique intangibles, and reliable comparable data is readily available for Indian companies. **Accordingly, ${V.short} has been selected as the tested party for this analysis.**`;
  ap += '\n' + F(S.tested_party, { testedPartyPara: tpp });
  add('applicability', 'Applicability of Method and Selection of Tested Party', 'client', ap);

  // Search
  let se = F(S.search_intro) + '\n\n';
  if (B) {
    se += tbl(['S. No', 'Criteria', 'Parameter', 'Companies evaluated', 'Accepted', 'Rejected'], (B.criteria || []).map(c => [c.sno, c.criteria, c.parameter, inr(c.evaluated), inr(c.accepted), inr(c.rejected)])) + '\n';
    se += `To ensure comparability, the companies were quantitatively screened on economically significant financial data and ratios. Companies clearing the quantitative criteria were then analysed qualitatively by reviewing their business profiles, and only companies functionally comparable to ${V.short} were retained. The search resulted in **${B.comps.length} final comparable companies**.\n\n`;
  } else se += TODO('search trail – upload the benchmarking workbook') + '\n\n';
  se += '## Selection of Profit Level Indicator\n\n' + F(S.pli, { pliPara: `Considering the nature of the international transactions (${Object.values(mod.classesByMethod).flat().filter((x, i, a) => a.indexOf(x) === i).join('; ')}), ${V.short} operates as ${V.characterisation}, wherein value creation is primarily driven by the costs incurred in the course of its operations. Accordingly, **${V.pliName}** has been selected as the most appropriate PLI, as it directly links operating profitability to the cost base incurred for performing the functions and assuming routine risks.` });
  add('search', 'Search for Uncontrolled Comparables', 'client', se);

  // Results
  let rs = '';
  if (B) {
    const R = mod.range, c = B.comps;
    rs = `## Determination of Arm’s Length Results – External Comparables\n\nThe weighted-average results of the comparable companies for ${V.compYears} are given below. Workings of the operating margins of the comparables and their business descriptions are provided in the appendices.\n\n`;
    rs += tbl(['S. No', 'Company Name', 'OP/OC', 'OP/OR'], [...c.map((x, i) => [i + 1, x.name, pct(x.opoc), pct(x.opor)]), ['', '', '', ''], ['', '**35th Percentile**', '**' + pct(R.opoc.lower) + '**', '**' + pct(R.opor.lower) + '**'], ['', '**65th Percentile**', '**' + pct(R.opoc.upper) + '**', '**' + pct(R.opor.upper) + '**'], ['', '**Median**', '**' + pct(R.opoc.median) + '**', '**' + pct(R.opor.median) + '**'], ['', `**${V.short}’s Margin**`, '**' + pct(mod.tp.opoc) + '**', '**' + pct(mod.tp.opor) + '**']]);
    rs += `\n${R.n >= 6 ? `Since ${V.short} has ${R.n} comparable companies (six or more), the arm’s length range is determined as the 35th to 65th percentile under Rule 10CA(4) of the Rules.` : `Since the number of comparable companies is less than six, Rule 10CA(4) is not applicable; the ALP shall be the arithmetic mean of all the values in the dataset, and the variation between the ALP so determined and the price at which the international transaction was undertaken must not exceed 3% of the latter.`}\n\n`;
    rs += `Our analysis shows that the arm’s length range of the ${V.pliName} of the comparable companies is between **${pct(R.opoc.lower)}** and **${pct(R.opoc.upper)}** (median ${pct(R.opoc.median)}). `;
    rs += mod.result === 'within' ? `The ${V.short}’s margin of **${pct(mod.tp.opoc)}** lies within this range and therefore meets the arm’s length standard required under the Indian TP regulations.` : mod.result === 'above' ? `The operating margin of ${V.short} stands at **${pct(mod.tp.opoc)}**, which is higher than the upper end of the arm’s length range; the international transactions therefore meet the arm’s length standard and no transfer pricing adjustment is warranted.` : `The operating margin of ${V.short} stands at **${pct(mod.tp.opoc)}**, which is **below** the lower end of the arm’s length range. An adjustment to the median (indicatively INR ${inr(Math.abs((R.opoc.median - mod.tp.opoc) * (mod.tp.oc || 0) * 1e5))}) may be required.`;
    rs += `\n\nFurther, the comparables selected for analysis may perform additional functions (while being engaged in comparable lines of business), and the risk profiles of independent companies usually differ from that of ${V.short}. No adjustments have been made to account for such functional and risk differences between the tested party and the comparable companies, and ${V.short} reserves the right to undertake an adjustment for such differences (including differences in risks assumed and working capital employed), if warranted.\n`;
  } else rs = TODO('arm’s length results – upload the benchmarking workbook');
  add('results', 'Determination of Arm’s Length Results', 'client', rs);

  const outcome = !B ? 'the international transactions are at arm’s length.' : mod.result === 'below' ? `the operating margin of ${V.short} is below the arm’s length range and an adjustment may be required.` : `the international transactions undertaken by ${V.short} with its associated enterprises during the year ended ${V.fyEnd}, to the extent covered in this report, are at prices which comply with the ‘arm’s length price’ standard required by the Indian regulations.`;
  add('conclusion', 'Conclusion', 'client', F(S.conclusion, { conclusionOutcome: outcome }));
  add('disclaimer', 'Disclaimer', 'static', F(S.disclaimer));
  add('appA', 'Appendix A – Relevant Transfer Pricing Regulations', 'static', F(S.laws));

  // Appendix B
  let ab = TODO('upload the benchmarking workbook');
  if (B) {
    const rowsB = []; B.comps.forEach((c, i) => { c.years.forEach(y => { const op = y.or - y.oc; rowsB.push([i + 1, c.name, y.label, inr(y.or, 2), inr(y.oc, 2), inr(op, 2), pct(op / y.oc), pct(op / y.or)]); }); rowsB.push(['', `**${c.name} – weighted average**`, '', '**' + inr(c.sumOr, 2) + '**', '**' + inr(c.sumOc, 2) + '**', '**' + inr(c.sumOr - c.sumOc, 2) + '**', '**' + pct(c.opoc) + '**', '**' + pct(c.opor) + '**']); });
    ab = `Net cost plus (NCP) working of the final comparable companies (amounts in INR crore):\n\n` + tbl(['S. No', 'Company', 'Year', 'Operating revenue', 'Operating cost', 'Operating profit', 'OP/OC', 'OP/OR'], rowsB);
  }
  add('appB', 'Appendix B – NCP of Comparable Companies', 'client', ab);
  // Appendix C
  let ac = ''; 
  if (B) B.comps.forEach((c, i) => { const d = (m.comp || {})[c.name] || (c.profile && c.profile.length > 3 ? c.profile : ''); if (!d) need({ id: 'cmp' + i, label: `Business description – ${c.name}`, path: ['m', 'comp', c.name], type: 'area', hint: 'Short business profile of the comparable company (saved in the Comparable Library for reuse).', section: 'Appendix C', saveMaster: true }); ac += `### ${i + 1}. ${c.name}\n\n${d || TODO('business description')}\n\n`; });
  add('appC', 'Appendix C – Business Description of Comparable Companies', 'client', ac || TODO('upload the benchmarking workbook'));
  const mats = ['Form No. 3CEB filed for the year ended ' + V.fyEnd + (mod.F.ack ? ' (Acknowledgement No. ' + mod.F.ack + ')' : ''), 'Audited financial statements of ' + V.company + ' for the year ended ' + V.fyEnd, 'Intercompany transaction ledgers, agreements and supporting documents', B ? `Benchmarking study prepared using ${V.database} database – ${B.comps.length} comparable companies, years ${V.compYears}` : 'Benchmarking study', 'Income-tax Act, 1961 and Income-tax Rules, 1962; OECD Transfer Pricing Guidelines 2022', ...(I.materials || '').split('\n').filter(Boolean)];
  add('appD', 'Appendix D – Materials Relied Upon', 'client', mats.map(x => '- ' + x).join('\n'));
  // global needs
  if (!I.industry) needs.unshift({ id: 'indname', required: true, label: 'Industry of the client', path: ['p', 'inputs', 'industry'], type: 'combo', options: Object.keys(m.industry || {}), hint: 'Pick an existing Industry Pack or type a new industry name (e.g. Automotive Components).', section: 'Industry Overview' });
  // dedupe industry need when no name
  mod.needs = needs;
  return { sections: sec, needs, warnings: mod.warnings, model: mod };
}

// ---------- markdown-lite ----------
function inline(s) { const runs = []; const re = /(\*\*[^*]+\*\*|\*[^*]+\*)/g; let last = 0, mm; s = String(s); while ((mm = re.exec(s))) { if (mm.index > last) runs.push({ t: s.slice(last, mm.index) }); const x = mm[0]; if (x.startsWith('**')) runs.push({ t: x.slice(2, -2), b: 1 }); else runs.push({ t: x.slice(1, -1), i: 1 }); last = mm.index + x.length; } if (last < s.length) runs.push({ t: s.slice(last) }); return runs; }
function parseMd(md) {
  const L = String(md || '').replace(/\r/g, '').split('\n'); const out = []; let i = 0;
  while (i < L.length) {
    const l = L[i]; if (!l.trim()) { i++; continue; }
    let m = l.match(/^(#{2,4})\s+(.*)$/); if (m) { out.push({ t: 'h', l: m[1].length, text: m[2].trim() }); i++; continue; }
    if (/^\|/.test(l.trim())) { const rows = []; while (i < L.length && /^\|/.test(L[i].trim())) { const c = L[i].trim().replace(/^\||\|$/g, '').split('|').map(x => x.trim()); if (!c.every(x => /^:?-{3,}:?$/.test(x))) rows.push(c); i++; } out.push({ t: 'table', rows }); continue; }
    if (/^\s*[-*•]\s+/.test(l)) { const it = []; while (i < L.length && /^\s*[-*•]\s+/.test(L[i])) { it.push(L[i].replace(/^\s*[-*•]\s+/, '')); i++; } out.push({ t: 'ul', items: it }); continue; }
    if (/^\s*\d+[.)]\s+/.test(l) && !/^\d+\.\s+[A-Z][^.]{0,3}$/.test(l)) { const it = []; while (i < L.length && /^\s*\d+[.)]\s+/.test(L[i])) { it.push(L[i].replace(/^\s*\d+[.)]\s+/, '')); i++; } out.push({ t: 'ol', items: it }); continue; }
    const para = [l]; i++; while (i < L.length && L[i].trim() && !/^(#{2,4}\s|\||\s*[-*•]\s|\s*\d+[.)]\s)/.test(L[i])) { para.push(L[i]); i++; } out.push({ t: 'p', text: para.join(' ') });
  }
  return out;
}
const inl = s => inline(s).map(r => { let h = esc(r.t); if (r.b) h = `<strong>${h}</strong>`; if (r.i) h = `<em>${h}</em>`; return h; }).join('');
const isNum = s => /^[\s*]*[-–]?[\d,]+(\.\d+)?%?[\s*]*$/.test(s);
function mdToHtml(md) {
  return parseMd(md).map(b => {
    if (b.t === 'h') return `<h${b.l} class="md-h">${inl(b.text)}</h${b.l}>`;
    if (b.t === 'p') return `<p>${inl(b.text)}</p>`;
    if (b.t === 'ul') return `<ul>${b.items.map(x => `<li>${inl(x)}</li>`).join('')}</ul>`;
    if (b.t === 'ol') return `<ol>${b.items.map(x => `<li>${inl(x)}</li>`).join('')}</ol>`;
    if (b.t === 'table') { const [h, ...r] = b.rows; return `<div class="tw"><table><thead><tr>${h.map(c => `<th>${inl(c)}</th>`).join('')}</tr></thead><tbody>${r.map(row => `<tr>${row.map(c => `<td${isNum(c) ? ' class="n"' : ''}>${inl(c)}</td>`).join('')}</tr>`).join('')}</tbody></table></div>`; }
    return '';
  }).join('\n');
}

// ---------- theme ----------
const hex2rgb = h => { h = h.replace('#', ''); if (h.length === 3) h = h.split('').map(c => c + c).join(''); return [0, 2, 4].map(i => parseInt(h.slice(i, i + 2), 16)); };
const rgb2hex = a => '#' + a.map(v => Math.max(0, Math.min(255, Math.round(v))).toString(16).padStart(2, '0')).join('').toUpperCase();
const mix = (a, b, t) => rgb2hex(hex2rgb(a).map((v, i) => v * (1 - t) + hex2rgb(b)[i] * t));
function themeFrom(c) { c = /^#?[0-9a-f]{6}$/i.test(c || '') ? ('#' + c.replace('#', '')).toUpperCase() : '#2563EB'; const [r, g, b] = hex2rgb(c); const lum = (0.299 * r + 0.587 * g + 0.114 * b) / 255; return { primary: c, dark: mix(c, '#000000', .35), light: mix(c, '#FFFFFF', .88), band: mix(c, '#FFFFFF', .94), border: mix(c, '#FFFFFF', .6), onPrimary: lum > .62 ? '#111827' : '#FFFFFF' }; }

function tocOf(rep) { const toc = []; rep.sections.forEach(s => { toc.push({ l: 1, t: s.title, id: s.id }); parseMd(s.md).filter(b => b.t === 'h' && b.l === 2).forEach(h => toc.push({ l: 2, t: h.text, id: s.id + ':' + h.text })); }); return toc; }
function fontStack(f) { f = f || 'Book Antiqua'; const serif = /antiqua|palatino|cambria|times|georgia|garamond|bookman|constantia|baskerville|schoolbook|didot|century$/i.test(f); const alt = /antiqua|palatino/i.test(f) ? "'Palatino Linotype',Palatino,'URW Palladio L','Book Antiqua'," : ''; return `'${f}',${alt}${serif ? 'serif' : 'Calibri,Carlito,sans-serif'}`; }
function renderHTML(rep, opts) {
  opts = opts || {}; const T = themeFrom(opts.color); const pm = opts.pageMap || {}; const V = rep.model.vars; const firm = opts.firm || {};
  const toc = tocOf(rep); const part = opts.part || 'all'; const scr = !!opts.screen; const W = (x, c) => scr ? `<div class="paper ${c || ''}">${x}</div>` : x;
  const css = `
  :root{--p:${T.primary};--pd:${T.dark};--pl:${T.light};--pb:${T.band};--pbd:${T.border};--op:${T.onPrimary}}
  @page{size:A4;margin:20mm 16mm 20mm 16mm}
  *{box-sizing:border-box} body{font-family:${fontStack(opts.font)};font-size:10.5pt;line-height:1.5;color:#1f2933;margin:0}
  .cover{height:257mm;display:flex;flex-direction:column;justify-content:center;page-break-after:always;border-left:14px solid var(--p);padding-left:22mm}
  .cover img{max-width:70mm;max-height:34mm;object-fit:contain;margin-bottom:26mm;align-self:flex-start}
  .cover .kick{color:var(--p);font-weight:700;letter-spacing:.2em;font-size:10pt;text-transform:uppercase}
  .cover h1{font-size:30pt;line-height:1.15;margin:6mm 0 4mm;color:var(--pd)} .cover h2{font-size:17pt;font-weight:600;margin:0 0 20mm;color:#374151}
  .cover .meta{color:#4b5563;font-size:10.5pt;border-top:3px solid var(--p);padding-top:5mm;max-width:120mm}
  h1.sec{font-size:20pt;color:var(--pd);border-bottom:3px solid var(--p);padding-bottom:3mm;margin:0 0 6mm;page-break-before:always;break-after:avoid}
  .toc-h{font-size:20pt;color:var(--pd);border-bottom:3px solid var(--p);padding-bottom:3mm;margin:0 0 6mm;page-break-before:always}
  .toc div{display:flex;gap:6px;padding:1.5px 0;align-items:baseline} .toc .l1{font-weight:700;margin-top:3mm;color:var(--pd)} .toc .l2{padding-left:8mm;color:#374151}
  .toc .dots{flex:1;border-bottom:1px dotted #9ca3af;transform:translateY(-3px)}
  h2.md-h{font-size:14pt;color:var(--p);margin:7mm 0 2.5mm;break-after:avoid} h3.md-h{font-size:12pt;color:var(--pd);margin:5mm 0 2mm;break-after:avoid} h4.md-h{font-size:11pt;margin:4mm 0 1.5mm;break-after:avoid}
  p{margin:0 0 2.8mm;text-align:justify} ul,ol{margin:0 0 3mm;padding-left:7mm} li{margin-bottom:1.2mm;text-align:justify}
  .tw{margin:2mm 0 5mm} table{border-collapse:collapse;width:100%;font-size:9.5pt} th{background:var(--p);color:var(--op);text-align:left;padding:4px 6px;border:1px solid var(--p);font-weight:600}
  td{border:1px solid var(--pbd);padding:3.5px 6px;vertical-align:top} tr:nth-child(even) td{background:var(--pb)} td.n{text-align:right;white-space:nowrap} tr{break-inside:avoid}
  em{color:#b45309}
  @media screen{.paper{background:#fff;max-width:210mm;margin:0 auto 22px;padding:18mm 16mm;box-shadow:0 10px 40px rgba(0,0,0,.45);border-radius:3px}.paper.cp{padding:0}.paper .cover{height:auto;min-height:270mm;padding:18mm 16mm 18mm 20mm}.paper h1.sec,.paper .toc-h{page-break-before:auto}}`;
  let h = `<!doctype html><html><head><meta charset="utf-8"><title>${esc(rep.title)}</title><style>${css}${opts.extraCss || ''}</style></head><body>`;
  const coverH = `<section class="cover">${opts.logo ? `<img src="${opts.logo}">` : ''}<div class="kick">Transfer Pricing Documentation</div><h1>Transfer Pricing Report</h1><h2>${esc(V.company)}<br>Financial Year ${esc(V.fy)} &nbsp;|&nbsp; Assessment Year ${esc(V.ay)}</h2><div class="meta">Prepared under Section 92D of the Income-tax Act, 1961 read with Rule 10D of the Income-tax Rules, 1962<br>${firm.name ? 'Prepared by ' + esc(firm.name) + '<br>' : ''}Strictly private &amp; confidential</div></section>`;
  const tocH = `<div class="toc-h">Contents</div><div class="toc">${toc.map(e => `<div class="l${e.l}"><span>${esc(e.t)}</span><span class="dots"></span><span>${pm[e.id] || ''}</span></div>`).join('')}</div>`;
  if (part !== 'body') h += W(coverH, 'cp');
  if (part !== 'cover') { h += W(tocH); rep.sections.forEach(s => { h += W(`<h1 class="sec" id="${s.id}">${esc(s.title)}</h1>${mdToHtml(s.md)}`); }); }
  return h + '</body></html>';
}

return { CATS, fontStack, tocOf, buildModel, buildSections, parseMd, inline, mdToHtml, renderHTML, themeFrom, mix, inr, pct, esc, getPath, setPath, fill, normName, matchAE, mapMethod, tbl, titleCase };
});
