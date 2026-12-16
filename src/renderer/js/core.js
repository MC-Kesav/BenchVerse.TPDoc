const $ = (s, el = document) => el.querySelector(s), $$ = (s, el = document) => [...el.querySelectorAll(s)];
const esc = Report.esc, inr = Report.inr, pct = Report.pct;
const P_ = {
  dashboard: '<rect x="3" y="3" width="7" height="9" rx="2"/><rect x="14" y="3" width="7" height="5" rx="2"/><rect x="14" y="12" width="7" height="9" rx="2"/><rect x="3" y="16" width="7" height="5" rx="2"/>',
  master: '<ellipse cx="12" cy="5" rx="8" ry="3"/><path d="M4 5v6c0 1.7 3.6 3 8 3s8-1.3 8-3V5M4 11v6c0 1.7 3.6 3 8 3s8-1.3 8-3v-6"/>',
  upload: '<path d="M12 16V4M7 9l5-5 5 5M4 16v3a2 2 0 002 2h12a2 2 0 002-2v-3"/>',
  review: '<rect x="5" y="4" width="14" height="17" rx="2"/><path d="M9 4V3h6v1M9 13l2 2 4-4"/>',
  preview: '<path d="M2 12s3.5-7 10-7 10 7 10 7-3.5 7-10 7S2 12 2 12z"/><circle cx="12" cy="12" r="3"/>',
  export: '<path d="M12 4v12M7 11l5 5 5-5M4 20h16"/>',
  log: '<circle cx="12" cy="12" r="9"/><path d="M12 7v5l3 2"/>',
  plus: '<path d="M12 5v14M5 12h14"/>', trash: '<path d="M4 7h16M10 11v6M14 11v6M6 7l1 13h10l1-13M9 7V4h6v3"/>', check: '<path d="M5 12l5 5 9-10"/>',
  alert: '<path d="M12 3l10 18H2L12 3zM12 10v5M12 18v.5"/>', file: '<path d="M6 3h8l5 5v13H6zM14 3v5h5"/>', edit: '<path d="M4 20h4L19 9l-4-4L4 16v4zM13 7l4 4"/>',
  refresh: '<path d="M20 11a8 8 0 10-2 6M20 4v7h-7"/>', x: '<path d="M6 6l12 12M18 6L6 18"/>', chev: '<path d="M9 6l6 6-6 6"/>', spark: '<path d="M12 3l2 6 6 2-6 2-2 6-2-6-6-2 6-2z"/>',
  building: '<rect x="5" y="3" width="14" height="18" rx="1"/><path d="M9 7h2M13 7h2M9 11h2M13 11h2M10 21v-4h4v4"/>', pdf: '<path d="M6 3h8l5 5v13H6zM14 3v5h5M9 15h6M9 18h4"/>', word: '<path d="M6 3h8l5 5v13H6zM14 3v5h5M9 12l1.5 6 1.5-4 1.5 4 1.5-6"/>',
  image: '<rect x="3" y="4" width="18" height="16" rx="2"/><circle cx="9" cy="10" r="2"/><path d="M21 16l-5-5-8 9"/>', sheet: '<rect x="4" y="3" width="16" height="18" rx="2"/><path d="M4 9h16M4 15h16M10 3v18"/>', users: '<circle cx="9" cy="8" r="3.5"/><path d="M2 20c0-4 3-6 7-6s7 2 7 6M17 5a3.5 3.5 0 010 7M22 20c0-3-2-5-5-5.5"/>',
  link: '<path d="M10 14a4 4 0 005.7 0l3-3a4 4 0 00-5.7-5.7l-1 1M14 10a4 4 0 00-5.7 0l-3 3a4 4 0 005.7 5.7l1-1"/>', shield: '<path d="M12 3l8 3v6c0 5-3.5 8-8 9-4.5-1-8-4-8-9V6z"/><path d="M9 12l2 2 4-4"/>', folder: '<path d="M3 6a2 2 0 012-2h4l2 2h8a2 2 0 012 2v10a2 2 0 01-2 2H5a2 2 0 01-2-2z"/>', bolt: '<path d="M13 2L4 14h7l-1 8 9-12h-7z"/>',
};
const ic = (n, s = 18) => `<svg width="${s}" height="${s}" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round">${P_[n] || ''}</svg>`;
const uid = () => Math.random().toString(36).slice(2, 10);
const fmtTime = iso => new Date(iso).toLocaleString('en-IN', { day: '2-digit', month: 'short', year: 'numeric', hour: '2-digit', minute: '2-digit', second: '2-digit' });

const App = { S: null, defs: null, tab: 'dashboard', ver: 0, _rep: null, needsShown: {}, sub: {} };
const TABS = [['dashboard', 'Dashboard', 'dashboard'], ['master', 'Master Data', 'master'], ['uploads', 'Uploads', 'upload'], ['review', 'Review', 'review'], ['preview', 'Preview', 'preview'], ['export', 'Export', 'export'], ['log', 'Process Log', 'log']];
const cur = () => App.S.projects.find(p => p.id === App.S.currentId);
const master = () => App.S.master;

let saveT; function save() { App.ver++; App._rep = null; $('#savestate') && ($('#savestate').innerHTML = '<span class="dot" style="background:var(--warn);box-shadow:0 0 8px var(--warn)"></span>Saving…'); clearTimeout(saveT); saveT = setTimeout(async () => { await bv.saveStore(JSON.stringify(App.S)); $('#savestate') && ($('#savestate').innerHTML = '<span class="dot"></span>Saved locally'); }, 450); }
async function sha(s) { const b = await crypto.subtle.digest('SHA-256', new TextEncoder().encode(s)); return [...new Uint8Array(b)].map(x => x.toString(16).padStart(2, '0')).join(''); }
async function log(type, tab, msg) {
  const L = App.S.log; const e = { id: uid(), ts: new Date().toISOString(), type, tab, msg, project: cur() ? cur().name : '—', prev: L.length ? L[L.length - 1].hash : 'GENESIS', hash: '' };
  L.push(e); e.hash = await sha([e.prev, e.ts, e.type, e.tab, e.msg, e.project].join('|')); if (L.length > 6000) L.splice(0, L.length - 6000); save();
}
function toast(msg, kind = '', ms = 4200, action) {
  const t = document.createElement('div'); t.className = 'toast ' + kind; t.innerHTML = `<div>${ic(kind === 'ok' ? 'check' : kind === 'bad' ? 'x' : kind === 'warn' ? 'alert' : 'spark')}</div><div style="flex:1">${msg}</div>${action ? `<button class="btn sm" data-a>${action.label}</button>` : ''}`;
  if (action) $('[data-a]', t).onclick = () => { action.fn(); t.remove(); }; $('#toasts').appendChild(t); setTimeout(() => t.remove(), ms);
}
function modal({ title, sub, body, foot, wide }) {
  const root = $('#modal-root'); const el = document.createElement('div'); el.className = 'ov'; el.innerHTML = `<div class="modal" ${wide ? 'style="width:min(1050px,94vw)"' : ''}><div class="mh"><h2 style="font-size:18px">${title}</h2>${sub ? `<div style="color:var(--tx2);font-size:13px;margin-top:5px">${sub}</div>` : ''}</div><div class="mb">${body}</div><div class="mf">${foot || ''}</div></div>`;
  root.appendChild(el); el.close = () => el.remove(); return el;
}
const askConfirm = (title, msg, okLabel = 'Confirm') => new Promise(res => { const m = modal({ title, body: `<div style="color:var(--tx2)">${msg}</div>`, foot: `<button class="btn" data-n>Cancel</button><button class="btn pri" data-y>${okLabel}</button>` }); $('[data-n]', m).onclick = () => { m.close(); res(false); }; $('[data-y]', m).onclick = () => { m.close(); res(true); }; });

// ---------- report access ----------
function getReport() { if (!App._rep) { const p = cur(); const r = Report.buildSections(p, master()); const O = p.overrides || {}; r.final = r.sections.map(s => ({ ...s, auto: s.md, md: O[s.id] != null ? O[s.id] : s.md, edited: O[s.id] != null, stale: O[s.id] != null && p.snap && p.snap[s.id] !== undefined && p.snap[s.id] !== s.md, approved: !!(p.approved || {})[s.id] })); App._rep = r; } return App._rep; }
const themeColor = () => cur().themeOverride || (cur().uploads.logo && cur().uploads.logo.color) || '#2F8BFF';
const placeholdersIn = md => (String(md).match(/\[To be provided/g) || []).length;
function approvedCount() { const r = getReport(); return r.final.filter(s => s.approved).length; }

// ---------- needs modal ----------
function openNeeds(only) {
  const r = getReport(); const list = (only || r.needs); if (!list.length) { toast('Nothing is required right now – all inputs are filled.', 'ok'); return; }
  const grouped = {}; list.forEach(n => (grouped[n.section] = grouped[n.section] || []).push(n));
  const fld = (n, i) => { const cur0 = Report.getPath({ p: cur(), m: master() }, n.path); const v = (cur0 != null && String(cur0).trim()) ? cur0 : (n.prefill || '');
    const inp = n.type === 'area' ? `<textarea rows="${n.prefill ? 7 : 4}" data-i="${i}" placeholder="${esc(n.hint || '')}">${esc(v)}</textarea>` : n.type === 'combo' ? `<input data-i="${i}" list="dl${i}" value="${esc(v)}" placeholder="${esc(n.hint || '')}"><datalist id="dl${i}">${(n.options || []).map(o => `<option value="${esc(o)}">`).join('')}</datalist>` : `<input data-i="${i}" value="${esc(v)}" placeholder="${esc(n.hint || '')}">`;
    return `<div><label class="f">${esc(n.label)} ${n.path[0] === 'm' ? '<span class="tag" style="margin-left:6px">saved to Master Data</span>' : ''}</label>${inp}${n.hint ? `<div class="hint">${esc(n.hint)}</div>` : ''}</div>`; };
  let i = 0; const body = Object.entries(grouped).map(([g, arr]) => `<div class="grp-h">${esc(g)}</div>` + arr.map(n => fld(n, list.indexOf(n))).join('')).join('');
  const m = modal({ title: `${ic('spark', 20)} Input required from you`, sub: `${list.length} item${list.length > 1 ? 's' : ''} could not be derived from the uploaded files. Fill them in now (or skip – they appear as highlighted placeholders in the report).`, body, wide: true, foot: `<span class="hint" style="margin-right:auto">Master Data items are reused for future clients.</span><button class="btn" data-skip>Skip for now</button><button class="btn pri" data-save>${ic('check', 16)} Save &amp; apply</button>` });
  $('[data-skip]', m).onclick = () => m.close();
  $('[data-save]', m).onclick = () => { let n = 0; const root = { p: cur(), m: master() };
    const vals = {}; $$('[data-i]', m).forEach(el => vals[el.dataset.i] = el.value.trim());
    list.forEach((nd, idx) => { let v = vals[idx]; if (!v) return; let path = nd.path;
      if (nd.pickIndustry) { const nm = (list.find(x => x.id === 'indname') ? vals[list.indexOf(list.find(x => x.id === 'indname'))] : '') || cur().inputs.industry; if (nm) path = ['m', 'industry', nm]; }
      Report.setPath(root, path, v); n++; });
    const ind = list.find(x => x.id === 'indname'); if (ind && vals[list.indexOf(ind)]) cur().inputs.industry = vals[list.indexOf(ind)];
    save(); log('Input', 'Review', `Filled ${n} required input(s) via pop-up`); m.close(); toast(`${n} input${n === 1 ? '' : 's'} saved`, 'ok'); render(); };
}
function maybeNeeds(tabKey) { if (!cur()) return; const r = getReport(); if (r.needs.length && !App.needsShown[tabKey + cur().id]) { App.needsShown[tabKey + cur().id] = 1; openNeeds(); } }

// ---------- shell ----------
function progress() {
  const p = cur(), r = getReport(); const U = p.uploads, F = U.form3ceb && U.form3ceb.data;
  const slots = [['form3ceb'], ['c10'], ['bench'], ['logo']]; const cl = F ? F.clauses : {}; if (!F || cl.c11a !== false) slots.push(['c11a']); if (!F || cl.c11b !== false) slots.push(['c11b']); if (!F || cl.c13 !== false) slots.push(['c13']); if (!F || cl.c19 !== false) slots.push(['c19']); ['c11c', 'c12', 'c14', 'c15', 'c16', 'c17', 'c18', 'c20', 'c22a', 'c22b', 'c23', 'c24', 'c25', 'c26'].forEach(k => { if (F && cl[k] === true) slots.push([k]); });
  const up = { done: slots.filter(s => U[s[0]]).length, total: slots.length };
  const m = master(), mod = r.model; const checks = [];
  Object.keys(App.defs.static).forEach(k => checks.push(!!(m.static[k] || '').trim()));
  checks.push(!!(p.inputs.industry && (m.industry[p.inputs.industry] || '').trim())); checks.push(!!(m.far[p.inputs.farProfile || Object.keys(m.far)[0]]));
  checks.push(!!Object.keys(m.group).find(k => k.toLowerCase().startsWith((mod.vars.group || '').toLowerCase().replace(/ group$/, '')) ));
  Object.keys(mod.methods || {}).forEach(k => checks.push(!!((p.inputs.mamJust || {})[k] || '').trim()));
  if (mod.B) mod.B.comps.forEach(c => checks.push(!!((m.comp[c.name] || '').trim())));
  (mod.transacting || []).forEach(a => checks.push(!!(a.dirAddress || a.address)));
  const md = { done: checks.filter(Boolean).length, total: checks.length || 1 };
  const rv = { done: approvedCount(), total: r.final.length };
  const ex = { done: (p.exports && p.exports.pdf ? 1 : 0) + (p.exports && p.exports.docx ? 1 : 0), total: 2 };
  return { md, up, rv, ex, pv: { done: p.previewed ? 1 : 0, total: 1 }, overall: Math.round(100 * (md.done / md.total + up.done / up.total + rv.done / rv.total + ex.done / ex.total) / 4) };
}
function renderSide() {
  const pr = progress(); const bd = (o) => `<span class="bd ${o.done >= o.total ? 'ok' : ''}">${o.done}/${o.total}</span>`;
  const badges = { master: bd(pr.md), uploads: bd(pr.up), review: bd(pr.rv), preview: bd(pr.pv), export: bd(pr.ex), log: `<span class="bd">${App.S.log.length}</span>`, dashboard: `<span class="bd ${pr.overall >= 100 ? 'ok' : 'warn'}">${pr.overall}%</span>` };
  $('#side').innerHTML = `<div class="brand"><img src="assets/logo.png" alt="BenchVerse"></div>
  <div class="projbox"><label>Active engagement</label><select id="projsel">${App.S.projects.map(p => `<option value="${p.id}" ${p.id === App.S.currentId ? 'selected' : ''}>${esc(p.name)}</option>`).join('')}</select>
  <div style="display:flex;gap:6px;margin-top:8px"><button class="btn sm" style="flex:1" id="newproj">${ic('plus', 14)} New</button><button class="btn sm" id="renproj" title="Rename">${ic('edit', 14)}</button><button class="btn sm bad" id="delproj" title="Delete">${ic('trash', 14)}</button></div></div>
  <nav>${TABS.map(([k, n, i]) => `<button class="nav ${App.tab === k ? 'on' : ''}" data-tab="${k}"><span class="ico">${ic(i, 17)}</span><span class="nm">${n}</span>${badges[k]}</button>`).join('')}</nav>
  <div class="sidefoot"><span id="savestate"><span class="dot"></span>Saved locally</span><span>v1.0</span></div>`;
  $$('.nav').forEach(b => b.onclick = () => go(b.dataset.tab));
  $('#projsel').onchange = e => { App.S.currentId = e.target.value; App._rep = null; log('Project', 'Dashboard', 'Switched engagement'); render(); };
  $('#newproj').onclick = () => newProject(); $('#renproj').onclick = renameProject; $('#delproj').onclick = deleteProject;
}
function newProject(name) { const p = { id: uid(), name: name || 'New client engagement', created: new Date().toISOString(), uploads: {}, inputs: {}, overrides: {}, snap: {}, approved: {}, exports: {}, previewed: false }; App.S.projects.push(p); App.S.currentId = p.id; App._rep = null; save(); log('Project', 'Dashboard', `Created engagement “${p.name}”`); render(); return p; }
function renameProject() { const m = modal({ title: 'Rename engagement', body: `<input id="rn" value="${esc(cur().name)}">`, foot: '<button class="btn" data-n>Cancel</button><button class="btn pri" data-y>Save</button>' }); $('[data-n]', m).onclick = () => m.close(); $('[data-y]', m).onclick = () => { const v = $('#rn').value.trim(); if (v) { cur().name = v; save(); log('Project', 'Dashboard', `Renamed engagement to “${v}”`); } m.close(); render(); }; }
async function deleteProject() { if (App.S.projects.length < 2) return toast('At least one engagement must exist.', 'warn'); if (!(await askConfirm('Delete engagement?', `“${esc(cur().name)}” and all its uploads/edits will be removed. Master Data is not affected.`, 'Delete'))) return; const n = cur().name; App.S.projects = App.S.projects.filter(p => p.id !== App.S.currentId); App.S.currentId = App.S.projects[0].id; App._rep = null; save(); log('Project', 'Dashboard', `Deleted engagement “${n}”`); render(); }
function go(tab) { App.tab = tab; render(); }
const TITLES = { dashboard: ['Dashboard', 'Progress and work achieved across every stage'], master: ['Master Data', 'Reusable libraries – grouped by how often their content changes'], uploads: ['Uploads', 'Drop Form 3CEB, its CSV annexures, the benchmarking workbook and the client logo'], review: ['Review', 'View, edit and approve every section of the TP Study Report'], preview: ['Preview', 'The final report exactly as it will be exported'], export: ['Export', 'Download the report as PDF or a theme-matched Word document'], log: ['Process Log', 'Tamper-evident audit trail of every action'] };
function render() {
  renderSide(); const [t, s] = TITLES[App.tab]; const r = cur() ? getReport() : null;
  $('#top').innerHTML = `<div><h1>${t}</h1><div class="sub">${s} · <b style="color:var(--tx)">${esc(cur().name)}</b></div></div><div class="sp"></div>${r && r.needs.length ? `<button class="btn" id="needbtn" style="border-color:rgba(245,165,36,.5);color:var(--warn)">${ic('alert', 16)} ${r.needs.length} input${r.needs.length > 1 ? 's' : ''} required</button>` : ''}`;
  if ($('#needbtn')) $('#needbtn').onclick = () => openNeeds();
  const v = $('#view'); const keep = v.scrollTop; v.innerHTML = ''; (App.views[App.tab])(v); if (App.keepScroll) v.scrollTop = keep;
}
App.views = {};
async function boot() {
  App.defs = await bv.defaults(); const saved = await bv.loadStore(); const S = saved || { version: 1, master: {}, projects: [], currentId: null, log: [] }; App.S = S;
  const m = S.master; ['static', 'industry', 'far', 'group', 'aeDir', 'mam', 'comp', 'firm'].forEach(k => m[k] = m[k] || {});
  const seed = (dst, src) => Object.keys(src).forEach(k => { if (dst[k] === undefined) dst[k] = JSON.parse(JSON.stringify(src[k])); });
  seed(m.static, App.defs.static); seed(m.industry, App.defs.industry); seed(m.far, App.defs.far); seed(m.group, App.defs.group); seed(m.mam, App.defs.mam); if (!m.firm.database) m.firm.database = 'CMIE Prowess';
  if (!S.projects.length) { S.projects.push({ id: uid(), name: 'New client engagement', created: new Date().toISOString(), uploads: {}, inputs: {}, overrides: {}, snap: {}, approved: {}, exports: {}, previewed: false }); S.currentId = S.projects[0].id; }
  if (!cur()) S.currentId = S.projects[0].id;
  bv.onProgress(m2 => { const e = $('#progmsg'); if (e) e.textContent = m2; });
  if (!saved) await log('System', 'Dashboard', 'BenchVerse initialised – Master Data seeded from sample TP report');
  render();
}
window.addEventListener('DOMContentLoaded', boot);
