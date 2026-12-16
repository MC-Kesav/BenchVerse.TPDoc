/* Browser replacement for the desktop (Electron) bridge – everything runs locally in the page. */
(function () {
  const P = window.BVParsers, X = window.BVDocx; const KEY = 'benchverse-data-v1'; let mem = null, prog = () => { };
  document.documentElement.dataset.web = '1';
  const dl = (blob, name) => { if (window.__bvTestDl) return window.__bvTestDl(blob, name); const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name; document.body.appendChild(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 4000); };
  const wrap = async f => { try { return await f(); } catch (e) { return { ok: false, error: e.message || String(e) }; } };
  window.bv = {
    loadStore: async () => { try { return JSON.parse(localStorage.getItem(KEY)); } catch (e) { return mem ? JSON.parse(mem) : null; } },
    saveStore: async j => { try { localStorage.setItem(KEY, j); return true; } catch (e) { mem = j; console.warn('Browser storage full – data kept in memory only'); return false; } },
    defaults: async () => (await fetch('data/defaults.json')).json(),
    parse3CEB: b => wrap(async () => ({ ok: true, data: await P.parse3CEB(b) })),
    parseCSV: (b, n) => wrap(async () => { const r = P.parseCSV(b); return { ok: true, ...r, clause: P.detectClause(n, r.columns) }; }),
    parseBench: b => wrap(async () => ({ ok: true, data: await P.parseBench(b, m => prog(m)) })),
    importDoc: (data, name) => wrap(async () => { const ext = name.split('.').pop().toLowerCase(); if (ext === 'docx') { const ab = data.buffer.slice(data.byteOffset, data.byteOffset + data.byteLength); const r = await window.mammoth.convertToMarkdown({ arrayBuffer: ab }); return { ok: true, text: r.value.replace(/\\([.*_#\[\]()-])/g, '$1').replace(/__/g, '**').replace(/\n{3,}/g, '\n\n').trim() }; } return { ok: true, text: new TextDecoder().decode(data) }; }),
    openDialog: (filters, multi) => new Promise(res => { const i = document.createElement('input'); i.type = 'file'; i.multiple = !!multi; i.accept = filters.flatMap(f => f.extensions).map(e => '.' + e).join(','); i.onchange = async () => res(await Promise.all([...i.files].map(async f => ({ name: f.name, data: new Uint8Array(await f.arrayBuffer()) })))); i.oncancel = () => res([]); i.click(); }),
    exportDocx: (rep, opts, fname) => wrap(async () => { const blob = await X.buildDocx(rep, opts); dl(blob, fname); return { ok: true, path: fname, size: blob.size }; }),
    exportPdf: (rep, opts, fname) => wrap(async () => {
      const html = Report.renderHTML(rep, { ...opts, extraCss: '@page{margin:20mm 16mm 22mm 16mm;@bottom-left{content:"Strictly private & confidential";font-size:8pt;color:#6b7280}@bottom-right{content:"Page " counter(page) " of " counter(pages);font-size:8pt;color:#6b7280}}@page :first{@bottom-left{content:none}@bottom-right{content:none}}.toc .dots,.toc div>span:last-child{display:none}' });
      const w = window.open('', '_blank'); if (!w) return { ok: false, error: 'Pop-up blocked – allow pop-ups for this site and try again.' };
      w.document.open(); w.document.write(html); w.document.close(); w.document.title = fname.replace(/\.pdf$/, '');
      setTimeout(() => { w.focus(); w.print(); }, 900); return { ok: true, path: fname + ' (choose “Save as PDF” in the print dialog)', size: html.length };
    }),
    showInFolder: () => { }, openPath: () => { }, saveText: async (n, t) => { dl(new Blob([t], { type: 'text/csv' }), n); return n; },
    onProgress: cb => { prog = cb; },
  };
})();
