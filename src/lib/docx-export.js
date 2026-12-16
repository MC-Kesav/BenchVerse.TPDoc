const D = require('docx');
const R = require('./report.js');

const isNum = s => /^[\s*]*[-–]?[\d,]+(\.\d+)?%?[\s*]*$/.test(s);
const hex = c => c.replace('#', '');

function runs(text, base = {}, T) {
  return R.inline(text).map(r => new D.TextRun({ text: r.t, bold: !!r.b || base.bold, italics: !!r.i, color: r.i ? 'B45309' : base.color, size: base.size, font: base.font }));
}

async function buildDocx(rep, opts) {
  opts = opts || {}; const T = R.themeFrom(opts.color); const V = rep.model.vars; const FONT = opts.font || 'Book Antiqua'; const firm = opts.firm || {};
  const P = hex(T.primary), PD = hex(T.dark), PL = hex(T.light), PB = hex(T.band), BD = hex(T.border), ON = hex(T.onPrimary);
  const children = [];
  const sectionProps = { page: { size: { width: 11906, height: 16838 }, margin: { top: 1134, bottom: 1134, left: 907, right: 907, header: 500, footer: 500 } } };
  const CW = 11906 - 907 * 2;

  // ---- cover ----
  const cover = [];
  const bar = { left: { style: D.BorderStyle.SINGLE, size: 48, color: P, space: 18 } };
  cover.push(new D.Paragraph({ spacing: { before: 1800 }, border: bar, children: [] }));
  if (opts.logo) { try { const b = typeof Buffer !== 'undefined' ? Buffer.from(opts.logo.split(',')[1], 'base64') : Uint8Array.from(atob(opts.logo.split(',')[1]), c => c.charCodeAt(0)); const w = opts.logoSize ? opts.logoSize.w : 200, h = opts.logoSize ? opts.logoSize.h : 80; const sc = Math.min(220 / w, 110 / h, 1.5); cover.push(new D.Paragraph({ border: bar, spacing: { after: 900 }, children: [new D.ImageRun({ type: /png/.test(opts.logo.slice(0, 20)) ? 'png' : 'jpg', data: b, transformation: { width: Math.round(w * sc), height: Math.round(h * sc) } })] })); } catch (e) { } }
  cover.push(new D.Paragraph({ border: bar, spacing: { after: 120 }, children: [new D.TextRun({ text: 'TRANSFER PRICING DOCUMENTATION', bold: true, color: P, size: 20, characterSpacing: 60, font: FONT })] }));
  cover.push(new D.Paragraph({ border: bar, spacing: { after: 160 }, children: [new D.TextRun({ text: 'Transfer Pricing Report', bold: true, color: PD, size: 64, font: FONT })] }));
  cover.push(new D.Paragraph({ border: bar, spacing: { after: 80 }, children: [new D.TextRun({ text: V.company, color: '374151', size: 34, bold: true, font: FONT })] }));
  cover.push(new D.Paragraph({ border: bar, spacing: { after: 700 }, children: [new D.TextRun({ text: `Financial Year ${V.fy}  |  Assessment Year ${V.ay}`, color: '374151', size: 30, font: FONT })] }));
  cover.push(new D.Paragraph({ border: { ...bar, top: { style: D.BorderStyle.SINGLE, size: 18, color: P, space: 8 } }, spacing: { after: 60 }, children: [new D.TextRun({ text: 'Prepared under Section 92D of the Income-tax Act, 1961 read with Rule 10D of the Income-tax Rules, 1962', color: '4B5563', size: 21, font: FONT })] }));
  if (firm.name) cover.push(new D.Paragraph({ border: bar, spacing: { after: 60 }, children: [new D.TextRun({ text: 'Prepared by ' + firm.name, color: '4B5563', size: 21, font: FONT })] }));
  cover.push(new D.Paragraph({ border: bar, children: [new D.TextRun({ text: 'Strictly private & confidential', color: '4B5563', size: 21, font: FONT })] }));

  // ---- toc ----
  const toc = [new D.Paragraph({ spacing: { after: 240 }, border: { bottom: { style: D.BorderStyle.SINGLE, size: 18, color: P, space: 4 } }, children: [new D.TextRun({ text: 'Contents', bold: true, size: 40, color: PD, font: FONT })] }),
    new D.TableOfContents('Contents', { hyperlink: true, headingStyleRange: '1-2' })];

  // ---- body ----
  const body = [];
  const numRef = { ul: 'bv-bullets', ol: 'bv-numbers' }; let olCount = 0;
  function mkTable(rows) {
    const head = rows[0], data = rows.slice(1); const nC = head.length;
    const w = head.map((h, c) => { const mx = Math.max(h.length, ...data.map(r => String((r[c] || '')).replace(/\*/g, '').length)); const small = /^(s\.?\s?no)$/i.test(h.trim()); return small ? 6 : Math.min(60, Math.max(8, mx)); });
    const sum = w.reduce((a, b) => a + b, 0); const cols = w.map(x => Math.floor(CW * x / sum));
    const border = { style: D.BorderStyle.SINGLE, size: 4, color: BD };
    const borders = { top: border, bottom: border, left: border, right: border };
    const mkCell = (txt, c, hdr, band) => new D.TableCell({ width: { size: cols[c], type: D.WidthType.DXA }, borders, shading: hdr ? { type: D.ShadingType.CLEAR, fill: P, color: 'auto' } : band ? { type: D.ShadingType.CLEAR, fill: PB, color: 'auto' } : undefined, margins: { top: 50, bottom: 50, left: 90, right: 90 },
      children: [new D.Paragraph({ alignment: !hdr && isNum(txt) ? D.AlignmentType.RIGHT : D.AlignmentType.LEFT, spacing: { after: 0 }, children: runs(txt, { size: 19, color: hdr ? ON : undefined, bold: hdr, font: FONT }, T) })] });
    return new D.Table({ width: { size: CW, type: D.WidthType.DXA }, columnWidths: cols, rows: [new D.TableRow({ tableHeader: true, cantSplit: true, children: head.map((h, c) => mkCell(h, c, true, false)) }), ...data.map((r, ri) => new D.TableRow({ cantSplit: true, children: head.map((_, c) => mkCell(r[c] || '', c, false, ri % 2 === 1)) }))] });
  }
  rep.sections.forEach(s => {
    body.push(new D.Paragraph({ heading: D.HeadingLevel.HEADING_1, pageBreakBefore: true, children: [new D.TextRun({ text: s.title, font: FONT })] }));
    R.parseMd(s.md).forEach(b => {
      if (b.t === 'h') body.push(new D.Paragraph({ heading: b.l === 2 ? D.HeadingLevel.HEADING_2 : b.l === 3 ? D.HeadingLevel.HEADING_3 : D.HeadingLevel.HEADING_4, keepNext: true, children: [new D.TextRun({ text: b.text.replace(/\*+/g, ''), font: FONT })] }));
      else if (b.t === 'p') body.push(new D.Paragraph({ alignment: D.AlignmentType.JUSTIFIED, spacing: { after: 140, line: 276 }, children: runs(b.text, { size: 21, font: FONT }, T) }));
      else if (b.t === 'ul') b.items.forEach(x => body.push(new D.Paragraph({ numbering: { reference: numRef.ul, level: 0 }, alignment: D.AlignmentType.JUSTIFIED, spacing: { after: 60 }, children: runs(x, { size: 21, font: FONT }, T) })));
      else if (b.t === 'ol') { olCount++; b.items.forEach(x => body.push(new D.Paragraph({ numbering: { reference: numRef.ol, level: 0, instance: olCount }, alignment: D.AlignmentType.JUSTIFIED, spacing: { after: 60 }, children: runs(x, { size: 21, font: FONT }, T) }))); }
      else if (b.t === 'table' && b.rows.length) { body.push(mkTable(b.rows)); body.push(new D.Paragraph({ spacing: { after: 120 }, children: [] })); }
    });
  });

  const header = new D.Header({ children: [new D.Paragraph({ border: { bottom: { style: D.BorderStyle.SINGLE, size: 8, color: P, space: 4 } }, tabStops: [{ type: D.TabStopType.RIGHT, position: CW }], children: [new D.TextRun({ text: V.company, size: 17, color: '6B7280', font: FONT }), new D.TextRun({ text: `\tTransfer Pricing Report – FY ${V.fy}`, size: 17, color: P, bold: true, font: FONT })] })] });
  const footer = new D.Footer({ children: [new D.Paragraph({ border: { top: { style: D.BorderStyle.SINGLE, size: 8, color: P, space: 4 } }, tabStops: [{ type: D.TabStopType.RIGHT, position: CW }], children: [new D.TextRun({ text: 'Strictly private & confidential', size: 16, color: '6B7280', font: FONT }), new D.TextRun({ children: ['\tPage ', D.PageNumber.CURRENT, ' of ', D.PageNumber.TOTAL_PAGES], size: 16, color: P, bold: true, font: FONT })] })] });

  const hs = (id, name, size, color, before, after, extra = {}) => ({ id, name, basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { font: FONT, size, bold: true, color }, paragraph: { spacing: { before, after }, ...extra } });
  const doc = new D.Document({
    creator: firm.name || 'BenchVerse', title: `Transfer Pricing Report FY ${V.fy} – ${V.company}`, features: { updateFields: true },
    styles: { default: { document: { run: { font: FONT, size: 21 } } }, paragraphStyles: [
      hs('Heading1', 'Heading 1', 40, PD, 0, 220, { border: { bottom: { style: D.BorderStyle.SINGLE, size: 18, color: P, space: 4 } }, keepNext: true }),
      hs('Heading2', 'Heading 2', 28, P, 280, 120, { keepNext: true }), hs('Heading3', 'Heading 3', 24, PD, 220, 100, { keepNext: true }), hs('Heading4', 'Heading 4', 22, '374151', 160, 80, { keepNext: true })] },
    numbering: { config: [{ reference: 'bv-bullets', levels: [{ level: 0, format: D.LevelFormat.BULLET, text: '•', alignment: D.AlignmentType.LEFT, style: { paragraph: { indent: { left: 540, hanging: 270 } }, run: { color: P } } }] },
      { reference: 'bv-numbers', levels: [{ level: 0, format: D.LevelFormat.DECIMAL, text: '%1.', alignment: D.AlignmentType.LEFT, style: { paragraph: { indent: { left: 540, hanging: 340 } }, run: { color: P, bold: true } } }] }] },
    sections: [{ properties: sectionProps, children: cover }, { properties: sectionProps, headers: { default: header }, footers: { default: footer }, children: [...toc, ...body] }],
  });
  return typeof Buffer !== 'undefined' ? D.Packer.toBuffer(doc) : D.Packer.toBlob(doc);
}
module.exports = { buildDocx };
