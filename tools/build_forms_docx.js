/*
 * Builds the Word (.docx) assessment forms — HOD and TEAM for every department + BLANK.
 * Usage:  node tools/build_forms_docx.js            (needs npm packages: docx, qrcode)
 * Every data row starts with its field code (A01, D01 …) so the website can read
 * a completed form back automatically (Upload forms tab).
 */
const fs = require('fs'), path = require('path');
const docx = require('docx');
const QR = require(process.env.QR_MODULE || 'qrcode');
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, AlignmentType, BorderStyle,
  ShadingType, ImageRun, Footer, Header, PageNumber, HeightRule, VerticalAlign, LevelFormat, TableLayoutType } = docx;

const ROOT = path.join(__dirname, '..');
const SCH = JSON.parse(fs.readFileSync(path.join(ROOT, 'config/schema.json')));
const INST = JSON.parse(fs.readFileSync(path.join(ROOT, 'config/institution.json')));
const LOGO = path.join(ROOT, INST.logo);
const hasLogo = fs.existsSync(LOGO);
const NAVY = '1B2A4A', TEAL = '0E5F73', SOFT = 'EEF2F6', GREY = '5B6578';
const W = 11906 - 2 * 1000;           // A4 width minus 2 × 1000 DXA margins (~0.69 in)
const FONT = 'Arial';
const border = { style: BorderStyle.SINGLE, size: 4, color: '9AA4B5' };
const borders = { top: border, bottom: border, left: border, right: border };

const t = (text, o = {}) => new TextRun({ text: String(text), font: FONT, size: o.size || 19, bold: o.bold, color: o.color, italics: o.italics });
const p = (runs, o = {}) => new Paragraph({ children: Array.isArray(runs) ? runs : [runs], alignment: o.align, spacing: { before: o.before || 0, after: o.after ?? 60 }, keepNext: o.keepNext, numbering: o.numbering });
function cell(content, width, o = {}) {
  const paras = (Array.isArray(content) ? content : [content]).map(c => c instanceof Paragraph ? c : p(t(c, o.font || {}), { align: o.align }));
  return new TableCell({ children: paras, width: { size: width, type: WidthType.DXA }, borders,
    shading: o.fill ? { fill: o.fill, type: ShadingType.CLEAR, color: 'auto' } : undefined,
    margins: { top: 50, bottom: 50, left: 80, right: 80 }, verticalAlign: o.valign || VerticalAlign.CENTER, columnSpan: o.span });
}
function table(widths, rows) {
  return new Table({ width: { size: widths.reduce((a, b) => a + b, 0), type: WidthType.DXA }, columnWidths: widths, layout: TableLayoutType.FIXED, rows });
}
const hdrRow = (widths, labels) => new TableRow({ tableHeader: true, cantSplit: true, children: labels.map((l, i) => cell(l, widths[i], { fill: SOFT, font: { bold: true, size: 17, color: NAVY }, align: i > 1 ? AlignmentType.CENTER : undefined })) });
const codeCell = (code, w) => cell(code, w, { font: { bold: true, size: 18, color: TEAL } });
const blank = (w, h) => new TableCell({ children: [p(t(''))], width: { size: w, type: WidthType.DXA }, borders, margins: { top: 40, bottom: 40, left: 80, right: 80 } });
function rowH(cells, h) { return new TableRow({ cantSplit: true, height: h ? { value: h, rule: HeightRule.ATLEAST } : undefined, children: cells }); }

function sectionBlock(sec, formType) {
  const fs_ = SCH.fields.filter(f => f.sec === sec.id && f.forms.includes(formType));
  if (!fs_.length) return [];
  const out = [p([t(`${sec.id}. ${sec.title}`, { bold: true, size: 23, color: NAVY })], { before: 200, after: 40, keepNext: true })];
  if (sec.note) out.push(p(t(sec.note, { size: 17, italics: true, color: GREY }), { after: 60, keepNext: true }));
  if (sec.kind === 'year') {
    const wd = [820, W - 820 - 3 * 1250, 1250, 1250, 1250];
    out.push(table(wd, [hdrRow(wd, ['Code', 'Indicator', ...SCH.years.map(String)]),
      ...fs_.map(f => rowH([codeCell(f.code, wd[0]), cell(f.label + (f.unit && f.unit !== 'number' ? ` (${f.unit})` : ''), wd[1], { font: { size: 18 } }), blank(wd[2]), blank(wd[3]), blank(wd[4])], 420))]));
  } else if (sec.kind === 'num') {
    const wd = [820, W - 820 - 1900, 1900];
    out.push(table(wd, [hdrRow(wd, ['Code', 'Item', 'Value']), ...fs_.map(f => rowH([codeCell(f.code, wd[0]), cell(f.label, wd[1], { font: { size: 18 } }), blank(wd[2])], 420))]));
  } else if (sec.kind === 'chk' || sec.kind === 'rate' || sec.kind === 'verify') {
    const opt = sec.kind === 'rate' ? '1 – 5' : sec.kind === 'verify' ? 'Y / P / N' : 'Y / P / N / NA';
    const wd = [820, W - 820 - 1900, 1900];
    const rows = [hdrRow(wd, ['Code', 'Item', `Answer (${opt})`])];
    fs_.forEach(f => {
      if (f.kind === 'text') rows.push(rowH([codeCell(f.code, wd[0]), cell([p(t(f.label, { bold: true, size: 18 }))], wd[1] + wd[2], { span: 2, valign: VerticalAlign.TOP })], 1400));
      else rows.push(rowH([codeCell(f.code, wd[0]), cell(f.label, wd[1], { font: { size: 18 } }), blank(wd[2])], 420));
    });
    out.push(table(wd, rows));
  } else if (sec.kind === 'text') {
    const wd = [820, 2300, W - 820 - 2300];
    out.push(table(wd, [hdrRow(wd, ['Code', 'Item', 'Response (one point per line)']),
      ...fs_.map(f => rowH([codeCell(f.code, wd[0]), cell(f.label, wd[1], { font: { bold: true, size: 18 }, valign: VerticalAlign.TOP }), blank(wd[2])], ['L06'].includes(f.code) ? 500 : 1500))]));
  } else if (sec.kind === 'tick') {
    const wd = [820, W - 820 - 3000 - 1000, 3000, 1000];
    out.push(table(wd, [hdrRow(wd, ['Code', 'Support needed', 'Usual channel', 'Tick ✓']),
      ...fs_.map(f => rowH([codeCell(f.code, wd[0]), cell(f.label, wd[1], { font: { size: 18 } }), cell(f.help || '', wd[2], { font: { size: 16, color: GREY } }), blank(wd[3])], 400))]));
  }
  return out;
}

async function buildForm(dept, formType) {
  const isHod = formType === 'HOD';
  const code = dept ? dept.code : 'BLANK';
  const formId = `YMCRD-${formType}-${code}`;
  const qrPng = await QR.toBuffer(`YMCRD|2|${formType}|${code}`, { margin: 1, width: 220, errorCorrectionLevel: 'M' });
  const headCells = [];
  if (hasLogo) headCells.push(new TableCell({ width: { size: 1500, type: WidthType.DXA }, borders: { top: { style: BorderStyle.NONE }, bottom: { style: BorderStyle.NONE }, left: { style: BorderStyle.NONE }, right: { style: BorderStyle.NONE } }, verticalAlign: VerticalAlign.CENTER,
    children: [p(new ImageRun({ type: 'png', data: fs.readFileSync(LOGO), transformation: { width: 80, height: 80 } }))] }));
  const midW = W - 1500 - (hasLogo ? 1500 : 0);
  headCells.push(new TableCell({ width: { size: midW, type: WidthType.DXA }, borders: { top: { style: BorderStyle.NONE }, bottom: { style: BorderStyle.NONE }, left: { style: BorderStyle.NONE }, right: { style: BorderStyle.NONE } }, verticalAlign: VerticalAlign.CENTER,
    children: [p(t(INST.name, { bold: true, size: 30, color: NAVY }), { after: 0 }), p(t(INST.parent, { size: 18, color: GREY }), { after: 0 }), p(t(`${INST.office} · ${INST.committee}`, { size: 18, color: GREY }), { after: 0 })] }));
  headCells.push(new TableCell({ width: { size: 1500, type: WidthType.DXA }, borders: { top: { style: BorderStyle.NONE }, bottom: { style: BorderStyle.NONE }, left: { style: BorderStyle.NONE }, right: { style: BorderStyle.NONE } },
    children: [p(new ImageRun({ type: 'png', data: qrPng, transformation: { width: 78, height: 78 } }), { align: AlignmentType.RIGHT, after: 0 })] }));
  const head = new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: hasLogo ? [1500, midW, 1500] : [midW, 1500], layout: TableLayoutType.FIXED, rows: [new TableRow({ children: headCells })] });

  const title = isHod ? 'HOD SELF-ASSESSMENT FORM' : 'VISITING R&D TEAM ASSESSMENT FORM';
  const idW = [820, 3000, W - 3820];
  const metaRows = [
    ['X01', 'Form ID', formId], ['X02', isHod ? 'Completed by (HOD name)' : 'Completed by (team convenor)', ''], ['X03', 'Designation / role', ''],
    ['X04', isHod ? 'Date of completion' : 'Date of visit', ''], ['X05', 'Visiting team no.', '']];
  const children = [
    head,
    p([], { after: 0 }),
    new Paragraph({ children: [t(title, { bold: true, size: 28, color: 'FFFFFF' })], alignment: AlignmentType.CENTER, shading: { fill: NAVY, type: ShadingType.CLEAR, color: 'auto' }, spacing: { before: 60, after: 0 } }),
    new Paragraph({ children: [t(INST.exercise + ' · ' + INST.reference, { size: 18, color: NAVY })], alignment: AlignmentType.CENTER, shading: { fill: 'F5A318', type: ShadingType.CLEAR, color: 'auto' }, spacing: { after: 120 } }),
    p([t('Department: ', { bold: true, size: 24 }), t(dept ? dept.name : '______________________________________', { bold: true, size: 24, color: TEAL }), t(dept && dept.group !== dept.name ? `   (${dept.group})` : '', { size: 18, color: GREY })], { after: 100 }),
    table(idW, metaRows.map(([c, l, v]) => rowH([codeCell(c, idW[0]), cell(l, idW[1], { font: { bold: true, size: 18 } }), cell(v, idW[2], { font: { size: 19, bold: !!v } })], 380))),
    p(t('How to complete this form', { bold: true, size: 21, color: NAVY }), { before: 160, after: 40 }),
    ...[
      `Report figures for the calendar years ${SCH.years.join(', ')}, and keep the supporting documents ready (sanction letters, DOIs, certificates).`,
      'Write only in the white answer cells. Do not change the codes in the first column (A01, D01 …), because the website uses them to read this form automatically.',
      'Leave a cell blank if the figure is not known. Write 0 only when the true value is zero. Amounts are in ₹ lakh.',
      isHod ? 'Return the completed form before the RDC visit: upload the Word file or a scan/photo at the R&D portal (Upload forms), or hand it to the visiting team.'
            : 'Complete this form during or after the visit, verify the figures against the documents (Section N), and upload it at the R&D portal.',
    ].map(s => p(t(s, { size: 18 }), { numbering: { reference: 'bul', level: 0 }, after: 30 })),
  ];
  for (const sec of SCH.sections) {
    if (sec.id === 'K' && isHod) { children.push(...sectionBlock({ ...sec, title: sec.title + ' — self-rating' }, formType)); continue; }
    children.push(...sectionBlock(sec, formType));
  }
  // signatures
  children.push(p(t('Declaration and signatures', { bold: true, size: 23, color: NAVY }), { before: 260, after: 60, keepNext: true }));
  children.push(p(t(isHod ? 'I certify that the information given above is correct to the best of my knowledge and is supported by records available in the department.'
    : 'We certify that the information above was reviewed with the department and verified against the documents produced, as recorded in Section N.', { size: 18 }), { after: 120, keepNext: true }));
  const sigs = isHod ? ['Head of Department (signature & seal)', 'Date'] : ['Chairperson', 'Convenor', 'Member', 'Member'];
  const sw = Math.floor(W / sigs.length);
  children.push(table(sigs.map(() => sw), [rowH(sigs.map(() => blank(sw)), 900), new TableRow({ children: sigs.map(s => cell(s, sw, { font: { size: 17, color: GREY }, align: AlignmentType.CENTER })) })]));

  const doc = new Document({
    creator: `${INST.committee}, ${INST.name}`, title: `${title} — ${dept ? dept.name : 'Blank'}`,
    styles: { default: { document: { run: { font: FONT, size: 19 } } } },
    numbering: { config: [{ reference: 'bul', levels: [{ level: 0, format: LevelFormat.BULLET, text: '•', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 360, hanging: 260 } } } }] }] },
    sections: [{
      properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 900, bottom: 900, left: 1000, right: 1000 } } },
      footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [t(`${formId} · ${INST.shortName} R&D Committee · page `, { size: 15, color: GREY }), new TextRun({ children: [PageNumber.CURRENT], font: FONT, size: 15, color: GREY }), t(' of ', { size: 15, color: GREY }), new TextRun({ children: [PageNumber.TOTAL_PAGES], font: FONT, size: 15, color: GREY })] })] }) },
      children
    }]
  });
  return Packer.toBuffer(doc);
}

(async () => {
  const out = path.join(ROOT, 'forms/word');
  let n = 0;
  for (const ft of ['HOD', 'TEAM']) {
    fs.mkdirSync(path.join(out, ft), { recursive: true });
    for (const d of [...INST.departments, null]) {
      const buf = await buildForm(d, ft);
      fs.writeFileSync(path.join(out, ft, `YMCRD_${ft}_${d ? d.code : 'BLANK'}.docx`), buf); n++;
    }
  }
  console.log(n, 'Word forms written; logo', hasLogo ? 'embedded' : 'not found (text header)');
})();
