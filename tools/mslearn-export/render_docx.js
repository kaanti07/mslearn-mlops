// Render a module.json (from learn_extract.py) into a study-friendly .docx.
// Usage: node render_docx.js <module_dir> <path.json> <out.docx | out_dir>
const fs = require("fs");
const path = require("path");
const {
  Document, Packer, Paragraph, TextRun, ExternalHyperlink, ImageRun, Table, TableRow, TableCell,
  HeadingLevel, AlignmentType, BorderStyle, WidthType, ShadingType, LevelFormat, Footer, Header,
  PageNumber, TableLayoutType, LineRuleType,
} = require("docx");

const [moduleDir, pathJson, outFile] = process.argv.slice(2);
const mod = JSON.parse(fs.readFileSync(path.join(moduleDir, "module.json"), "utf8"));
const lp = JSON.parse(fs.readFileSync(pathJson, "utf8"));
const answersFile = path.join(moduleDir, "answers.json");
const answers = fs.existsSync(answersFile) ? JSON.parse(fs.readFileSync(answersFile, "utf8")) : {};

// ---- page geometry (US Letter, 0.5" margins, like the original samples)
const PAGE_W = 12240, MARGIN = 720, CONTENT = PAGE_W - 2 * MARGIN; // 10800 DXA = 7.5"
const PX_PER_DXA = 96 / 1440;
const FONT = "Calibri", MONO = "Consolas";
const C = { accent: "0F6CBD", muted: "616161", codeBg: "F3F3F3", codeBorder: "D1D1D1", link: "0563C1" };
const ALERT = {
  Note: { bar: "0F6CBD", bg: "EBF3FC" }, Tip: { bar: "107C10", bg: "EEF7EE" },
  Important: { bar: "8764B8", bg: "F3EFF9" }, Warning: { bar: "C19C00", bg: "FFF8E1" },
  Caution: { bar: "C50F1F", bg: "FDEDEE" }, Quote: { bar: "8A8886", bg: "F5F5F5" },
  Exercise: { bar: "107C10", bg: "EEF7EE" }, Answer: { bar: "8764B8", bg: "F6F2FB" },
};

// ---- lists: each list gets its own numbering instance so numbering restarts
let listInstance = 0;

// ---- inline runs
function runs(rs, base = {}) {
  const out = [];
  for (const r of rs) {
    if (r.br) { out.push(new TextRun({ break: 1 })); continue; }
    const opts = {
      text: r.text, bold: r.bold || base.bold, italics: r.italic || base.italics,
      color: base.color, size: base.size, font: base.font,
    };
    if (r.code) Object.assign(opts, { font: MONO, size: (base.size || 22) - 2, shading: { type: ShadingType.CLEAR, color: "auto", fill: C.codeBg } });
    if (r.link) {
      out.push(new ExternalHyperlink({ link: r.link, children: [new TextRun({ ...opts, color: C.link, underline: {} })] }));
    } else out.push(new TextRun(opts));
  }
  return out;
}

// ---- images
function imageBlock(b, maxDxa, extra = {}) {
  const file = path.join(moduleDir, b.path);
  if (!fs.existsSync(file)) return [new Paragraph({ children: [new TextRun({ text: `[missing image: ${b.alt}]`, italics: true })] })];
  const maxPx = maxDxa * PX_PER_DXA, maxH = 8.5 * 96;
  let w = b.w, h = b.h;
  const scale = Math.min(1, maxPx / w, maxH / h);
  w = Math.round(w * scale); h = Math.round(h * scale);
  const img = new ImageRun({
    type: b.format === "jpg" ? "jpg" : b.format, data: fs.readFileSync(file),
    transformation: { width: w, height: h },
    altText: { title: b.alt || "image", description: b.alt || "", name: path.basename(file) },
  });
  return [new Paragraph({ children: [img], spacing: { before: 80, after: 120, line: 240, lineRule: LineRuleType.AUTO }, alignment: extra.align || AlignmentType.LEFT, keepNext: false })];
}

// ---- code
function codeBlock(b, width) {
  const lines = b.text.split("\n");
  const border = { style: BorderStyle.SINGLE, size: 4, color: C.codeBorder, space: 4 };
  const out = [];
  if (b.lang) out.push(new Paragraph({ children: [new TextRun({ text: b.lang.toUpperCase(), size: 16, bold: true, color: C.muted, font: FONT })], spacing: { before: 120, after: 0 }, keepNext: true }));
  // A shaded single-cell table: docx-js emits paragraph borders as top/bottom/left/right,
  // which is schema-invalid when bottom and left are both present.
  const paras = lines.map((ln, i) => new Paragraph({
    children: [new TextRun({ text: ln.length ? ln : " ", font: MONO, size: 18 })],
    spacing: { before: 0, after: 0, line: 260, lineRule: LineRuleType.AUTO },
    keepLines: true, keepNext: i < lines.length - 1 && lines.length < 25,
  }));
  if (!b.lang) out.push(new Paragraph({ children: [], spacing: { before: 0, after: 60 } }));
  out.push(new Table({
    width: { size: width, type: WidthType.DXA }, columnWidths: [width], layout: TableLayoutType.FIXED,
    rows: [new TableRow({ children: [new TableCell({
      width: { size: width, type: WidthType.DXA },
      shading: { type: ShadingType.CLEAR, color: "auto", fill: C.codeBg },
      margins: { top: 100, bottom: 100, left: 160, right: 160 },
      borders: { top: border, bottom: border, left: border, right: border },
      children: paras,
    })] })],
  }));
  out.push(new Paragraph({ children: [], spacing: { before: 0, after: 100 } }));
  return out;
}

// ---- callout box (single-cell table)
function box(kind, title, children, width) {
  const st = ALERT[kind] || ALERT.Note;
  const none = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
  const inner = width - 120;
  const kids = [];
  if (title) kids.push(new Paragraph({ children: [new TextRun({ text: title, bold: true, color: st.bar })], spacing: { after: 60 }, keepNext: true }));
  kids.push(...children(inner - 300));
  return [
    new Table({
      width: { size: width, type: WidthType.DXA }, columnWidths: [width], layout: TableLayoutType.FIXED,
      rows: [new TableRow({
        cantSplit: false,
        children: [new TableCell({
          width: { size: width, type: WidthType.DXA },
          shading: { type: ShadingType.CLEAR, color: "auto", fill: st.bg },
          margins: { top: 100, bottom: 100, left: 200, right: 160 },
          borders: { left: { style: BorderStyle.SINGLE, size: 24, color: st.bar }, top: none, bottom: none, right: none },
          children: kids,
        })],
      })],
    }),
    new Paragraph({ children: [], spacing: { after: 60 } }),
  ];
}

// ---- tables
function textLen(blocks) {
  let n = 0;
  for (const b of blocks) {
    if (b.runs) n += b.runs.reduce((a, r) => a + (r.text || "").length, 0);
    if (b.type === "image") n += 15;
    if (b.blocks) n += textLen(b.blocks);
    for (const it of b.items || []) n += textLen(it);
  }
  return n;
}
function tableBlock(b, width) {
  const ncol = Math.max(...b.rows.map((r) => r.length));
  const avg = Array.from({ length: ncol }, (_, c) => {
    const ls = b.rows.map((r) => (r[c] ? textLen(r[c].blocks) : 0));
    return Math.max(8, ls.reduce((a, x) => a + x, 0) / ls.length);
  });
  let weights = avg.map((a) => Math.sqrt(a));
  const total = weights.reduce((a, x) => a + x, 0);
  // floor each column at 14% of the width, or half an even share for wide tables (9 cols would overflow at 14%)
  const floor = Math.min(width * 0.14, (width / ncol) * 0.5);
  let cols = weights.map((w) => Math.max(floor, (width * w) / total));
  const sum = cols.reduce((a, x) => a + x, 0);
  cols = cols.map((c) => Math.round((c * width) / sum));
  cols[cols.indexOf(Math.max(...cols))] += width - cols.reduce((a, x) => a + x, 0);
  const border = { style: BorderStyle.SINGLE, size: 4, color: "C8C8C8" };
  const rows = b.rows.map((r, ri) => new TableRow({
    tableHeader: r.every((c) => c.header) && ri === 0,
    cantSplit: true,
    children: Array.from({ length: ncol }, (_, ci) => {
      const cell = r[ci] || { header: false, blocks: [] };
      const kids = render(cell.blocks, cols[ci] - 220, { inTable: true, header: cell.header, small: ncol >= 7 });
      return new TableCell({
        width: { size: cols[ci], type: WidthType.DXA },
        shading: cell.header ? { type: ShadingType.CLEAR, color: "auto", fill: "E8EEF7" } : undefined,
        margins: { top: 80, bottom: 80, left: 110, right: 110 },
        borders: { top: border, bottom: border, left: border, right: border },
        children: kids.length ? kids : [new Paragraph({ children: [] })],
      });
    }),
  }));
  return [new Table({ width: { size: width, type: WidthType.DXA }, columnWidths: cols, layout: TableLayoutType.FIXED, rows }),
    new Paragraph({ children: [], spacing: { after: 80 } })];
}

// ---- lists
function listBlock(b, width, level, ctx) {
  const inst = ++listInstance;
  const ref = b.ordered ? "numbers" : "bullets";
  const out = [];
  for (const item of b.items) {
    let first = true;
    for (const sub of item) {
      if (sub.type === "paragraph" && first) {
        out.push(new Paragraph({ children: runs(sub.runs), numbering: { reference: ref, level, instance: inst }, spacing: { after: 60 } }));
        first = false;
      } else if (sub.type === "list") {
        out.push(...listBlock(sub, width, Math.min(level + 1, 3), ctx));
      } else {
        if (first) { out.push(new Paragraph({ children: [], numbering: { reference: ref, level, instance: inst }, spacing: { after: 0 } })); first = false; }
        out.push(...render([sub], width - 360 * (level + 1), { ...ctx, indent: 360 * (level + 1) }));
      }
    }
    if (first) out.push(new Paragraph({ children: [], numbering: { reference: ref, level, instance: inst } }));
  }
  return out;
}

// ---- generic block renderer
function render(blocks, width, ctx = {}) {
  const out = [];
  for (const b of blocks) {
    switch (b.type) {
      case "heading": {
        const lvl = b.level <= 2 ? HeadingLevel.HEADING_2 : b.level === 3 ? HeadingLevel.HEADING_3 : HeadingLevel.HEADING_4;
        out.push(new Paragraph({ heading: lvl, children: [new TextRun(b.text)] }));
        break;
      }
      case "paragraph":
        out.push(new Paragraph({
          children: runs(b.runs, { ...(ctx.header ? { bold: true } : {}), ...(ctx.small ? { size: 18 } : {}) }),
          spacing: { after: ctx.inTable ? 40 : 140 }, indent: ctx.indent ? { left: ctx.indent } : undefined,
        }));
        break;
      case "image":
        if (ctx.labs && b.lab_url) { out.push(...labBox(b.lab_url, ctx.labs)); break; }
        if (ctx.dropLinkedImages && b.link) break;
        out.push(...imageBlock(b, ctx.inTable ? Math.min(width, 1100) : width));
        break;
      case "code": out.push(...codeBlock(b, width)); break;
      case "list": out.push(...listBlock(b, width, 0, ctx)); break;
      case "table": out.push(...tableBlock(b, width)); break;
      case "alert": out.push(...box(b.kind, b.kind, (w) => render(b.blocks, w, { ...ctx, inTable: true }), width)); break;
      case "video":
        out.push(new Paragraph({
          children: [new TextRun({ text: "▶  Video: ", bold: true, color: C.muted }),
            new ExternalHyperlink({ link: b.url, children: [new TextRun({ text: "watch on Microsoft Learn", color: C.link, underline: {} })] })],
          spacing: { after: 140 },
        }));
        break;
      default:
        out.push(new Paragraph({ children: [new TextRun({ text: `[unsupported block: ${b.type}]`, italics: true })] }));
    }
  }
  return out;
}

// ---- hands-on lab link box (replaces Learn's "Launch exercise" button)
function labBox(url, labs) {
  labs.n += 1;
  const title = labs.total > 1 ? `Hands-on lab ${labs.n} of ${labs.total}` : "Hands-on lab";
  return box("Exercise", title, () => [
    new Paragraph({ children: [new ExternalHyperlink({ link: url, children: [new TextRun({ text: url, color: C.link, underline: {} })] })], spacing: { after: 60 } }),
    new Paragraph({ children: [new TextRun({ text: "Lab steps aren't included in this document. Open the link to do the exercise.", italics: true, color: C.muted, size: 18 })] }),
  ], CONTENT);
}

const LETTERS = "ABCDEFGHIJ";
function quiz(unit, width) {
  const out = [];
  const ans = answers[unit.slug] || [];
  unit.questions.forEach((q, qi) => {
    const stem = q.stem.flatMap((b) => (b.runs ? b.runs : []));
    out.push(new Paragraph({ children: [new TextRun({ text: `Question ${qi + 1}`, bold: true, color: C.accent })], spacing: { before: 200, after: 40 }, keepNext: true }));
    out.push(new Paragraph({ children: runs(stem), spacing: { after: 80 }, keepNext: true }));
    const nonPara = q.stem.filter((b) => !b.runs);
    if (nonPara.length) out.push(...render(nonPara, width));
    q.choices.forEach((c, ci) => {
      out.push(new Paragraph({
        children: [new TextRun({ text: `${LETTERS[ci]}.  `, bold: true }), ...runs(c)],
        indent: { left: 360 }, spacing: { after: 40 }, keepNext: true,
      }));
    });
    if (q.multi) out.push(new Paragraph({ children: [new TextRun({ text: "(Select all that apply.)", italics: true, color: C.muted })], indent: { left: 360 } }));
    out.push(new Paragraph({ children: [], spacing: { after: 60 } }));
    const a = ans[qi];
    if (a) {
      out.push(...box("Answer", "Suggested answer (Claude, not confirmed by Microsoft)", (w) => [
        new Paragraph({
          children: [new TextRun({ text: a.answer.map((i) => LETTERS[i]).join(", ") + " — ", bold: true }),
            ...runs(a.answer.flatMap((i, k) => (k ? [{ text: "; " }] : []).concat(q.choices[i])), { bold: true })],
          spacing: { after: 60 },
        }),
        new Paragraph({ children: [new TextRun({ text: a.why, color: "404040" })] }),
      ], width));
    }
  });
  out.push(new Paragraph({
    children: [new TextRun({ text: "Microsoft Learn only reveals the correct answers after you submit the assessment. The answers above are Claude's own reading of the module, so check them against Learn.", italics: true, size: 18, color: C.muted })],
    spacing: { before: 120 },
  }));
  return out;
}

// ---- assemble
const W = CONTENT;
const children = [];
const total = lp.modules.length;
children.push(new Paragraph({ children: [new TextRun({ text: `${lp.title.toUpperCase()}  ·  MODULE ${mod.index} OF ${total}`, size: 18, bold: true, color: C.muted })], spacing: { after: 60 } }));
children.push(new Paragraph({ heading: HeadingLevel.TITLE, children: [new TextRun(mod.title)] }));
if (mod.summary) children.push(new Paragraph({ children: [new TextRun({ text: mod.summary.trim(), italics: true, color: "404040" })], spacing: { after: 120 } }));
const meta = [];
if (mod.duration_min) meta.push(`${mod.duration_min} min`);
meta.push(`${mod.units.length} units`);
if (mod.levels && mod.levels.length) meta.push(mod.levels.map((l) => l[0].toUpperCase() + l.slice(1)).join(", "));
children.push(new Paragraph({
  children: [new TextRun({ text: meta.join("  ·  ") + "  ·  ", color: C.muted }),
    new ExternalHyperlink({ link: mod.url, children: [new TextRun({ text: "Module on Microsoft Learn", color: C.link, underline: {} })] }),
    new TextRun({ text: `  ·  Extracted ${mod.extracted}`, color: C.muted })],
  spacing: { after: 200 },
}));

// unit overview table
{
  const cols = [700, 8300, 1800];
  const hb = { style: BorderStyle.SINGLE, size: 4, color: "C8C8C8" };
  const cell = (t, w, opts = {}) => new TableCell({
    width: { size: w, type: WidthType.DXA }, margins: { top: 60, bottom: 60, left: 110, right: 110 },
    borders: { top: hb, bottom: hb, left: hb, right: hb },
    shading: opts.head ? { type: ShadingType.CLEAR, color: "auto", fill: "E8EEF7" } : undefined,
    children: [new Paragraph({ children: [new TextRun({ text: t, bold: !!opts.head })] })],
  });
  const rows = [new TableRow({ tableHeader: true, children: [cell("#", cols[0], { head: 1 }), cell("Unit", cols[1], { head: 1 }), cell("Duration", cols[2], { head: 1 })] })];
  mod.units.forEach((u, i) => rows.push(new TableRow({ children: [cell(String(i + 1), cols[0]), cell(u.title, cols[1]), cell(u.duration, cols[2])] })));
  children.push(new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: cols, layout: TableLayoutType.FIXED, rows }));
}

mod.units.forEach((u, i) => {
  children.push(new Paragraph({ heading: HeadingLevel.HEADING_1, pageBreakBefore: true, children: [new TextRun(`${i + 1}. ${u.title}`)] }));
  children.push(new Paragraph({
    children: [new TextRun({ text: `Unit ${i + 1} of ${mod.units.length}  ·  ${u.duration}  ·  `, color: C.muted, size: 18 }),
      new ExternalHyperlink({ link: u.url, children: [new TextRun({ text: "View on Microsoft Learn", color: C.link, underline: {}, size: 18 })] })],
    spacing: { after: 200 },
    border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: "D0D7E2", space: 6 } },
  }));
  if (u.kind === "quiz") {
    children.push(...quiz(u, W));
  } else if (u.kind === "exercise") {
    const blocks = u.blocks.filter((b) => !(b.type === "paragraph" && /launch the exercise/i.test(b.runs.map((r) => r.text || "").join(""))));
    const inline = blocks.some((b) => b.lab_url);
    children.push(...render(blocks, W, { dropLinkedImages: true, labs: inline ? { n: 0, total: blocks.filter((b) => b.lab_url).length } : null }));
    if (!inline && u.exercise_url) children.push(...labBox(u.exercise_url, { n: 0, total: 1 }));
  } else {
    children.push(...render(u.blocks, W));
  }
});

const doc = new Document({
  creator: "Microsoft Learn export (personal study)",
  title: mod.title,
  description: `${lp.title} - ${mod.title}`,
  styles: {
    default: { document: { run: { font: FONT, size: 22 }, paragraph: { spacing: { line: 276, lineRule: LineRuleType.AUTO } } } },
    paragraphStyles: [
      { id: "Title", name: "Title", basedOn: "Normal", next: "Normal", run: { font: FONT, size: 44, bold: true, color: "1B1B1B" }, paragraph: { spacing: { after: 120 } } },
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true, run: { font: FONT, size: 34, bold: true, color: C.accent }, paragraph: { spacing: { before: 0, after: 60 }, outlineLevel: 0, keepNext: true } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true, run: { font: FONT, size: 27, bold: true, color: "1B1B1B" }, paragraph: { spacing: { before: 280, after: 100 }, outlineLevel: 1, keepNext: true } },
      { id: "Heading3", name: "Heading 3", basedOn: "Normal", next: "Normal", quickFormat: true, run: { font: FONT, size: 24, bold: true, color: "404040" }, paragraph: { spacing: { before: 220, after: 80 }, outlineLevel: 2, keepNext: true } },
      { id: "Heading4", name: "Heading 4", basedOn: "Normal", next: "Normal", quickFormat: true, run: { font: FONT, size: 22, bold: true, italics: true, color: "404040" }, paragraph: { spacing: { before: 180, after: 60 }, outlineLevel: 3, keepNext: true } },
      { id: "FooterText", name: "Footer Text", basedOn: "Normal", run: { font: FONT, size: 16, color: "8A8886" } },
    ],
  },
  numbering: {
    config: [
      { reference: "bullets", levels: [0, 1, 2, 3].map((l) => ({ level: l, format: LevelFormat.BULLET, text: ["•", "◦", "▪", "•"][l], alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 360 * (l + 1), hanging: 260 } } } })) },
      { reference: "numbers", levels: [0, 1, 2, 3].map((l) => ({ level: l, format: [LevelFormat.DECIMAL, LevelFormat.LOWER_LETTER, LevelFormat.LOWER_ROMAN, LevelFormat.DECIMAL][l], text: `%${l + 1}.`, alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 360 * (l + 1), hanging: 300 } } } })) },
    ],
  },
  sections: [{
    properties: { page: { size: { width: PAGE_W, height: 15840 }, margin: { top: MARGIN, bottom: MARGIN, left: MARGIN, right: MARGIN, header: 360, footer: 360 } } },
    headers: { default: new Header({ children: [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ text: `${lp.title}  ·  Module ${mod.index}`, size: 16, color: "8A8886" })] })] }) },
    footers: { default: new Footer({ children: [new Paragraph({ style: "FooterText", alignment: AlignmentType.CENTER, children: [
      new TextRun({ text: `${mod.title}  ·  Page `, size: 16, color: "8A8886" }),
      new TextRun({ children: [PageNumber.CURRENT], size: 16, color: "8A8886" }),
      new TextRun({ text: " of ", size: 16, color: "8A8886" }),
      new TextRun({ children: [PageNumber.TOTAL_PAGES], size: 16, color: "8A8886" })] })] }) },
    children,
  }],
});

// If given a directory, name the file "<Learning path>-NN-<Module title>.docx"
// "AZ-400: Title" -> "AZ-400 - Title"; other characters Windows forbids become "-"
const safe = (t) => t.replace(/\s*:\s+/g, " - ").replace(/[\\/:*?"<>|]/g, "-").replace(/\s+/g, " ").trim();
const target = fs.existsSync(outFile) && fs.statSync(outFile).isDirectory()
  ? path.join(outFile, `${safe(lp.title)}-${String(mod.index).padStart(2, "0")}-${safe(mod.title)}.docx`)
  : outFile;
Packer.toBuffer(doc).then((buf) => { fs.writeFileSync(target, buf); console.log("wrote", target); });
