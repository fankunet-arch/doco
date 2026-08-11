const fs = require("fs");
const path = require("path");
const {
  Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType,
  Table, TableRow, TableCell, WidthType, ShadingType, BorderStyle,
  ImageRun, PageBreak, TableOfContents, LevelFormat, PageOrientation,
  convertMillimetersToTwip,
} = require("docx");

const IMG = "/home/user/doco/dao";
const OUT = "/home/user/doco/dao/柳刃研磨体系_课程梳理总结.docx";

// ---------- design tokens ----------
const CJK = "微软雅黑";
const LAT = "Calibri";
const NAVY = "1F3864";
const BLUE = "2F5496";
const SLATE = "44546A";
const RED = "9C2B2B";
const GREEN = "2E6B36";
const GREY = "6E7480";
const TW = 9630;              // text width in DXA (~17 cm)
const PX = 37.7952755906;     // px per cm @96dpi

const F = { ascii: LAT, hAnsi: LAT, eastAsia: CJK, cs: LAT };

// ---------- helpers ----------
function run(text, o = {}) {
  return new TextRun({ text: String(text), font: F, size: o.size || 21, bold: o.bold,
    italics: o.italics, color: o.color, highlight: o.highlight });
}

// ---------------------------------------------------------------------
// Japanese-term annotation.
//
// Convention: EVERY Japanese technical term is written 日文（中文） throughout
// the document. Applied here at build time rather than by hand so that all 86
// tables, captions, callouts and headings stay consistent.
//
// Scope rule: one gloss per term per *block* (a paragraph, list item, table
// cell, callout line, caption or heading). A reader landing on any single block
// anywhere in the document always sees the Chinese gloss; but a term is not
// glossed twice inside the same sentence.
//
// Deliberately NOT auto-glossed: 柳刃, 包丁, 砥石 — 砥石 is ordinary Chinese,
// and 柳刃/包丁 are the document's subject, defined in ch.1 and Appendix A;
// glossing them in every block would add ~400 repetitions of no value.
const TERMS = [
  ["ダイヤモンド砥石", "金刚石砥石"], ["メラミンスポンジ", "美耐皿海绵 / 魔术海绵"],
  ["青紙スーパー", "青纸超级钢"], ["ハマグリ刃", "蛤刃 / 微凸刃"],
  ["レジノイド", "树脂结合剂"], ["刃の黒幕", "刃之黑幕"],
  ["中仕上砥", "中精磨砥石"], ["本刃付け", "本开刃"], ["刃付け師", "开刃研磨师"],
  ["刃こぼれ", "崩刃 / 缺口"], ["引き切り", "拉切"], ["白紙一号", "白纸一号"],
  ["白紙二号", "白纸二号"], ["青紙二号", "青纸二号"], ["銀紙三号", "银三"],
  ["しのぎ筋", "镐线"], ["刃付け", "开刃几何"], ["裏押し", "背面平磨"],
  ["裏すき", "背面凹槽"], ["面直し", "砥石整平"], ["研ぎ汁", "研磨泥"],
  ["研ぎ師", "磨刀师"], ["霞研ぎ", "霞面研磨"], ["和包丁", "日式厨刀"],
  ["洋包丁", "西式厨刀"], ["共ズリ", "两石互磨"], ["仕上げ", "精磨"],
  ["仕上砥", "精磨砥石"], ["カエリ", "返刃 / 毛刺"], ["切刃", "主刃面"],
  ["刃先", "刃口"], ["刃線", "刃线"], ["切先", "刀尖"], ["小刃", "二次刃面"],
  ["平地", "刀身平面"], ["裏刃", "背面刃"], ["片刃", "单刃"], ["荒砥", "粗砥石"],
  ["中砥", "中砥石"], ["番手", "粒度号"], ["抜け", "通过感 / 离刃感"],
  ["地金", "软铁 / 软钢"], ["境目", "钢与地金的结合线"], ["本焼", "本烧"],
  ["刃文", "淬火纹"], ["鏡面", "镜面"], ["白紙", "白纸钢"], ["青紙", "青纸钢"],
  ["銀三", "银三"], ["アゴ", "刀根"], ["研ぎ", "研磨"], ["鋼", "刃钢"],
  ["峰", "刀背"], ["霞", "霞面"],
].sort((a, b) => b[0].length - a[0].length);

// A parenthetical that is just a reading/gloss we should normalize away.
const GLOSSY = /^[^）]*$/;
function isGlossParen(inner, gloss) {
  if (inner === gloss) return true;
  // reading forms like 「きりは / Kiriba，主刃面」 or 「背面平磨/背押」
  return /[぀-ヿ]\s*\/|\/\s*[A-Za-z]|[A-Za-z]{3,}，/.test(inner)
      || inner.replace(/\s/g, "") === gloss.replace(/\s/g, "");
}

function annotate(text, seen) {
  if (typeof text !== "string" || !text) return text;
  let s = text;
  const prot = []; // protected [start,end) ranges (already-processed spans)
  const overlaps = (a, b) => prot.some(([x, y]) => a < y && x < b);
  for (const [term, gloss] of TERMS) {
    let i = 0;
    while ((i = s.indexOf(term, i)) !== -1) {
      const end = i + term.length;
      if (overlaps(i, end)) { i = end; continue; }
      // is it already followed by a parenthetical?
      let tail = 0, inner = null;
      if (s[end] === "（") {
        const close = s.indexOf("）", end);
        if (close !== -1) { inner = s.slice(end + 1, close); tail = close - end + 1; }
      }
      // A term sitting inside an existing （…） takes 〔…〕 for its gloss, which
      // is the correct Chinese nesting bracket — 「（… 裏押し〔背面平磨〕 …）」
      // rather than a malformed 「（… 裏押し（背面平磨） …）」.
      let depth = 0;
      for (let k = 0; k < i; k++) {
        if (s[k] === "（") depth++; else if (s[k] === "）") depth--;
      }
      const ob = depth > 0 ? "〔" : "（", cb = depth > 0 ? "〕" : "）";
      const first = !seen.has(term);
      let repl;
      if (first) { repl = term + ob + gloss + cb; seen.add(term); }
      else if (inner !== null && isGlossParen(inner, gloss)) repl = term;
      else { i = end; continue; }
      const cut = (inner !== null && (first || isGlossParen(inner, gloss))) ? tail : 0;
      s = s.slice(0, i) + repl + s.slice(end + cut);
      const newEnd = i + repl.length;
      prot.push([i, newEnd]);
      for (let k = 0; k < prot.length - 1; k++) {
        const d = repl.length - (term.length + cut);
        if (prot[k][0] > i) { prot[k][0] += d; prot[k][1] += d; }
      }
      i = newEnd;
    }
  }
  return s;
}

// Normalize any of: string | TextRun | [text,opts] pair | array of the above
// (nested) into a flat array of TextRun, annotating Japanese terms as we go.
// `seen` is the per-block set; pass NOGLOSS to disable (glossary tables).
const NOGLOSS = null;
function toRuns(x, o = {}, seen) {
  if (seen === undefined) seen = new Set();
  const mk = (t, oo) => run(seen ? annotate(t, seen) : t, oo);
  if (typeof x === "string") return [mk(x, o)];
  if (!Array.isArray(x)) return [x];
  const out = [];
  for (const el of x) {
    if (typeof el === "string") out.push(mk(el, o));
    else if (Array.isArray(el)) {
      if (typeof el[0] === "string") out.push(mk(el[0], el[1] || {}));
      else out.push(...toRuns(el, o, seen));
    } else out.push(el);
  }
  return out;
}

function P(text, o = {}) {
  const children = toRuns(text, o);
  return new Paragraph({
    children,
    alignment: o.align,
    spacing: { before: o.before ?? 40, after: o.after ?? 100, line: o.line ?? 300 },
    indent: o.indent,
    border: o.border,
    shading: o.fill ? { type: ShadingType.CLEAR, color: "auto", fill: o.fill } : undefined,
    keepNext: o.keepNext,
  });
}

// rich paragraph: array of [text, opts] pairs
function RP(parts, o = {}) {
  // Hand the raw [text, opts] pairs to P so toRuns() applies term annotation;
  // building the TextRuns here would bypass it.
  return P(parts, o);
}

function H1(t) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_1, pageBreakBefore: true,
    spacing: { before: 0, after: 220, line: 300 },
    border: { bottom: { style: BorderStyle.SINGLE, size: 12, color: NAVY, space: 6 } },
    children: [new TextRun({ text: annotate(t, new Set()), font: F, size: 30, bold: true, color: NAVY })],
  });
}
function H2(t) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_2,
    spacing: { before: 280, after: 120, line: 300 }, keepNext: true,
    children: [new TextRun({ text: annotate(t, new Set()), font: F, size: 25, bold: true, color: BLUE })],
  });
}
function H3(t) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_3,
    spacing: { before: 200, after: 90, line: 300 }, keepNext: true,
    children: [new TextRun({ text: annotate(t, new Set()), font: F, size: 22, bold: true, color: SLATE })],
  });
}

function bullet(text, level = 0, o = {}) {
  return new Paragraph({ children: toRuns(text, o), numbering: { reference: "dot", level },
    spacing: { before: 20, after: 60, line: 300 } });
}
function numItem(text, level = 0, o = {}) {
  return new Paragraph({ children: toRuns(text, o), numbering: { reference: "num", level },
    spacing: { before: 20, after: 60, line: 300 } });
}

// callout box
function box(title, lines, o = {}) {
  const fill = o.fill || "EEF2F8";
  const bar = o.bar || BLUE;
  const kids = [];
  if (title) kids.push(new Paragraph({ spacing: { before: 20, after: 60 },
    children: [run(annotate(title, new Set()), { bold: true, color: bar, size: 21 })] }));
  lines.forEach((l) => {
    kids.push(new Paragraph({ spacing: { before: 10, after: 40, line: 300 },
      children: toRuns(l, { size: 21 }) }));
  });
  return new Table({
    columnWidths: [TW],
    width: { size: TW, type: WidthType.DXA },
    borders: {
      top: { style: BorderStyle.SINGLE, size: 2, color: fill },
      bottom: { style: BorderStyle.SINGLE, size: 2, color: fill },
      right: { style: BorderStyle.SINGLE, size: 2, color: fill },
      left: { style: BorderStyle.SINGLE, size: 24, color: bar },
      insideHorizontal: { style: BorderStyle.NONE }, insideVertical: { style: BorderStyle.NONE },
    },
    rows: [new TableRow({ children: [new TableCell({
      width: { size: TW, type: WidthType.DXA },
      shading: { type: ShadingType.CLEAR, color: "auto", fill },
      margins: { top: 120, bottom: 120, left: 180, right: 140 },
      children: kids,
    })] })],
  });
}

// data table
function T(cols, header, rows, opt = {}) {
  const cell = (content, isH, i, idx) => {
    const arr = Array.isArray(content) ? content : [content];
    const seen = opt.noGloss ? NOGLOSS : new Set();   // one gloss per cell
    return new TableCell({
      width: { size: cols[i], type: WidthType.DXA },
      shading: { type: ShadingType.CLEAR, color: "auto",
        fill: isH ? NAVY : (idx % 2 ? "F4F6FA" : "FFFFFF") },
      margins: { top: 70, bottom: 70, left: 110, right: 110 },
      children: arr.map((t) => new Paragraph({
        spacing: { before: 10, after: 10, line: 260 },
        children: [run(seen ? annotate(t, seen) : t,
          { size: 19, bold: isH, color: isH ? "FFFFFF" : undefined })],
      })),
    });
  };
  return new Table({
    columnWidths: cols,
    width: { size: TW, type: WidthType.DXA },
    borders: {
      top: { style: BorderStyle.SINGLE, size: 4, color: NAVY },
      bottom: { style: BorderStyle.SINGLE, size: 4, color: NAVY },
      left: { style: BorderStyle.NONE }, right: { style: BorderStyle.NONE },
      insideHorizontal: { style: BorderStyle.SINGLE, size: 2, color: "C9D2E0" },
      insideVertical: { style: BorderStyle.SINGLE, size: 2, color: "C9D2E0" },
    },
    rows: [
      new TableRow({ tableHeader: true, children: header.map((h, i) => cell(h, true, i, 0)) }),
      ...rows.map((r, ri) => new TableRow({ children: r.map((c, i) => cell(c, false, i, ri + 1)) })),
    ],
  });
}

function spacer(h = 120) { return new Paragraph({ spacing: { before: 0, after: h }, children: [] }); }

// image sized to fit a box, with caption
const dims = {}; // filled below
function figure(file, caption, maxWcm = 17, maxHcm = 21.5) {
  const d = dims[file];
  let w = maxWcm, h = (d.h / d.w) * maxWcm;
  if (h > maxHcm) { h = maxHcm; w = (d.w / d.h) * maxHcm; }
  // Embed the JPEG (q93, 4:4:4) re-encode: visually identical to the source PNG at
  // full zoom, but ~3.5x smaller, keeping the whole document under 6 MB.
  const jpg = path.join(__dirname, "jpg", file.replace(/\.png$/, ".jpg"));
  const kids = [new Paragraph({
    alignment: AlignmentType.CENTER, spacing: { before: 140, after: 60 },
    children: [new ImageRun({ type: "jpg", data: fs.readFileSync(jpg),
      transformation: { width: Math.round(w * PX), height: Math.round(h * PX) } })],
  })];
  if (caption) kids.push(new Paragraph({
    alignment: AlignmentType.CENTER, spacing: { before: 0, after: 200 },
    children: [run(annotate(caption, new Set()), { size: 18, color: GREY, italics: false })],
  }));
  return kids;
}


const PANELS = JSON.parse(fs.readFileSync(path.join(__dirname, "panels.json"), "utf8"));

// Emit an image from an arbitrary path at a chosen display size.
function imgFig(file, caption, maxWcm, maxHcm, px, py) {
  let w = maxWcm, h = (py / px) * maxWcm;
  if (h > maxHcm) { h = maxHcm; w = (px / py) * maxHcm; }
  const kids = [new Paragraph({
    alignment: AlignmentType.CENTER, spacing: { before: 130, after: 50 },
    children: [new ImageRun({ type: file.endsWith(".png") ? "png" : "jpg",
      data: fs.readFileSync(file),
      transformation: { width: Math.round(w * PX), height: Math.round(h * PX) } })],
  })];
  if (caption) kids.push(new Paragraph({
    alignment: AlignmentType.CENTER, spacing: { before: 0, after: 180 },
    children: [run(annotate(caption, new Set()), { size: 18, color: GREY })],
  }));
  return kids;
}

// The split panels for one source infographic. Each panel is sized so its text
// lands at ~42 px/cm — roughly 2x the magnification of the whole-image
// placement (~90 px/cm), which is the point of splitting them at all.
const LETTERS = "abcdefghijklmnopqrstuvwxyz";
function panelSet(srcPng, figNo) {
  const out = [];
  PANELS[srcPng].forEach((p, i) => {
    const w = Math.min(17, Math.max(6.8, p.w / 42));
    out.push(...imgFig(path.join(__dirname, "panels", p.name),
      `图 ${figNo}${LETTERS[i]}　${p.title}`, w, 20.5, p.w, p.h));
  });
  return out;
}

function diagram(name, caption) {
  const f = path.join(__dirname, "diagrams", name + ".png");
  const b = fs.readFileSync(f);
  const px = b.readUInt32BE(16), py = b.readUInt32BE(20);
  return imgFig(f, caption, 17, 22.5, px, py);
}

// read png dimensions
for (const f of fs.readdirSync(IMG).filter((x) => x.endsWith(".png"))) {
  const b = fs.readFileSync(path.join(IMG, f));
  dims[f] = { w: b.readUInt32BE(16), h: b.readUInt32BE(20) };
}

// shorthand markers
const OK = ["√ ", { color: GREEN, bold: true }];
const NG = ["× ", { color: RED, bold: true }];
const WARN = ["※ ", { color: "B7791F", bold: true }];

// =====================================================================
//  CONTENT
// =====================================================================
const body = [];
const A = (...x) => body.push(...x.flat());

// ---------- cover ----------
A(
  new Paragraph({ spacing: { before: 2600, after: 0 }, alignment: AlignmentType.CENTER,
    children: [run("柳 刃 研 磨 体 系", { size: 56, bold: true, color: NAVY })] }),
  new Paragraph({ spacing: { before: 180, after: 0 }, alignment: AlignmentType.CENTER,
    children: [run("课 程 梳 理 总 结", { size: 36, bold: true, color: BLUE })] }),
  new Paragraph({ spacing: { before: 320, after: 0 }, alignment: AlignmentType.CENTER,
    border: { top: { style: BorderStyle.SINGLE, size: 8, color: SLATE, space: 10 } }, children: [] }),
  new Paragraph({ spacing: { before: 220, after: 0 }, alignment: AlignmentType.CENTER,
    children: [run("从几何认知 → 动作控制 → 标准作业 → 故障诊断 → 验收", { size: 24, color: SLATE })] }),
  new Paragraph({ spacing: { before: 120, after: 0 }, alignment: AlignmentType.CENTER,
    children: [run("单刃和包丁（日式单刃厨刀）研磨方法论", { size: 22, color: GREY })] }),
  new Paragraph({ spacing: { before: 1400, after: 0 }, alignment: AlignmentType.CENTER,
    children: [run("素材来源：dao/ 目录《柳刃磨刀基础篇》第 1–24 课", { size: 20, color: GREY })] }),
  new Paragraph({ spacing: { before: 60, after: 0 }, alignment: AlignmentType.CENTER,
    children: [run("＋ 第 25 课（凸切刃 A/B/C 压力法）及后续专题问答", { size: 20, color: GREY })] }),
  new Paragraph({ spacing: { before: 60, after: 0 }, alignment: AlignmentType.CENTER,
    children: [run("配图 11 张（采用 10 张，说明见附录 C）", { size: 20, color: GREY })] }),
  new Paragraph({ spacing: { before: 400, after: 0 }, alignment: AlignmentType.CENTER,
    children: [run("整理日期：2026 年 8 月 11 日　·　版本 v1.0", { size: 20, color: GREY })] }),
);

// ---------- 说明 ----------
A(H1("本文档说明"));
A(P("本文档不是课程原文的格式转换，而是对全部课程内容的重新梳理与结构化总结。原课程按「一课一概念」的顺序展开，适合逐日学习；本文档则按知识本身的层次重组，适合作为长期查阅与实操参照。"));

A(H2("一、重组逻辑"));
A(P("原课程 24 课（及后续追加专题）被重新归入六个层次："));
A(T([1500, 3200, 4930],
  ["层次", "内容", "对应原课"],
  [
    ["认知层", "柳刃由哪些几何面构成、各面的功能与不可逆性", "第 1、7 课"],
    ["参数层", "角度体系（正面基础角 / 蛤刃微抬 / 背面 0°）", "第 1、5、8、24 课及追加专题"],
    ["动作层", "手势、摆角、分段、压力分配、记号笔法", "第 2、6、18、25 课"],
    ["流程层", "砥石体系、研磨阶段、完整 SOP", "第 3、10、12、15、16 课"],
    ["诊断层", "磨痕判读、症状→原因→对策、专题排障", "第 17、19 课及追加专题"],
    ["验收与修形层", "验收标准、刃线/崩刃/切先修复、停手边界", "第 20–23 课"],
  ]));

A(H2("二、日文术语的处理约定"));
A(P("原课程从第 4 课起才开始统一采用「日文（中文）」的写法，在此之前大量日文术语是不加注释直接出现的。本文档从第一页起、全文统一执行这一约定："));
A(bullet([[["全文所有日文专用术语一律写成 ", {}], ["日文（中文）", { bold: true }], ["，例如 裏押し（背面平磨）、カエリ（返刃 / 毛刺）、しのぎ筋（镐线）。正文、表格、图注、章节标题、方框一律适用。", {}]]]));
A(bullet([[["注释粒度：每个独立段落、每个表格单元格、每条列表项、每张图注、每个标题各注一次。", { bold: true }], ["这样无论从文档哪一处、哪一张表格开始读，都能就地看到中文释义而不必回翻；同时不会在同一句话里把同一个词注释两遍。", {}]]]));
A(bullet([[["三个词不做逐处注释：", { bold: true }], ["「砥石」本身即通用中文词；「柳刃」「包丁」是本文档的主题词，已在第 1 章与附录 A 中定义。若对它们也逐块注释，全文会多出约 400 处重复且无信息量的括号。", {}]]]));
A(bullet([[["附录 A 提供 ", {}], ["完整术语总表", { bold: true }], ["（日文 · 读音 · 罗马音 · 中文译名 · 释义），共 45 条。", {}], ["读音与罗马音只在附录 A 出现", { bold: true }], ["，不进入正文 —— 正文保持「日文（中文）」的单一形式，避免长括号打断阅读。", {}]]]));

A(H2("三、内容分级标记"));
A(P("原课程反复强调一点：不同师傅、不同刀型、不同钢材会采取不同策略，不应把个人经验伪装成唯一标准。本文档因此对结论做了分级标注："));
A(T([2100, 7530],
  ["标记", "含义"],
  [
    ["【结构原则】", "由柳刃的物理结构决定，各来源高度一致，不因流派而变。例如「背面 0°」「不可长期只磨刃口」。"],
    ["【流派做法】", "特定店家 / 厂商 / 师傅的具体主张，合理但非唯一解。例如「裏押し只用仕上砥」（堺一文字）。"],
    ["【课程建议】", "原课程针对初学者给出的教学性建议，随水平提高可调整。例如「初学先不要追求霞面」。"],
    ["【口径差异】", "不同来源之间存在冲突或表述不一致，本文档如实列出并给出调和思路，见附录 C。"],
  ]));

A(H2("四、图版说明"));
A(P("dao/ 目录提供了 11 张配图。它们的分辨率并不低（多为 1536×1024），但信息密度极高 —— 一张图往往塞进 6～9 个独立面板。整张图放在 A4 版心上时，面板内的正文只有约 5～6 pt，纸面阅读非常吃力。因此本文档对配图做了三件事："));
A(numItem([[["总览 + 分解。", { bold: true }], ["每张原图先以「（总览）」整幅呈现，用作定位地图；随后拆成分解图逐一放大。分解边界不是目测的，而是用一个「低方差行 / 列」检测程序找出面板之间的真实分隔带 —— 早期目测版本曾把 S25、S27、S28、S30 的若干面板从中间切断。", {}]]]));
A(numItem([[["10 张原图共拆出 75 张分解图。", { bold: true }], ["每张分解图按其像素宽度定尺寸，使图内文字稳定落在约 42 px/cm，相当于整幅呈现（约 90 px/cm）的 ", {}], ["2 倍放大", { bold: true }], ["，正文字号约 11～12 pt，纸面可直接阅读。", {}]]]));
A(numItem([[["补绘 5 张说明图。", { bold: true }], ["第 6、7、8、9、12 章在原始素材中完全没有配图，而它们恰好是全课最不可逆（裏押し）、最容易误解（カエリ 的双重身份）、最反直觉（修低点要磨周围）的部分。这 5 张为本文档绘制，图注中标注「本图为本文档绘制」以便与原始素材区分。", {}]]]));
A(bullet([[["S29.png 未被采用。", { bold: true, color: RED }], ["该图第 3 节存在一条镜像倒置的乱码文字带，第 5 节标题误作「姐度控制参考」（应为「角度」），属于原图生成缺陷。其内容与 S28.png、S30.png 完全重叠，故以后两图替代。详见附录 C。", {}]]]));
A(bullet("此外，各图的关键判读内容仍然同步转写为正文表格 —— 即使完全不看图，文档本身也是完整可用的。"));

A(spacer(200));
A(box("阅读建议", [
  [["第一次通读", { bold: true }], ["：按顺序读第 1–6 章，建立几何与角度认知，这是全部内容的地基。", {}]],
  [["准备实际磨刀", { bold: true }], ["：直接看第 9 章（标准作业流程 SOP）与附录 B（速查卡）。", {}]],
  [["磨完出问题", { bold: true }], ["：查第 10 章（诊断与排障）与第 11 章（验收）。", {}]],
  [["买砥石 / 换钢材", { bold: true }], ["：查第 8 章、第 12 章、第 13 章。", {}]],
]));

// ---------- TOC ----------
A(new Paragraph({ pageBreakBefore: true, spacing: { before: 0, after: 240 },
  children: [run("目　录", { size: 30, bold: true, color: NAVY })] }));
A(new TableOfContents("目录", { hyperlink: true, headingStyleRange: "1-2" }));

// =====================================================================
A(H1("第 1 章　先给结论：心法与底层原则"));
A(P("本章是全文的压缩版。如果只记住一页，记这一页。"));

A(H2("1.1 五句口诀（原课程第 24 课）"));
A(box(null, [
  [["先看刀，再选石。", { bold: true, size: 24, color: NAVY }]],
  [["正面随切刃，背面永远平。", { bold: true, size: 24, color: NAVY }]],
  [["粗石看毛刺，细石减压力。", { bold: true, size: 24, color: NAVY }]],
  [["哪里没到磨哪里，不按次数磨。", { bold: true, size: 24, color: NAVY }]],
  [["锋利看刃口，好不好切看几何。", { bold: true, size: 24, color: NAVY }]],
], { fill: "EAF0F8", bar: NAVY }));

A(H2("1.2 四条底层原则"));
A(P("这四条是从全部课程中提炼出的、贯穿始终的判断依据。后续每一章的具体做法，本质上都是它们的展开。"));

A(H3("原则一：研磨的对象是「几何」，不是「锋利度」"));
A(RP([["【结构原则】", { bold: true, color: NAVY }], ["　堺一文字光秀明确要求：磨柳刃之前首先要检查刀的整体形状。因为只追求锋利而不断磨刃尖，会逐渐破坏刀型、缩短刀的寿命。", {}]]));
A(P("柳刃真正要长期维护的，是切刃（きりは / Kiriba，主刃面）、刃先（はさき / Hasaki，刃口）、小刃（こば / Koba，二次刃面）、しのぎ筋（しのぎすじ / Shinogi-suji，镐线）、裏すき（うらすき / Urasuki，背面凹槽）、裏押し（うらおし / Uraoshi，背面平磨区域）以及整条刃線（はせん / Hasen，刃线）的形状。锋利，是这套几何正确之后的副产品。"));
A(box(null, [[["由此得到全课最重要的一句诊断语：「锋利 ≠ 几何正确」。一把能割纸、却拉不好刺身的柳刃，是完全存在的。", { bold: true }]]], { fill: "FDF6E7", bar: "B7791F" }));

A(H3("原则二：正面可主动塑形，背面只能谨慎维护（不对称原则）"));
A(RP([["【结构原则】", { bold: true, color: NAVY }], ["　这是柳刃与西式双刃刀最根本的分野。正面（切刃侧）允许你通过角度与压力主动调整几何；背面因为存在 裏すき（背面凹槽），每磨一次都在永久消耗它，且无法靠普通磨刀恢复。", {}]]));

A(H3("原则三：研磨量由「结果」决定，不由「次数」决定"));
A(P("全课反复否定「每段磨 20 下 / 30 下」这类计数式操作。原因是钢材、砥石、刀况不同，磨削速度差异极大。正确的循环永远是：磨几次 → 停 → 检查 → 决定下一步。哪一段没有出现 カエリ（Kaeri，返刃 / 毛刺），就只补哪一段。"));

A(H3("原则四：先读懂刀，再决定怎么磨"));
A(P("拿到一把柳刃，第一步不是套用任何磨法，而是判断它原本的 刃付け（はづけ / Hazuke，开刃 / 刃口研磨几何）是什么：是平切刃还是 ハマグリ刃（はまぐりば / Hamaguri-ba，蛤刃 / 微凸刃）？是霞（かすみ / Kasumi）结构还是 本焼（ほんやき / Hon'yaki，本烧）？切刃有没有被前人磨出小刃？"));
A(P("初期维护的默认动作是延续原有几何，而不是把任何一把刀都改成自己理解的形状。"));

A(H2("1.3 一句话区分「磨刀石教程」与「柳刃研ぎ」"));
A(T([4815, 4815],
  ["典型磨刀石教程", "柳刃研ぎ（とぎ / Togi，研磨）"],
  [
    [["#1000 磨锋利", "↓", "#3000", "↓", "#8000", "↓", "完成"],
     ["检查刀型与刃线", "→ 判断是否需要修正几何", "→ 维护整个切刃厚度", "→ 建立 / 恢复刃尖", "→ 精细调整切刃几何", "→ 仕上げ（精磨）", "→ 极少量 裏押し", "→ 完全去除 カエリ", "→ 最后检查刃线、切先、アゴ 与左右整体几何"]],
  ]));
A(P("差别不在番手，而在于：前者的对象是「刃口」，后者的对象是「整把刀的几何」。", { color: SLATE }));

// =====================================================================
A(H1("第 2 章　几何认知：柳刃由哪些面构成"));
A(P("柳刃是 片刃（かたは / Kataha，单刃）刀。正面与背面的结构完全不同，且承担不同的功能。这一章是后面所有操作的地基。"));

A(H2("2.1 正面与背面的结构序列"));
A(T([1300, 8330],
  ["面", "从刀背到刃口的结构序列"],
  [
    ["正面（表）", "峰（みね / Mine，刀背）　→　平地（ひらじ / Hiraji，刀身平面）　→　しのぎ筋（镐线）　→　切刃（主刃面）　→　刃先（刃口）"],
    ["背面（裏）", "外缘平面（即 裏押し 区域）　→　裏すき（背面凹槽，中间凹进去的区域）　→　刃先（刃口）"],
  ]));
A(RP([["【结构原则】", { bold: true, color: NAVY }], ["　藤次郎（TOJIRO）对传统和包丁结构的说明非常明确：背面并不是一整块平面，而是有一个凹陷的 裏すき。它的作用之一是减少背面与砥石的接触面积，帮助建立稳定的平面和锋利刃口，并影响食材脱离刀面的性能。", {}]]));

A(figure("s7.png", "图 2-1（总览）　しのぎ筋（镐线）与切刃（主刃面）详解 —— 正面结构、「越磨越厚」的成因、记号笔法判读"));
A(panelSet("s7.png", "2-1"));

A(H2("2.2 各部位的功能与研磨态度"));
A(T([1750, 1450, 3100, 3330],
  ["部位", "中文", "功能", "研磨时的态度"],
  [
    ["切刃（きりは）", "主刃面", "从镐线延伸到刃口的大斜面；它的角度就是刀匠预设的基础研磨角，它的厚度决定切入后的顺畅度", "核心维护对象。必须长期保持薄；不能只磨最下面的刃口"],
    ["しのぎ筋", "镐线", "平地与切刃的分界线；决定切刃宽度与整体几何，是全刀的几何基准", "会被涉及，但不能为了「漂亮」专门猛磨，不能磨成波浪，不能随意改变位置"],
    ["刃先（はさき）", "刃口", "真正切入食材的交汇线", "由结果（カエリ）判断是否磨到，而非次数"],
    ["小刃（こば）", "二次刃面", "刃口附近额外磨出的一小段更大角度的面", "柳刃基础磨法中通常是「误差产物」，不是目标；长期积累会使刀变厚"],
    ["裏すき（うらすき）", "背面凹槽", "减少背面接触面积、辅助建立平面与锋利刃口、改善食材离刃", "只能保护，不能主动加工；被磨浅后需专业研ぎ師重做"],
    ["裏押し（うらおし）", "背面平磨（区域 / 动作）", "凹面外围的窄接触带；去除カエリ、修整刃口", "宁少勿多。宽度失控就是几何被破坏的警报"],
    ["切先（きっさき）", "刀尖", "精细操作部位；此处切刃几何会发生变化", "轻压、短行程，不可推出砥石边缘"],
    ["アゴ（顎）", "刀根 / 刃跟", "靠近柄部的刃口末端，整条刃线的起点", "最怕习惯性过磨导致局部内凹"],
  ]));

A(H2("2.3 核心机理：「锋利但不好切」是怎么产生的"));
A(P("这是全课最需要理解的因果链，也是第 7、19、23 章的共同基础。"));
A(box("失控链条", [
  [["长期只磨最下面的刃先（刃口）", { bold: true }]],
  ["↓　刀不断消耗变窄，但上方的切刃没有同步减薄"],
  [["↓　刃口后方的「肩部」越来越厚", { bold: true, color: RED }]],
  ["↓　入刀（接触鱼肉的瞬间）依然容易"],
  [["↓　但进入几毫米后阻力明显增加，容易挤压柔软鱼肉，切面不干净", { bold: true, color: RED }]],
  [["结果：一把「能割纸，但拉刺身不好用」的柳刃。日文用 抜け（ぬけ / Nuke，通过感 / 离刃感）来描述后半段的表现。", { bold: true }]],
], { fill: "FBEEEE", bar: RED }));
A(RP([["【结构原则】", { bold: true, color: NAVY }], ["　貝印（KAI）的技术资料给出的对策是：应连同刃口上方约 1–2 cm 的切刃一起维护，使整体保持锐利的楔形。堺一文字的说法更直接 —— ", {}], ["切刃必须长期保持薄。", { bold: true }]]));

// =====================================================================
A(H1("第 3 章　角度体系（全课最反直觉的一章）"));
A(P("初学柳刃最常见、也最有破坏性的错误，就是把网上流传的「日本刀磨刀角度 10–15°」直接套到柳刃上。本章先拆掉这个错误，再建立正确的角度观。"));

A(H2("3.1 先分清两个完全不同的「角度」"));
A(P("很多初学者把这两件事混为一谈，导致后续所有描述都对不上。"));
A(T([2400, 3600, 3630],
  ["名称", "定义", "取值与要点"],
  [
    ["① 研磨角度（上下）", "刀身相对于砥石表面的角度", "不设定数值，由切刃面本身决定（见 3.2）"],
    ["② 摆放角度（左右）", "从上往下看，刀身与砥石长边方向的夹角", "一般约 15°–30°。具体角度不是核心，目的是让你能稳定磨到整段切刃"],
  ]));
A(P("这两个角度要同时掌握，才能磨出又薄又直的柳刃。", { color: SLATE }));

A(figure("s1.png", "图 3-1（总览）　柳刃的磨刀角度 —— 基础角的找法、蛤刃微抬、背面 0°，以及「研磨角度 / 摆放角度」的区分"));
A(panelSet("s1.png", "3-1"));

A(H2("3.2 正面基础角度 ＝ 让切刃面贴住砥石"));
A(RP([["【结构原则】", { bold: true, color: NAVY }], ["　柳刃从 しのぎ筋（镐线）到 刃先（刃口）本身已经形成了一个切刃面 —— 它就是刀匠提前给你的「角度导向」。堺一文字明确指出：和包丁因为有 しのぎ筋 和切刃，可以根据这个既有面找到砥石接触角度。", {}]]));
A(H3("找法（不需要量角器）"));
A(numItem("把柳刃正面放到砥石上，先让刀躺低。"));
A(numItem("慢慢抬起刀背。"));
A(numItem("感觉整个切刃面开始同时接触砥石 —— 这个位置就是你的基础研磨角度。"));
A(box(null, [[["不是拿量角器找 15°，而是找切刃面。", { bold: true, size: 23, color: NAVY }]]], { fill: "EAF0F8", bar: NAVY }));
A(RP([[...NG], ["常见错误：", { bold: true, color: RED }], ["　看到「日本刀磨刀角度 10–15°」，于是直接把柳刃抬到 10–15° 磨。10–15° 是双刃洋包丁（西式双刃厨刀）的通用基础教学值 —— 藤次郎公开教程中的 10–15° 也是这种通用磨刀基准，不能直接套到柳刃切刃上。这样做很容易变成只磨刃口、不磨切刃，慢慢制造出越来越厚的 小刃（二次刃面），破坏柳刃原有几何。", {}]]));

A(H2("3.3 精修刃先：ハマグリ刃 的「微抬」到底抬多少"));
A(P("这是基础角度之外唯一的例外动作，只在精磨阶段、且确认这把刀本来就是蛤刃时才做。"));
A(RP([["从「切刃完整贴石」的基准位置，再抬约 ", {}], ["1–3° 这个量级", { bold: true }], ["。但必须强调：1–3° 只是用来理解动作幅度的参考，不是日本柳刃统一规定的标准角度。实际操作应看接触区域与磨痕，而不是拿量角器追 2°。", {}]]));
A(P("以 300 mm 柳刃、刀身宽约 30 mm 换算，「微抬」的实际幅度小到什么程度："));
A(T([2200, 2600, 4830],
  ["再抬角度", "刀背抬起高度（约值）", "体感"],
  [
    ["1°", "约 0.5 mm", "几乎感觉不到"],
    ["2°", "约 1.0 mm", "非常轻微"],
    ["3°", "约 1.6 mm", "仍然很小"],
  ]));
A(box("初学者的安全做法", [
  "① 切刃完全贴石 → 这是基准位置，用于维护整个切刃。",
  "② 手指压力逐渐移向刃先 → 开始加强切刃下部。",
  "③ 刀背只抬约 0.5–1 mm 试磨。",
  [[...NG], ["④ 如果只出现一条非常明显的窄亮线 → 抬得太高，你正在制造 小刃（二次刃面），立即降低。", {}]],
  [[...WARN], ["宁可蛤刃做得不明显，也不要抬角过头。前几次练习建议从「几乎不抬 → 约 0.5 mm 级微抬」开始体会。", { bold: true }]],
]));

A(figure("S25.png", "图 3-2（总览）　切刃贴紧砥石后需要再抬起多少度 —— 基准角、1–3° 微抬的实际高度、记号笔磨痕对比"));
A(panelSet("S25.png", "3-2"));

A(H2("3.4 背面角度 ＝ 0°"));
A(box(null, [
  [["裏押し（背面平磨）＝ 0°，刀背面完全平贴砥石。", { bold: true, size: 24, color: NAVY }]],
  [[...NG], ["不要抬刀背　　", {}], [...NG], ["不要自己找 3°、5°　　", {}], [...NG], ["不要像双刃刀一样磨", {}]],
  ["一旦抬角，你实际上是在背面制造一个本来不应该存在的新刃面。这一条不要自行发挥。"],
], { fill: "EAF0F8", bar: NAVY }));
A(P("同时，裏押し 必须使用非常平的砥石 —— 砥石不平，就谈不上真正的 0° 平贴。详见第 6 章与第 8.4 节。"));

A(H2("3.5 【口径差异】关于具体角度数值"));
A(RP([[...WARN], ["配图 S30 给出了具体的角度参考表：切刃角度约 10°–13°、刃先角度约 12°–15°、基准角约 13°；并给出「以 13° 为中心、每次微调 0.5°–1°」的操作建议。这与课程正文反复强调的「不要背固定角度、以切刃面为准」在表述上存在张力。", {}]]));
A(P("调和思路（本文档的建议）："));
A(bullet([[["把这些数字当作事后校验值，不要当作事前设定值。", { bold: true }], ["它们描述的是「常见柳刃的切刃角落在哪个区间」，可以用来判断一把刀是否异常、或与他人沟通；但实操时的输入信号仍然是接触位置与记号笔磨痕。", {}]]]));
A(bullet("S30 的真正价值不在具体数值，而在它把「刀背高度变化 → 接触点在切刃上移动」这一因果关系可视化了：角度小 → 接触点上移（靠镐线）；角度大 → 接触点下移（靠刃口）。这个映射关系是普适的，与具体是 11° 还是 13° 无关。"));
A(bullet("凡两者冲突时，以「找切刃面 / 看磨痕」为准。"));

A(figure("S30.png", "图 3-3（总览）　贴紧砥石后的正视图（从刀尖看向刀柄）—— 刀背高度与接触点位置的映射关系"));
A(panelSet("S30.png", "3-3"));

// =====================================================================
A(H1("第 4 章　动作体系：分段、手势与压力"));
A(P("第 3 章解决「刀怎么放」，本章解决「手怎么动」。原课程明确指出：角度决定刀怎么接触砥石，压力决定哪里被磨掉得更多。"));

A(H2("4.1 分段研磨"));
A(P("长柳刃（如 300 mm）不能一次从刀根磨到刀尖，必须分段："));
A(box(null, [[["アゴ（刀根）　→　中段　→　前段　→　切先（刀尖）", { bold: true, size: 23, color: NAVY }]]], { fill: "EAF0F8", bar: NAVY }));
A(bullet("段与段之间必须有重叠，避免磨出高低不平的「台阶」。"));
A(bullet([[["预防性习惯（第 22 课）：", { bold: true }], ["不要每次都用同一个固定顺序。偶尔改变起始段，例如「中段 → 刀根 → 前段 → 刀尖」，可以减少「第一段永远磨得最多」的累积性误差 —— 这正是 アゴ（刀根）长期内凹的主因。真正应该决定研磨量的是刀况，而不是顺序。", {}]]]));

A(H2("4.2 双手分工（以右利手柳刃为例）"));
A(T([1700, 7930],
  ["部位", "任务"],
  [
    ["右手（握柄）", "控制角度与运动。核心任务不是使劲，而是让切刃面稳定贴住砥石。磨的过程中如果右手上下晃动，切刃就容易被磨成不受控的圆弧。"],
    ["左手（2–3 指）", "压在正在研磨区域的切刃附近。原则极其简单：磨哪里，手指就跟到哪里 —— 磨根部手指在根部，磨中段手指移到中段，磨刀尖手指跟到刀尖附近。绝不能手指一直压在刀中间，却试图磨完整把 300 mm 柳刃。"],
  ]));

A(H2("4.3 推 / 拉的用力分配"));
A(P("初学阶段建议建立的习惯：朝刃口方向运动时加压，离开刃口方向时减压。但不要理解成「一边完全不出力」—— 核心是一个方向承担主要研磨压力、回程明显放松，这样更容易控制切刃几何。"));
A(RP([[...NG], ["「压得越重 → 磨得越快」是错误认知。压力过大会让刀身变形、角度不稳定，也更容易把 しのぎ筋（镐线）磨乱。", {}]]));

A(H2("4.4 压力三档"));
A(P("不需要用秤记公斤，建立三个档位就够："));
A(T([2400, 1900, 2200, 3130],
  ["阶段", "典型番手", "压力", "目的"],
  [
    ["修正 / 建立刃口", "#1000", "中等（■■■■）", "维持切刃几何，让整条刃线形成连续的 カエリ"],
    ["精磨", "#3000", "轻（■■）", "消除粗划痕、细化刃口，让 カエリ 越来越小"],
    ["仕上げ（最终精磨）", "#6000–#8000", "极轻（■）", "已不是靠力量削钢，而是整理刃先"],
  ]));
A(box(null, [[["规律：砥石越细 → 压力越小。越接近 仕上げ（しあげ / Shiage，精磨收尾），压力越轻、磨的次数越少、检查越频繁。", { bold: true }]]], { fill: "EAF0F8", bar: BLUE }));

A(H2("4.5 压力位置决定几何 —— 控制蛤刃的真正手段"));
A(P("左手手指除了「跟随研磨位置」之外，还有第二层控制：可以稍微偏向镐线侧或刃口侧，产生完全不同的结果。"));
A(T([2100, 2500, 2400, 2630],
  ["压力偏向", "砥石主要作用区", "效果", "过度的后果"],
  [
    ["しのぎ筋（镐线）侧", "切刃上部", "减薄切刃、调整整体几何（薄刃化的主要手段）", "しのぎ筋 上移、变宽、变得不整齐甚至出现波浪"],
    ["刃先（刃口）侧", "切刃下部", "建立 / 精修刃口，配合极微小角度变化维持 ハマグリ刃", "退回「只磨刃口」的错误，刀最终越来越厚"],
  ]));
A(P("因此，真正漂亮的蛤刃不是靠一个固定的「12°」磨出来的，而是靠压力分配形成的连续过渡：切刃上部适度研磨 → 切刃中部自然过渡 → 刃先附近轻微加强，最终形成一个极浅、连续的凸曲面。"));

A(H2("4.6 凸切刃（跷跷板现象）的 A/B/C 三段压力法"));
A(RP([["这是第 25 课新增的进阶内容，针对一种非常具体的现象：", {}], ["把切刃放在确认完全平整的砥石上，中间某个位置先接触，刀可以以这个位置为支点前后摇动，像跷跷板。", { bold: true }]]));
A(H3("这意味着什么"));
A(P("从切刃的横截面看，它是一个凸面 —— 这与 ハマグリ刃（蛤刃 / 微凸刃）的几何特征吻合。"));
A(box(null, [
  [[...OK], ["不能因为它不能整个面同时贴住砥石，就判断「切刃不平、需要磨平」。", { bold: true }]],
  [[...WARN], ["对于这种真正有明显微凸几何的切刃，「让整个切刃完全贴石」本身就做不到。你实际上是在通过压力位置和非常小的角度变化，让砥石依次处理切刃的不同区域。", {}]],
  [[...NG], ["强行把跷跷板磨成完全平面，相当于主动改变原厂的 刃付け（开刃几何），且不可逆。", { color: RED }]],
], { fill: "FDF6E7", bar: "B7791F" }));

A(H3("A / B / C 三区定义"));
A(T([1300, 2400, 3000, 2930],
  ["区", "位置", "动作", "目标"],
  [
    ["A 区", "镐线侧（切刃上部）", "刀背微微降低 ＋ 手指压力偏 A；接触点 B → A", "维护切刃上部与厚度，避免镐线不断上移"],
    ["B 区", "中部 / 跷跷板支点附近", "自然放下刀身，找到中间先接触的位置；轻磨 2–3 下", "建立基准位置"],
    ["C 区", "刃口侧（切刃下部）", "刀背微微抬高 ＋ 手指压力靠 C；接触点 B → C", "精修刃先，获得锋利度"],
  ]));
A(RP([["压力分配：", { bold: true }], ["A ＞ B ＞ C（从后向前逐渐减小）。", {}]]));

A(H3("最关键的一点：不是三档切换，而是连续移动"));
A(P("高水平操作是让砥石接触点沿着原有凸曲面在 A → B → C 之间做非常细微、连续的变化。如果真的「A 磨一个平面 → B 磨一个平面 → C 再磨一个平面」，最后会把圆弧磨成三个折面。"));
A(box("第一次练习的安全流程（记号笔测试）", [
  "① 整个切刃涂黑记号笔。",
  "② 在 B 位置轻磨 2–3 下 → 看磨痕（应集中在中部）。",
  "③ 稍微降低刀背，轻磨 2–3 下 → 看 A 区（磨痕移向镐线侧）。",
  "④ 从 B 极轻微抬刀背，轻磨 2–3 下 → 看 C 区（磨痕移向刃口侧）。",
  [[["你会第一次非常直观地看到：刀背只改变一点点，砥石接触区域就在整个切刃上移动。这比记「1°、2°、3°」有用得多。", { bold: true }]]],
]));
A(RP([[...NG], ["何时说明「抬得过高」：只有最下面出现一条很窄的、与刃口平行的亮线 / 磨痕，切刃上部磨痕消失 —— 这是在制造 小刃（二次刃面）。应立即降低刀背角度，回到 B 或从 B 向 C 轻微移动。", {}]]));

A(figure("S25-2.png", "图 4-1（总览）　凸切刃（跷跷板现象）的磨刃方法 —— A/B/C 三段压力法", 16.2, 22.5));
A(panelSet("S25-2.png", "4-1"));

// =====================================================================
A(H1("第 5 章　记号笔法：贯穿全课的核心训练工具"));
A(P("记号笔法在原课程中出现于第 2、6、7、8、17、25 课以及全部排障专题，是使用频率最高的单项技术。它把「凭手感猜角度」变成「看证据判断」，因此单独成章。"));

A(H2("5.1 操作步骤"));
A(numItem("在整个切刃面轻轻涂一层记号笔（涂黑）。"));
A(numItem("按切刃原来的贴石位置，不加额外角度，轻磨 3–5 下。"));
A(numItem("擦干，观察墨水消失的分布（即砥石的实际接触痕迹）。"));

A(H2("5.2 判读表"));
A(T([2900, 2700, 4030],
  ["磨痕表现", "判断", "修正"],
  [
    ["整片切刃基本一起、均匀消失", "接触正确，角度合适", "保持"],
    ["只有最下面刃口附近消失", "角度太高（刀背抬太高），实际上只在磨刃先", "降低刀背，重新找到切刃原有接触面"],
    ["只有靠近しのぎ筋处消失", "角度太低（刀放得太低），压力集中在镐线附近", "刀背稍微抬高"],
    ["上下都磨到、中间没磨到", "不一定是角度错。可能是切刃本身微凹、原厂几何、既往研磨造成的不平，或砥石状态有问题", "先判断几何，不要为了追求「整面亮」大量改变一把本来正常的刀"],
    ["某一小段始终留下黑色", "先查砥石是否平；砥石确认平整仍不接触，则可能是切刃局部低点 / 几何差异", "不要猛磨该低点（低点接触不到砥石，越压也不一定磨得到），往往需要修整周围的高点"],
  ]));
A(box(null, [[["记号笔法的价值在于：低点本身接触不到砥石，你越用力压它，也不一定能直接磨到。看得见接触位置，才谈得上调整。", { bold: true }]]], { fill: "EAF0F8", bar: BLUE }));

A(H2("5.3 变体用法"));
A(bullet("判断切刃弧形性质（第 10.4 节）：整个切刃涂黑，轻磨 3–5 下，据磨痕分布区分「正常微凸」与「局部凹陷」。"));
A(bullet("诊断 #3000 是否磨到刃先（第 10.3 节）：只涂刃先附近的切刃区域，在 #3000 上以现有角度磨 2–3 下，看 C 区是否掉色。"));
A(bullet("练习蛤刃微抬（第 3.3、4.6 节）：先正常贴面磨几下看接触区，再轻微改变压力 / 角度磨刃先，观察磨痕是否形成从镐线附近 → 切刃中部 → 刃先的自然过渡。"));

// =====================================================================
A(H1("第 6 章　裏押し（背面平磨）—— 唯一不可逆的动作"));
A(P("原课程称这是「柳刃最不能乱磨的地方」，也是新手最容易永久毁掉一把刀的地方。它之所以单独成章，是因为它的损害无法靠普通磨刀恢复。"));

A(H2("6.1 一句话总纲"));
A(box(null, [[["正面可以磨，背面要「惜磨」。", { bold: true, size: 26, color: NAVY }]]], { fill: "EAF0F8", bar: NAVY }));

A(H2("6.2 三条铁律"));
A(T([1100, 2500, 6030],
  ["#", "铁律", "说明"],
  [
    ["①", "角度 ＝ 0°，完全平贴", "【结构原则】刀背面完全平贴砥石，并且砥石必须非常平。一旦抬角，就是在背面制造一个本不应存在的新刃面。"],
    ["②", "只用 仕上砥（しあげと / Shiageto，精磨砥石）", "【流派做法】堺一文字明确建议：荒砥（あらと / Arato，粗砥石）和 中砥（なかと / Nakato，中砥石）磨削力太强，很容易把 裏押し 做过头。正面用 #1000 出 カエリ 后，翻到背面应直接使用较细的仕上砥。"],
    ["③", "宁少勿多，达到目的马上停止", "不规定「10 下」或「20 下」。正常维护可能只需要非常少的往复。你是在去除上一阶段产生的 カエリ，不是在扩大背面的磨痕。"],
  ]));

A(H2("6.3 观察方法：怎么知道自己磨过头了"));
A(P("磨完以后，把背面擦干，在灯光下观察。"));
A(RP([[...OK], ["正常：", { bold: true, color: GREEN }], ["外围有一圈窄而连续的研磨带 ＋ 中间仍然明显保留 裏すき（背面凹槽）。", {}]]));
A(RP([[...NG], ["异常：", { bold: true, color: RED }], ["「背面亮亮的平面越来越宽」。这通常不是磨得漂亮，而是磨多了。", {}]]));

A(H2("6.4 失控链条（不可逆）"));
A(box(null, [
  [["每做一次 裏押し，都会永久磨掉一点钢。长期过度研磨的后果是：", {}]],
  [["裏押し 区域越来越宽", { bold: true, color: RED }]],
  ["↓"],
  [["裏すき（背面凹槽）越来越浅", { bold: true, color: RED }]],
  ["↓"],
  [["背面的几何结构逐渐被破坏 → 不仅影响锋利度，还影响食材脱离刀面的性能", { bold: true, color: RED }]],
  ["↓"],
  [["这个过程不能靠普通磨刀恢复。严重时需要专业 研ぎ師（とぎし / Togi-shi，磨刀师）重新做 裏すき。", { bold: true }]],
], { fill: "FBEEEE", bar: RED }));

A(H2("6.5 频率：不是「正面 30 下、背面 30 下」"));
A(P("柳刃与双刃刀不同，不能机械地理解成「正 1 下 → 背 1 下 × 20」。实际思路更接近："));
A(box(null, [[["正面完成精磨　→　背面 0° 轻触处理毛刺　→　检查　→　必要时重复极少次数", { bold: true, size: 22, color: NAVY }]]], { fill: "EAF0F8", bar: NAVY }));
A(P("尤其进入细砥阶段以后，裏押し 的动作应该非常克制。"));
A(diagram("fig6-1", "图 6-1　背面结构与「裏押し」的失控链条 —— 裏押し带的宽度，就是判断背面有没有被磨过头的唯一指标（本图为本文档绘制）"));

A(H2("6.6 最容易犯的错误"));
A(RP([[...NG], ["发现还有一点毛刺 → 背面再磨 20 下 → 还不放心，再磨 20 下。", { bold: true, color: RED }]]));
A(P("你为了去掉几微米的毛刺，却可能持续扩大 裏押し 区域。正确原则是：背面永远使用「达到目的所需的最低研磨量」。"));
A(RP([[...WARN], ["特别提醒：某些高合金不锈钢（如部分钴系）的 カエリ 更顽固，此时最容易犯的错误就是「毛刺去不掉 → 背面一直磨」。钢材再难磨，也不能牺牲 裏すき。", {}]]));

// =====================================================================
A(H1("第 7 章　カエリ（返刃 / 毛刺）的全周期管理"));
A(P("カエリ 在不同阶段的意义完全相反：在 #1000 它是必须出现的成功信号，在最终阶段它是必须彻底消失的失败残留。理解这一点，就理解了「刚磨完极锋利、切几刀就钝」的原因。"));

A(H2("7.1 什么是 カエリ"));
A(P("正面磨到刃口后，最薄的一层钢会向背面翻卷，形成一道极细的卷边。这就是 カエリ（Kaeri，返刃 / 毛刺）。"));

A(H2("7.2 三个阶段的目标完全不同"));
A(T([2000, 2500, 5130],
  ["阶段", "对 カエリ 的目标", "判断标准"],
  [
    ["建立期（#1000）", "必须出现", "从 アゴ（刀根）→ 中段 → 前段 → 切先（刀尖），整条刃线都出现细小而连续的返刃。这是「已经磨到刃口」的唯一可靠信号。"],
    ["缩小期（#3000–#6000）", "越来越小、越来越难感觉到", "如果 #6000 还能摸到很大的毛刺，通常说明压力太大或磨得太多。"],
    ["归零期（最终）", "彻底消失", "手感 / 光线 / 切割测试三重确认（见 7.5）。"],
  ]));
A(RP([[...NG], ["「毛刺越大越好」是错误的。", { bold: true, color: RED }], ["貝印只要求整条刃线形成能够确认的细小返刃；磨出巨大毛刺通常只意味着你多磨掉了钢材。", {}]]));

A(diagram("fig7-1", "图 7-1　カエリ 的全周期：#1000 必须出现 → 精磨阶段越来越小 → 最终必须归零（本图为本文档绘制）"));
A(H2("7.3 怎么摸 カエリ"));
A(numItem("手指从刀背方向，向刃口方向轻轻滑。"));
A(numItem("到刃口时，如果感觉到非常细微的「挂手 / 小台阶」，就是 カエリ。"));
A(numItem("分段确认：根部 ✓　中段 ✓　前段 ✓　刀尖 ✓。只有整条刃线都有返刃，才说明这一阶段真正磨到刃口。"));
A(box(null, [[[...NG], ["绝对不要沿着刀刃长度方向（左右）滑手指 —— 会受伤。", { bold: true, color: RED }]]], { fill: "FBEEEE", bar: RED }));

A(H2("7.4 某一段没有返刃怎么办"));
A(RP([[...OK], ["正确：只继续磨那一段。", { bold: true, color: GREEN }]]));
A(RP([[...NG], ["错误：因为刀尖没出毛刺，就把整把刀重新磨几十次 —— 已经磨到位的区域会被过度磨损，慢慢改变刃线形状。", { color: RED }]]));

A(H2("7.5 为什么最终必须彻底去除"));
A(P("大的返刃本身很薄。刚磨完时它还是直的，摸起来异常锋利；实际切割后，返刃折断或翻倒，锋利度迅速下降。这就是「刚磨完锋利得吓人、切几刀突然变钝」的机理。"));
A(box(null, [[["真正稳定的刃口应该是两侧几何真正交汇，而不是靠一片薄薄的钢屑在切。", { bold: true }]]], { fill: "EAF0F8", bar: BLUE }));

A(H3("去除方法"));
A(bullet("精磨阶段完成正面的 刃付け（刃口研磨）后，翻到背面。"));
A(bullet("进行极轻的 裏押し（背面平磨）：0° 完全平贴、细砥石、压力非常轻。"));
A(bullet("目的只有一个 —— 把翻到背面的 カエリ 去掉，不是继续扩大 裏押し 区域。"));
A(bullet("必要时正面极轻收尾，再回背面极轻触，反复次数极少。目标是 カエリ 消失，而不是把它从正面翻到背面、再从背面翻回正面。"));

A(H3("三重确认"));
A(T([1600, 8030],
  ["方法", "标准"],
  [
    ["手感", "从刀背向刃口方向垂直轻摸，不应该再感觉明显挂手。"],
    ["光线", "对着灯观察 刃先（刃口）。理想的锋利刃口非常细，通常不会形成明显连续反光线；如果某段明显反光，可能仍有钝点、卷刃或局部问题。"],
    ["切割测试", "可以用薄纸做基础检查，但别把「切纸」当成柳刃的最终标准。真正的柳刃最终还要看切食材时的阻力和切面（见第 11 章）。"],
  ]));

// =====================================================================
A(H1("第 8 章　砥石体系与面直し"));
A(box(null, [[["不是番数越多越专业。专业的关键是：知道什么时候该用哪一块。", { bold: true, size: 23, color: NAVY }]]], { fill: "EAF0F8", bar: NAVY }));

A(H2("8.1 番手分工"));
A(T([1700, 1750, 1300, 2900, 1980],
  ["番手区间", "日文分类", "典型", "任务", "日常使用频率"],
  [
    ["#220–#400", "荒砥（粗砥石）", "#320", "大量削钢、修崩口、改变几何、修正刀型、大幅减薄切刃", "极低。正常维护基本不要碰"],
    ["#800–#1200", "中砥（中砥石）", "#1000", "建立刃口、修正常磨损、形成连续 カエリ", "主力。只买一块「磨刀用」砥石就选这一级"],
    ["#2000–#4000", "中仕上砥（中精磨）", "#3000", "消除 #1000 粗划痕、细化刃口、开始明显降低 カエリ", "常用过渡级，但非绝对必须"],
    ["#5000–#8000", "仕上砥（精磨砥石）", "#6000 / #8000", "精修刃先、去除细小 カエリ、提升切割细腻度", "完成级。专业寿司 / 刺身用途在此区间已可得到非常好的工作刃"],
    ["#10000+", "高精度仕上", "#12000", "进一步提高刃口精细程度与抛光效果", "非必需。过度抛光可能让刃口的微观「咬合感」下降"],
  ]));
A(RP([[...WARN], ["#12000 不是 #6000 的「高级替代品」，而是不同的最终刃口选择。柳刃最终停在哪个番数，与钢材、鱼种、切法以及你想要的刃口性质都有关系。", {}]]));

A(H2("8.2 按刀况选起点（不要每次机械地从最低番数开始）"));
A(T([4200, 5430],
  ["刀的状态", "建议起点"],
  [
    ["仍然锋利，只想维护", "#6000–#8000 轻维护"],
    ["轻微变钝", "#3000 → #6000/#8000"],
    ["正常明显变钝", "#1000 → #3000 → #6000/#8000"],
    ["微小 刃こぼれ（はこぼれ / Hakobore，崩刃 / 缺口）", "从 #1000 开始判断"],
    ["明显崩口 / 刃线变形", "粗砥修形 → 之后走完整流程"],
    ["高价 本焼（本烧）严重损伤", "建议交给专业 研ぎ師（磨刀师）"],
  ]));

A(H2("8.3 一套实用配置"));
A(box(null, [
  [["#1000　→　#3000　→　#6000–#8000　＋　面直し（めんなおし / Men-naoshi，砥石整平工具）", { bold: true, size: 22, color: NAVY }]],
  ["这比「#1000 → #2000 → #3000 → #5000 → #6000 → #8000 → #10000 → #12000」合理得多。你根本不需要七八块砥石。"],
], { fill: "EAF0F8", bar: NAVY }));

A(H2("8.4 面直し（砥石整平）—— 对柳刃是必修，不是附加项"));
A(RP([["【结构原则】", { bold: true, color: NAVY }], ["　柳刃的切刃、しのぎ筋 和 裏押し 全部高度依赖砥面的几何。如果砥石已经凹了，你实际上是在把砥石的曲率复制到刀身上。对 裏押し 尤其危险 —— ", {}], ["砥石不平，就谈不上真正的 0° 平贴。", { bold: true }]]));
A(box(null, [[["因此，专业磨柳刃的人真正该关注的不是「我有一块 3000 还是 5000」，而是「我的砥石现在到底平不平」。可以说，面直し 设备的重要性不亚于仕上砥石本身。", { bold: true }]]], { fill: "EAF0F8", bar: BLUE }));

A(H3("怎么知道砥石凹了：铅笔井字格法"));
A(numItem("拿铅笔在砥石表面画「井」字格。"));
A(numItem("进行 面直し，磨一会儿后观察。"));
A(numItem("铅笔线全部消失 → 整个表面基本已经接触；四周消失、中间还有铅笔 → 中间凹了，继续整平。"));

A(H3("用什么整平"));
A(P("最推荐 ダイヤモンド砥石 / 面直し砥石（金刚石整平板 / 砥石整平器）。使用时：加水 → 整平板与砥石贴合 → 均匀移动 → 检查铅笔线。不要只在砥石中间来回磨，否则可能制造新的不平。"));

A(H3("修正番手的配对（重要误区）"));
A(RP([[...WARN], ["#8000 砥石并不意味着必须用 #8000 的修正石。", { bold: true }], ["面直し 与磨刀的番数逻辑不是一回事 —— Naniwa 自己的面直し砥石实际上只有 #24、#60、#220 等规格，却就是专门用来修正砥石平面的。", {}]]));
A(T([2900, 6730],
  ["被修正砥石", "整平建议"],
  [
    ["#220–#400", "#120–#220 级修正即可"],
    ["#800–#2000", "#140–#400 金刚石板"],
    ["#3000–#5000", "#400–#600 左右更舒服"],
    ["#6000–#8000+", "可以先用金刚石板建立平面，但最终最好再调理表面（见下）"],
  ]));
A(RP([["最后一行是关键。", { bold: true }], ["用 #140/#220 金刚石板去修 #8000 可以把它修平，但修完的表面可能留下比较粗的修正纹，影响最初的手感和 仕上げ 效果。Naniwa 官方明确说明：粗 面直し 用于仕上砥石可能产生小伤痕，建议之后用接近粒度的砥石", {}], ["共ズリ（ともずり / Tomozuri，两石互磨）", { bold: true }], ["恢复表面。Shapton 对 #4000 以上要求更严格，建议使用专用修正器或较细的共ズリ方式。", {}]]));
A(box("最省钱的正确做法（针对 #5000 / #8000 级仕上砥）", [
  "① 在仕上砥上画铅笔网格；",
  "② 用一块本身平整的 #1000–#2000 砥石共ズリ；",
  "③ 铅笔线完全消失 ＝ 平面基本完成；",
  "④ 清洗干净；⑤ 再使用仕上砥磨刀。",
  [[...WARN], ["前提：拿来修 #5000 的那块 #1000/#2000 本身必须是平的，否则你是在拿一个弯曲基准去修另一块砥石。", { bold: true }]],
]));

A(diagram("fig8-1", "图 8-1　面直し（砥石整平）：凹砥石会把自己的曲率复制到刀上，铅笔井字格法与修正番手的配对（本图为本文档绘制）"));
A(H3("整平频率与使用习惯"));
A(bullet("不要等到肉眼看到「大坑」。形成「经常检查、小幅整平」的习惯，比「用十几次 → 凹得很严重 → 一次磨掉很多」合理。"));
A(bullet([[["准备做 裏押し 前，优先级最高的一件事就是：先确认砥石是平的。", { bold: true }]]]));
A(bullet("新手常犯：总在砥石正中央工作 → 中间磨损特别快 → 很快形成凹槽。正确习惯是主动利用整块砥石表面，前、中、后区域都使用。"));

A(H2("8.5 研ぎ汁（研磨泥）：什么时候留，什么时候冲"));
A(P("研ぎ汁（とぎじる / Togi-jiru，研磨泥）是磨刀过程中出现的灰黑色泥浆，主要来自砥石磨粒 ＋ 被磨下来的钢 ＋ 水。它会改变砥石与刀之间的研磨状态，所以看到泥浆不要习惯性马上全部冲掉。"));
A(T([2600, 7030],
  ["场景", "处理"],
  [
    ["#1000（削钢 / 建立刃口）", "任务是有效切削。若泥浆变得非常浓、发黑、明显发黏，可能开始影响砥石继续有效切削 → 加少量水稀释或冲掉部分，继续磨。"],
    ["#3000–#8000（仕上げ）", "适量研磨泥可帮助细化研磨痕、柔化切刃表面、改善 仕上げ 效果。不要「磨两下 → 冲干净 → 磨两下 → 又冲」。"],
    ["检查切刃时", "冲洗干净，看真实的研磨痕。"],
    ["裏押し 之前", "更重要的是砥石平整、表面状态干净可控。不要为了「泥多效果好」带着大量粗颗粒去磨背面。"],
  ]));
A(P("加水方式：不是一直把砥石泡在水流下面。更实用的做法是「表面开始变干 → 加少量水」，让表面保持湿润且有流动性的研磨泥。如果泥已变成很厚的黑色糊状物，加水稀释或适当冲洗。"));

A(H2("8.6 浸水与养护"));
A(RP([[...WARN], ["关键点：不能靠「白刚玉 / 氧化铝」判断能不能长期泡水。", { bold: true }], ["白刚玉（WA）只是磨料；真正决定能否长期浸泡的是砥石的结合剂、孔隙结构和厂家设计。", {}]]));
A(H3("判断顺序"));
A(numItem("看厂家说明。出现「Splash & Go / 水をかけて使用」→ 只需淋水，通常不要长期泡；出现「使用前に○分吸水」→ 使用前浸泡，但这也不等于可以永久泡水保存；只有厂家明确允许「常時水中保管 / permasoak」，才建议长期泡。"));
A(numItem("查具体品牌 ＋ 系列 ＋ 番手。同一品牌甚至同一系列，不同番数都可能要求不同。"));
A(numItem("不知道型号的砥石，一律按「不长期泡」处理：使用前短时间吸水，用后阴干保存。"));
A(RP([["需特别注意：", { bold: true }], ["レジノイド（树脂结合剂）、某些高密度陶瓷 / 镁质结合砥石对长期浸水可能比较敏感，可能出现软化、开裂、结合剂劣化。「需要泡 10–20 分钟」和「可以 365 天泡在水里」是两个完全不同的概念。", {}]]));
A(H3("日常养护流程"));
A(P("使用 → 清掉研磨泥 / 金属屑 → 检查平面 → 必要时 面直し → 擦掉表面水 → 阴凉通风处自然干燥 → 干燥保存。"));
A(RP([[...NG], ["不要太阳暴晒、吹风机、暖气烘或风扇直吹；快速且不均匀的干燥可能导致开裂。Shapton 也明确要求常温、避免直射日光和急速干燥。", {}]]));

// =====================================================================
A(H1("第 9 章　标准作业流程（SOP）"));
A(P("前八章是零件，本章把它们串起来。假设条件：右利手柳刃、正常变钝、无明显崩口。"));

A(H2("9.1 七步流程"));
A(T([900, 1900, 3400, 3430],
  ["STEP", "动作", "要点", "完成标志 / 常见错误"],
  [
    ["1", "检查", "看四件事：刃先（有无崩口、卷刃）、切先（形状是否正常）、刃線（有无局部凹陷）、裏すき（是否完整）", "没有结构性问题就不要碰粗砥"],
    ["2", "面直し（砥石整平）", "尤其准备做 裏押し 时，先确认砥石平（铅笔井字格法）", "铅笔线均匀消失"],
    ["3", "#1000 建立刃口", "正面朝下，切刃贴住砥石原有角度；分段研磨 アゴ → 中段 → 前段 → 切先；手指跟着研磨位置移动；中等压力", "整条刃先出现连续、细小的 カエリ。哪段没有就补哪段。× 不要「磨 30 下」"],
    ["4", "第一次 裏押し", "换到较细且已整平的砥石；背面 0° 完全平贴；轻压、少量", "カエリ 被处理。× 不是把背面磨亮"],
    ["5", "#3000 细化", "回正面，仍遵循原来的切刃几何；压力比 #1000 小；消除粗研磨痕、细化刃口、让 カエリ 越来越小；完成后再做一次非常轻的 裏押し", "磨痕细而均匀，刃口更精炼"],
    ["6", "#6000–#8000 仕上げ", "继续降低压力；可根据这把刀原来的 刃付け 对靠近刃先的位置做非常细微的压力 / 角度调整。若原本就是 ハマグリ刃 → 轻微维持它，而不是重新制造一个明显的二次刃角", "刃口锐利、无可见毛刺"],
    ["7", "最终去毛刺 ＋ 验收", "正面极轻处理 → 背面 0° 极轻 裏押し → 必要时重复极少次数。然后强光看刃口 → 检查返刃 → 切纸 → 实际切鱼", "カエリ 彻底消失；入刀容易 ＋ 抜け 顺畅 ＋ 切面干净"],
  ]));

A(diagram("fig9-1", "图 9-1　一次完整的柳刃磨刀 SOP —— 七个步骤，以及每一步不满足时该怎么办（本图为本文档绘制）"));
A(H2("9.2 压缩成一句"));
A(box(null, [[["检查 → 面直し → #1000 建立刃口 → 出 カエリ → 轻 裏押し → #3000 细化 → 轻 裏押し → #6000/8000 仕上げ → 最终去毛刺 → 检查几何", { bold: true, size: 21, color: NAVY }]]], { fill: "EAF0F8", bar: NAVY }));

A(H2("9.3 最终检查四项"));
A(T([1700, 7930],
  ["检查项", "标准"],
  [
    ["① 刃线", "从 アゴ（刀根）到 切先（刀尖）连续自然，无凹陷、无突然凸起、刀尖未变圆"],
    ["② 刃口", "灯光下不应出现明显连续的反光钝线"],
    ["③ 切刃", "没有明显高低不平、没有异常的二次刃面"],
    ["④ 裏押し", "保持窄而连续，裏すき（背面凹槽）没有被明显扩大侵蚀"],
  ]));

A(H2("9.4 重要限定"));
A(RP([[...WARN], ["这不是每次必须执行的固定菜单。", { bold: true }], ["刀只是轻微变钝，可以直接从 #3000 甚至 #6000 开始；只有出现崩口或几何问题，才需要进入粗砥和修形。起点由刀况决定 —— 这正是第 8.2 节的表。", {}]]));

// =====================================================================
A(H1("第 10 章　诊断与排障"));
A(P("本章的目标是从「照步骤磨」进入「自己诊断」。核心思维是：看到异常，第一反应不该是「再磨 20 下看看」。"));

A(H2("10.1 通用诊断顺序"));
A(box(null, [[["停　→　看磨痕　→　检查砥石　→　判断接触位置　→　再调整角度 / 压力", { bold: true, size: 22, color: NAVY }]]], { fill: "EAF0F8", bar: NAVY }));
A(P("这一个习惯能避免很多不可逆的错误。", { color: SLATE }));

A(H2("10.2 磨痕诊断（记号笔测试）"));
A(P("完整判读表见第 5.2 节。快速版本："));
A(T([3900, 5730],
  ["磨痕现象", "结论"],
  [
    ["只磨到刃口", "角度通常偏高"],
    ["只磨到镐线", "角度通常偏低"],
    ["局部不接触", "先检查砥石平面度和刀本身几何，不要猛磨"],
    ["しのぎ筋 变成波浪", "分段压力 / 研磨量出现问题，立即停止盲磨。每磨一段时间就停下来、擦干、从侧面观察整条镐线，不要等最后才检查"],
  ]));
A(figure("s17.png", "图 10-1（总览）　看研磨痕，判断哪里磨错了 —— 五种典型磨痕、成因与修正方向"));
A(panelSet("s17.png", "10-1"));

A(H2("10.3 症状 → 原因 → 对策 总表"));
A(T([2600, 2500, 2600, 1930],
  ["症状", "首先怀疑", "对策", "不要做"],
  [
    ["切纸很锋利，但切鱼入刀后明显卡", "切刃（主刃面）后方太厚 —— 几何问题，非刃口问题", "维护整个切刃、进行薄刃化；压力略偏 しのぎ筋 侧（见 12.1）", "继续疯狂磨刃口"],
    ["通过感很好，但鱼皮第一下很难进去 / 番茄皮都难进入", "刃先（刃口）锋利度不足", "回到能建立刃口的番手，重新建立刃先", "—"],
    ["刚磨完极锋利，切几刀就钝", "カエリ 未彻底去除（虚假锋利）", "0° 极轻 裏押し ＋ 正面极轻收尾，直至返刃消失", "背面反复猛磨"],
    ["#1000 锋利 → #3000 反而变钝", "刃先接触丢失、压力过大、#1000 虚假锋利、砥石状态", "见 10.4 专题", "「可能磨得不够，再磨 50 下」"],
    ["裏押し 带越来越宽", "背面磨得过多 —— 这是一个重要警报", "立即降低 裏押し 量；检查 裏すき 是否被侵蚀", "为求「背面漂亮」继续磨"],
    ["しのぎ筋 变成波浪", "分段压力不均、手指位置不一致、局部过磨", "停止盲磨，侧面观察整条镐线，重新分配压力", "为「让镐线漂亮」专门猛磨"],
    ["某一段始终磨不到", "先查砥石平面度；砥石平仍不接触 ＝ 切刃局部低点", "修整周围高点（属修形范畴，见第 12 章）", "猛磨那个低点"],
  ]));

A(H2("10.4 专题一：#1000 很锋利，#3000 磨完反而变钝"));
A(P("这是柳刃从 #1000 换到 #3000 时非常典型的问题。正常情况下 #3000 不会把正确的 #1000 刃口「天然磨钝」；如果明显变钝，通常说明 #3000 阶段改变了刃先几何，或毛刺处理出了问题。"));
A(H3("四个常见原因"));
A(T([700, 2600, 6330],
  ["#", "原因", "机理"],
  [
    ["1", "角度更低，根本没磨到刃先（最常见）", "在凸切刃（跷跷板结构）上，#1000 时你可能刚好磨到了 C 区刃先；换 #3000 后刀自然落回 B 区支点，你磨得很漂亮，但实际一直在抛光切刃中部。"],
    ["2", "压力过大，把已经很薄的刃先磨圆", "#1000 需要一定切削力，但到 #3000 仍保持同样压力，尤其在凸切刃上前后摇动，很容易在 C 区越过正确接触位置。结果不是「更精细」，而是「尖锐交汇 → 微圆刃」。"],
    ["3", "#1000 所谓的「非常锋利」其实有一部分来自 カエリ", "#1000 形成较明显毛刺时，纸张测试可能表现得非常锋利。到 #3000 毛刺脱落 → 暴露真正的刃口。你感觉是「#3000 把刀磨钝了」，实际上是 #1000 阶段的锋利度被毛刺虚高了。"],
    ["4", "#3000 砥石表面状态有问题", "砥石凹陷、表面堵塞（loading）、修正后表面过粗、研磨泥里混入 #1000 粗颗粒。换砥石时务必把刀、手、砥石台上的 #1000 泥浆冲干净。"],
  ]));
A(H3("诊断（记号笔）"));
A(P("把靠近刃先的切刃区域涂黑，在 #3000 上用你当前的角度只磨 2–3 下，然后观察："));
A(bullet([[["B 区掉色、最下面 C 区仍然黑", { bold: true }], [" → 没有磨到刃先。刀背非常轻微提高，让接触点 B → C。", {}]]]));
A(bullet([[["只有最下面出现一条非常窄的亮带", { bold: true }], [" → 又抬得过高。降低回来。", {}]]]));

A(H3("补救七步（不要立刻回 #1000）"));
A(numItem("把 #3000 整平、清洁。"));
A(numItem("刃先附近涂记号笔。"));
A(numItem("找到 B 区基准（跷跷板支点）。"));
A(numItem("极轻微向 C 区移动（刀背仅抬一点点）。"));
A(numItem("很轻压力磨几下（2–5 下即可）。"));
A(numItem("裏押し 0°，极轻处理去毛刺。"));
A(numItem("再回正面 C 区，用极轻压力收尾，测试锋利度。"));
A(RP([[...OK], ["如果锋利度回来，说明钢材根本不需要重新大量削除。", {}]]));
A(RP([[...NG], ["只有当你已经明显把刃口磨圆、怎么都建立不了清晰刃先时，才回 #1000 重新建立刃先（出非常细且连续的 カエリ），再进 #3000。", {}]]));

A(H3("预防"));
A(box(null, [[["换更细的砥石，不是「重新磨一次刀」，而是精炼 #1000 已经建立好的刃口。角度微调、压力更轻、次数更少、检查更频繁。", { bold: true }]]], { fill: "EAF0F8", bar: NAVY }));
A(P("对凸切刃，第一次可以：涂记号笔 → #3000 磨 3 下 → 看 → 调整 → 再 3 下。等手真正记住 B→C 的移动量，再脱离记号笔。"));
A(RP([["口诀：", { bold: true }], ["#1000 锋利、#3000 变钝 —— 先查刃先接触，不要先怪砥石。", { bold: true, color: NAVY }]]));

A(figure("S28.png", "图 10-2（总览）　为什么 #1000 磨完很锋利，而 #3000 磨完反而变钝 —— 原因、诊断、补救与预防", 15.6, 22.5));
A(panelSet("S28.png", "10-2"));

A(H2("10.5 专题二：切刃有弧形，需要磨平吗"));
A(box(null, [[["结论：先不要为了「平」直接把它磨平。要先判断弧形的性质，再决定处理方式。切刃一旦磨掉钢材是不可逆的。", { bold: true, size: 21 }]]], { fill: "FDF6E7", bar: "B7791F" }));
A(T([2000, 3600, 4030],
  ["情况", "特征", "处理"],
  [
    ["① 正常的弧形（多为 ハマグリ刃）", "沿刀的横截面看，切刃呈轻微凸弧；中间略高。放在平砥石上会出现「跷跷板」现象", "这是正常、甚至是刻意做出来的几何。维持现有几何，正常磨刀即可，不要磨平"],
    ["② 异常的弧形（研磨不均或几何问题）", "沿刀身长度方向看，切刃高低不平、しのぎ筋 呈波浪、某些位置凹陷，导致无法均匀接触砥石", "需要修正。用 #800–#1000 保持原来的贴石角度，轻轻研磨高点部分，边磨边检查磨痕分布"],
  ]));
A(H3("判断方法"));
A(numItem("在平整的砥石（如 #1000）上，用记号笔把整个切刃涂黑。"));
A(numItem("以切刃原来的贴石角度、不加额外角度，轻轻在砥石上前后磨 3–5 下。"));
A(numItem("观察磨痕分布："));
A(bullet([[["结果 A：磨痕均匀连续", { bold: true, color: GREEN }], [" —— 整个切刃都有均匀磨痕 → 正常的轻微凸弧（蛤刃的一部分），不需要磨平。", {}]]], 1));
A(bullet([[["结果 B：磨痕不均匀", { bold: true, color: RED }], [" —— 只有前端和后端有磨痕、中间几乎没有；或出现局部亮点（未接触到）→ 切刃高低不平或凹陷，需要修正。", {}]]], 1));
A(RP([[...WARN], ["特别提醒：如果切刃贴到砥石上，中间某些区域接触不到、前后能接触，这也可能是原厂 刃付け 造成的。在未判断清楚之前，不要盲目把整个切刃磨平 —— 否则会大量削钢、改变刀的几何，甚至影响锋利度。不确定时，拍照给有经验的研磨者判断。", {}]]));
A(H3("修正后必须走完的后半程"));
A(P("#3000 → #6000/#8000 → 裏押し（背面平磨）→ 去毛刺 → 验收。"));

A(figure("S27.png", "图 10-3（总览）　切刃有弧形要不要磨平（一）—— 横截面 vs 长度方向两种情况的区分与判断表"));
A(panelSet("S27.png", "10-3"));
A(figure("S26.png", "图 10-4（总览）　切刃有弧形要不要磨平（二）—— 弧形的常见形态、判断流程与修正步骤", 15.6, 22.5));
A(panelSet("S26.png", "10-4"));

// =====================================================================
A(H1("第 11 章　验收：怎么判断柳刃真的磨好了"));
A(box(null, [[["真正验收 ＝ 几何 ＋ 刃口 ＋ 实际切割。不要只用「能不能切纸」判断。", { bold: true, size: 22, color: NAVY }]]], { fill: "EAF0F8", bar: NAVY }));

A(H2("11.1 五关验收"));
A(T([700, 1500, 4000, 3430],
  ["关", "方法", "标准", "说明"],
  [
    ["1", "看", "把 刃先（刃口）对着强光慢慢改变角度。理想状态是基本看不到连续亮线", "亮点 → 可能局部钝点 / 小崩口；连续亮线 → 刃口可能没有真正交汇。注意：光检只能发现部分问题，「不反光」不等于「一定锋利」"],
    ["2", "摸", "从刀身方向垂直向刃口轻触，检查 カエリ", "整条刃线应均匀、干净，没有明显挂手的毛刺。※ 永远不要沿刃口左右滑手指"],
    ["3", "切纸", "用普通打印纸，从 アゴ → 中段 → 切先 连续切开", "目的不是表演，而是检查整条刃线有没有某个位置突然卡住。某一点总是挂纸，就回头检查那个位置"],
    ["4", "番茄（参考）", "轻轻拉切番茄皮，不明显施压就能进入表皮", "有一定意义，但不是柳刃最重要的测试。专做刺身的柳刃，最终评价不应由番茄决定"],
    ["5", "实际切鱼（最重要）", "用 引き切り（ひきぎり / Hiki-giri，拉切）切刺身", "观察三项：① 入刀是否容易；② 抜け（通过 / 离刃感）是否顺畅；③ 切面是否平整、干净、少撕裂、少挤压"],
  ]));

A(H2("11.2 用验收结果反查问题（最重要的诊断）"));
A(T([3600, 3000, 3030],
  ["现象", "指向", "行动"],
  [
    ["切纸极锋利 ＋ 入刀很好 ＋ 进入鱼肉后明显卡", "切刃（主刃面）几何 / 厚度问题", "不要继续磨刃口。进入薄刃化判断（第 12.1 节）"],
    ["通过感很好，但鱼皮第一下很难进去", "刃先（刃口）锋利程度不足", "回到建立刃口的番手"],
    ["某段切纸容易，某段总是挂纸", "局部刃线不平或有缺口", "修正该处刃线，并检查砥石是否平整"],
    ["切面有撕裂、毛边", "刃口有崩点或返刃未除净", "去除返刃，必要时细化刃口"],
  ]));
A(box(null, [[["真正会磨刀的人不是只会说「这把刀不锋利」，而是能判断：到底是刃先的问题，还是切刃几何的问题。", { bold: true }]]], { fill: "EAF0F8", bar: BLUE }));

A(figure("S23.png", "图 11-1（总览）　怎么判断柳刃真的磨好了 —— 五关验收、诊断对照表与验收顺序"));
A(panelSet("S23.png", "11-1"));

// =====================================================================
A(H1("第 12 章　进阶：薄刃化与修形"));
A(RP([[...WARN], ["本章内容风险明显高于日常磨刀。总纲：先修形，再谈锋利；而修形的每一步都是不可逆的。", { bold: true }]]));

A(H2("12.1 薄刃化（减薄）：什么时候该磨薄"));
A(box(null, [[["刃口决定「能不能切进去」，刀刃后方的厚度决定「进去以后顺不顺」。", { bold: true, size: 21, color: NAVY }]]], { fill: "EAF0F8", bar: NAVY }));
A(H3("典型信号"));
A(bullet("刃先很锋利，切纸完全没问题。"));
A(bullet("但实际 引き切り（拉切）刺身时：刚接触鱼肉很容易进去 → 进入几毫米后阻力明显增加 → 容易挤压柔软鱼肉 → 切面不够干净。"));
A(P("这时问题不在刃先，而在切刃后方太厚。"));
A(H3("怎么减薄"));
A(P("柳刃本身已经给了你一个很好的基准 —— 切刃。减薄不是把刃口抬高，而是重点研磨整个切刃，尤其通过压力分配维护切刃上、中部（压力稍偏 しのぎ筋 侧 → 更多作用于切刃上部）。随着材料被去除，切刃重新变薄，切入阻力下降。"));
A(H3("三条限制"));
A(RP([[...NG], ["不是越薄越好。", { bold: true, color: RED }], ["减薄过度 → 切入感 ↑，但刃口支撑 ↓、稳定性 ↓、崩刃风险 ↑。尤其高硬度碳钢柳刃，不能为了追求「激光一样薄」无限减薄。专业研磨追求的是「足够薄，同时保留这把刀需要的强度」。", {}]]));
A(RP([[...NG], ["新的高端柳刃不要拿到手就主动薄刃化。", { bold: true, color: RED }], ["刀匠 / 刃付け師（はづけし / Hazuke-shi，开刃研磨师）已经给它建立了几何。先使用；只有当长期研磨后出现「刃口锋利但实际切割阻力逐渐增加」，才需要判断是否进一步维护切刃厚度。", {}]]));
A(RP([[...NG], ["减薄 ≠ 把 しのぎ筋 磨高。", { bold: true, color: RED }], ["减薄过程中镐线可能发生一定变化，但目的不是把镐线往上推，而是恢复合理的切刃截面几何。为了「看起来切刃很宽」疯狂磨镐线侧，只会破坏刀型。", {}]]));

A(H2("12.2 刃線（刃线）修正"));
A(H3("常见异常"));
A(T([2000, 7630],
  ["类型", "表现（刀刃朝下、从侧面观察）"],
  [
    ["局部低点（凹陷）", "刃线中某处比两侧低 —— 最麻烦的一种"],
    ["局部凸点", "某处比周围高"],
    ["刀尖变圆", "切先 轮廓由尖变钝"],
  ]));
A(H3("检查方法"));
A(P("拿一把真正平直的直尺，配合侧面灯光检查刃线；或让刃先非常轻地接触一个已确认平整的参考面，观察间隙。哪里透光异常，就说明那里可能存在高低差。但不要只凭一次观察下结论，还要排除刀身本身的正常曲率设计。"));
A(H3("最重要的一条：发现凹点，不是磨凹点"));
A(box(null, [
  [[...NG], ["错误：对着低点猛磨。", { bold: true, color: RED }]],
  [[...OK], ["正确：处理低点两侧较高的区域，把周围逐渐降低，重新建立连续刃线。", { bold: true, color: GREEN }]],
  ["修刃线的本质，是把其他地方磨到与最低点重新协调。这也解释了为什么严重低点的修复会损失不少刀宽。"],
], { fill: "EEF4EE", bar: GREEN }));
A(H3("用什么砥石"));
A(P("轻微问题：#800–#1000 就可能足够。明显变形：专业研磨可能使用 荒砥（粗砥石）。但对于高端柳刃，第一次遇到明显凹陷时不建议直接拿 #220/#400 修 —— 粗砥几分钟就可能永久改变刀型。"));

A(H2("12.3 刃こぼれ（崩刃 / 缺口）"));
A(box(null, [[["修崩口不是只把缺口磨消失，而是重新建立那一段的完整几何。", { bold: true, size: 21, color: NAVY }]]], { fill: "EAF0F8", bar: NAVY }));
A(H3("严重程度分级"));
A(T([2600, 7030],
  ["程度", "处理"],
  [
    ["极小微崩", "正常 #1000 研磨可能自然消失"],
    ["明显小缺口", "需要主动修正刃线"],
    ["较深缺口（例如接近 1 mm 或以上）", "已经属于明显修刀"],
  ]));
A(P("不能机械用「0.5 mm 必须怎样」判断，还要看位置、深度、刀厚和钢材。尤其高价 本焼（本烧）柳刃出现明显崩口，更倾向交给专业 研ぎ師。"));
A(H3("最错误的方法"));
A(P("只对着缺口疯狂磨 → 崩口没了，但你制造了一个更大的刃线低点。"));
A(H3("正确思路"));
A(P("把缺口附近一段刃线整体、渐进地降低，把整条刃线重新连接起来，而不是「挖掉」缺口。"));
A(H3("修到缺口消失就结束了吗 —— 没有，只完成一半"));
A(P("因为刃口整体往上退了：原来切刃很薄，修完以后新的刃口位置更靠近刀身，那里的钢更厚。所以必须继续："));
A(box(null, [[["刃线修复　→　切刃减薄　→　重新建立刃先　→　仕上げ（精磨）　→　去 カエリ", { bold: true, size: 21, color: NAVY }]]], { fill: "EAF0F8", bar: NAVY }));
A(P("这一步很多新手会漏掉。同理，刃线修正后也必须重新检查切刃厚度和整体几何。", { color: SLATE }));

A(diagram("fig12-1", "图 12-1　修形的共同原则：不要磨低点，要降低它周围的高点；缺口消失只完成了一半（本图为本文档绘制）"));
A(H2("12.4 切先（刀尖）与 アゴ（刀根）"));
A(P("柳刃磨久以后「刀型漂掉」，往往先发生在这两个位置。核心原则：不要追求「每个位置磨一样多」，而要维持整条刃线。"));
A(T([1700, 3400, 4530],
  ["部位", "常见问题与成因", "正确做法"],
  [
    ["切先（刀尖）", "磨圆 / 磨低 / 逐渐消失。成因：像磨中段一样把刀完全压住来回磨；磨刀时推出砥石边缘（压力集中）；刀尖压力过大；长期错误抬角", "压力明显减轻；手指移动到刀尖附近；行程缩短；随刀尖曲线轻微调整刀柄高度与接触位置。重点不是「额外抬几度」，而是始终确认砥石到底在磨刀尖的哪里。× 刀尖绝不可悬在砥石外继续推 —— 宁可缩短行程"],
    ["アゴ（刀根）", "局部内凹。成因：每次磨刀都从刀根开始、第一段压力最大、在这里磨得最多，几十次后累积成形", "短行程 ＋ 控制压力 ＋ 经常检查刃线。不要因为这里「不好磨到」就一直猛磨。偶尔改变研磨的起始段"],
  ]));
A(H3("修复原则（与 12.2 一致）"));
A(P("轻微磨圆的切先，可以通过重新建立刀尖附近的刃线与切刃逐渐恢复 —— 但不要只磨刀尖尖端，否则会把柳刃越修越短。切先真的断了一截，属于明显修刀，需要重新协调 峰（刀背）轮廓 ＋ 刃线 ＋ 切刃 ＋ 新的尖端；如果只从刃口方向一直往上磨，虽然最终也能形成一个「尖」，但可能损失大量刀宽，刀尖形状也会改变。"));
A(P("アゴ 凹陷同理：不要继续猛磨凹陷本身，而是重新调整周围刃线，让「刀根 → 中段」恢复自然连续。修正以后，还要重新检查切刃厚度 ＋ しのぎ筋 ＋ 刃线。"));

A(H2("12.5 停手边界：什么时候不要自己修"));
A(box("出现以下任一情况，建议交给专业 研ぎ師（磨刀师）", [
  "明显大缺口",
  "多个连续崩口",
  "刀身弯曲",
  "裏すき（背面凹槽）已经异常",
  "高价 本焼（本烧）柳刃需要大量削钢",
  [[["因为这时候已经不是「磨锋利」，而是在重新塑造一把刀。", { bold: true }]]],
], { fill: "FBEEEE", bar: RED }));

// =====================================================================
A(H1("第 13 章　钢材：磨法会怎样改变"));
A(box(null, [[["钢材主要改变「研磨反馈、速度和最终刃口特性」，不会改变柳刃的基本几何原则。", { bold: true, size: 21, color: NAVY }]]], { fill: "EAF0F8", bar: NAVY }));
A(P("也就是说，无论白紙还是青紙，切刃、裏押し、裏すき 这些基本结构都不能乱改。"));

A(H2("13.1 常见钢材对照"));
A(T([2100, 2500, 2400, 2630],
  ["钢材", "特点", "研磨反馈", "注意事项"],
  [
    ["白紙一号（白一 / Shirogami #1）", "纯、硬，能做出非常细腻的刃口；配合高水平热处理可达到非常高的锋利度，在高级和包丁里很受重视", "通常比较直接，容易感受到砥石在「吃钢」", "高硬度白一的刃先不能追求无限薄，否则抗崩性会下降。适合追求极细腻的刺身切面"],
    ["白紙二号（白二 / Shirogami #2）", "非常经典的专业和包丁钢", "通常更容易研磨、韧性相对友好，锋利度仍然非常高", "不是「低一级的白一」。对每天工作的寿司师傅，是好磨 ＋ 锋利 ＋ 维护效率高的合理平衡"],
    ["青紙二号（青二 / Aogami #2）", "加入铬、钨等合金元素，耐磨性通常更高、保持性更好", "研磨速度往往更慢。同一块 #1000，白二可能很快形成 カエリ，青二则需要更多时间", "× 不要因此增加角度 ＋ 猛压。√ 保持几何和角度，让砥石完成工作"],
    ["青紙スーパー（Aogami Super）", "进一步提高合金与碳含量，硬度与保持性优秀", "通常更难磨", "对砥石的磨削能力要求更高 —— 不是所有「#1000」磨起来都一样快"],
    ["不锈钢柳刃（銀三 / Ginsan、VG10 等）", "不能把「不锈钢」当成一种钢，各牌号研磨表现差别很大", "部分高合金不锈钢的 カエリ 更顽固", "最容易犯的错误：「毛刺去不掉 → 背面一直磨」。仍然要保护 裏押し"],
  ]));

A(H2("13.2 钢材会不会改变磨刀角度"));
A(P("不会给你一个新的固定角度。仍然遵循第 3 章的原则：先读取这把柳刃原来的切刃几何。"));
A(P("但可以根据「钢材 ＋ 硬度 ＋ 热处理 ＋ 使用对象」调整 ハマグリ刃 的程度和刃先强度："));
A(T([4815, 4815],
  ["追求极致薄刃", "稍微加强刃先"],
  [[["切入感 ↑", "崩刃风险 ↑"], ["稳定性 ↑", "极限切入感 ↓"]]]));
A(P("这就是专业研磨里的取舍。", { color: SLATE }));

A(H2("13.3 一个重要提醒"));
A(RP([[...NG], ["不要形成「白一 ＞ 白二 ＞ 青二」这种认知 —— 这是错误的。", { bold: true, color: RED }]]));
A(P("钢材只是一个变量。真正决定一把高级柳刃表现的是：钢材 × 热处理 × 锻造 × 刃付け（开刃几何）× 使用者研磨水平。一把做得优秀的白二，完全可能比做得一般的白一更好。看见「白一」两个字，不代表这把刀自动成为高级柳刃。"));

// =====================================================================
A(H1("第 14 章　外观：霞研ぎ、镜面与天然砥石"));
A(box(null, [[["磨得漂亮 ≠ 磨得锋利。锋利是刃口几何问题；霞面、镜面主要是表面 仕上げ（精加工）问题。", { bold: true, size: 21, color: NAVY }]]], { fill: "EAF0F8", bar: NAVY }));

A(H2("14.1 霞研ぎ（かすみとぎ / Kasumi-togi，霞面研磨）"));
A(P("传统 霞（かすみ / Kasumi）柳刃通常是复合结构：鋼（はがね / Hagane，刃钢）＋ 地金（じがね / Jigane，软铁 / 软钢）。经过合适的砥石研磨后，两种材料会呈现不同质感："));
A(bullet("地金 → 柔和、雾状灰白"));
A(bullet("鋼 → 更深、更清晰、更有光泽"));
A(bullet("两者交界处还能看到 境目（さかいめ / Sakaime，钢与地金的结合线）"));
A(P("霞面的产生关键通常不是单纯「#1000 → #3000 → #6000 → #12000」，而是由砥石性质 ＋ 研磨泥 ＋ 压力 ＋ 地金性质 ＋ 表面平整度共同决定。尤其是天然砥石，不同石头对地金和鋼的研磨效果差异很大。这也是为什么高级霞研ぎ本身就是一门技术。"));

A(H2("14.2 本焼（本烧）不适用霞面那套逻辑"));
A(P("本焼（ほんやき / Hon'yaki，本烧）通常是一整块钢通过差异淬火制作，不是传统的「鋼 ＋ 地金」霞结构。因此不能拿霞柳刃那套「地金出雾、刃钢出亮」的逻辑直接套过去。本焼 更常见的是追求均匀精细研磨 / 鏡面（きょうめん / Kyōmen，镜面）/ 刃文（はもん / Hamon，淬火纹）表现。"));
A(RP([["因此，判断一把刀该怎么磨，第一步往往是：", {}], ["它是霞还是本焼。", { bold: true }]]));

A(H2("14.3 初学阶段要不要追求漂亮霞面"));
A(RP([["【课程建议】", { bold: true, color: NAVY }], ["　暂时不要。学习顺序应该是：", {}]]));
A(numItem("几何正确"));
A(numItem("刃线正确"));
A(numItem("裏押し 正确"));
A(numItem("カエリ 处理正确"));
A(numItem("锋利度稳定"));
A(numItem("最后才研究 霞研ぎ"));
A(P("否则非常容易为了「把划痕磨漂亮」，把 しのぎ筋 和切刃几何磨坏。你完全可以拥有「镜面但刃口很差的柳刃」，也可以拥有「霞面但锋利度极高的柳刃」。不要为了追求「亮」不停提高番数。"));

A(H2("14.4 天然砥石 vs 人造砥石"));
A(box(null, [[["天然砥石不是人造砥石的「高级版」。两者更像不同工具。", { bold: true, size: 21, color: NAVY }]]], { fill: "EAF0F8", bar: NAVY }));
A(T([2100, 3700, 3830],
  ["类型", "特点", "适用"],
  [
    ["人造砥石（人工砥石）", "最大优势是稳定、可预测。#1000 就是大致确定的研磨区间，同型号不同块之间差异也相对小", "基础训练首选。特别适合建立「角度 → 压力 → カエリ → 研磨量」之间的手感"],
    ["天然砥石", "没有真正统一的「#6000 / #8000」精确番数体系。即使来自同一矿山，硬度、颗粒、研磨速度、泥浆性质、仕上げ 表现都可能不同", "重点不只是「更细」，而是独特的刃口性质、研磨反馈与霞面表现"],
  ]));
A(H3("常见误区"));
A(bullet([[["「天然 ＝ 自动比人造锋利」是错的。", { bold: true }], ["优秀的人造 #6000/#8000 完全可以把专业柳刃磨到非常高的工作锋利度。", {}]]]));
A(bullet([[["买天然砥石不能只问「这块是多少目？」", { bold: true }], [" —— 这个问题本身就不够专业。", {}]]]));
A(bullet("同一个名字「京都天然仕上砥」，价格可能从几万日元到几十万甚至更高，但贵并不代表适合你的柳刃。还要看硬度、细度、是否容易出泥、是否有筋、是否有有害杂质、尺寸、具体用途。甚至同一矿山、同一层口，也不能简单认为每块表现完全相同。"));
A(H3("现在需要买吗"));
A(RP([["【课程建议】", { bold: true, color: NAVY }], ["　暂时不需要。建议顺序：人造 #1000 → #3000 → #6000–8000 → 掌握几何、压力、裏押し → 稳定磨出好刃 → 再进入天然砥石。否则你很容易买了一块很贵的天然砥石，却不知道到底是石头的问题、刀的问题，还是自己的角度和压力有问题。", {}]]));

// =====================================================================
A(H1("第 15 章　装备选购与工位管理"));

A(H2("15.1 砥石采购：哪些该省，哪些不该省"));
A(P("以下判断针对「白刚玉（WA）＋ 标称番手」的工厂直出砥石。白刚玉本身是成熟的大宗工业磨料，品牌砥石贵出来的部分不只是磨料 —— 真正影响体验的是磨粒粒度分布、结合剂、硬度、组织密度、磨粒脱落速度、平整度和批次一致性。"));
A(T([2600, 1700, 5330],
  ["用途", "厂货态度", "理由"],
  [
    ["#120–#320 修崩口 / 修形", "√ 非常划算", "不好用无非切削慢一点、掉粉多一点、磨痕粗一点"],
    ["#400–#800 粗磨", "√ 值得买", "同上"],
    ["#1000 建立刃口", "√ 可以买好的厂货试", "但学习期建议用成熟品牌 —— 稳定的砥石能排除一个变量：磨不锋利时，你更容易判断是自己角度的问题还是石头的问题"],
    ["#2000–#3000", "※ 看具体产品", "这一级对「什么时候真正磨到刃先」的学习帮助很大，建议专业品牌"],
    ["#5000 以上", "※※ 不建议只凭「目数」购买", "标称 #8000 但偶尔存在明显粗颗粒时，你刚把切刃表面做漂亮，突然被拉出一道深划痕"],
    ["#8000–#12000 仕上げ", "× / 慎重", "已不是追求大量切削，颗粒一致性、表面状态、反馈和批次稳定性的重要性明显提高"],
    ["金刚石修正板 / 修正砥石", "√ 强烈推荐工业级", "只要确认板本身平整、金刚石分布均匀、基板不翘即可。对柳刃，平整度的重要性甚至高于它印什么品牌"],
  ]));
A(H3("向厂家该问的七个问题"));
A(P("如果商家只写「优质白刚玉磨刀石，日本技术，专业厨师级，#10000 超细」，这种信息价值很低。应该问："));
A(bullet("① 磨料：WA 还是其他氧化铝？"));
A(bullet("② 粒度执行什么标准：JIS / FEPA / 国标？"));
A(bullet("③ 结合剂是什么？"));
A(bullet("④ 硬度等级？"));
A(bullet("⑤ 组织号 / 气孔率？"));
A(bullet("⑥ 烧结陶瓷结合还是树脂结合？"));
A(bullet("⑦ 是否需要浸水？能否长期浸泡？"));
A(RP([[...WARN], ["粒度标准尤其重要：一个品牌的 #3000 不一定等于另一个品牌的 #3000。不同粒度标准不能简单拿数字横向比较。", { bold: true }]]));

A(H2("15.2 Shapton 两条路线（针对 銀三 / 钴钢柳刃）"));
A(P("刃の黒幕（はのくろまく / Ha-no-Kuromaku，Shapton Kuromaku）是非常成熟实用的专业人造砥石，实心 15 mm 厚、带塑料收纳盒。优点是硬、平面保持性好、切削反馈直接、速度快、不同番数之间比较稳定 —— 对学习切刃几何和 裏押し，平面保持能力尤其重要。缺点是手感不像一些较软的日系水砥石那么「糯」，若日后追求非常漂亮的霞研ぎ，它不是终极选择。"));
A(T([2400, 3600, 3630],
  ["对比项", "刃の黒幕（Kuromaku）", "RockStar / GlassStone"],
  [
    ["第一块", "#1000（橙 K0702）", "#1000（11 μm）"],
    ["第二块", "#2000（绿 K0703）", "#3000（4 μm）"],
    ["第三块", "#5000（酒红 K0704）", "#8000（1 μm）"],
    ["柳刃适用性", "★★★★★", "★★★★★"],
    ["学习容错", "更好（跨度温和）", "稍低"],
    ["最终精细度", "足够专业使用", "更高"],
    ["现阶段推荐", "第一选择", "第二选择"],
  ]));
A(P("这两条路线都不是自行拼凑：Shapton 官方对刃の黒幕给出的基础进阶路线本身就是「橙 #1000 → 绿 #2000 → 酒红 #5000 → 奶油 #12000」；而 GlassStone 官方 50708 套装就是「#1000（11 μm）→ #3000（4 μm）→ #8000（1 μm）」。RockStar 目前也正好有 #1000＝11 μm、#3000＝4 μm、#6000＝2 μm、#8000＝1 μm，且均为 WA 白刚玉磨料。"));
A(box("暂时不要买的", [
  [[...NG], ["#1500 蓝（K0707）：夹在 #1000 和 #2000 之间，对已经拥有 #1000 的人意义很小。", {}]],
  [[...NG], ["#8000 Melon（K0710）：不必与 #5000 同时买。先把 #1000 → #2000 → #5000 练稳定，能稳定做到「#1000 锋利 → #2000 更细且不掉锋利度 → #5000 仍然保持锋利」，再考虑加 #8000。", {}]],
  [[...NG], ["#12000：对銀三 / 钴钢做刺身，#8000 已经非常高。番数越高，压力控制、角度控制、去毛刺越重要 —— 如果「#1000 锋利 → #3000 变钝」的操作问题还存在，买 #12000 只会把问题放大。", {}]],
]));
A(RP([[...WARN], ["刃の黒幕不要长期泡水。", { bold: true, color: RED }], ["Shapton 官方明确说明，长时间浸水（特别是超过 30 分钟）可能造成仕上砥表面软化；官方对仕上砥的使用说明是磨前吸水约 5–6 分钟。", {}]]));
A(H3("配套修正方案"));
A(T([3000, 6630],
  ["砥石", "修正方案"],
  [
    ["粗砥（厂货）", "#120–#400 随意一些"],
    ["刃黑 #1000", "厂货 #400 修正即可"],
    ["刃黑 #2000", "厂货 #400 也能用"],
    ["刃黑 #5000", "× 不要以 #400 作为最终砥面。省钱方案：另买一块便宜但平整的 #1000–#2000 专门做共ズリ；更专业方案：高精度金刚石修正板 / 专用修正器"],
  ]));

A(H2("15.3 清洁与工位管理"));
A(P("柳刃磨刀后的黑水主要是 研ぎ汁（研磨泥）＋ 砥石磨粒 ＋ 极细金属粉末 / 氧化物，普通清水往往冲不彻底，尤其抹布纤维和塑料盒容易吃色。"));
A(T([2200, 7430],
  ["对象", "处理方法"],
  [
    ["磨刀水盒 / 水槽", "磨完马上倒掉黑水 → 清水冲一次 → 中性洗洁精 ＋ 海绵刷洗。仍有灰黑膜时，用 メラミンスポンジ（美耐皿海绵 / 魔术海绵）轻擦，通常非常有效。不要等黑泥干在盒子上"],
    ["砥石台、塑料防滑垫", "先用大量水冲掉颗粒，再用旧牙刷 ＋ 中性洗洁精刷纹路。× 不要一开始就拿布硬擦 —— 相当于拿砥石颗粒当研磨剂到处磨"],
    ["磨刀抹布", "磨完立即用大量冷水冲洗、反复揉搓，把游离黑泥先冲出去，再用洗衣液 / 洗洁精浸泡后洗。× 不要先晾干，也不要先用热水 —— 干掉以后细金属粉进入纤维会明显更难洗"],
  ]));
A(H3("两个好习惯"));
A(bullet("磨完以后先用喷头大量清水冲，而不是直接拿抹布擦。先把砥石颗粒和金属粉「冲走」，再清洁残留，黑色污染会少很多。"));
A(bullet("省水做法：黑水先静置沉淀 → 倒掉上层水 → 集中处理底部研磨泥。这样用水量比每次整盆冲洗低很多。"));
A(bullet("专门准备深色磨刀毛巾（深灰 / 黑色），水盒选白色或浅灰色光滑 PP 材质，方便看到沉积物并及时清洗。磨刀布不要和厨房擦刀布、擦台布混用，也不追求每次洗回白色。"));
A(H3("强力清洁剂（以西班牙 Mercadona 为例）"));
A(bullet("水盒 / 砥石架 / 塑料盆：Limpiador Potente Bosque Verde（cal y suciedad/óxido，针对水垢、锈迹和顽固污垢的强力清洁剂）。做法：先倒掉黑水 → 喷在盒子内壁 → 按产品标签规定的接触时间 → 海绵 / 刷子刷 → 用少量清水彻底冲净。"));
A(bullet("抹布：Oxi Active Bosque Verde Quitamanchas（活氧去渍剂，有彩色衣物粉剂版本）。做法：少量水 ＋ Oxi Active → 浸泡 → 揉洗 → 最后一次漂洗。"));
A(box(null, [
  [[...NG], ["不要拿除垢 / 除锈类清洁剂清洗柳刃本身，也不要让刀长时间接触酸性清洁剂。白紙、青紙这类碳钢尤其不合适。", { bold: true, color: RED }]],
  [[...NG], ["不要把 Limpiador Potente、Oxi Active 与 lejía（漂白水）混在一起使用。酸性清洁剂和漂白水绝对不能混合。", { bold: true, color: RED }]],
  [[...WARN], ["现实预期：磨刀产生的黑色不是普通「污渍」，里面有非常细的砥石颗粒和金属颗粒嵌进纤维。化学剂可以明显改善，但很难保证把已深入纤维的黑灰 100% 溶掉。", {}]],
], { fill: "FBEEEE", bar: RED }));

// =====================================================================
A(H1("附录 A　日文术语总表"));
A(P("按主题分组。「读音」列给出平假名 / 片假名与罗马音；片假名外来语或已通用的写法直接给罗马音。"));

A(H2("A.1 刀身几何"));
A(T([1900, 2100, 1700, 3930],
  ["日文", "读音 / 罗马音", "中文", "说明"],
  [
    ["柳刃（柳刃包丁）", "やなぎば / Yanagiba", "柳叶刺身刀", "单刃长刀，用于切刺身；常见 270–330 mm"],
    ["和包丁", "わぼうちょう / Wa-bōchō", "日式厨刀", "相对于「洋包丁」（西式厨刀）"],
    ["片刃", "かたは / Kataha", "单刃", "只有一面开刃，正背结构不对称"],
    ["峰", "みね / Mine", "刀背", "刀的非刃口侧脊部"],
    ["平地", "ひらじ / Hiraji", "刀身平面", "镐线以上的大平面"],
    ["しのぎ筋", "しのぎすじ / Shinogi-suji", "镐线", "平地与切刃的分界线；柳刃的重要几何基准"],
    ["切刃", "きりは / Kiriba", "主刃面", "镐线到刃口之间的大斜面；其贴石位置即基础研磨角"],
    ["刃先", "はさき / Hasaki", "刃口", "真正切入食材的最前缘"],
    ["刃線", "はせん / Hasen", "刃线", "从刀根到刀尖的整条刃口轮廓"],
    ["小刃", "こば / Koba", "二次刃面", "刃口附近额外的更大角度小面；柳刃基础磨法中通常是误差产物"],
    ["切先", "きっさき / Kissaki", "刀尖", "刀的前端尖部"],
    ["アゴ（顎）", "あご / Ago", "刀根 / 刃跟", "靠近柄部的刃口末端"],
    ["裏すき", "うらすき / Urasuki", "背面凹槽 / 凹磨", "背面中间的浅凹面；减少接触面积、影响离刃性能"],
    ["裏押し", "うらおし / Uraoshi", "背面平磨", "既指背面凹面外围的窄接触带，也指 0° 平贴研磨这个动作"],
    ["ハマグリ刃", "はまぐりば / Hamaguri-ba", "蛤刃 / 微凸刃", "切刃区域形成的非常轻微、连续的凸曲面"],
    ["本刃付け", "ほんはづけ / Hon-hazuke", "本开刃", "更激进的极薄开刃，切入感更强但强度与容错率下降"],
  ], { noGloss: true }));

A(H2("A.2 研磨动作与现象"));
A(T([1900, 2100, 1700, 3930],
  ["日文", "读音 / 罗马音", "中文", "说明"],
  [
    ["研ぎ", "とぎ / Togi", "研磨 / 磨刀", "—"],
    ["研ぎ師", "とぎし / Togi-shi", "（专业）磨刀师", "承接修形、重做裏すき等专业作业"],
    ["刃付け", "はづけ / Hazuke", "开刃 / 刃口研磨几何", "一把刀出厂或经研磨后形成的刃口几何形态"],
    ["刃付け師", "はづけし / Hazuke-shi", "开刃研磨师", "为新刀建立几何的专业职人"],
    ["カエリ", "Kaeri", "返刃 / 毛刺（burr）", "磨到刃口后向背面翻卷的极薄钢边"],
    ["刃こぼれ", "はこぼれ / Hakobore", "崩刃 / 缺口", "刃口局部崩缺"],
    ["仕上げ", "しあげ / Shiage", "精磨 / 最终收尾", "研磨的最后阶段"],
    ["面直し", "めんなおし / Men-naoshi", "砥石整平", "把砥石修回平面；对柳刃是必修项"],
    ["共ズリ（共擦り）", "ともずり / Tomozuri", "两石互磨", "用另一块砥石互磨以整平并调理表面"],
    ["研ぎ汁", "とぎじる / Togi-jiru", "研磨泥", "砥石磨粒 ＋ 钢粉 ＋ 水形成的灰黑色泥浆"],
    ["引き切り", "ひきぎり / Hiki-giri", "拉切", "刺身的标准切法，向自己方向拉"],
    ["抜け", "ぬけ / Nuke", "通过感 / 离刃感", "刀进入食材后是否顺畅通过、食材是否易于脱离刀面"],
    ["番手", "ばんて / Bante", "粒度号 / 目数", "即 #1000、#3000 中的数字"],
  ], { noGloss: true }));

A(H2("A.3 砥石"));
A(T([1900, 2100, 1700, 3930],
  ["日文", "读音 / 罗马音", "中文", "说明"],
  [
    ["砥石", "といし / Toishi", "磨刀石", "—"],
    ["荒砥", "あらと / Arato", "粗砥石", "约 #220–#400；修形、修崩口"],
    ["中砥", "なかと / Nakato", "中砥石", "约 #800–#1200；建立刃口的主力"],
    ["中仕上砥", "なかしあげと / Naka-shiageto", "中精磨砥石", "约 #2000–#4000；过渡级"],
    ["仕上砥", "しあげと / Shiageto", "精磨砥石", "约 #5000–#8000；柳刃的完成级"],
    ["天然砥石", "てんねんといし / Tennen-toishi", "天然砥石", "无统一番数体系，个体差异大"],
    ["人造砥石 / 人工砥石", "じんぞうといし / Jinzō-toishi", "人造砥石", "稳定、可预测，适合建立技术"],
    ["ダイヤモンド砥石", "Diamond", "金刚石砥石 / 修正板", "主要用于 面直し"],
    ["レジノイド", "Resinoid", "树脂结合（剂）", "对长期浸水可能较敏感"],
    ["刃の黒幕", "はのくろまく / Ha-no-Kuromaku", "刃之黑幕（Shapton 系列）", "硬、平面保持性好、切削快"],
    ["メラミンスポンジ", "Melamine sponge", "美耐皿海绵 / 魔术海绵", "清理水盒灰黑膜很有效"],
  ], { noGloss: true }));

A(H2("A.4 钢材与外观"));
A(T([1900, 2100, 1700, 3930],
  ["日文", "读音 / 罗马音", "中文", "说明"],
  [
    ["鋼", "はがね / Hagane", "刃钢", "复合刀中承担刃口的硬钢"],
    ["地金", "じがね / Jigane", "软铁 / 软钢", "包覆刃钢的软质部分"],
    ["境目", "さかいめ / Sakaime", "钢与地金的结合线", "霞面上可见的分界"],
    ["霞", "かすみ / Kasumi", "霞（面）", "鋼＋地金复合结构呈现的雾状效果"],
    ["霞研ぎ", "かすみとぎ / Kasumi-togi", "霞面研磨", "使地金呈雾面、鋼呈清晰光泽的研磨技术"],
    ["鏡面", "きょうめん / Kyōmen", "镜面", "高度抛光；≠ 更锋利"],
    ["本焼", "ほんやき / Hon'yaki", "本烧", "整块钢差异淬火制作，非复合结构"],
    ["刃文", "はもん / Hamon", "淬火纹", "本焼刀常见的表现要素"],
    ["白紙一号 / 二号", "しろがみ / Shirogami #1・#2", "白纸一号 / 二号", "高纯碳钢；易磨、能出极细刃口"],
    ["青紙二号", "あおがみ / Aogami #2", "青纸二号", "含铬钨；保持性更好但更费磨"],
    ["青紙スーパー", "Aogami Super", "青纸超级钢", "更高合金与碳含量；通常更难磨"],
    ["銀紙三号（銀三）", "ぎんさん / Ginsan", "银三", "不锈钢，研磨表现接近碳钢"],
  ], { noGloss: true }));

// =====================================================================
A(H1("附录 B　速查卡"));
A(P("建议单独打印这两页，贴在磨刀工位附近。"));

A(H2("B.1 五条禁止事项"));
A(box(null, [
  [[...NG], ["不要拿固定 10–15° 直接套柳刃。", { bold: true, size: 22 }]],
  [[...NG], ["不要长期只磨刃口。", { bold: true, size: 22 }]],
  [[...NG], ["不要在凹砥石上做 裏押し。", { bold: true, size: 22 }]],
  [[...NG], ["不要为了去毛刺反复猛磨背面。", { bold: true, size: 22 }]],
  [[...NG], ["不要为了漂亮霞面 / 镜面牺牲刀的几何。", { bold: true, size: 22 }]],
], { fill: "FBEEEE", bar: RED }));

A(H2("B.2 角度速查"));
A(T([2400, 7230],
  ["位置", "角度"],
  [
    ["正面基础研磨", "不要背 10°、12°、15°。找到原来的切刃（主刃面），让它稳定接触砥石 —— 刀本身的几何决定基础角度"],
    ["精修刃先（仅当原刀为 ハマグリ刃 时）", "从基础切刃角度，在刃先附近极轻微增加接触角度 / 改变压力（约 1–3° 量级，刀背抬高约 0.5–1.6 mm）。不是突然抬高制造明显小刃"],
    ["背面 裏押し", "0°，完全平贴砥石。这一条不要自行发挥"],
  ]));

A(H2("B.3 起点速查"));
A(T([4200, 5430],
  ["刀的状态", "建议起点"],
  [
    ["仍然锋利，只想维护", "#6000–#8000"],
    ["轻微变钝", "#3000 → #6000/#8000"],
    ["正常明显变钝", "#1000 → #3000 → #6000/#8000"],
    ["微小 刃こぼれ（崩刃）", "#1000 开始判断"],
    ["明显崩口 / 刃线变形", "粗砥修形 → 后续全流程"],
    ["高价 本焼（本烧）严重损伤", "建议专业 研ぎ師（磨刀师）"],
  ]));

A(H2("B.4 出问题速查"));
A(T([4200, 5430],
  ["现象", "指向"],
  [
    ["切纸锋利，但切鱼进去以后卡", "检查切刃厚度 / 几何，不要继续疯狂磨刃口"],
    ["番茄皮都难进入", "检查刃先（刃口）锋利度"],
    ["只有刃口位置有研磨痕", "基础角度通常偏高"],
    ["只有 しのぎ筋 附近有研磨痕", "基础角度通常偏低"],
    ["某一段始终磨不到", "先检查砥石平面度 ＋ 刀本身几何"],
    ["しのぎ筋 变成波浪", "分段压力 / 研磨量出现问题，立即停止盲磨"],
    ["裏押し 越来越宽", "背面磨得过多 —— 重要警报"],
    ["刚磨完极锋利，切几刀就钝", "カエリ 未彻底去除"],
    ["#1000 锋利 → #3000 变钝", "先查刃先接触，不要先怪砥石"],
  ]));

A(H2("B.5 口诀"));
A(box(null, [
  [["先看刀，再选石。", { bold: true, size: 24, color: NAVY }]],
  [["正面随切刃，背面永远平。", { bold: true, size: 24, color: NAVY }]],
  [["粗石看毛刺，细石减压力。", { bold: true, size: 24, color: NAVY }]],
  [["哪里没到磨哪里，不按次数磨。", { bold: true, size: 24, color: NAVY }]],
  [["锋利看刃口，好不好切看几何。", { bold: true, size: 24, color: NAVY }]],
], { fill: "EAF0F8", bar: NAVY }));

// =====================================================================
A(H1("附录 C　编辑说明：口径差异、图版处理与来源"));

A(H2("C.1 需要注意的口径差异"));
A(T([2200, 3700, 3730],
  ["议题", "差异", "本文档的处理"],
  [
    ["具体磨刀角度", "课程正文：不要背固定角度，以切刃面为准。配图 S30（及未采用的 S29）：给出切刃 10°–13°、刃先 12°–15°、基准 13° 等具体值", "以正文为准。数值仅作事后校验与沟通用语；S30 的真正价值是「刀背高度 ↔ 接触点位置」的映射关系，与具体度数无关。详见 3.5 节"],
    ["「让整个切刃贴住砥石」", "第 1–2 课的教学表述。但第 25 课确认：对真正的凸切刃（跷跷板结构），整面同时贴石本身做不到", "把「整面贴石」理解为学习基础阶段的目标；掌握后进入 A/B/C 连续接触的控制方式。详见 4.6 节"],
    ["裏押し 用什么砥石", "堺一文字：尽量只用仕上砥。其他来源未做同等强度的限定", "标注为【流派做法】。其背后的结构理由（粗砥中砥磨削过快、容易做过头）是成立的，因此本文档采纳"],
    ["是否必须三块砥石全用", "貝印、實光把荒砥 / 中砥 / 仕上砥作为完整体系；但这不等于每次磨刀都要从荒砥开始", "按刀况选起点。详见 8.2 节"],
    ["蛤刃是否要主动做", "堺一文字柳刃教程会在仕上げ阶段有意识形成一定程度的蛤刃；但并非所有柳刃都应由使用者主动改造", "遵循「先读懂刀，再决定怎么磨」：新的高端柳刃优先延续原厂 刃付け。详见 3.3、12.1 节"],
    ["刃の黒幕 的番数路线", "原始对话中曾把「1000 → 3000 → 8000」与刃の黒幕混谈，随后已自行更正", "本文档只保留更正后的版本：刃の黒幕走 1000 → 2000 → 5000；要走 1000 → 3000 → 8000 应选 RockStar / GlassStone。详见 15.2 节"],
    ["面直し 的番手", "曾笼统建议「#140–400 金刚石板一路修到 #8000」，随后更正", "本文档采用更正后的两段式：金刚石板负责建立平面，仕上砥的最终砥面再用细砥共ズリ调理。详见 8.4 节"],
  ]));

A(H2("C.2 图版处理说明"));
A(T([1250, 1350, 1150, 1150, 4730],
  ["文件", "尺寸(px)", "处理", "分解图", "说明"],
  [
    ["s1.png", "1536×1024", "采用（图 3-1）", "8 张", "角度体系总览：基础角的找法、蛤刃微抬、背面 0°、两种「角度」的区分"],
    ["s7.png", "1536×1024", "采用（图 2-1）", "6 张", "しのぎ筋 与切刃详解：正面结构、「越磨越厚」的成因、记号笔法判读"],
    ["s17.png", "1536×1024", "采用（图 10-1）", "7 张", "磨痕诊断：五种典型磨痕、成因与修正方向"],
    ["S23.png", "1536×1024", "采用（图 11-1）", "5 张", "五关验收与诊断对照表"],
    ["S25.png", "1536×1024", "采用（图 3-2）", "7 张", "微抬 1～3° 的量级与记号笔磨痕对比"],
    ["S25-2.png", "1215×1295", "采用（图 4-1）", "9 张", "凸切刃 A/B/C 三段压力法。原图第 ③ 节的三个分区实际按 A＋B / C 分栏，分解时已按真实分隔带切分"],
    ["S26.png", "1024×1536", "采用（图 10-4）", "9 张", "切刃弧形的常见形态、判断流程与修正步骤"],
    ["S27.png", "1536×1024", "采用（图 10-3）", "7 张", "切刃弧形两种情况的区分与处理判定。与 S26 互补：S27 偏判断，S26 偏流程"],
    ["S28.png", "1024×1536", "采用（图 10-2）", "10 张", "#3000 变钝专题：原因、诊断、补救、预防"],
    ["S29.png", "1180×1333", "未采用", "—", "第 3 节含一条镜像倒置的乱码文字带；第 5 节标题误作「姐度控制参考」（应为「角度」）。属原图生成缺陷，对人类阅读不友好。其全部内容已由 S28（原因 / 诊断 / 补救 / 预防）与 S30（正视图角度关系）覆盖"],
    ["S30.png", "1536×1024", "采用（图 3-3）", "7 张", "正视图角度关系。其角度数值的适用范围见 3.5 节。原图第 6 节步骤 ② 有轻微字形重叠，属源文件问题，不影响判读"],
    ["（本文档绘制）", "2080×约1200", "新增 5 张", "—", "图 6-1 裏押し 失控链条 / 图 7-1 カエリ 全周期 / 图 8-1 面直し / 图 9-1 SOP 流程 / 图 12-1 修形原则 —— 对应第 6、7、8、9、12 章，这五章在原始素材中没有任何配图"],
  ]));
A(P("采用的 10 张原图内容本身未做任何重绘或改动 —— 分解图是原图的无损裁切，按面板的真实分隔带切分，再按约 42 px/cm 定尺寸放大。补绘的 5 张说明图不改写原课程结论，只是把已有的文字结论画成图。", { color: SLATE }));

A(H2("C.3 课程内容来源"));
A(P("原课程在讨论中引用了以下日本刀具厂商与专业包丁店的公开资料："));
A(T([2600, 7030],
  ["来源", "被引用的主要内容"],
  [
    ["堺一文字光秀", "磨刀前先检查刀的整体形状；切刃必须长期保持薄；裏押し 应控制到最小限度且必须完全平贴；裏押し 理想使用仕上砥；和包丁可依据 しのぎ筋 与切刃找到砥石接触角度；仕上げ 阶段有意识形成一定程度的 ハマグリ刃；面直し 的重要性"],
    ["藤次郎（TOJIRO）", "传统和包丁的刀身构造与 裏すき 的作用；切刃直线型 / ハマグリ形状 / 本刃付け 三种断面结构的区分；10–15° 作为通用磨刀基准（非柳刃切刃专用）"],
    ["貝印（KAI）", "应连同刃口上方约 1–2 cm 的切刃一起维护以保持锐利楔形；カエリ 只需形成能够确认的细小返刃；荒砥 / 中砥 / 仕上砥 的完整体系"],
    ["實光、酔心", "砥石体系；面直し 的强调"],
    ["Shapton", "刃の黒幕 产品定位与 1000→2000→5000→12000 的仕上げ路线；GlassStone 50708 套装（1000/3000/8000）；RockStar 各番手的微米对应与 WA 磨料；浸水时间限制与保管条件；仕上砥砥面修正要求"],
    ["Naniwa（ナニワ研磨工業）", "面直し 砥石规格（#24 / #60 / #220）；粗 面直し 用于仕上砥可能产生小伤痕，建议之后以接近粒度的砥石共ズリ恢复表面"],
  ]));
A(RP([[...WARN], ["说明：以上为原课程转述的内容，本文档未再逐条回溯核验原始网页。涉及具体产品参数（型号、番手、微米值、浸水时间）时，实际购买或使用前建议以厂商当时的官方说明为准。", {}]]));

A(H2("C.4 本文档未覆盖的内容"));
A(P("原课程明确列为「以后单独开进阶篇」而未展开的主题，本文档同样未覆盖："));
A(bullet("霞研ぎ 的实际操作技法（泥浆控制、天然砥石选配、地金与鋼的分别处理）"));
A(bullet("天然砥石的选石实务（层口、筋、硬度评估、试磨判断）"));
A(bullet("柳刃研磨实战篇：以一把具体的 300 mm 霞柳刃为例，从检查开始逐步模拟完整磨刀过程"));
A(P("此外，原对话中若干需要用户提供照片才能判断的个案（如某把刀切刃弧形的具体性质、某几块砥石能否长期浸泡），因缺少照片而未有结论，本文档只保留了其中可推广的判断方法，未保留个案结论。", { color: SLATE }));

// =====================================================================
const doc = new Document({
  creator: "柳刃研磨体系整理",
  title: "柳刃研磨体系 · 课程梳理总结",
  description: "基于 dao/ 目录 24 课基础篇及后续专题问答的结构化梳理总结",
  features: { updateFields: true },
  styles: {
    default: {
      document: {
        run: { font: F, size: 21, color: "1A1A1A" },
        paragraph: { spacing: { line: 300, before: 40, after: 100 } },
      },
      heading1: { run: { font: F, size: 30, bold: true, color: NAVY } },
      heading2: { run: { font: F, size: 25, bold: true, color: BLUE } },
      heading3: { run: { font: F, size: 22, bold: true, color: SLATE } },
    },
  },
  numbering: {
    config: [
      { reference: "dot", levels: [
        { level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 400, hanging: 220 } }, run: { font: F } } },
        { level: 1, format: LevelFormat.BULLET, text: "○", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 800, hanging: 220 } }, run: { font: F } } },
      ] },
      { reference: "num", levels: [
        { level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 400, hanging: 260 } }, run: { font: F } } },
      ] },
    ],
  },
  sections: [{
    properties: {
      page: {
        size: { orientation: PageOrientation.PORTRAIT },
        margin: {
          top: convertMillimetersToTwip(20), bottom: convertMillimetersToTwip(20),
          left: convertMillimetersToTwip(20), right: convertMillimetersToTwip(20),
        },
      },
    },
    footers: {
      default: new (require("docx").Footer)({
        children: [new Paragraph({
          alignment: AlignmentType.CENTER,
          children: [
            run("柳刃研磨体系 · 课程梳理总结　|　", { size: 17, color: GREY }),
            new TextRun({ children: [require("docx").PageNumber.CURRENT], font: F, size: 17, color: GREY }),
          ],
        })],
      }),
    },
    children: body,
  }],
});

Packer.toBuffer(doc).then((buf) => {
  fs.writeFileSync(OUT, buf);
  console.log("written:", OUT, (buf.length / 1024 / 1024).toFixed(2) + " MB");
});
