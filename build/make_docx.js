/* Microsoft Copilot 技術仕様書（調査報告書）Word 版ビルダー
 * 使い方: NODE_PATH=<global node_modules> node build/make_docx.js
 */
const fs = require("fs");
const path = require("path");
const d = require("docx");
const {
  Document, Packer, Paragraph, TextRun, ExternalHyperlink, HeadingLevel, AlignmentType,
  Table, TableRow, TableCell, WidthType, ShadingType, BorderStyle, VerticalAlign,
  Header, Footer, PageNumber, PageBreak, TableOfContents, LevelFormat, convertMillimetersToTwip,
} = d;

const BASE = path.resolve(__dirname, "..");
const CONTENT = path.join(BASE, "build", "content");
const read = (n) => JSON.parse(fs.readFileSync(path.join(CONTENT, n + ".json"), "utf8"));

/* ---------- 体裁定数 ---------- */
const FONT = { ascii: "Yu Gothic", eastAsia: "Yu Gothic", hAnsi: "Yu Gothic", cs: "Yu Gothic" };
const MONO = { ascii: "Consolas", eastAsia: "Yu Gothic", hAnsi: "Consolas", cs: "Consolas" };
const ACCENT = "1F4E79";
const LINE = "9DB2C6";
const LINE_SOFT = "D7DEE7";
const ZEBRA = "F4F7FA";
const NOTE_BG = "EEF4FB";
const WARN_BG = "FFF8E6";
const GRAY = "555F6B";

const PAGE_W = convertMillimetersToTwip(210);
const MARGIN_LR = convertMillimetersToTwip(18);
const MARGIN_TB = convertMillimetersToTwip(22);
const CONTENT_W = PAGE_W - MARGIN_LR * 2; // 約 9,922 DXA

const DOC_NO = "MC-SPEC-2026-01";
const DOC_TITLE = "Microsoft Copilot（Microsoft 365 Copilot）技術仕様書";
const VERSION = "1.0";
const ISSUE_DATE = "2026 年 9 月 20 日";
const SURVEY_DATE = "2026 年 9 月 19 日";

const cellBorders = (color = LINE_SOFT, size = 2) => ({
  top: { style: BorderStyle.SINGLE, size, color },
  bottom: { style: BorderStyle.SINGLE, size, color },
  left: { style: BorderStyle.SINGLE, size, color },
  right: { style: BorderStyle.SINGLE, size, color },
});
const NO_BORDER = {
  top: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
  bottom: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
  left: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
  right: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
};
const CELL_MARGIN = { top: 40, bottom: 40, left: 90, right: 90 };

/* ---------- インライン run ---------- */
function toRuns(runs, opt = {}) {
  const size = opt.size || 20;
  const color = opt.color;
  const out = [];
  (runs || []).forEach((r) => {
    if (r.br) { out.push(new TextRun({ text: "", break: 1, font: FONT, size })); if (!r.t) return; }
    if (!r.t) return;
    const base = {
      text: r.t,
      bold: !!r.b || !!opt.bold,
      font: r.code ? MONO : FONT,
      size: r.code ? size - 1 : size,
      color: r.code ? ACCENT : color,
    };
    if (r.href) {
      out.push(new ExternalHyperlink({
        link: r.href,
        children: [new TextRun({ ...base, style: "Hyperlink" })],
      }));
    } else {
      out.push(new TextRun(base));
    }
  });
  return out.length ? out : [new TextRun({ text: "", font: FONT, size })];
}

/* ---------- 表 ---------- */
function buildTable(b, opt = {}) {
  const fontSize = opt.size || 17;
  const head = b.head || [];
  const rows = b.rows || [];
  const sample = (head[0] || rows[0] || []);
  const nCols = sample.reduce((a, c) => a + (c.colspan || 1), 0) || 1;

  // 列幅（px 指定を比率換算、未指定は残りを等分）
  let widths = (b.widths || []).slice(0, nCols);
  while (widths.length < nCols) widths.push(null);
  const known = widths.filter((w) => w).reduce((a, w) => a + w, 0);
  const unknownCount = widths.filter((w) => !w).length;
  const totalPx = known + unknownCount * (known && unknownCount ? Math.max(120, known / (nCols - unknownCount)) : 150);
  const colWidths = widths.map((w) => {
    const px = w || (totalPx - known) / Math.max(1, unknownCount);
    return Math.max(520, Math.round((px / totalPx) * CONTENT_W));
  });
  // 合計を CONTENT_W に合わせる
  const diff = CONTENT_W - colWidths.reduce((a, w) => a + w, 0);
  colWidths[colWidths.length - 1] += diff;

  const mkCell = (c, isHead, rowIdx) => {
    const span = c.colspan || 1;
    let startCol = c.__col || 0;
    let w = 0;
    for (let i = startCol; i < Math.min(nCols, startCol + span); i++) w += colWidths[i];
    const shade = isHead ? ACCENT : (c.grp ? "E8EEF5" : (rowIdx % 2 === 1 ? ZEBRA : null));
    return new TableCell({
      width: { size: w, type: WidthType.DXA },
      columnSpan: span,
      verticalAlign: VerticalAlign.TOP,
      margins: CELL_MARGIN,
      borders: cellBorders(isHead ? ACCENT : LINE_SOFT, isHead ? 2 : 2),
      shading: shade ? { type: ShadingType.CLEAR, color: "auto", fill: shade } : undefined,
      children: [new Paragraph({
        alignment: c.num ? AlignmentType.RIGHT : AlignmentType.LEFT,
        spacing: { before: 0, after: 0, line: 240, lineRule: "auto" },
        children: toRuns(c.runs, {
          size: fontSize,
          bold: isHead || c.grp,
          color: isHead ? "FFFFFF" : (c.grp ? ACCENT : undefined),
        }),
      })],
    });
  };

  const assignCols = (cells) => {
    let col = 0;
    cells.forEach((c) => { c.__col = col; col += c.colspan || 1; });
    return cells;
  };

  const trs = [];
  head.forEach((hr) => {
    trs.push(new TableRow({
      tableHeader: true,
      children: assignCols(hr).map((c) => mkCell(c, true, 0)),
    }));
  });
  rows.forEach((r, i) => {
    trs.push(new TableRow({ children: assignCols(r).map((c) => mkCell(c, false, i)) }));
  });

  return new Table({
    columnWidths: colWidths,
    width: { size: CONTENT_W, type: WidthType.DXA },
    layout: d.TableLayoutType.FIXED,
    rows: trs,
  });
}

/* ---------- 注記ボックス ---------- */
function buildBox(b) {
  const fill = b.kind === "warn" ? WARN_BG : NOTE_BG;
  const bar = b.kind === "warn" ? "D9A430" : "2B6CB0";
  const inner = [];
  b.blocks.forEach((x) => inner.push(...renderBlock(x, { inBox: true })));
  return new Table({
    columnWidths: [CONTENT_W],
    width: { size: CONTENT_W, type: WidthType.DXA },
    layout: d.TableLayoutType.FIXED,
    rows: [new TableRow({
      children: [new TableCell({
        width: { size: CONTENT_W, type: WidthType.DXA },
        margins: { top: 110, bottom: 110, left: 170, right: 140 },
        shading: { type: ShadingType.CLEAR, color: "auto", fill },
        borders: {
          top: { style: BorderStyle.SINGLE, size: 2, color: LINE_SOFT },
          bottom: { style: BorderStyle.SINGLE, size: 2, color: LINE_SOFT },
          left: { style: BorderStyle.SINGLE, size: 18, color: bar },
          right: { style: BorderStyle.SINGLE, size: 2, color: LINE_SOFT },
        },
        children: inner.length ? inner : [new Paragraph("")],
      })],
    })],
  });
}

/* ---------- ブロック描画 ---------- */
function renderBlock(b, ctx = {}) {
  const out = [];
  const level = ctx.level || 0; // 0=本編, 1=別紙（見出しを 1 段下げる）
  switch (b.type) {
    case "h2": {
      const hl = level === 0 ? HeadingLevel.HEADING_1 : HeadingLevel.HEADING_2;
      out.push(new Paragraph({
        heading: hl,
        pageBreakBefore: level === 0,
        children: toRuns(b.runs, { size: level === 0 ? 26 : 23 }),
      }));
      break;
    }
    case "h3":
      out.push(new Paragraph({
        heading: level === 0 ? HeadingLevel.HEADING_2 : HeadingLevel.HEADING_3,
        children: toRuns(b.runs, { size: 23 }),
      }));
      break;
    case "h4":
      out.push(new Paragraph({
        heading: level === 0 ? HeadingLevel.HEADING_3 : HeadingLevel.HEADING_4,
        children: toRuns(b.runs, { size: 21 }),
      }));
      break;
    case "p": {
      const isTagLine = (b.cls || []).includes("tag-line");
      out.push(new Paragraph({
        spacing: { before: isTagLine ? 120 : 60, after: isTagLine ? 60 : 100, line: 300, lineRule: "auto" },
        indent: ctx.inBox ? undefined : { left: 0 },
        children: toRuns(b.runs, { size: isTagLine ? 17 : 20, color: isTagLine ? GRAY : undefined }),
      }));
      break;
    }
    case "ul":
    case "ol":
      (b.items || []).forEach((it) => {
        out.push(new Paragraph({
          numbering: { reference: b.type === "ul" ? "bullets" : "numbers", level: 0 },
          spacing: { before: 20, after: 20, line: 290, lineRule: "auto" },
          children: toRuns(it.runs, { size: 20 }),
        }));
        (it.subs || []).forEach((sub) => {
          out.push(new Paragraph({
            numbering: { reference: "bullets", level: 1 },
            spacing: { before: 10, after: 10, line: 290, lineRule: "auto" },
            children: toRuns(sub, { size: 19 }),
          }));
        });
      });
      break;
    case "table":
      out.push(buildTable(b, { size: ctx.tableSize || 17 }));
      out.push(new Paragraph({ spacing: { before: 0, after: 140 }, children: [new TextRun({ text: "", size: 10 })] }));
      break;
    case "box":
      out.push(buildBox(b));
      out.push(new Paragraph({ spacing: { before: 0, after: 140 }, children: [new TextRun({ text: "", size: 10 })] }));
      break;
    default:
      break;
  }
  return out;
}

function renderAll(blocks, ctx) {
  const out = [];
  blocks.forEach((b) => out.push(...renderBlock(b, ctx)));
  return out;
}

/* ---------- 表紙・改訂履歴 ---------- */
const coverRule = () => new Paragraph({
  spacing: { before: 0, after: 0 },
  border: { bottom: { style: BorderStyle.SINGLE, size: 12, color: ACCENT } },
  children: [new TextRun({ text: "", size: 2 })],
});

function infoTable(rows, labelW = 2400) {
  return new Table({
    columnWidths: [labelW, CONTENT_W - labelW],
    width: { size: CONTENT_W, type: WidthType.DXA },
    layout: d.TableLayoutType.FIXED,
    rows: rows.map(([k, v]) => new TableRow({
      children: [
        new TableCell({
          width: { size: labelW, type: WidthType.DXA },
          margins: CELL_MARGIN, borders: cellBorders(),
          shading: { type: ShadingType.CLEAR, color: "auto", fill: "F0F4F8" },
          children: [new Paragraph({ spacing: { before: 30, after: 30 }, children: [new TextRun({ text: k, bold: true, font: FONT, size: 19, color: ACCENT })] })],
        }),
        new TableCell({
          width: { size: CONTENT_W - labelW, type: WidthType.DXA },
          margins: CELL_MARGIN, borders: cellBorders(),
          children: [new Paragraph({ spacing: { before: 30, after: 30 }, children: [new TextRun({ text: v, font: FONT, size: 19 })] })],
        }),
      ],
    })),
  });
}

function signatureBox() {
  const w = Math.floor(CONTENT_W / 4);
  const head = ["承認", "確認", "作成", "受領"];
  return new Table({
    columnWidths: [w, w, w, CONTENT_W - w * 3],
    width: { size: CONTENT_W, type: WidthType.DXA },
    layout: d.TableLayoutType.FIXED,
    rows: [
      new TableRow({
        children: head.map((h, i) => new TableCell({
          width: { size: i === 3 ? CONTENT_W - w * 3 : w, type: WidthType.DXA },
          margins: CELL_MARGIN, borders: cellBorders(LINE, 4),
          shading: { type: ShadingType.CLEAR, color: "auto", fill: "F0F4F8" },
          children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: h, bold: true, font: FONT, size: 18, color: ACCENT })] })],
        })),
      }),
      new TableRow({
        height: { value: 1100, rule: "atLeast" },
        children: head.map((h, i) => new TableCell({
          width: { size: i === 3 ? CONTENT_W - w * 3 : w, type: WidthType.DXA },
          margins: CELL_MARGIN, borders: cellBorders(LINE, 4),
          children: [new Paragraph({ children: [new TextRun({ text: "", font: FONT, size: 18 })] })],
        })),
      }),
    ],
  });
}

function coverChildren() {
  const gap = (n) => new Paragraph({ spacing: { before: n, after: 0 }, children: [new TextRun({ text: "", size: 2 })] });
  return [
    new Paragraph({ alignment: AlignmentType.RIGHT, spacing: { after: 60 }, children: [new TextRun({ text: `文書番号：${DOC_NO}`, font: FONT, size: 19, color: GRAY })] }),
    new Paragraph({ alignment: AlignmentType.RIGHT, spacing: { after: 0 }, children: [new TextRun({ text: `版数：${VERSION}`, font: FONT, size: 19, color: GRAY })] }),
    gap(2400),
    new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 120 }, children: [new TextRun({ text: "技術調査報告書", font: FONT, size: 26, color: ACCENT, characterSpacing: 60 })] }),
    coverRule(),
    gap(320),
    new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 100 }, children: [new TextRun({ text: "Microsoft Copilot", font: FONT, size: 48, bold: true })] }),
    new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 240 }, children: [new TextRun({ text: "（旧称：Microsoft 365 Copilot）", font: FONT, size: 24 })] }),
    new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 60 }, children: [new TextRun({ text: "技術仕様書 ／ リリース計画 ／ 出典一覧表", font: FONT, size: 28, bold: true, color: ACCENT })] }),
    gap(1400),
    infoTable([
      ["文書番号", DOC_NO],
      ["文書名", DOC_TITLE],
      ["版数", `${VERSION}`],
      ["発行日", ISSUE_DATE],
      ["調査基準日", `${SURVEY_DATE}（全出典を同日に参照）`],
      ["構成", "本編（技術仕様書 全 22 章）／別紙 A（リリース計画）／別紙 B（出典一覧表）"],
      ["関連文書", "MC-PARAM-2026-01 Microsoft Copilot パラメータシート（Excel 版・全 438 パラメータ）"],
      ["出典", "Microsoft 公式ドキュメント 55 件（うち 53 件は本文を直接確認）"],
      ["記載方針", "一次情報に基づき、公式に確認できない値は「未確認」と明示する。推定値は記載しない。"],
    ]),
    gap(900),
    signatureBox(),
  ];
}

function revisionChildren() {
  const cols = [900, 1500, 1500, CONTENT_W - 900 - 1500 - 1500];
  const head = ["版数", "改訂日", "改訂者", "改訂内容"];
  const rows = [["1.0", "2026-09-20", "—", "初版発行。Microsoft 公式ドキュメント（参照日 2026-09-19）に基づき新規作成。"]];
  return [
    new Paragraph({ heading: HeadingLevel.HEADING_1, spacing: { after: 160 }, children: [new TextRun({ text: "改訂履歴", font: FONT, size: 26 })] }),
    new Table({
      columnWidths: cols,
      width: { size: CONTENT_W, type: WidthType.DXA },
      layout: d.TableLayoutType.FIXED,
      rows: [
        new TableRow({
          tableHeader: true,
          children: head.map((h, i) => new TableCell({
            width: { size: cols[i], type: WidthType.DXA }, margins: CELL_MARGIN,
            borders: cellBorders(ACCENT, 2),
            shading: { type: ShadingType.CLEAR, color: "auto", fill: ACCENT },
            children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: h, bold: true, font: FONT, size: 18, color: "FFFFFF" })] })],
          })),
        }),
        ...rows.map((r) => new TableRow({
          children: r.map((v, i) => new TableCell({
            width: { size: cols[i], type: WidthType.DXA }, margins: CELL_MARGIN, borders: cellBorders(),
            children: [new Paragraph({ alignment: i < 3 ? AlignmentType.CENTER : AlignmentType.LEFT, children: [new TextRun({ text: v, font: FONT, size: 18 })] })],
          })),
        })),
        ...Array.from({ length: 4 }).map(() => new TableRow({
          children: cols.map((w) => new TableCell({
            width: { size: w, type: WidthType.DXA }, margins: CELL_MARGIN, borders: cellBorders(),
            children: [new Paragraph({ children: [new TextRun({ text: "", font: FONT, size: 18 })] })],
          })),
        })),
      ],
    }),
    new Paragraph({ spacing: { before: 200 }, children: [new TextRun({ text: "※ 本書の記載は Microsoft 公式ドキュメントの更新により変化する。別紙 B「出典一覧表」3 章の手順に従い、定期的に差分を確認すること。", font: FONT, size: 18, color: GRAY })] }),
    new Paragraph({ children: [new PageBreak()] }),
    new Paragraph({ heading: HeadingLevel.HEADING_1, spacing: { after: 160 }, children: [new TextRun({ text: "目次", font: FONT, size: 26 })] }),
    new TableOfContents("目次", { hyperlink: true, headingStyleRange: "1-3", captionLabel: false }),
  ];
}

/* ---------- 文書生成 ---------- */
const spec = read("01_technical_spec");
const plan = read("04_release_plan");
const src = read("03_source_list");

const divider = (title, sub) => [
  new Paragraph({ children: [new PageBreak()] }),
  new Paragraph({ spacing: { before: 2600, after: 100 }, alignment: AlignmentType.CENTER, children: [new TextRun({ text: title, font: FONT, size: 40, bold: true, color: ACCENT })] }),
  coverRule(),
  new Paragraph({ spacing: { before: 200 }, alignment: AlignmentType.CENTER, children: [new TextRun({ text: sub, font: FONT, size: 22, color: GRAY })] }),
];

const bodyChildren = [
  ...divider("本編", "技術仕様書（全 22 章）"),
  ...renderAll(spec, { level: 0 }),

  ...divider("別紙 A", "リリース計画"),
  new Paragraph({ heading: HeadingLevel.HEADING_1, pageBreakBefore: true, children: [new TextRun({ text: "別紙 A　リリース計画", font: FONT, size: 26 })] }),
  ...renderAll(plan, { level: 1 }),

  ...divider("別紙 B", "出典一覧表"),
  new Paragraph({ heading: HeadingLevel.HEADING_1, pageBreakBefore: true, children: [new TextRun({ text: "別紙 B　出典一覧表", font: FONT, size: 26 })] }),
  ...renderAll(src, { level: 1, tableSize: 16 }),
];

const headerFor = () => new Header({
  children: [new Paragraph({
    spacing: { after: 40 },
    border: { bottom: { style: BorderStyle.SINGLE, size: 4, color: LINE } },
    tabStops: [{ type: d.TabStopType.RIGHT, position: CONTENT_W }],
    children: [
      new TextRun({ text: DOC_TITLE, font: FONT, size: 16, color: GRAY }),
      new TextRun({ text: "\t" + DOC_NO + "　v" + VERSION, font: FONT, size: 16, color: GRAY }),
    ],
  })],
});

const footerFor = () => new Footer({
  children: [new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 60 },
    children: [
      new TextRun({ text: "- ", font: FONT, size: 17, color: GRAY }),
      new TextRun({ children: [PageNumber.CURRENT], font: FONT, size: 17, color: GRAY }),
      new TextRun({ text: " / ", font: FONT, size: 17, color: GRAY }),
      new TextRun({ children: [PageNumber.TOTAL_PAGES], font: FONT, size: 17, color: GRAY }),
      new TextRun({ text: " -", font: FONT, size: 17, color: GRAY }),
    ],
  })],
});

const pageProps = {
  page: {
    size: { width: PAGE_W, height: convertMillimetersToTwip(297) },
    margin: { top: MARGIN_TB, bottom: MARGIN_TB, left: MARGIN_LR, right: MARGIN_LR, header: convertMillimetersToTwip(12), footer: convertMillimetersToTwip(12) },
  },
};

const doc = new Document({
  creator: "Microsoft Copilot 技術調査",
  title: DOC_TITLE,
  description: `${DOC_NO} v${VERSION}`,
  styles: {
    default: {
      document: { run: { font: FONT, size: 20, color: "16202C" }, paragraph: { spacing: { line: 300, lineRule: "auto", before: 40, after: 80 } } },
      heading1: {
        run: { font: FONT, size: 26, bold: true, color: ACCENT },
        paragraph: { spacing: { before: 260, after: 160 }, border: { bottom: { style: BorderStyle.SINGLE, size: 10, color: ACCENT } }, outlineLevel: 0 },
      },
      heading2: {
        run: { font: FONT, size: 23, bold: true, color: "17405F" },
        paragraph: { spacing: { before: 260, after: 120 }, border: { bottom: { style: BorderStyle.SINGLE, size: 4, color: LINE_SOFT } }, outlineLevel: 1 },
      },
      heading3: {
        run: { font: FONT, size: 21, bold: true, color: "2B6CB0" },
        paragraph: { spacing: { before: 200, after: 100 }, outlineLevel: 2 },
      },
      heading4: {
        run: { font: FONT, size: 20, bold: true, color: GRAY },
        paragraph: { spacing: { before: 160, after: 80 }, outlineLevel: 3 },
      },
    },
  },
  numbering: {
    config: [
      {
        reference: "bullets",
        levels: [
          { level: 0, format: LevelFormat.BULLET, text: "●", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 420, hanging: 220 } }, run: { font: FONT, size: 16, color: ACCENT } } },
          { level: 1, format: LevelFormat.BULLET, text: "－", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 840, hanging: 220 } }, run: { font: FONT, size: 18, color: GRAY } } },
        ],
      },
      {
        reference: "numbers",
        levels: [
          { level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 480, hanging: 280 } }, run: { font: FONT, size: 20, bold: true, color: ACCENT } } },
          { level: 1, format: LevelFormat.DECIMAL, text: "(%2)", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 900, hanging: 300 } } } },
        ],
      },
    ],
  },
  sections: [
    { properties: { ...pageProps }, children: coverChildren() },
    {
      properties: { ...pageProps, pageNumberStart: 1 },
      headers: { default: headerFor() },
      footers: { default: footerFor() },
      children: [...revisionChildren(), ...bodyChildren],
    },
  ],
});

const outPath = path.join(BASE, "MC-SPEC-2026-01_Microsoft_Copilot技術仕様書_v1.0.docx");
Packer.toBuffer(doc).then((buf) => {
  fs.writeFileSync(outPath, buf);
  console.log("written:", outPath, (buf.length / 1024).toFixed(0) + " KB");
});
