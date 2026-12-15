/**
 * Tenable customer-facing Word document helpers (docx-js).
 *
 * Reusable component builders for the brand-compliant .docx layout used in
 * Tenable customer/prospect-facing documents: dark title block with logo,
 * lime section headers, light-gray callout boxes, dark-header comparison
 * tables, a horizontal icon+label legend row (for documents that embed an
 * architecture diagram), a References section with live hyperlinks, and a
 * branded footer with page numbers.
 *
 * Import into a per-document build script (see build_template.js in this
 * same folder for a full working skeleton) rather than editing this file
 * in place; this file is the reusable library, the per-document script
 * supplies the actual title/content/citations.
 *
 * Requires: npm install docx
 */
const fs = require("fs");
const path = require("path");
const {
  Paragraph, TextRun, Table, TableRow, TableCell,
  WidthType, ShadingType, BorderStyle, AlignmentType, ImageRun,
  Header, Footer, PageNumber, VerticalAlign, ExternalHyperlink,
} = require("docx");

// ---- Brand palette (exact hex, from the tenable-brand-deck spec) ----
const DARK = "1E2426";       // primary dark background
const PANEL = "172225";      // secondary panel tint on dark bg
const LIME = "E7FF00";       // the ONE accent color, use sparingly: one hero element per page
const WHITE = "FFFFFF";
const BLACK = "000000";
const GRAY = "6B6B6B";
const LIGHTGRAY = "F2F2F2";
const RULE = "D8D8D8";

// IMPORTANT: unlike pptx decks (which use Work Sans per tenable-brand-deck),
// do NOT default to Work Sans here. Word documents should match whatever
// font is actually embedded in the customer-facing PDF/doc template you're
// working from. Verify with `pdffonts some-reference.pdf` rather than
// assuming. Arial is what's embedded in Tenable's existing customer guide
// templates (e.g. the SolarWinds Orion integration guide) as of this
// writing, which is why it's the default below, but re-verify per project.
const FONT = "Arial";

// US Letter in twips (docx defaults to A4; override explicitly)
const PAGE_W = 12240, PAGE_H = 15840;
const MARGIN = 1080; // 0.75in
const CONTENT_W = PAGE_W - MARGIN * 2; // 10080

function assetPath(name) {
  return path.join(__dirname, "..", "assets", name);
}

function loadBrandAssets() {
  return {
    logoWhite: fs.readFileSync(assetPath("logo_full_white.png")),
    logoBlack: fs.readFileSync(assetPath("logo_full_black.png")),
    iconBlack: fs.readFileSync(assetPath("icon_black.png")),
    hexWhiteImg: fs.readFileSync(assetPath("hex_white.png")),
    hexLimeImg: fs.readFileSync(assetPath("hex_lime.png")),
    lineSolidImg: fs.readFileSync(assetPath("line_solid.png")),
    lineDashedImg: fs.readFileSync(assetPath("line_dashed.png")),
  };
}

function noBorder() {
  return { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
}

// ---- Section heading: lime left border + gray bottom rule ----
function sectionHeading(text, font = FONT) {
  return new Paragraph({
    spacing: { before: 320, after: 140 },
    border: {
      left: { style: BorderStyle.SINGLE, size: 24, color: LIME, space: 8 },
      bottom: { style: BorderStyle.SINGLE, size: 4, color: RULE, space: 6 },
    },
    children: [new TextRun({ font, text, bold: true, color: BLACK, size: 28 })],
  });
}

// ---- Body paragraph ----
function body(text, opts = {}, font = FONT) {
  return new Paragraph({
    spacing: { after: 160 },
    children: [new TextRun({ font, text, size: 21, color: BLACK, ...opts })],
  });
}

// ---- Callout box: light-gray shaded, lime left bar, bold label + text ----
function calloutBox(label, text, font = FONT) {
  return new Table({
    width: { size: CONTENT_W, type: WidthType.DXA },
    columnWidths: [CONTENT_W],
    rows: [
      new TableRow({
        children: [
          new TableCell({
            width: { size: CONTENT_W, type: WidthType.DXA },
            shading: { type: ShadingType.CLEAR, fill: LIGHTGRAY, color: "auto" },
            margins: { top: 180, bottom: 180, left: 220, right: 220 },
            borders: {
              top: noBorder(), right: noBorder(), bottom: noBorder(),
              left: { style: BorderStyle.SINGLE, size: 24, color: LIME },
            },
            children: [
              new Paragraph({
                spacing: { after: 80 },
                children: [new TextRun({ font, text: label, bold: true, size: 19, color: BLACK })],
              }),
              new Paragraph({
                children: [new TextRun({ font, text, size: 20, color: "2A2A2A" })],
              }),
            ],
          }),
        ],
      }),
    ],
  });
}

// ---- Comparison / options table: dark header row, ruled body cells ----
function headerCell(text, widthPct, font = FONT) {
  return new TableCell({
    width: { size: Math.round(CONTENT_W * widthPct), type: WidthType.DXA },
    shading: { type: ShadingType.CLEAR, fill: DARK, color: "auto" },
    margins: { top: 120, bottom: 120, left: 140, right: 140 },
    verticalAlign: VerticalAlign.CENTER,
    children: [new Paragraph({ children: [new TextRun({ font, text, bold: true, color: WHITE, size: 18 })] })],
  });
}

function bodyCell(text, widthPct, opts = {}, font = FONT) {
  return new TableCell({
    width: { size: Math.round(CONTENT_W * widthPct), type: WidthType.DXA },
    margins: { top: 140, bottom: 140, left: 140, right: 140 },
    borders: {
      top: { style: BorderStyle.SINGLE, size: 2, color: RULE },
      bottom: { style: BorderStyle.SINGLE, size: 2, color: RULE },
      left: { style: BorderStyle.SINGLE, size: 2, color: RULE },
      right: { style: BorderStyle.SINGLE, size: 2, color: RULE },
    },
    children: [new Paragraph({ children: [new TextRun({ font, text, size: 18, color: BLACK, ...opts })] })],
  });
}

/**
 * Build a dark-header comparison/options table.
 * @param {string[]} headers - column headers
 * @param {number[]} widths - fractional widths summing to 1 (e.g. [0.2,0.3,0.22,0.28])
 * @param {Array<{cells: string[], boldFirst?: boolean}>} rows - one entry per row;
 *   `cells` must have the same length as `headers`.
 */
function comparisonTable(headers, widths, rows, font = FONT) {
  const header = new TableRow({
    tableHeader: true,
    children: headers.map((h, i) => headerCell(h, widths[i], font)),
  });
  const bodyRows = rows.map(r => new TableRow({
    cantSplit: true, // keep each row intact, don't let it split awkwardly across a page break
    children: r.cells.map((text, i) =>
      bodyCell(text, widths[i], i === 0 && r.boldFirst !== false ? { bold: true } : {}, font)
    ),
  }));
  return new Table({
    width: { size: CONTENT_W, type: WidthType.DXA },
    columnWidths: widths.map(w => Math.round(CONTENT_W * w)),
    rows: [header, ...bodyRows],
  });
}

// ---- Legend row: horizontal icon+label pairs, matching an accompanying
// diagram's own legend styling. Use this whenever the document embeds an
// architecture diagram image that has its own legend: rebuild that same
// legend here rather than a generic 2-column key/value table, so the two
// feel like one connected piece.
//
// Icon kinds: "line-solid", "line-dashed", "hex-white", "hex-lime",
// "border-dashed" (a small dashed-outline swatch), or "image" (pass a
// pre-loaded image buffer directly via item.image).
//
// IMPORTANT: render every icon as a small PNG image (see assets/ and the
// SKILL.md note on why), never as a cell border. A cell's border sits at
// the outer edge of the full row height regardless of vertical-align, so a
// border-based "line" swatch will not line up with the label text next to
// it once the row is tall enough to contain other cells (e.g. hexagon
// images). Rendering every icon as an image avoids that mismatch entirely.
function legendIconCell(kind, assets, iconW, image) {
  const base = {
    width: { size: iconW, type: WidthType.DXA },
    margins: { top: 60, bottom: 60, left: 0, right: 60 },
    verticalAlign: VerticalAlign.CENTER,
    borders: { top: noBorder(), left: noBorder(), right: noBorder(), bottom: noBorder() },
  };
  if (kind === "image" && image) {
    return new TableCell({ ...base, children: [new Paragraph({ children: [new ImageRun({ data: image, transformation: { width: 20, height: 14 }, type: "png" })] })] });
  }
  if (kind === "line-solid") {
    return new TableCell({ ...base, children: [new Paragraph({ children: [new ImageRun({ data: assets.lineSolidImg, transformation: { width: 24, height: 8 }, type: "png" })] })] });
  }
  if (kind === "line-dashed") {
    return new TableCell({ ...base, children: [new Paragraph({ children: [new ImageRun({ data: assets.lineDashedImg, transformation: { width: 24, height: 8 }, type: "png" })] })] });
  }
  if (kind === "hex-white" || kind === "hex-lime") {
    return new TableCell({ ...base, children: [new Paragraph({ children: [new ImageRun({ data: kind === "hex-white" ? assets.hexWhiteImg : assets.hexLimeImg, transformation: { width: 15, height: 15 }, type: "png" })] })] });
  }
  if (kind === "border-dashed") {
    return new TableCell({ ...base, children: [dashedZoneSwatch(iconW)] });
  }
  throw new Error(`Unknown legend icon kind: ${kind}`);
}

function legendLabelCell(text, labelW, font = FONT) {
  return new TableCell({
    width: { size: labelW, type: WidthType.DXA },
    margins: { top: 60, bottom: 60, left: 0, right: 60 },
    borders: { top: noBorder(), bottom: noBorder(), left: noBorder(), right: noBorder() },
    verticalAlign: VerticalAlign.CENTER,
    children: [new Paragraph({ children: [new TextRun({ font, text, size: 16, color: BLACK })] })],
  });
}

function dashedZoneSwatch(iconW) {
  return new Table({
    width: { size: iconW - 60, type: WidthType.DXA },
    columnWidths: [iconW - 60],
    rows: [new TableRow({ children: [new TableCell({
      width: { size: iconW - 60, type: WidthType.DXA },
      margins: { top: 0, bottom: 0, left: 0, right: 0 },
      borders: {
        top: { style: BorderStyle.DASHED, size: 8, color: DARK },
        bottom: { style: BorderStyle.DASHED, size: 8, color: DARK },
        left: { style: BorderStyle.DASHED, size: 8, color: DARK },
        right: { style: BorderStyle.DASHED, size: 8, color: DARK },
      },
      children: [new Paragraph({ children: [new TextRun({ text: " ", size: 10 })] })],
    })] })],
  });
}

/**
 * Build the full legend panel: a bordered/shaded card containing a bold
 * "Legend" label and a single horizontal row of icon+label pairs.
 * @param {Array<{kind: string, label: string, image?: Buffer}>} items
 * @param {object} assets - from loadBrandAssets()
 */
function legendPanel(items, assets, font = FONT) {
  const iconW = Math.floor((CONTENT_W - 440) / items.length * 0.13);
  const labelW = Math.floor((CONTENT_W - 440) / items.length) - iconW;

  const cells = [];
  for (const item of items) {
    cells.push(legendIconCell(item.kind, assets, iconW, item.image));
    cells.push(legendLabelCell(item.label, labelW, font));
  }
  // cantSplit on BOTH the inner row and the outer wrapper row is required;
  // without it, LibreOffice/Word will split the panel across a page break,
  // orphaning the "Legend" label + border on one page and the icon row,
  // unstyled, on the next.
  const row = new TableRow({ cantSplit: true, children: cells });
  const inner = new Table({
    width: { size: CONTENT_W - 440, type: WidthType.DXA },
    columnWidths: items.flatMap(() => [iconW, labelW]),
    borders: { top: noBorder(), bottom: noBorder(), left: noBorder(), right: noBorder(), insideHorizontal: noBorder(), insideVertical: noBorder() },
    rows: [row],
  });

  return new Table({
    width: { size: CONTENT_W, type: WidthType.DXA },
    columnWidths: [CONTENT_W],
    rows: [new TableRow({ cantSplit: true, children: [new TableCell({
      width: { size: CONTENT_W, type: WidthType.DXA },
      shading: { type: ShadingType.CLEAR, fill: "FAFAFA", color: "auto" },
      margins: { top: 160, bottom: 160, left: 220, right: 220 },
      borders: {
        top: { style: BorderStyle.SINGLE, size: 4, color: RULE },
        bottom: { style: BorderStyle.SINGLE, size: 4, color: RULE },
        left: { style: BorderStyle.SINGLE, size: 4, color: RULE },
        right: { style: BorderStyle.SINGLE, size: 4, color: RULE },
      },
      children: [
        new Paragraph({ spacing: { after: 100 }, children: [new TextRun({ font, text: "Legend", bold: true, size: 18, color: BLACK })] }),
        inner,
      ],
    })] })],
  });
}

// ---- Numbered list (Next Steps, etc.) ----
function numbered(items, font = FONT) {
  return items.map((t, i) => new Paragraph({
    spacing: { after: 100 },
    children: [
      new TextRun({ font, text: `${i + 1}.  `, bold: true, size: 21, color: BLACK }),
      new TextRun({ font, text: t, size: 21, color: BLACK }),
    ],
  }));
}

// ---- References section: numbered items with a live hyperlink ----
// Always populate this with the actual public URLs used while researching
// the document's claims. Never omit it, and never cite a source you did
// not actually verify.
function referenceItem(index, title, url, font = FONT) {
  return new Paragraph({
    spacing: { after: 120 },
    children: [
      new TextRun({ font, text: `${index}.  ${title}: `, size: 19, color: BLACK }),
      new ExternalHyperlink({
        link: url,
        children: [new TextRun({ font, text: url, size: 19, color: "0563C1", underline: {} })],
      }),
    ],
  });
}

function referencesSection(references, font = FONT) {
  return references.map(([title, url], i) => referenceItem(i + 1, title, url, font));
}

// ---- In-text clickable citations ----
// A segment is either a plain string or { text, url }. A { text, url }
// segment renders as a live blue underlined hyperlink right where the claim
// is made, so the reader can click straight to the source. Every in-text
// link should also appear in the References section.
function inlineRuns(segments, { size = 21, font = FONT, bold = false } = {}) {
  const runs = [];
  segments.forEach(seg => {
    if (typeof seg === "string") {
      // **text** inside a plain string renders bold (use it for UI labels)
      seg.split(/(\*\*[^*]+\*\*)/).filter(Boolean).forEach(part => {
        const isBold = part.startsWith("**") && part.endsWith("**");
        runs.push(new TextRun({ font, text: isBold ? part.slice(2, -2) : part, size, color: BLACK, bold: bold || isBold }));
      });
      return;
    }
    runs.push(new ExternalHyperlink({
      link: seg.url,
      children: [new TextRun({ font, text: seg.text, size, color: "0563C1", underline: {}, bold })],
    }));
  });
  return runs;
}

// Paragraph with inline citations, e.g.
// richBody(["Agents report every ", {text: "24 hours", url: "https://..."}, " by default."])
function richBody(segments, font = FONT) {
  return new Paragraph({ spacing: { after: 160 }, children: inlineRuns(segments, { font }) });
}

// ---- Click-by-click steps ----
// Each step is ONE physical action: click this, type that, select this
// option. Assume the reader knows nothing. Name the exact button, menu,
// field and page as it appears on screen, in bold. A step may be a string or
// an array of segments (so it can carry an in-text citation).
// Optional "expected" text prints under the step in gray: what the reader
// should see after the action.
function stepList(steps, font = FONT) {
  const out = [];
  steps.forEach((s, i) => {
    const segs = typeof s === "string" ? [s] : (Array.isArray(s) ? s : (s.segments || [s.text]));
    const expected = (s && !Array.isArray(s) && typeof s === "object") ? s.expected : null;
    out.push(new Paragraph({
      spacing: { after: expected ? 40 : 100 },
      indent: { left: 360, hanging: 360 },
      keepNext: !!expected,
      children: [
        new TextRun({ font, text: `${i + 1}.  `, bold: true, size: 21, color: BLACK }),
        ...inlineRuns(segs, { font }),
      ],
    }));
    if (expected) {
      out.push(new Paragraph({
        spacing: { after: 100 },
        indent: { left: 360 },
        children: [new TextRun({ font, text: `You should see: ${expected}`, italics: true, size: 19, color: GRAY })],
      }));
    }
  });
  return out;
}

// ---- Title block: dark card, logo, lime eyebrow label, bold white title,
// italic gray subtitle. Do NOT add a "Prepared for / Prepared by / date"
// line. These documents are meant to be reusable across customers and
// over time, not tied to one account or one point in time.
function titleBlock(assets, { eyebrow, title, subtitle }, font = FONT) {
  return new Table({
    width: { size: CONTENT_W, type: WidthType.DXA },
    columnWidths: [CONTENT_W],
    rows: [
      new TableRow({
        children: [
          new TableCell({
            width: { size: CONTENT_W, type: WidthType.DXA },
            shading: { type: ShadingType.CLEAR, fill: DARK, color: "auto" },
            margins: { top: 420, bottom: 420, left: 420, right: 420 },
            children: [
              new Paragraph({
                spacing: { after: 260 },
                children: [new ImageRun({ data: assets.logoWhite, transformation: { width: 118, height: 31 }, type: "png" })],
              }),
              new Paragraph({
                spacing: { after: 100 },
                children: [new TextRun({ font, text: eyebrow, bold: true, color: LIME, size: 19 })],
              }),
              new Paragraph({
                spacing: { after: 160 },
                children: [new TextRun({ font, text: title, bold: true, color: WHITE, size: 32 })],
              }),
              new Paragraph({
                children: [new TextRun({ font, text: subtitle, italics: true, color: "C8C8C8", size: 20 })],
              }),
            ],
          }),
        ],
      }),
    ],
  });
}

// ---- Header / footer ----
function pageHeader(labelText, font = FONT) {
  return new Header({
    children: [
      new Paragraph({
        alignment: AlignmentType.RIGHT,
        border: { bottom: { style: BorderStyle.SINGLE, size: 2, color: RULE, space: 4 } },
        children: [new TextRun({ font, text: labelText, color: GRAY, size: 15, bold: true })],
      }),
    ],
  });
}

function pageFooter(assets, font = FONT) {
  return new Footer({
    children: [
      new Table({
        width: { size: CONTENT_W, type: WidthType.DXA },
        columnWidths: [Math.round(CONTENT_W * 0.6), Math.round(CONTENT_W * 0.4)],
        borders: { top: noBorder(), bottom: noBorder(), left: noBorder(), right: noBorder(), insideHorizontal: noBorder(), insideVertical: noBorder() },
        rows: [
          new TableRow({
            children: [
              new TableCell({
                width: { size: Math.round(CONTENT_W * 0.6), type: WidthType.DXA },
                borders: { top: noBorder(), bottom: noBorder(), left: noBorder(), right: noBorder() },
                verticalAlign: VerticalAlign.CENTER,
                children: [new Paragraph({
                  children: [
                    new ImageRun({ data: assets.iconBlack, transformation: { width: 14, height: 14 }, type: "png" }),
                    new TextRun({ font, text: "  tenable", bold: true, color: BLACK, size: 16 }),
                  ],
                })],
              }),
              new TableCell({
                width: { size: Math.round(CONTENT_W * 0.4), type: WidthType.DXA },
                borders: { top: noBorder(), bottom: noBorder(), left: noBorder(), right: noBorder() },
                verticalAlign: VerticalAlign.CENTER,
                children: [new Paragraph({
                  alignment: AlignmentType.RIGHT,
                  children: [new TextRun({ font, children: ["Page ", PageNumber.CURRENT, " of ", PageNumber.TOTAL_PAGES], color: GRAY, size: 16 })],
                })],
              }),
            ],
          }),
        ],
      }),
    ],
  });
}

// ---- A disclaimer/footnote paragraph for a specific figure (e.g. a
// diagram reconstructed from a public source rather than an official one).
function figureDisclaimer(text, font = FONT) {
  return new Paragraph({
    spacing: { before: 220, after: 160 },
    border: { top: { style: BorderStyle.SINGLE, size: 4, color: RULE, space: 8 } },
    children: [new TextRun({ font, text, italics: true, color: GRAY, size: 16 })],
  });
}

module.exports = {
  DARK, PANEL, LIME, WHITE, BLACK, GRAY, LIGHTGRAY, RULE,
  FONT, PAGE_W, PAGE_H, MARGIN, CONTENT_W,
  loadBrandAssets, noBorder,
  sectionHeading, body, calloutBox,
  headerCell, bodyCell, comparisonTable,
  legendPanel, numbered, referenceItem, referencesSection,
  inlineRuns, richBody, stepList,
  titleBlock, pageHeader, pageFooter, figureDisclaimer,
};
