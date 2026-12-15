/**
 * Template for a Tenable customer/prospect-facing Word document.
 *
 * Copy this file into your working directory (next to a local copy of
 * docx_helpers.js and the assets/ folder), fill in the placeholders, and
 * run `node build_template.js`. Delete sections that don't apply (not every
 * document needs an architecture diagram + legend, for instance): the
 * section order below (Overview -> Options -> Architecture -> Recommendation
 * -> Next Steps -> References -> Disclaimer -> Contact) is the default
 * shape, not a rigid requirement.
 *
 * Before running: npm install docx
 */
const fs = require("fs");
const { Document, Packer, Paragraph, AlignmentType, ImageRun } = require("docx");
const H = require("./docx_helpers");

const assets = H.loadBrandAssets();

// ---------------------------------------------------------------------
// 1. TITLE BLOCK: no "Prepared for / Prepared by / date" line. These
//    documents should read as reusable, not tied to one account or date.
// ---------------------------------------------------------------------
const titleBlock = H.titleBlock(assets, {
  eyebrow: "TENABLE <PRODUCT NAME>",                    // e.g. "TENABLE PATCH MANAGEMENT"
  title: "<Document Title>",                            // e.g. "Air-Gapped Environments: Deployment Options and Considerations"
  subtitle: "<One-sentence framing of what this document covers.>",
});

// ---------------------------------------------------------------------
// 2. OPTIONS / COMPARISON TABLE (optional, delete if not applicable)
// ---------------------------------------------------------------------
const optionsTable = H.comparisonTable(
  ["Option", "How It Works", "Best For", "Considerations"],
  [0.20, 0.30, 0.22, 0.28],
  [
    { cells: ["<Option name>", "<how it works>", "<best for>", "<considerations>"] },
    // ...more rows
  ]
);

// ---------------------------------------------------------------------
// 3. ARCHITECTURE DIAGRAM + LEGEND (optional, delete if no diagram)
//    diagramImg should be a PNG screenshot of the diagram element only
//    (e.g. rendered via Playwright from an HTML/SVG source at high DPI).
//    Keep the legend items identical to the diagram's own legend so the
//    two read as one connected piece, not two different styling systems.
// ---------------------------------------------------------------------
// const diagramImg = fs.readFileSync("assets/diagram_only.png");
// const DIAGRAM_W = 672, DIAGRAM_H = 412; // px @96dpi, match the source image's aspect ratio
// const legend = H.legendPanel([
//   { kind: "line-solid", label: "Network connection" },
//   { kind: "line-dashed", label: "Manual transfer / no network" },
//   { kind: "hex-white", label: "Process step" },
//   { kind: "hex-lime", label: "Key step / hero element" },
//   { kind: "border-dashed", label: "Isolated zone" },
// ], assets);

// ---------------------------------------------------------------------
// 4. REFERENCES: the actual public URLs used while researching this
//    document's claims. Never fabricate a citation and never omit this
//    section for a document that makes factual claims.
// ---------------------------------------------------------------------
const REFERENCES = [
  ["<Source title>", "https://example.com/source-1"],
  // ...
];

// ---------------------------------------------------------------------
// 5. ASSEMBLE
// ---------------------------------------------------------------------
const doc = new Document({
  styles: {
    default: {
      document: { run: { font: H.FONT } },
      heading1: { run: { font: H.FONT } },
      heading2: { run: { font: H.FONT } },
      hyperlink: { run: { font: H.FONT } },
    },
  },
  sections: [
    {
      properties: {
        page: {
          size: { width: H.PAGE_W, height: H.PAGE_H }, // US Letter; docx defaults to A4, override explicitly
          margin: { top: H.MARGIN, bottom: H.MARGIN, left: H.MARGIN, right: H.MARGIN },
        },
      },
      headers: { default: H.pageHeader("TENABLE / CUSTOMER GUIDE") },
      footers: { default: H.pageFooter(assets) },
      children: [
        titleBlock,
        new Paragraph({ spacing: { after: 100 }, children: [] }),

        H.sectionHeading("Overview"),
        // richBody takes plain strings and { text, url } segments. The
        // { text, url } segments become clickable in-text citations. Every
        // URL used here must also appear in REFERENCES below.
        H.richBody([
          "<Overview sentence with a claim, ",
          { text: "<linked source name>", url: "https://example.com/source-1" },
          ", followed by more text.>",
        ]),

        // Step-by-step section. One physical action per step. Name each
        // button, menu and field exactly as it appears on screen.
        // H.sectionHeading("Procedure"),
        // ...H.stepList([
        //   "In your browser, go to <exact URL> and sign in.",
        //   "In the left menu, click **Settings**.",
        //   { segments: ["Click ", { text: "Sensors", url: "https://example.com/source-1" }, "."], expected: "the Sensors page with a list of linked scanners" },
        // ]),

        // H.calloutBox("<LABEL>", "<callout text, e.g. a support-status caveat>"),

        H.sectionHeading("Options"),
        optionsTable,

        // H.sectionHeading("Architecture: <Name>"),
        // H.body("<Diagram intro paragraph.>"),
        // new Paragraph({
        //   alignment: AlignmentType.CENTER,
        //   spacing: { before: 120, after: 160 },
        //   children: [new ImageRun({ data: diagramImg, transformation: { width: DIAGRAM_W, height: DIAGRAM_H }, type: "png" })],
        // }),
        // legend,
        // H.figureDisclaimer("Disclaimer: <sourcing/unofficial-nature caveat for the diagram specifically.>"),

        H.sectionHeading("Recommendation"),
        H.body("<Recommendation paragraph.>"),

        H.sectionHeading("Next Steps"),
        ...H.numbered([
          "<Step 1>",
          "<Step 2>",
          "<Step 3>",
        ]),

        H.sectionHeading("References"),
        ...H.referencesSection(REFERENCES),

        H.sectionHeading("Disclaimer"),
        // General document-level disclaimer. Do NOT include a creation
        // date or "as of <date>" / "as of this writing" phrasing. The
        // point is for this document to stay usable without looking stale.
        H.body("This document is provided for informational purposes only and reflects publicly available information and Tenable product documentation. It does not constitute a commitment, promise, or guarantee of current or future product functionality, and Tenable's roadmap, third-party integrations, and product capabilities are subject to change without notice. Confirm current capabilities with your Tenable account team or Tenable product management before making deployment, purchasing, or compliance decisions based on this document."),

        H.sectionHeading("Contact"),
        H.body("<Name>  |  <email>"),
      ],
    },
  ],
});

Packer.toBuffer(doc).then(buf => {
  fs.writeFileSync("output.docx", buf);
  console.log("written output.docx");
});
