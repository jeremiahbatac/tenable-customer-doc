---
name: tenable-customer-doc
description: "Use when building or updating a customer- or prospect-facing Word (.docx) document in Tenable branding: deployment guides, integration guides, option briefs, technical one-pagers, and step-by-step technical how-to guides. Every factual claim gets an in-text clickable citation to a source that was actually checked, plus a References section. Procedures are written as exhaustive click-by-click steps for a reader who knows nothing. No creation date, so the document stays reusable."
---

## Tenable customer-facing document workflow

This skill builds any Word document that will leave the building and land in a customer's or prospect's inbox: option briefs, integration guides, technical one-pagers, architecture explainers, and step-by-step technical guides. It gives you three things: the visual template (dark title block, lime accents, gray callouts, dark-header tables, branded footer), a component library (`scripts/docx_helpers.js`) so you do not rebuild tables, legends and title blocks each time, and a set of rules that keep the document safe to hand to a customer.

### When this applies

Use it when the deliverable is a Word document (not a deck, not a spreadsheet) that:
- will be read by a customer or prospect, and/or
- should be reusable across accounts instead of written for one named customer, and/or
- is a how-to or operator guide where the reader follows along on screen.

### Document structure (default shape)

1. **Title block**: dark card, Tenable logo (white version), a lime eyebrow label naming the product or area, a bold white title, an italic gray one-sentence subtitle. No "Prepared for / Prepared by / Date" line. That line ties the document to one account and one moment.
2. **Overview**: a short paragraph framing the question the document answers.
3. **Status or caveat callout** (optional): light-gray box with a lime left bar, for support-status caveats or unconfirmed claims that should not be buried in body text.
4. **Options table** (optional): dark header row, ruled cells, `cantSplit` rows so a row never tears across a page.
5. **Architecture section** (optional): context paragraph, centered diagram image, a rebuilt legend panel, and a diagram-specific disclaimer if the diagram was reconstructed from a public source.
6. **Procedure** (for how-to guides): prerequisites, then numbered click-by-click steps. See the step rules below.
7. **Recommendation** and **Next Steps** (as they apply).
8. **References**: every URL used, as live hyperlinks.
9. **Disclaimer**: general and undated.
10. **Contact**: name and email.

Drop sections that do not apply, but keep the ones you use in this order.

### In-text clickable citations (required)

- Every factual claim, version number, default value, limit, port, path or support statement carries a clickable link at the point where it is made, not only in the References section at the end. Use `H.richBody([...])` and pass `{ text, url }` segments for the linked words.
- Link text names the source or the claim (for example "Tenable Nessus Agent documentation"), never "click here" and never a bare long URL in the middle of a sentence.
- Every URL used in-text also appears in References. Every References entry is cited in-text at least once.
- Only cite URLs you actually fetched during this task, or that the user supplied. Never write a plausible-looking URL from memory. If a claim cannot be backed by a source you opened, say it is unverified or leave it out.
- Prefer primary sources: vendor documentation, release notes, advisories, standards bodies. Skip forums and aggregators unless nothing else exists, and say so when you use one.
- Paraphrase sources. Do not paste long passages from a source into the document.

### Click-by-click steps (required for how-to and operator guides)

Assume the reader knows nothing. Use `H.stepList([...])`.
- One physical action per step: one click, one typed value, one selected option. Do not combine "open X, go to Y and click Z" into a single step.
- Name every control exactly as it appears on screen, in bold with `**Label**` (button, menu item, tab, field, checkbox, page title).
- Say where the control is when it is not obvious ("in the left menu", "top right corner", "in the dialog that opens").
- Give exact values to type or paste, in their own step, including file paths and commands.
- Add an `expected` result after any step where the reader could get lost: what the screen should show next.
- Put prerequisites (accounts, roles, versions, ports, downloads) before step 1.
- End with a short Troubleshooting list for the two or three most likely failures, each with a cited source if one exists.
- Link the vendor page that backs a step right inside the step, using a `{ text, url }` segment.

### Hard rules

- **No creation date** anywhere in the disclaimer or body framing ("as of <date>", "as of this writing"). Publication dates of cited sources are fine. The goal is that the same document can be sent again months later without looking stale.
- **No customer name** unless the user wants a fill-in template. Write generically.
- **No em dashes or en dashes.** Scan for them before delivering (see verify loop).
- **Font**: Arial, matching the Tenable customer guide templates this layout was matched to. If you have a newer reference PDF, check it with `pdffonts` and update `FONT` in `docx_helpers.js`.
- Do not claim certifications, compliance status or product availability (FedRAMP, IL5, SOC 2 and similar) without checking Tenable's official documentation first.

### Component library

`scripts/docx_helpers.js` exports: brand constants, `sectionHeading`, `body`, `richBody`, `calloutBox`, `comparisonTable`, `legendPanel`, `numbered`, `stepList`, `referenceItem`, `referencesSection`, `titleBlock`, `pageHeader`, `pageFooter`, `figureDisclaimer`. `scripts/build_template.js` is a filled-in skeleton showing how they compose. Copy both and the `assets/` folder into a working directory, then fill in the placeholders.

```js
const H = require("./docx_helpers");
const assets = H.loadBrandAssets();
```

Requires `npm install docx`.

If a document needs a component the library lacks, extend your working copy of `docx_helpers.js` rather than hand-styling one-off elements.

### Legend panel trap

When a diagram has its own legend, rebuild it with `H.legendPanel(items, assets)` as a horizontal row of icon and label pairs. Render every icon, including plain lines, as a small PNG image. Cell borders drift out of line with the label text. The panel uses `cantSplit` on both rows so it moves to the next page as one unit.

### Build and verify loop

1. Write or adapt the build script and run it with `node`. Confirm it writes a `.docx`.
2. Convert to PDF and look at the pages. Reading the source does not catch overflow, bad page breaks or misaligned icons:
   ```
   soffice --headless --convert-to pdf your-file.docx
   pdftoppm -jpeg -r 150 your-file.pdf page
   ```
   Open each `page-N.jpg` and check page boundaries and images.
3. Click-check: confirm every in-text link and every References link is a live hyperlink in the docx, and that every URL was one you actually opened.
4. Dash scan, must print `0`:
   ```
   pandoc -t plain your-file.docx -o extracted.txt
   python3 -c "t=open('extracted.txt',encoding='utf-8').read(); print(sum(c in chr(8212)+chr(8211) for c in t))"
   ```
5. Deliver the file. When revising, rebuild from the same script instead of hand-editing the `.docx`.

### Network use

The skill itself makes no network calls. While researching, Claude uses its normal web search and fetch tools to open the public sources it cites.
