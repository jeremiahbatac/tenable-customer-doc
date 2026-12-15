# tenable-customer-doc

A Claude skill that builds Tenable-branded Word (.docx) documents for customers and prospects: option briefs, integration guides, technical one-pagers, and step-by-step technical how-to guides.

## What it does

- Applies a Tenable-style layout: dark title block with logo, lime accents, light-gray callout boxes, dark-header tables, branded footer with page numbers.
- Puts a clickable in-text citation at every factual claim, and lists every source in a References section. Only sources that were actually opened are cited.
- Writes procedures as exhaustive click-by-click steps for a reader who knows nothing: one action per step, exact on-screen labels in bold, expected results after tricky steps.
- Keeps documents reusable: no creation date, no customer name, no "Prepared for" line, no em or en dashes.

## Prerequisites

- Node.js 18 or newer
- The `docx` npm package: `npm install docx`
- For the optional visual check: LibreOffice (`soffice`), `pdftoppm` (poppler) and `pandoc`

## Install

Claude Code:
1. Copy this folder to `~/.claude/skills/tenable-customer-doc/`
2. Run `npm install docx` inside that folder.

Claude Desktop and Cowork:
1. Zip this folder so the `tenable-customer-doc` folder is the top level of the zip.
2. Open Customize, then Skills, click **+**, then **Upload a skill**, and choose the zip.

## Use

Claude Code: run `/tenable-customer-doc` and describe the document.

Claude Desktop and Cowork: name the skill in your request, for example "Use tenable-customer-doc to build a step-by-step guide for installing a Nessus Agent on Windows, with in-text citations."

## Output

A `.docx` file built from `scripts/build_template.js`, plus the rendered PDF pages used for the visual check.

## Files

- `SKILL.md`: the instructions Claude follows.
- `scripts/docx_helpers.js`: component library (title block, callouts, tables, legend, citations, click-by-click steps, references, header and footer).
- `scripts/build_template.js`: a filled-in skeleton that shows how the pieces compose.
- `assets/`: the Tenable logo and small icon images used by the title block, footer and legend. They are Tenable brand assets, included only so the layout renders. Use them for Tenable-authored documents.

## Known limitations

- Brand rules are matched to existing Tenable customer guide templates and may drift if the brand changes. Check the output against the current template.
- Citations are only as good as the pages Claude could open. Review the References before you send a document outside Tenable.
- The skill does not verify product certification or compliance claims for you. Confirm them in Tenable's official documentation.

## Network use

The skill's scripts make no network calls. While researching, Claude uses its normal web search and fetch tools to open the public sources it cites.

## License

MIT, see `LICENSE`.
