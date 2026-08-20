# Industrial Earnings Research

A reusable Codex skill for collecting industrial-company earnings evidence, building an auditable workbook, comparing common peer segments, producing publication-quality figures, and performing a final web-backed fact check.

The repository packages the workflow used for the Parker-Hannifin FY2024–FY2026 research project. The Parker workbook and chart builders are included as worked examples; issuer documents and third-party reports are not redistributed.

## Install

```bash
git clone https://github.com/Guj2023/industrial-earnings-research.git ~/.codex/skills/industrial-earnings-research
```

Restart Codex after installation if the skill does not appear immediately.

## Use

Invoke the skill directly:

```text
Use $industrial-earnings-research to collect the latest earnings materials for an industrial company, compare its common segments with peers, build an analytical workbook and figures, and fact-check the final article.
```

The skill can also be selected automatically for industrial earnings dossiers, peer comparisons, and publication QA.

## Included resources

- `SKILL.md`: routing, evidence rules, and completion standard.
- `references/`: detailed workflow, source schema, metric definitions, and publication checklist.
- `scripts/extract_html_text.py`: local HTML-to-text extraction.
- `scripts/parker_example_build_workbook.mjs`: complete worked-example workbook builder.
- `scripts/parker_example_build_charts.mjs`: six worked-example figures.
- `scripts/inspect_workbook.mjs`: workbook range inspection.
- `scripts/validate_workbook.mjs`: formula-error scan and optional sheet rendering.
- `scripts/validate_markdown_article.mjs`: local-link and publication-marker checks.

The spreadsheet scripts expect a Codex runtime that provides `@oai/artifact-tool`; the chart example expects `sharp`. The HTML and Markdown validators use standard Python or Node.js libraries.

## Scope

This skill supports operating and financial-report analysis. It does not make an investment recommendation or replace full filing, accounting, legal, or valuation diligence.

## License

MIT.
