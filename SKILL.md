---
name: industrial-earnings-research
description: Research, compare, visualize, and publication-check industrial-company earnings using official disclosures, peer common-segment evidence, industry research, and an auditable financial workbook. Use for earnings dossiers, multi-year operating analysis, competitor comparisons, or source-backed explanatory articles; do not infer valuation or investment recommendations unless explicitly requested.
---

# Industrial Earnings Research

Build a traceable operating analysis whose claims can be followed from article to chart, workbook, metric row, and source.

## Core workflow

1. Define the company, fiscal periods, deliverables, and publication cutoff date.
2. Collect official releases, presentations, filings, and call materials before using secondary sources. Record missing expected documents explicitly.
3. Normalize facts into a source inventory and metric-level dataset. Keep annual, quarterly, reported, adjusted, actual, and forward-looking values distinct.
4. Analyze demand, organic growth, segments, margin conversion, cash generation, guidance accuracy, and management adjustments.
5. Compare peers only at the narrowest common segment, nearly aligned period, and consistent high-level metric. Drop a comparison when those conditions are not met.
6. Use reputable independent research to pressure-test management’s assumptions, separating industry evidence from company disclosure.
7. Build figures that answer one analytical question each. State period, unit, basis, and source; visually inspect every rendered figure.
8. Write an answer-first article with caveats beside the affected claim, not hidden in an appendix.
9. Recheck every material number against local evidence and current official web sources immediately before publication.
10. Validate links, workbook formulas, chart labels, source coverage, and date-sensitive limitations.

For the detailed sequence and stopping conditions, read [references/workflow.md](references/workflow.md).

## Evidence rules

- Prefer issuer filings and investor-relations releases for company facts.
- Never substitute reported growth for organic growth without labeling the change.
- Do not invent price/volume, geography, or margin decompositions that were not disclosed.
- Treat earnings-call transcripts as management commentary; corroborate important numbers with official materials when possible.
- Treat non-GAAP measures as company-defined and retain the reconciliation boundary.
- Keep missing values as `N/A` with a reason. Do not silently reconstruct a company-defined metric.
- Date-check filing availability and other time-sensitive claims on the web.
- Describe peer results as context unless definitions and product mixes are genuinely comparable.

Read [references/source-and-metric-schema.md](references/source-and-metric-schema.md) when designing the source inventory or workbook. Read [references/publication-checklist.md](references/publication-checklist.md) before the final fact check.

## Included scripts

- `scripts/extract_html_text.py`: converts saved HTML releases or transcripts into clean local text.
- `scripts/parker_example_build_workbook.mjs`: complete Parker-Hannifin worked example using `@oai/artifact-tool`; accepts an optional output directory.
- `scripts/parker_example_build_charts.mjs`: generates the six worked-example SVG/PNG figures; accepts an optional output directory.
- `scripts/inspect_workbook.mjs`: inspects selected workbook sheets as values and formulas.
- `scripts/validate_workbook.mjs`: scans an `.xlsx` for formula errors and optionally renders every sheet for visual QA.
- `scripts/validate_markdown_article.mjs`: checks Markdown parsing basics, local links, image count, and unfinished markers.

The Parker scripts are reference implementations, not generic company data. Adapt their source rows and chart series rather than presenting the included values as current for another company.

## Completion standard

A deliverable is ready only when every headline claim is source-backed; fiscal periods and accounting bases are explicit; peer comparisons are appropriately scoped; visual QA is complete; formula/link validation passes; and unresolved filing, definition, or evidence gaps are disclosed.
