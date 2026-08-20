# Source and metric schema

## Source inventory

Recommended fields:

- `source_id`
- `company`
- `document_title`
- `document_type`
- `fiscal_period`
- `publication_date`
- `source_url`
- `local_path`
- `page_or_section`
- `status`
- `notes`

Use stable short identifiers such as `PH26_ER` or `ETN_2Q26`. For HTML, cite sections rather than inventing page numbers.

## Metric dataset

Recommended fields:

- `company`
- `fiscal_period`
- `period_end`
- `grain`
- `segment`
- `metric`
- `value`
- `unit`
- `basis`
- `source_id`
- `page_or_section`
- `fact_or_opinion`
- `notes`

Useful `grain` values include `Full Year`, `Quarter`, `Rolling 12 Months`, and `Forward Full Year`. Useful `basis` values include `Reported (GAAP)`, `Adjusted (non-GAAP)`, `Organic`, and `Management outlook`.

## Core calculations

- `free cash flow = operating cash flow - capital expenditure`
- `free-cash-flow margin = free cash flow / sales`
- `margin change in basis points = (current margin - prior margin) × 100`
- `reported-growth bridge check = organic + acquisitions + currency + divestitures + other disclosed effects`

Do not reconstruct company-defined conversion measures unless the denominator is explicitly disclosed and the article labels the reconstruction.

## Guidance records

Store low, midpoint, and high separately. If management discloses only an approximate midpoint, keep low and high as `N/A` and classify the actual as above, below, or at midpoint. Keep initial, revised, and final guidance separate; never use absence of interim releases to imply guidance was never revised.

## Peer comparison record

For every plotted peer observation retain company, segment, period start/end, metric definition, value, unit, accounting basis, and official source. Add a plain-language comparability note covering segment scope, period alignment, and definition differences.
