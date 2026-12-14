# Repository instructions for GitHub Copilot

## Clarify requirements

- For requests with ambiguous scope, output structure, headers, or calculation
  rules, first summarize the understood goal and proposed steps, then ask focused
  clarifying questions before editing.
- Confirm important business rules, such as what counts as a resighting, which
  records belong in a denominator, and how dates or age codes are interpreted.
- For clear, small requests, avoid unnecessary questions or checkpoints.

## Spreadsheet safety and headers

- Treat workbooks in `input/` as read-only source data. Never modify or overwrite
  an input workbook; write generated workbooks to `output/`.
- Use lowercase `snake_case` for new or changed spreadsheet column headers:
  use underscores between words and avoid spaces, punctuation, parentheses, or
  brackets so the columns are convenient to use in R.
- Preserve existing workbook data and unrelated tabs unless the request requires
  a change.

## Documentation and metadata

- Update the relevant README or `Instructions.txt` when behavior, workbook
  tabs, headers, or calculations change.
- For spreadsheet outputs, document each generated tab and column header.
  Explain how calculated values are derived, including source fields, filters,
  grouping and date rules, denominators, and how missing or zero-denominator
  cases are represented.
- Keep `README_individuals_table.md` aligned with changes to
  `build_individuals_table.py`, including the `Summary` calculations.
