# Semantic Cell Fill Prompt Template

Fill document cells by semantic headers, not by row broadcast.

## Input
- Semantic map: {{table_semantic_map}}
- Field candidates: {{field_candidates}}
- Period plan: {{period_plan}}
- Exclusions: {{exclude_sections}}

## Requirements
1. Fill each row by semantic columns (e.g. dimension/criteria/method/subject).
2. Never copy one value to all columns of a row.
3. Respect period split exactly.
4. Keep reflection rows blank when required.
5. Add layered homework (`Basic` and `Extended`) for each period.

## Output
- Write plan as structured JSON before writing:
  - `table_index`
  - `row`
  - `semantic_key`
  - `value`
