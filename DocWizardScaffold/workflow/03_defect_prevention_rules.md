# Defect Prevention Rules

## Rule D-001: Goal/Text-Type Semantic Split
- Scenario: unit table has `单元教学目标` and adjacent `语篇` (or similar) column.
- Requirement:
  - goal column stores objective statements only;
  - text-type column stores text/lesson type pointer only.
- Auto-fail if violated.

## Rule D-002: Slash Decision Must Be Evidence-Based
- For labels like `1a-2c/2d`, final selection must cite image evidence.
- Store evidence file and rationale in run artifacts.

## Rule D-003: Exclusion Rules Are Hard Constraints
- If `Project`/`Reading Plus` is excluded in task config, no period mapping may include them.

## Rule D-004: Layered Homework Mandatory
- Every period table must include both `Basic` and `Extended` items.

## Rule D-005: Reflection Blank Policy
- If configured, reflection content rows must remain empty after filling.
