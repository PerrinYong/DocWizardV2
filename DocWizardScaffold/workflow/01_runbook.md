# Runbook

## Phase 1: Prepare
1. Fill `config/01_task.template.json`.
2. Fill `config/02_period_plan.template.json`.
3. Fill `config/03_semantic_map.template.json`.
4. Set quality and cost policies.

## Phase 2: Validate Config
Run:

```bash
python scripts/validate_config.py
```

If validation fails, do not continue.

## Phase 3: Execute Pipeline
1. Parse template structure.
2. Extract evidence from references.
3. Normalize fields with confidence.
4. Build semantic fill plan.
5. Fill cells.
6. Run quality gates.

## Phase 4: Deliverables
Required artifacts per run:
- filled output file
- write audit json
- validation report
- requirement coverage report
- iteration log update

## Phase 5: Optimization Loop
1. Collect failure cases.
2. Classify root causes.
3. Update semantic map and gate thresholds.
4. Re-run on benchmark samples.
