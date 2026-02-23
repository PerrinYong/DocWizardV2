# Evidence Extraction Prompt Template

You are extracting evidence from mixed references (text/images/PDF).

## Input Context
- Task ID: {{run_id}}
- Domain: {{domain}}
- Template: {{template_file}}
- Constraints: {{constraints_summary}}

## Output Format (JSONL)
Each line must include:
`field`, `value`, `confidence`, `source_file`, `source_location`, `evidence_quote`

## Rules
1. Do not infer without evidence.
2. Keep one field-value per line.
3. Preserve source traceability.
4. Mark uncertain extraction with confidence < 0.78.
