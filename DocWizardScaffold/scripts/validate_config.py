import json
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]
CFG = ROOT / "config"


def load(name):
    return json.loads((CFG / name).read_text(encoding="utf-8"))


def assert_keys(obj, keys, label, errors):
    for k in keys:
        if k not in obj:
            errors.append(f"{label} missing key: {k}")


def main():
    errors = []

    task = load("01_task.template.json")
    plan = load("02_period_plan.template.json")
    sem = load("03_semantic_map.template.json")
    gates = load("04_quality_gates.template.json")
    cost = load("05_cost_policy.template.json")

    assert_keys(
        task,
        ["project_name", "run_id", "input", "output", "constraints"],
        "task",
        errors,
    )
    assert_keys(plan, ["period_count", "periods"], "period_plan", errors)
    assert_keys(gates, ["fail_closed", "gates", "acceptance"], "quality_gates", errors)
    assert_keys(
        cost,
        ["routing", "retry_policy", "cache", "human_review"],
        "cost_policy",
        errors,
    )

    if plan.get("period_count") != len(plan.get("periods", [])):
        errors.append("period_count does not match periods length")

    if not sem.get("word_table_mappings"):
        errors.append("semantic_map has no word_table_mappings")

    critical = [
        g
        for g in gates.get("gates", [])
        if g.get("severity") == "critical" and g.get("enabled")
    ]
    if len(critical) == 0:
        errors.append("quality_gates requires at least one enabled critical gate")

    if errors:
        print("CONFIG VALIDATION: FAILED")
        for e in errors:
            print("-", e)
        raise SystemExit(1)

    print("CONFIG VALIDATION: OK")


if __name__ == "__main__":
    main()
