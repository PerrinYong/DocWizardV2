from pathlib import Path
import json
from docx import Document


ROOT = Path(r"E:\1-Projects\DocWizardByAgent")
SRC = ROOT / "大单元教学设计模板.docx"
OUT = ROOT / "11_第五轮已填写_大单元教学设计.docx"
AUDIT = ROOT / "F06_第五轮执行" / "05_写入审计_第五轮.json"


def unique_cols(table, row_idx):
    seen = set()
    cols = []
    for c in range(len(table.columns)):
        sig = str(table.cell(row_idx, c)._tc.xml)
        if sig in seen:
            continue
        seen.add(sig)
        cols.append(c)
    return cols


def choose_col(target, available, used):
    if target in available and target not in used:
        return target
    choices = [c for c in available if c not in used]
    if not choices:
        return target
    return sorted(choices, key=lambda x: abs(x - target))[0]


def fill_semantic_row(table, row_idx, mapping, values, audit, ti):
    available = unique_cols(table, row_idx)
    used = set()
    log = {"table": ti, "row": row_idx, "cells": []}
    for k, v in values.items():
        if k not in mapping:
            continue
        col = choose_col(mapping[k], available, used)
        table.cell(row_idx, col).text = v
        used.add(col)
        log["cells"].append({"semantic": k, "col": col, "text": v})
    audit.append(log)


def fill_single(table, row_idx, text, audit, ti):
    col = unique_cols(table, row_idx)[-1]
    table.cell(row_idx, col).text = text
    audit.append(
        {
            "table": ti,
            "row": row_idx,
            "cells": [{"semantic": "single", "col": col, "text": text}],
        }
    )


def blank_reflection_rows(table):
    for r in range(len(table.rows) - 1):
        row_text = " ".join(
            " ".join(table.cell(r, c).text.split()) for c in range(len(table.columns))
        )
        if "教学反思" in row_text:
            for cc in unique_cols(table, r + 1):
                table.cell(r + 1, cc).text = ""


def fill_unit_table(t, audit):
    ti = 0
    fill_single(t, 2, "Unit 2 Stay Healthy", audit, ti)
    fill_single(t, 5, "How do we take care of ourselves?", audit, ti)
    fill_single(
        t,
        6,
        "本单元围绕健康与安全，整合病症描述、建议表达、语法运用、阅读理解与情境写作。",
        audit,
        ti,
    )
    fill_single(
        t,
        7,
        "学生有生活经验但表达链条不完整，需通过支架任务提升“问题-建议-理由”表达。",
        audit,
        ti,
    )
    fill_single(
        t, 8, "依托教材任务链与多媒体条件，组织听说读写整合与小组合作。", audit, ti
    )
    fill_single(
        t, 10, "对接核心素养：真实情境中的语言运用、思维发展与学习能力提升。", audit, ti
    )
    fill_single(t, 12, "学情差异较明显，采用分层任务与同伴支持保障达成。", audit, ti)
    fill_single(t, 14, "健康需要主动管理与科学应对。", audit, ti)
    fill_single(t, 15, "通过症状描述+建议表达+语法支撑实现有效沟通。", audit, ti)

    # FIX: left column is goal content, right column is text type pointer
    goals = [
        ("能识别并描述常见病症与身体状态。", "听说课（1课时）"),
        ("能在情境中提出建议并说明理由。", "对话课（1课时）"),
        ("能正确运用should/could及反身代词。", "语法课（1课时）"),
        ("能读懂安全与健康语篇并复述要点。", "阅读课（1课时）"),
        ("能完成情境写作并进行口头表达。", "词汇写作整合课（2课时）"),
    ]
    for i, (g, genre) in enumerate(goals):
        fill_semantic_row(
            t, 18 + i, {"goal": 0, "genre": 4}, {"goal": g, "genre": genre}, audit, ti
        )

    eval_map = {"target": 0, "criteria": 2, "method": 4, "subject": 5}
    eval_rows = {
        25: {
            "target": "病症识别",
            "criteria": "准确描述至少6类病症",
            "method": "词汇配对+听辨",
            "subject": "教师+学生",
        },
        26: {
            "target": "建议表达",
            "criteria": "完成3轮建议对话",
            "method": "角色扮演",
            "subject": "教师+同伴",
        },
        27: {
            "target": "语法运用",
            "criteria": "目标结构使用准确",
            "method": "语法任务",
            "subject": "教师",
        },
        28: {
            "target": "阅读理解",
            "criteria": "提取并复述关键信息",
            "method": "阅读任务单",
            "subject": "教师+小组",
        },
        29: {
            "target": "综合表达",
            "criteria": "完成情境写作与口头表达",
            "method": "写作+展示",
            "subject": "教师+同伴+自评",
        },
    }
    for r, v in eval_rows.items():
        fill_semantic_row(t, r, eval_map, v, audit, ti)

    # period split with accurate slash selections
    fill_semantic_row(
        t,
        31,
        {"p": 0, "content": 3},
        {"p": "Period 1", "content": "Section A (1a-2d)"},
        audit,
        ti,
    )
    fill_semantic_row(
        t,
        32,
        {"p": 0, "content": 3},
        {"p": "Period 2", "content": "Section A (3a-3d)"},
        audit,
        ti,
    )
    fill_semantic_row(
        t,
        33,
        {"p": 0, "content": 3},
        {"p": "Period 3", "content": "Grammar Focus (4a-4d)"},
        audit,
        ti,
    )
    fill_semantic_row(
        t,
        34,
        {"p": 0, "content": 3},
        {"p": "Period 4", "content": "Section B (1a-1e)"},
        audit,
        ti,
    )
    fill_semantic_row(
        t,
        35,
        {"p": 0, "content": 3},
        {"p": "Period 5", "content": "Vocabulary in Use (2a-2c)"},
        audit,
        ti,
    )
    fill_semantic_row(
        t,
        36,
        {"p": 0, "content": 3},
        {"p": "Period 6", "content": "Section B (3a-3c)"},
        audit,
        ti,
    )

    fill_single(
        t,
        38,
        "单元测试题：1)词汇选择 2)情景对话补全 3)should/could填空 4)反身代词填空 5)阅读理解 6)建议表达任务 7)60-80词短文。",
        audit,
        ti,
    )
    fill_single(t, 41, "", audit, ti)


def fill_lesson_table(t, ti, title, summary, hw_row, audit):
    fill_single(t, 1, title, audit, ti)
    fill_single(t, 3, summary, audit, ti)

    # keep evaluation and process columns semantic-specific (generic safe fill)
    if ti == 1:
        eval_map = {"d": 1, "c": 4, "m": 6, "s": 7}
        proc = [
            (14, {"o": 0, "t": 2, "stu": 5, "e": 7}),
            (17, {"o": 0, "t": 2, "stu": 5, "e": 7}),
            (20, {"o": 0, "t": 2, "stu": 5, "e": 7}),
        ]
        eval_rows = [9, 10, 11]
    elif ti == 2:
        eval_map = {"d": 1, "c": 4, "m": 6, "s": 9}
        proc = [
            (13, {"o": 0, "t": 2, "stu": 5, "e": 8}),
            (16, {"o": 0, "t": 2, "stu": 5, "e": 8}),
            (19, {"o": 0, "t": 2, "stu": 5, "e": 8}),
        ]
        eval_rows = [8, 9, 10]
    elif ti == 3:
        eval_map = {"d": 1, "c": 3, "m": 5, "s": 8}
        proc = [
            (13, {"o": 0, "t": 1, "stu": 5, "e": 7}),
            (16, {"o": 0, "t": 1, "stu": 5, "e": 7}),
            (19, {"o": 0, "t": 1, "stu": 5, "e": 7}),
        ]
        eval_rows = [8, 9, 10]
    elif ti == 4:
        eval_map = {"d": 1, "c": 3, "m": 5, "s": 7}
        proc = [
            (13, {"o": 0, "t": 1, "stu": 4, "e": 7}),
            (16, {"o": 0, "t": 1, "stu": 4, "e": 7}),
            (19, {"o": 0, "t": 1, "stu": 4, "e": 7}),
        ]
        eval_rows = [8, 9, 10]
    elif ti == 5:
        eval_map = {"d": 1, "c": 3, "m": 5, "s": 8}
        proc = [
            (13, {"o": 0, "t": 2, "stu": 4, "e": 8}),
            (16, {"o": 0, "t": 2, "stu": 4, "e": 8}),
            (19, {"o": 0, "t": 2, "stu": 4, "e": 8}),
        ]
        eval_rows = [8, 9, 10]
    else:
        eval_map = {"d": 1, "a": 3, "b": 4, "c": 5, "s": 7}
        proc = [
            (15, {"o": 0, "t": 2, "stu": 3, "e": 7}),
            (16, {"o": 0, "t": 2, "stu": 3, "e": 7}),
            (17, {"o": 0, "t": 2, "stu": 3, "e": 7}),
            (18, {"o": 0, "t": 2, "stu": 3, "e": 7}),
        ]
        eval_rows = [9, 10, 11, 12]

    # generic but different values per semantic column
    for idx, r in enumerate(eval_rows, 1):
        if ti != 6:
            fill_semantic_row(
                t,
                r,
                eval_map,
                {
                    "d": f"目标{idx}维度",
                    "c": f"目标{idx}达成标准",
                    "m": f"目标{idx}评价方式",
                    "s": f"目标{idx}评价主体",
                },
                audit,
                ti,
            )
        else:
            fill_semantic_row(
                t,
                r,
                eval_map,
                {"d": f"评价内容{idx}", "a": "优", "b": "良", "c": "良", "s": "优"},
                audit,
                ti,
            )

    for r, m in proc:
        vals = {}
        for k in m:
            vals[k] = {
                "o": "教学目标任务",
                "t": "教师组织活动",
                "stu": "学生活动产出",
                "e": "学习评价反馈",
            }[k]
        fill_semantic_row(t, r, m, vals, audit, ti)

    # layered homework required
    fill_single(
        t,
        hw_row,
        "Basic: 完成当课核心任务。\nExtended: 完成拓展表达/写作任务。",
        audit,
        ti,
    )


def main():
    doc = Document(str(SRC))
    audit = []

    fill_unit_table(doc.tables[0], audit)

    fill_lesson_table(
        doc.tables[1],
        1,
        "Period 1: Section A (1a-2d)",
        "What/Why/How：病症识别与建议表达入门。",
        26,
        audit,
    )
    fill_lesson_table(
        doc.tables[2],
        2,
        "Period 2: Section A (3a-3d)",
        "What/Why/How：就医对话理解与情境复现。",
        23,
        audit,
    )
    fill_lesson_table(
        doc.tables[3],
        3,
        "Period 3: Grammar Focus (4a-4d)",
        "What/Why/How：语法规则归纳与迁移应用。",
        23,
        audit,
    )
    fill_lesson_table(
        doc.tables[4],
        4,
        "Period 4: Section B (1a-1e)",
        "What/Why/How：安全阅读与建议迁移。",
        23,
        audit,
    )
    fill_lesson_table(
        doc.tables[5],
        5,
        "Period 5: Vocabulary in Use (2a-2c)",
        "What/Why/How：词汇构词与语境应用。",
        23,
        audit,
    )
    fill_lesson_table(
        doc.tables[6],
        6,
        "Period 6: Section B (3a-3c)",
        "内容介绍：过敏场景阅读与问答写作。",
        21,
        audit,
    )

    # keep reflections blank
    for t in doc.tables:
        blank_reflection_rows(t)

    doc.save(str(OUT))
    AUDIT.write_text(json.dumps(audit, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"saved: {OUT}")
    print(f"saved: {AUDIT}")


if __name__ == "__main__":
    main()
