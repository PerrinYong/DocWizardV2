from pathlib import Path
import json
from docx import Document


ROOT = Path(r"E:\1-Projects\DocWizardByAgent")
SRC = ROOT / "大单元教学设计模板.docx"
OUT = ROOT / "10_第四轮已填写_大单元教学设计.docx"
AUDIT = ROOT / "D04_第四轮执行" / "07_写入审计_第四轮.json"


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
    candidates = [c for c in available if c not in used]
    if not candidates:
        return target
    return sorted(candidates, key=lambda x: abs(x - target))[0]


def fill_semantic_row(table, row_idx, header_map, data_map, audit, table_idx):
    available = unique_cols(table, row_idx)
    used = set()
    row_log = {"table": table_idx, "row": row_idx, "cells": []}

    for key, text in data_map.items():
        if key not in header_map:
            continue
        col = choose_col(header_map[key], available, used)
        table.cell(row_idx, col).text = text
        used.add(col)
        row_log["cells"].append({"semantic": key, "col": col, "text": text})

    audit.append(row_log)


def fill_single(table, row_idx, text, table_idx, audit):
    col = unique_cols(table, row_idx)[-1]
    table.cell(row_idx, col).text = text
    audit.append(
        {
            "table": table_idx,
            "row": row_idx,
            "cells": [{"semantic": "single", "col": col, "text": text}],
        }
    )


def blank_reflection_rows(table):
    for r in range(len(table.rows)):
        for c in unique_cols(table, r):
            txt = " ".join(table.cell(r, c).text.split())
            if "教学反思" in txt:
                # keep header label, clear following blank row if exists
                if r + 1 < len(table.rows):
                    for cc in unique_cols(table, r + 1):
                        table.cell(r + 1, cc).text = ""


def fill_table0(t, audit):
    ti = 0
    fill_single(t, 2, "Unit 2 Stay Healthy", ti, audit)
    fill_single(t, 5, "How do we take care of ourselves?", ti, audit)
    fill_single(
        t,
        6,
        "本单元围绕健康与安全主题，聚焦病症表达、建议表达、反身代词、安全阅读与情境写作，强调语言学习与健康素养融合。",
        ti,
        audit,
    )
    fill_single(
        t,
        7,
        "学生熟悉健康话题但表达链条（症状-原因-建议）不完整，需通过分层任务和场景对话提升准确与连贯。",
        ti,
        audit,
    )
    fill_single(
        t,
        8,
        "课堂具备音视频与任务单支持，可开展听说读写整合活动、小组协作及展示互评。",
        ti,
        audit,
    )
    fill_single(
        t,
        10,
        "对接英语核心素养：在真实健康情境中提升语言能力、思维品质与学习能力。",
        ti,
        audit,
    )
    fill_single(
        t,
        12,
        "学情特征：能力差异明显；建议采用分层作业、同伴互助和过程性评价保障达成。",
        ti,
        audit,
    )
    fill_single(t, 14, "单元主题大观念：健康需要主动管理与科学应对。", ti, audit)
    fill_single(
        t, 15, "单元语言大观念：用症状描述+建议表达+语法支撑实现有效沟通。", ti, audit
    )

    goals = [
        "能识别并描述常见病症与身体状态。",
        "能在情境中提出建议并说明理由。",
        "能正确运用should/could及反身代词。",
        "能读懂安全与健康语篇并复述要点。",
        "能完成情境写作并进行口头表达。",
    ]
    for i, g in enumerate(goals):
        fill_semantic_row(
            t,
            18 + i,
            {"goal": 0, "text": 4},
            {"goal": f"目标{i + 1}", "text": g},
            audit,
            ti,
        )

    eval_header = {"target": 0, "criteria": 2, "method": 4, "subject": 5}
    rows = {
        25: {
            "target": "病症识别",
            "criteria": "能准确描述至少6类病症",
            "method": "词汇配对+听辨",
            "subject": "教师+学生",
        },
        26: {
            "target": "建议表达",
            "criteria": "完成3轮健康建议对话",
            "method": "角色扮演",
            "subject": "教师+同伴",
        },
        27: {
            "target": "语法运用",
            "criteria": "should/could与反身代词使用准确",
            "method": "语法任务",
            "subject": "教师",
        },
        28: {
            "target": "阅读理解",
            "criteria": "能提取并复述关键信息",
            "method": "阅读任务单",
            "subject": "教师+小组",
        },
        29: {
            "target": "综合表达",
            "criteria": "完成情境写作并表达清晰",
            "method": "写作+展示",
            "subject": "教师+同伴+自评",
        },
    }
    for r, payload in rows.items():
        fill_semantic_row(t, r, eval_header, payload, audit, ti)

    # fixed period split required by user
    fill_semantic_row(
        t,
        31,
        {"p": 0, "content": 3},
        {"p": "Period 1", "content": "Section A (1a-2c/2d)"},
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
        {"p": "Period 3", "content": "Grammar Focus (4a-4c/4d)"},
        audit,
        ti,
    )
    fill_semantic_row(
        t,
        34,
        {"p": 0, "content": 3},
        {"p": "Period 4", "content": "Section B (1a-1d/1e)"},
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

    # unit assignment with test paper requirement
    fill_single(
        t,
        38,
        "单元项目作业：完成健康主题任务单（可选展示）。单元测试题："
        "1) 词汇选择；2) 情景对话补全；3) should/could语法填空；4) 反身代词填空；"
        "5) 阅读理解（A Cooking Accident）；6) 建议表达任务；7) 60-80词健康短文。",
        ti,
        audit,
    )

    fill_single(t, 41, "", ti, audit)


def fill_lesson_table(
    t,
    ti,
    title,
    whatwhyhow,
    goal_header,
    goals,
    eval_header,
    eval_rows,
    proc_header_rows,
    proc_rows,
    summary,
    board,
    hw,
    audit,
):
    fill_single(t, 1, title, ti, audit)
    fill_single(t, 3, whatwhyhow, ti, audit)
    fill_semantic_row(t, 6, goal_header, goals, audit, ti)

    for r, payload in eval_rows.items():
        fill_semantic_row(t, r, eval_header, payload, audit, ti)

    for r, payload in proc_rows.items():
        header = None
        for hr, hm in proc_header_rows:
            if hr < r:
                header = hm
        if header is None:
            header = proc_header_rows[0][1]
        fill_semantic_row(t, r, header, payload, audit, ti)

    fill_single(t, summary[0], summary[1], ti, audit)
    fill_single(t, board[0], board[1], ti, audit)
    fill_single(t, hw[0], hw[1], ti, audit)


def main():
    doc = Document(str(SRC))
    audit = []

    fill_table0(doc.tables[0], audit)

    # Period 1
    fill_lesson_table(
        doc.tables[1],
        1,
        "Period 1: Section A (1a-2c/2d)",
        "What: 病症词汇与建议表达入门。 Why: 建立健康沟通基础。 How: 词汇匹配+听力提取+结对对话。",
        {"unit_goal": 0, "align_goal": 5, "lesson_goal": 8},
        {
            "unit_goal": "目标1、2",
            "align_goal": "病症识别与建议表达",
            "lesson_goal": "能在对话中描述问题并提出建议",
        },
        {"dimension": 1, "criteria": 4, "method": 6, "subject": 7},
        {
            9: {
                "dimension": "目标1 病症识别",
                "criteria": "6类病症匹配正确",
                "method": "配对任务",
                "subject": "教师",
            },
            10: {
                "dimension": "目标2 听力提取",
                "criteria": "提取问题与原因准确",
                "method": "听力填表",
                "subject": "教师+同伴",
            },
            11: {
                "dimension": "目标3 建议表达",
                "criteria": "完成2轮建议对话",
                "method": "结对对练",
                "subject": "同伴",
            },
        },
        [
            (13, {"objective": 0, "teacher": 2, "student": 5, "evaluation": 7}),
            (16, {"objective": 0, "teacher": 2, "student": 5, "evaluation": 7}),
            (19, {"objective": 0, "teacher": 2, "student": 5, "evaluation": 7}),
        ],
        {
            14: {
                "objective": "识别病症",
                "teacher": "组织图片导入与词汇匹配",
                "student": "完成匹配并口头描述",
                "evaluation": "即时纠错",
            },
            17: {
                "objective": "提取建议信息",
                "teacher": "播放听力并引导填表",
                "student": "记录健康问题与建议",
                "evaluation": "同伴核对",
            },
            20: {
                "objective": "输出建议对话",
                "teacher": "提供句型支架并巡视",
                "student": "角色扮演并展示",
                "evaluation": "量规评价",
            },
        },
        (22, "完成病症识别、建议理解与基础对话输出。"),
        (24, "What's wrong? / I have... / You should..."),
        (26, "Basic: 完成词汇与听力任务单。\nExtended: 写3组健康建议对话并录音。"),
        audit,
    )

    # Period 2
    fill_lesson_table(
        doc.tables[2],
        2,
        "Period 2: Section A (3a-3d)",
        "What: 就医对话语篇。 Why: 强化问诊与建议沟通。 How: 阅读提取+听说复现+情境创编。",
        {"unit_goal": 0, "align_goal": 5, "lesson_goal": 7},
        {
            "unit_goal": "目标2、4",
            "align_goal": "问诊语篇理解",
            "lesson_goal": "能完成医患情境对话",
        },
        {"dimension": 1, "criteria": 4, "method": 6, "subject": 9},
        {
            8: {
                "dimension": "目标1 信息提取",
                "criteria": "症状与建议记录完整",
                "method": "阅读任务",
                "subject": "教师",
            },
            9: {
                "dimension": "目标2 对话复现",
                "criteria": "句型使用准确",
                "method": "角色扮演",
                "subject": "同伴",
            },
            10: {
                "dimension": "目标3 创编表达",
                "criteria": "能迁移到新情境",
                "method": "小组展示",
                "subject": "教师+小组",
            },
        },
        [
            (12, {"objective": 0, "teacher": 2, "student": 5, "evaluation": 8}),
            (15, {"objective": 0, "teacher": 2, "student": 5, "evaluation": 8}),
            (18, {"objective": 0, "teacher": 2, "student": 5, "evaluation": 8}),
        ],
        {
            13: {
                "objective": "理解就医语篇",
                "teacher": "引导定位症状与诊断信息",
                "student": "完成信息表",
                "evaluation": "提问反馈",
            },
            16: {
                "objective": "复现对话结构",
                "teacher": "示范问诊语言框架",
                "student": "分角色复现",
                "evaluation": "同伴互评",
            },
            19: {
                "objective": "迁移输出",
                "teacher": "提供新病例情境",
                "student": "创编医患对话",
                "evaluation": "课堂展示",
            },
        },
        (21, "能够在就医情境中进行较完整交流。"),
        (22, "How are you feeling? / What should I do?"),
        (23, "Basic: 完成3b信息表与对话填空。\nExtended: 自拟病例并写医患对话。"),
        audit,
    )

    # Period 3
    fill_lesson_table(
        doc.tables[3],
        3,
        "Period 3: Grammar Focus (4a-4c/4d)",
        "What: should/could与反身代词。 Why: 提高表达准确度。 How: 规则归纳+分层练习+游戏应用。",
        {"unit_goal": 0, "align_goal": 5, "lesson_goal": 6},
        {
            "unit_goal": "目标3",
            "align_goal": "语法规则掌握",
            "lesson_goal": "能在语境中正确使用目标结构",
        },
        {"dimension": 1, "criteria": 3, "method": 5, "subject": 8},
        {
            8: {
                "dimension": "目标1 规则识别",
                "criteria": "能解释结构与功能",
                "method": "语法发现",
                "subject": "教师",
            },
            9: {
                "dimension": "目标2 句子应用",
                "criteria": "填空与改错正确",
                "method": "练习单",
                "subject": "教师",
            },
            10: {
                "dimension": "目标3 口头迁移",
                "criteria": "口语任务使用准确",
                "method": "情境对话",
                "subject": "同伴",
            },
        },
        [
            (12, {"objective": 0, "teacher": 1, "student": 5, "evaluation": 7}),
            (15, {"objective": 0, "teacher": 1, "student": 5, "evaluation": 7}),
            (18, {"objective": 0, "teacher": 1, "student": 5, "evaluation": 7}),
        ],
        {
            13: {
                "objective": "归纳语法规则",
                "teacher": "组织例句观察与总结",
                "student": "记录规则并举例",
                "evaluation": "板演检查",
            },
            16: {
                "objective": "完成分层练习",
                "teacher": "投放A/B层题目",
                "student": "独立完成并互改",
                "evaluation": "错因讲评",
            },
            19: {
                "objective": "语法迁移表达",
                "teacher": "设置病症情境",
                "student": "完成建议类对话",
                "evaluation": "同伴评分",
            },
        },
        (21, "语法知识可支撑真实健康表达。"),
        (22, "should/could + reflexive pronouns"),
        (23, "Basic: 4a-4c巩固题。\nExtended: 完成4d创意表演并写反思句。"),
        audit,
    )

    # Period 4
    fill_lesson_table(
        doc.tables[4],
        4,
        "Period 4: Section B (1a-1d/1e)",
        "What: A Cooking Accident阅读。 Why: 培养安全意识。 How: 排序复述+讨论迁移。",
        {"unit_goal": 0, "align_goal": 4, "lesson_goal": 6},
        {
            "unit_goal": "目标4",
            "align_goal": "安全阅读理解",
            "lesson_goal": "能复述并提出安全建议",
        },
        {"dimension": 1, "criteria": 3, "method": 5, "subject": 7},
        {
            8: {
                "dimension": "目标1 信息提取",
                "criteria": "事件顺序正确",
                "method": "阅读排序",
                "subject": "教师",
            },
            9: {
                "dimension": "目标2 复述表达",
                "criteria": "因果链清晰",
                "method": "口头复述",
                "subject": "同伴",
            },
            10: {
                "dimension": "目标3 安全迁移",
                "criteria": "提出2条可执行建议",
                "method": "讨论汇报",
                "subject": "教师+小组",
            },
        },
        [
            (12, {"objective": 0, "teacher": 1, "student": 4, "evaluation": 7}),
            (15, {"objective": 0, "teacher": 1, "student": 4, "evaluation": 7}),
            (18, {"objective": 0, "teacher": 1, "student": 4, "evaluation": 7}),
        ],
        {
            13: {
                "objective": "理解事故场景",
                "teacher": "引导看图与预测",
                "student": "描述并猜测",
                "evaluation": "口头反馈",
            },
            16: {
                "objective": "提取关键信息",
                "teacher": "组织精读与证据定位",
                "student": "完成排序与摘要",
                "evaluation": "同伴核查",
            },
            19: {
                "objective": "形成安全建议",
                "teacher": "组织1e讨论",
                "student": "提出家庭安全建议",
                "evaluation": "量规评价",
            },
        },
        (21, "能从事故语篇迁移到家庭安全建议。"),
        (22, "What should we do to stay safe?"),
        (23, "Basic: 完成1c/1d。\nExtended: 完成1e讨论记录并写安全倡议。"),
        audit,
    )

    # Period 5
    fill_lesson_table(
        doc.tables[5],
        5,
        "Period 5: Vocabulary in Use (2a-2c)",
        "What: 词缀与健康语境词汇。 Why: 提升词汇迁移与表达精度。 How: 构词训练+语篇填空。",
        {"unit_goal": 0, "align_goal": 4, "lesson_goal": 7},
        {
            "unit_goal": "目标1、3",
            "align_goal": "词汇与语法融合",
            "lesson_goal": "能在语境中准确使用词汇",
        },
        {"dimension": 1, "criteria": 3, "method": 5, "subject": 8},
        {
            8: {
                "dimension": "目标1 构词理解",
                "criteria": "词缀归类正确",
                "method": "2a表格任务",
                "subject": "教师",
            },
            9: {
                "dimension": "目标2 句子运用",
                "criteria": "2b选词准确",
                "method": "句子填空",
                "subject": "教师",
            },
            10: {
                "dimension": "目标3 语篇迁移",
                "criteria": "2c语篇连贯",
                "method": "语篇填空",
                "subject": "教师+同伴",
            },
        },
        [
            (12, {"objective": 0, "teacher": 2, "student": 4, "evaluation": 8}),
            (15, {"objective": 0, "teacher": 2, "student": 4, "evaluation": 8}),
            (18, {"objective": 0, "teacher": 2, "student": 4, "evaluation": 8}),
        ],
        {
            13: {
                "objective": "掌握词缀规律",
                "teacher": "讲解-ache/-less/-self",
                "student": "完成分类并举例",
                "evaluation": "课堂抽查",
            },
            16: {
                "objective": "句子层应用",
                "teacher": "组织2b纠错讲评",
                "student": "完成并互改",
                "evaluation": "正确率统计",
            },
            19: {
                "objective": "语篇层应用",
                "teacher": "引导2c情境理解",
                "student": "完成语篇填空并复述",
                "evaluation": "口头复述",
            },
        },
        (21, "词汇与语法在语篇中实现融合应用。"),
        (22, "suffixes + context use"),
        (23, "Basic: 完成2a-2c。\nExtended: 自拟5句健康语境句并同伴互改。"),
        audit,
    )

    # Period 6 (repurpose last table; project/reading plus excluded)
    fill_lesson_table(
        doc.tables[6],
        6,
        "Period 6: Section B (3a-3c)",
        "内容介绍：聚焦食物过敏场景阅读与医患问答写作，完成信息提取、对话构建与表达迁移。",
        {"unit_goal": 0, "align_goal": 4, "lesson_goal": 6},
        {
            "unit_goal": "目标2、4、5",
            "align_goal": "阅读+写作迁移",
            "lesson_goal": "能完成3b笔记并写3c对话",
        },
        {"dimension": 1, "member1": 3, "member2": 4, "member3": 5, "member4": 7},
        {
            9: {
                "dimension": "信息提取",
                "member1": "优",
                "member2": "良",
                "member3": "良",
                "member4": "优",
            },
            10: {
                "dimension": "问答构建",
                "member1": "良",
                "member2": "优",
                "member3": "良",
                "member4": "良",
            },
            11: {
                "dimension": "语言准确",
                "member1": "优",
                "member2": "良",
                "member3": "优",
                "member4": "良",
            },
            12: {
                "dimension": "迁移表达",
                "member1": "良",
                "member2": "优",
                "member3": "良",
                "member4": "优",
            },
        },
        [
            (14, {"objective": 0, "teacher": 2, "student": 3, "evaluation": 7}),
            (14, {"objective": 0, "teacher": 2, "student": 3, "evaluation": 7}),
            (14, {"objective": 0, "teacher": 2, "student": 3, "evaluation": 7}),
        ],
        {
            15: {
                "objective": "导入过敏情境",
                "teacher": "引导3a阅读预测",
                "student": "快速阅读获取主旨",
                "evaluation": "任务单检查",
            },
            16: {
                "objective": "完成3b笔记",
                "teacher": "指导提取问答要点",
                "student": "整理医生提问与患者回应",
                "evaluation": "阶段反馈",
            },
            17: {
                "objective": "完成3c写作",
                "teacher": "提供对话框架与反馈",
                "student": "写医患对话并同伴互改",
                "evaluation": "互评记录",
            },
            18: {
                "objective": "展示与总结",
                "teacher": "组织展示与讲评",
                "student": "口头展示并修订",
                "evaluation": "展示评分",
            },
        },
        (19, "完成Section B(3a-3c)阅读到写作的迁移闭环。"),
        (20, "allergy - symptom - advice - follow-up"),
        (21, "Basic: 完成3b与3c初稿。\nExtended: 优化对话并补充1段健康建议。"),
        audit,
    )

    # reflection rows should be blank where present
    for t in doc.tables:
        blank_reflection_rows(t)

    doc.save(str(OUT))
    AUDIT.write_text(json.dumps(audit, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"saved: {OUT}")
    print(f"saved: {AUDIT}")


if __name__ == "__main__":
    main()
