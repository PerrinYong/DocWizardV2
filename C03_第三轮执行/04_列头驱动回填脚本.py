from pathlib import Path
import json
from docx import Document


ROOT = Path(r"E:\1-Projects\DocWizardByAgent")
SRC = ROOT / "大单元教学设计模板.docx"
OUT = ROOT / "09_第三轮已填写_大单元教学设计.docx"
AUDIT = ROOT / "C03_第三轮执行" / "05_写入审计_列头驱动.json"


def unique_cols(table, row_idx):
    seen = set()
    cols = []
    for c in range(len(table.columns)):
        # Use XML signature to deduplicate merged alias cells.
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


def fill_table0(t, audit):
    ti = 0
    fill_single(t, 2, "UNIT 2 Stay Healthy（保持健康）", ti, audit)
    fill_single(t, 5, "How do we take care of ourselves?", ti, audit)
    fill_single(
        t,
        6,
        "本单元围绕健康与安全主题，整合病症识别、建议表达、反身代词、阅读语篇与项目任务，形成学用结合闭环。",
        ti,
        audit,
    )
    fill_single(
        t,
        7,
        "学生有话题经验，但在症状-原因-建议链条表达上不够完整，需通过支架化任务提升。",
        ti,
        audit,
    )
    fill_single(
        t,
        8,
        "支持条件：多媒体音频、图文语篇、角色扮演、小组合作与量规评价。",
        ti,
        audit,
    )
    fill_single(
        t,
        10,
        "对接课程标准核心素养：在真实健康情境中发展语言能力、思维品质与学习能力。",
        ti,
        audit,
    )
    fill_single(
        t,
        12,
        "学情特征：基础差异明显；建议分层任务与同伴互助并行，保障全员参与。",
        ti,
        audit,
    )
    fill_single(t, 14, "单元主题大观念：健康来自主动管理与安全行为。", ti, audit)
    fill_single(
        t, 15, "单元语言大观念：症状描述 + 建议表达 + 反身代词实现有效沟通。", ti, audit
    )

    # unit goals rows 18-22 use two semantic columns (0 and 4)
    goals = [
        "能识别并描述常见健康问题与身体状态。",
        "能在情境中提出建议并说明理由。",
        "能正确使用反身代词与建议表达。",
        "能读懂安全语篇并复述关键事件。",
        "能完成健康宣传册项目并展示反思。",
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
    eval_rows = {
        25: {
            "target": "识别病症",
            "criteria": "说出6种病症并配对正确",
            "method": "词汇配对+听辨",
            "subject": "教师+学生",
        },
        26: {
            "target": "提出建议",
            "criteria": "完成3轮建议对话",
            "method": "角色扮演",
            "subject": "教师+同伴",
        },
        27: {
            "target": "语法运用",
            "criteria": "反身代词应用正确率80%+",
            "method": "语法练习",
            "subject": "教师",
        },
        28: {
            "target": "阅读复述",
            "criteria": "复述因果链完整",
            "method": "阅读任务单",
            "subject": "教师+小组",
        },
        29: {
            "target": "项目产出",
            "criteria": "宣传册信息完整、建议可执行",
            "method": "项目展示+量规",
            "subject": "教师+同伴+自评",
        },
    }
    for r, payload in eval_rows.items():
        fill_semantic_row(t, r, eval_header, payload, audit, ti)

    fill_single(
        t,
        38,
        "项目作业：小组完成Health Brochure（成因/症状/应对/预防），展示后提交修订稿。",
        ti,
        audit,
    )
    fill_single(
        t, 41, "实施后关注：建议表达准确度、评价一致性、分层任务有效性。", ti, audit
    )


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
        # pick nearest process header mapping by row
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

    # Table 1
    fill_lesson_table(
        doc.tables[1],
        1,
        "Section A 1a-Pronunciation",
        "What: 病症词汇与问病情表达。 Why: 建立健康沟通起点。 How: 图片匹配+听力+对练。",
        {"unit_goal": 0, "align_goal": 5, "lesson_goal": 8},
        {
            "unit_goal": "识别病症词汇",
            "align_goal": "目标1、2",
            "lesson_goal": "能完成基础问病情对话",
        },
        {"dimension": 1, "criteria": 4, "method": 6, "subject": 7},
        {
            9: {
                "dimension": "目标1 词汇识别",
                "criteria": "6个病症匹配正确",
                "method": "配对任务",
                "subject": "教师",
            },
            10: {
                "dimension": "目标2 问答表达",
                "criteria": "2轮完整对话",
                "method": "同伴对练",
                "subject": "同伴",
            },
            11: {
                "dimension": "目标3 发音表现",
                "criteria": "关键词发音基本准确",
                "method": "跟读展示",
                "subject": "教师",
            },
        },
        [
            (13, {"objective": 0, "teacher": 2, "student": 5, "evaluation": 7}),
            (16, {"objective": 0, "teacher": 2, "student": 5, "evaluation": 7}),
            (19, {"objective": 0, "teacher": 2, "student": 5, "evaluation": 7}),
        ],
        {
            14: {
                "objective": "识别病症并说出症状",
                "teacher": "组织看图导入与词汇匹配",
                "student": "观察图片并完成匹配",
                "evaluation": "即时口头反馈",
            },
            17: {
                "objective": "听懂病症与原因",
                "teacher": "播放听力并引导表格提取",
                "student": "完成Name-Problem-Cause记录",
                "evaluation": "核对答案",
            },
            20: {
                "objective": "迁移问病情表达",
                "teacher": "示范并组织角色扮演",
                "student": "两人对话输出",
                "evaluation": "同伴互评",
            },
        },
        (22, "完成病症识别与基础问答表达。"),
        (24, "What's wrong? / I have ... / What happened?"),
        (26, "Basic: 词汇卡片。 Extended: 30秒对话录音。"),
        audit,
    )

    # Table 2
    fill_lesson_table(
        doc.tables[2],
        2,
        "Section A 2a-2e",
        "What: 建议表达学习。 Why: 提升健康问题解决沟通。 How: 听力提取+情景对话。",
        {"unit_goal": 0, "align_goal": 5, "lesson_goal": 7},
        {
            "unit_goal": "建议表达",
            "align_goal": "目标2、3",
            "lesson_goal": "能给出可行建议并回应",
        },
        {"dimension": 1, "criteria": 4, "method": 6, "subject": 9},
        {
            8: {
                "dimension": "目标1 理解建议",
                "criteria": "定位关键信息准确",
                "method": "听力任务",
                "subject": "教师",
            },
            9: {
                "dimension": "目标2 提出建议",
                "criteria": "至少2条恰当建议",
                "method": "口语任务",
                "subject": "同伴",
            },
            10: {
                "dimension": "目标3 综合输出",
                "criteria": "完成完整情景对话",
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
                "objective": "复习病症并导入建议句型",
                "teacher": "引导归纳should/could结构",
                "student": "完成句型替换",
                "evaluation": "提问检查",
            },
            16: {
                "objective": "提取校医建议",
                "teacher": "组织二次听力与关键信息定位",
                "student": "完成建议填空",
                "evaluation": "同桌互核",
            },
            19: {
                "objective": "实现建议类对话输出",
                "teacher": "设置情境并巡视支持",
                "student": "结对角色扮演",
                "evaluation": "量规打分",
            },
        },
        (21, "能够围绕健康问题给建议并回应。"),
        (22, "You should... / You could... / You shouldn't..."),
        (23, "Basic: 句型改写。 Extended: 校园健康咨询角脚本。"),
        audit,
    )

    # Table 3
    fill_lesson_table(
        doc.tables[3],
        3,
        "Unit 2 Grammar Focus",
        "What: 情态动词建议表达与反身代词。 Why: 提升准确表达。 How: 规则归纳+语境应用。",
        {"unit_goal": 0, "align_goal": 5, "lesson_goal": 6},
        {
            "unit_goal": "语法规则",
            "align_goal": "目标2、3",
            "lesson_goal": "能在情境中正确使用目标结构",
        },
        {"dimension": 1, "criteria": 3, "method": 5, "subject": 8},
        {
            8: {
                "dimension": "目标1 规则识别",
                "criteria": "能辨识并解释结构",
                "method": "语法发现",
                "subject": "教师",
            },
            9: {
                "dimension": "目标2 语境应用",
                "criteria": "填空与改错正确",
                "method": "练习单",
                "subject": "教师",
            },
            10: {
                "dimension": "目标3 迁移表达",
                "criteria": "对话运用准确",
                "method": "口语任务",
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
                "objective": "提炼语法规则",
                "teacher": "组织例句观察与归纳",
                "student": "总结规则并举例",
                "evaluation": "板演反馈",
            },
            16: {
                "objective": "巩固易错点",
                "teacher": "布置分层练习",
                "student": "完成练习并互改",
                "evaluation": "错因讲评",
            },
            19: {
                "objective": "语法迁移到真实语境",
                "teacher": "创设健康建议情景",
                "student": "完成小对话",
                "evaluation": "同伴评分",
            },
        },
        (21, "语法知识可服务真实健康沟通。"),
        (22, "Advice Modals + Reflexive Pronouns"),
        (23, "Basic: 语法巩固。 Extended: 我的健康建议短文。"),
        audit,
    )

    # Table 4
    fill_lesson_table(
        doc.tables[4],
        4,
        "Section B 1a-1d",
        "What: 事故叙事阅读与安全处置。 Why: 培养风险意识。 How: 排序+复述+讨论。",
        {"unit_goal": 0, "align_goal": 4, "lesson_goal": 6},
        {
            "unit_goal": "阅读理解",
            "align_goal": "目标3、4",
            "lesson_goal": "能复述并提出安全建议",
        },
        {"dimension": 1, "criteria": 3, "method": 5, "subject": 7},
        {
            8: {
                "dimension": "目标1 信息提取",
                "criteria": "事件排序正确",
                "method": "阅读任务",
                "subject": "教师",
            },
            9: {
                "dimension": "目标2 策略表达",
                "criteria": "给出2条安全建议",
                "method": "小组讨论",
                "subject": "同伴",
            },
            10: {
                "dimension": "目标3 复述输出",
                "criteria": "因果链表达完整",
                "method": "口头复述",
                "subject": "教师",
            },
        },
        [
            (12, {"objective": 0, "teacher": 1, "student": 4, "evaluation": 7}),
            (15, {"objective": 0, "teacher": 1, "student": 4, "evaluation": 7}),
            (18, {"objective": 0, "teacher": 1, "student": 4, "evaluation": 7}),
        ],
        {
            13: {
                "objective": "预测事故情境",
                "teacher": "看图提问导入",
                "student": "描述画面并猜测",
                "evaluation": "口头反馈",
            },
            16: {
                "objective": "提取起火原因与应对",
                "teacher": "组织精读定位证据句",
                "student": "完成信息表",
                "evaluation": "同伴核查",
            },
            19: {
                "objective": "迁移安全表达",
                "teacher": "组织复述与延展讨论",
                "student": "复述并提出防护建议",
                "evaluation": "量规评价",
            },
        },
        (21, "能够基于语篇提出可执行安全建议。"),
        (22, "How did it happen? / What should we do to stay safe?"),
        (23, "Basic: 复述提纲。 Extended: 家庭防火提示卡。"),
        audit,
    )

    # Table 5
    fill_lesson_table(
        doc.tables[5],
        5,
        "Section B 2a-2b",
        "What: 综合阅读与项目前写作准备。 Why: 支撑项目表达。 How: 信息整合+结构输出。",
        {"unit_goal": 0, "align_goal": 4, "lesson_goal": 7},
        {
            "unit_goal": "信息整合",
            "align_goal": "目标4、5",
            "lesson_goal": "形成项目文案初稿",
        },
        {"dimension": 1, "criteria": 3, "method": 5, "subject": 8},
        {
            8: {
                "dimension": "目标1 要点提取",
                "criteria": "关键信息完整",
                "method": "阅读任务单",
                "subject": "教师",
            },
            9: {
                "dimension": "目标2 结构组织",
                "criteria": "段落逻辑清晰",
                "method": "写作支架",
                "subject": "教师",
            },
            10: {
                "dimension": "目标3 迁移应用",
                "criteria": "输出项目草稿",
                "method": "小组共创",
                "subject": "小组",
            },
        },
        [
            (12, {"objective": 0, "teacher": 2, "student": 4, "evaluation": 8}),
            (15, {"objective": 0, "teacher": 2, "student": 4, "evaluation": 8}),
            (18, {"objective": 0, "teacher": 2, "student": 4, "evaluation": 8}),
        ],
        {
            13: {
                "objective": "明确输出任务",
                "teacher": "回顾语言点并示例结构",
                "student": "记录输出框架",
                "evaluation": "提问检测",
            },
            16: {
                "objective": "完成信息重组",
                "teacher": "指导问题-建议-预防重组",
                "student": "整理信息卡片",
                "evaluation": "过程观察",
            },
            19: {
                "objective": "形成项目草稿",
                "teacher": "组织小组汇报与反馈",
                "student": "展示并修订",
                "evaluation": "同伴互评",
            },
        },
        (21, "能围绕健康问题进行结构化书面表达。"),
        (22, "Problem - Cause - Advice - Prevention"),
        (23, "Basic: 段落改写。 Extended: 增补真实案例。"),
        audit,
    )

    # Table 6 project
    fill_lesson_table(
        doc.tables[6],
        6,
        "Unit 2 Project: Make a Health Brochure",
        "内容介绍：围绕一种健康问题进行研究、制作宣传册并进行展示答辩。",
        {"unit_goal": 0, "align_goal": 4, "lesson_goal": 6},
        {
            "unit_goal": "项目整合能力",
            "align_goal": "目标5",
            "lesson_goal": "完成宣传册与展示",
        },
        {"dimension": 1, "member1": 3, "member2": 4, "member3": 5, "member4": 7},
        {
            9: {
                "dimension": "信息准确性",
                "member1": "优",
                "member2": "良",
                "member3": "良",
                "member4": "优",
            },
            10: {
                "dimension": "表达质量",
                "member1": "良",
                "member2": "良",
                "member3": "优",
                "member4": "良",
            },
            11: {
                "dimension": "合作表现",
                "member1": "优",
                "member2": "良",
                "member3": "优",
                "member4": "良",
            },
            12: {
                "dimension": "反思改进",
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
                "objective": "准备与介绍",
                "teacher": "说明任务和评价标准",
                "student": "确定主题与分工",
                "evaluation": "任务单检查",
            },
            16: {
                "objective": "第一阶段",
                "teacher": "指导检索与筛选",
                "student": "完成资料整理",
                "evaluation": "阶段反馈",
            },
            17: {
                "objective": "第二阶段",
                "teacher": "组织演练与互评",
                "student": "修订宣传册内容",
                "evaluation": "互评记录",
            },
            18: {
                "objective": "第三阶段",
                "teacher": "组织展示答辩",
                "student": "完成展示与回应",
                "evaluation": "展示评分",
            },
        },
        (19, "完成从输入到输出的项目迁移。"),
        (20, "Problem-Cause-Symptom-Advice-Prevention"),
        (21, "Basic: 项目反思。 Extended: 1分钟讲解视频脚本。"),
        audit,
    )

    doc.save(str(OUT))
    AUDIT.write_text(json.dumps(audit, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"saved: {OUT}")
    print(f"saved: {AUDIT}")


if __name__ == "__main__":
    main()
