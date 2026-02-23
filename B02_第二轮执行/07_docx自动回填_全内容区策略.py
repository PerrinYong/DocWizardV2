from pathlib import Path
import json
from docx import Document


ROOT = Path(r"E:\1-Projects\DocWizardByAgent")
SRC = ROOT / "大单元教学设计模板.docx"
OUT = ROOT / "08_第二轮已填写_大单元教学设计.docx"
AUDIT = ROOT / "B02_第二轮执行" / "08_写入审计.json"


def unique_cells_in_row(table, row_idx):
    seen = set()
    unique = []
    for c in range(len(table.columns)):
        cell = table.cell(row_idx, c)
        tcid = id(cell._tc)
        if tcid in seen:
            continue
        seen.add(tcid)
        unique.append((c, cell))
    return unique


def fill_row_content_area(table, row_idx, text, audit):
    unique = unique_cells_in_row(table, row_idx)
    writable_cols = [c for c, cell in unique if cell.text.strip() == ""]
    # fallback: if no blank area is found, use the last unique column
    if not writable_cols:
        writable_cols = [unique[-1][0]]

    for c in writable_cols:
        table.cell(row_idx, c).text = text

    audit.append(
        {
            "row": row_idx,
            "written_cols": writable_cols,
            "written_col_count": len(writable_cols),
            "text_preview": text[:80],
        }
    )


def fill_unit_table(t, audit):
    mapping = {
        2: "UNIT 2 Stay Healthy（保持健康）",
        5: "How do we take care of ourselves?",
        6: "本单元围绕健康与安全主题，整合病症识别、建议表达、反身代词、阅读与项目学习，形成学用结合闭环。",
        7: "学生有生活经验但表达链条不完整，需通过情境问答、角色扮演与支架任务提升表达质量。",
        8: "依托教材任务链和多媒体条件，组织听说读写整合活动与小组协作学习。",
        10: "对接核心素养导向，在真实健康情境中发展语言能力、思维品质、文化意识和学习能力。",
        12: "班级内部水平差异明显，采用分层任务与同伴支持，提高全体参与与达成率。",
        14: "健康来自主动管理：科学认知、及时应对与长期习惯共同作用。",
        15: "语言大观念：症状描述 + 建议表达（should/could/shouldn't）+ 反身代词实现有效沟通。",
        18: "1) 能识别并描述常见病症与身体状态。",
        19: "2) 能在情境中提出建议并说明理由。",
        20: "3) 能正确使用反身代词进行表达。",
        21: "4) 能读懂健康安全语篇并复述关键事件。",
        22: "5) 能完成健康宣传册项目并进行展示反思。",
        25: "目标1：病症识别；标准：说出6种病症及症状；方式：听说任务单；主体：教师+学生",
        26: "目标2：建议表达；标准：完成3轮建议对话；方式：角色扮演；主体：教师+同伴",
        27: "目标3：语法运用；标准：反身代词使用正确率80%以上；方式：课堂练习；主体：教师",
        28: "目标4：阅读复述；标准：完成排序并复述因果链；方式：阅读任务；主体：教师+小组",
        29: "目标5：项目产出；标准：内容完整、建议可执行；方式：展示+量规；主体：教师+同伴+自评",
        38: "项目作业：小组完成 Health Brochure，呈现成因、症状、风险、应对与预防；展示后提交修订版。",
        41: "实施后复盘建议：关注建议表达准确度、评价一致性、分层任务有效性并迭代优化。",
    }
    for r, txt in mapping.items():
        fill_row_content_area(t, r, txt, audit)


def fill_lesson_table(t, title, rows, audit):
    fill_row_content_area(t, 1, title, audit)
    for r, txt in rows.items():
        fill_row_content_area(t, r, txt, audit)


def main():
    doc = Document(str(SRC))
    all_audit = {}

    # Table 0: unit
    a0 = []
    fill_unit_table(doc.tables[0], a0)
    all_audit["table_0"] = a0

    # Table 1
    a1 = []
    fill_lesson_table(
        doc.tables[1],
        "Section A 1a-Pronunciation",
        {
            3: "What: 病症词汇与问病情句型。 Why: 建立健康话题表达起点。 How: 图片匹配+听力+对话练习。",
            6: "目标对接：识别病症词汇；完成基础问答；形成健康沟通意识。",
            9: "评价任务1：词汇识别；标准：匹配正确；方式：配对活动；主体：教师。",
            10: "评价任务2：问答表达；标准：2轮完整；方式：同伴对练；主体：同伴。",
            11: "评价任务3：发音表现；标准：关键词发音准确；方式：跟读展示；主体：教师。",
            14: "环节一（导入）：看图猜病症，激活经验。",
            17: "环节二（建构）：听力获取‘症状-原因’信息，句型操练。",
            20: "环节三（产出）：角色扮演医生-患者对话。",
            22: "本课总结：完成病症识别与问病情基础表达。",
            24: "板书：What's wrong? / I have ... / What happened?",
            26: "Basic: 病症词汇卡片。 Extended: 30秒问病情对话录音。",
        },
        a1,
    )
    all_audit["table_1"] = a1

    # Table 2
    a2 = []
    fill_lesson_table(
        doc.tables[2],
        "Section A 2a-2e",
        {
            3: "What: 建议表达学习。 Why: 提升健康问题沟通能力。 How: 听力提取+情景对话。",
            6: "目标对接：理解建议表达；运用建议句型；完成听说输出。",
            8: "评价任务1：识别建议信息；标准：听力抓取准确；方式：听力任务；主体：教师。",
            9: "评价任务2：提出建议；标准：2条可行建议；方式：口语任务；主体：同伴。",
            10: "评价任务3：综合输出；标准：情景对话完整；方式：展示；主体：教师+小组。",
            13: "环节一：复习病症词汇并导入建议结构。",
            16: "环节二：完成校医建议信息提取。",
            19: "环节三：两人对话迁移应用。",
            21: "本课总结：能围绕健康问题提出建议并回应。",
            22: "板书：You should... / You could... / You shouldn't...",
            23: "Basic: 建议句型改写。 Extended: 校园健康咨询角脚本。",
        },
        a2,
    )
    all_audit["table_2"] = a2

    # Table 3
    a3 = []
    fill_lesson_table(
        doc.tables[3],
        "Unit 2 Grammar Focus",
        {
            3: "What: 情态动词建议表达与反身代词。 Why: 提升表达准确性。 How: 观察-归纳-应用。",
            6: "目标对接：掌握规则；完成练习；迁移到健康建议表达。",
            8: "评价任务1：规则识别；标准：能解释结构；方式：语法发现；主体：教师。",
            9: "评价任务2：语境应用；标准：填空与改错完成；方式：练习单；主体：教师。",
            10: "评价任务3：迁移表达；标准：对话中正确使用；方式：口头任务；主体：同伴。",
            13: "环节一：语料观察并归纳规则。",
            16: "环节二：分层练习处理易错点。",
            19: "环节三：在健康情境中迁移应用。",
            21: "本课总结：语法知识可服务真实沟通。",
            22: "板书：Advice Modals + Reflexive Pronouns",
            23: "Basic: 语法巩固。 Extended: 我的健康建议短文。",
        },
        a3,
    )
    all_audit["table_3"] = a3

    # Table 4
    a4 = []
    fill_lesson_table(
        doc.tables[4],
        "Section B 1a-1d",
        {
            3: "What: 事故叙事阅读与安全处置。 Why: 培养风险意识。 How: 阅读排序+复述+讨论。",
            6: "目标对接：提取事件信息；表达安全建议；复述因果链。",
            8: "评价任务1：信息提取；标准：事件排序正确；方式：阅读任务；主体：教师。",
            9: "评价任务2：策略表达；标准：2条安全建议；方式：小组讨论；主体：同伴。",
            10: "评价任务3：复述能力；标准：因果链完整；方式：口头复述；主体：教师。",
            13: "环节一：看图预测事故。",
            16: "环节二：精读文本定位起火原因与应对步骤。",
            19: "环节三：复述并讨论家庭防火要点。",
            21: "本课总结：理解事故叙事并能提出安全建议。",
            22: "板书：How did it happen? / What should we do to stay safe?",
            23: "Basic: 复述提纲。 Extended: 家庭防火提示卡。",
        },
        a4,
    )
    all_audit["table_4"] = a4

    # Table 5
    a5 = []
    fill_lesson_table(
        doc.tables[5],
        "Section B 2a-2b",
        {
            3: "What: 综合阅读与表达准备。 Why: 服务项目输出。 How: 信息整合+结构化表达。",
            6: "目标对接：整合信息；组织表达；迁移到项目文案。",
            8: "评价任务1：信息整合；标准：要点完整；方式：阅读任务单；主体：教师。",
            9: "评价任务2：表达组织；标准：结构清晰；方式：写作支架；主体：教师。",
            10: "评价任务3：迁移应用；标准：形成项目草稿；方式：小组共创；主体：小组。",
            13: "环节一：回顾语言点并明确输出目标。",
            16: "环节二：提取并重组问题-建议-预防信息。",
            19: "环节三：形成项目文案初稿并汇报。",
            21: "本课总结：可围绕健康主题进行结构化表达。",
            22: "板书：Problem - Cause - Advice - Prevention",
            23: "Basic: 段落改写。 Extended: 补充真实案例并给建议。",
        },
        a5,
    )
    all_audit["table_5"] = a5

    # Table 6 project
    a6 = []
    fill_lesson_table(
        doc.tables[6],
        "Unit 2 Project: Make a Health Brochure",
        {
            3: "项目内容：围绕一种健康问题完成研究、制作宣传册并展示。",
            6: "目标：整合单元语言；完成协作产出；在展示反馈中迭代改进。",
            9: "评价内容：信息准确性（成因/症状/建议科学）。",
            10: "评价内容：表达质量（结构清晰、语言基本准确）。",
            11: "评价内容：协作表现（分工明确、过程可追踪）。",
            12: "评价内容：展示效果（讲解清楚、可回应提问）。",
            15: "准备阶段：确定主题与分工，明确评价标准。",
            16: "第一阶段：资料检索与信息筛选，完成初稿。",
            17: "第二阶段：组内演练与互评，修订宣传册。",
            18: "第三阶段：全班展示与问答，提交最终版。",
            19: "本课总结：完成从语言输入到项目输出的迁移。",
            20: "板书：Problem-Cause-Symptom-Advice-Prevention",
            21: "Basic: 项目反思单。 Extended: 将宣传册改写为1分钟讲解脚本。",
        },
        a6,
    )
    all_audit["table_6"] = a6

    doc.save(str(OUT))
    AUDIT.write_text(
        json.dumps(all_audit, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    print(f"saved docx: {OUT}")
    print(f"saved audit: {AUDIT}")


if __name__ == "__main__":
    main()
