# 文档回填系统脚手架

这个目录是一个可迭代的参数化脚手架，用于自动完成“根据参考资料 + 示例 + 规则要求回填 Word/Excel 模板”的任务。

## 目录结构
- `config/` 任务参数、课时计划、列头语义映射、质量门、成本策略
- `prompts/` 抽取和回填提示模板
- `workflow/` 执行手册与迭代日志模板
- `scripts/` 参数校验脚本

## 最小使用步骤
1. 复制并填写 `config/*.template.json`
2. 按模板补充 `prompts/*.template.md`
3. 运行 `python scripts/validate_config.py`
4. 按 `workflow/01_runbook.md` 执行流程
5. 在 `workflow/02_iteration_log.template.md` 记录本轮结果与改进

## 新增鲁棒性约束
- `config/06_semantic_contract.template.json`：语义契约（如“单元目标列 vs 语篇列”分离规则）。
- `workflow/03_defect_prevention_rules.md`：缺陷预防规则库。

## 设计原则
- 列头语义驱动逐格写入（禁止固定末列、禁止按行广播）
- 失败即阻断（fail-closed）
- 每次运行可追溯（输入哈希、写入审计、验证报告）
- 成本分层（规则/OCR优先，复杂页再升视觉LLM）
