# plan.json 生成提示模板

> 本文件是给执行 Agent 的提示模板。把 `{{...}}` 占位内容替换为已读取的实际文件内容后,
> 作为生成 `plan.json` 的依据。严禁编造论文中不存在的数字、图、表或结论。

## 任务输入(必须已实际读取, 禁止假设)

- 案例约束 `work/case_summary.json` 摘要:
{{CASE_SUMMARY}}
- 压缩精读文本(标题/摘要/章节/图注/含数字句) `work/papers/*.compact.txt`:
{{COMPACT_TEXT}}
- 模板信息(版式与占位符清单) `work/prepared.json` 的 template 字段:
{{TEMPLATE_INFO}}
- (编辑模式)起始 deck 页面清单 `work/prepared.json` 的 deck 字段:
{{DECK_INFO}}
- 可用图文件清单(work/figs、work/img、work/pages):
{{FIGURE_FILES}}

## 任务要求

- 模式: {{MODE}}(build=按模板新建整稿; edit=按 workorder 修改起始 deck)
- 目标页数: {{SLIDE_COUNT}}(必须恰好等于此数)
- 时长: {{DURATION_MIN}} 分钟; 受众: {{AUDIENCE}}; 语言: {{LANGUAGE}}
- workorder 原文要求: {{WORKORDER}}

## 生成规则(逐条遵守)

1. 一页一个主张(claim): 每页用一句陈述句回答"这一页想让听众带走什么"。
2. 页序 = 讲解顺序: title → agenda/背景/问题 → 方法 → 结果(重点, 可多页, 每页一图或一论点)
   → 讨论/局限 → 结论。结果页放在方法页之后。
3. 每页要点 ≤ 6 条, 每条 ≤ 40 字(中文)/≤ 18 词(英文); 只写论文实际支持的内容。
4. **数字逐字**: 页面出现的每个数字必须原样抄自论文原文(不得四舍五入、不得换算、不得凭印象)。
   推算值须在该要点上写 `"derived": true, "basis": "由论文 Table 1 的 a 与 b 相除得到"`。
5. **图注逐字**: figure.caption 必须等于论文文本层提取的图注原文(见 COMPACT_TEXT 的 FIGURES/TABLES)。
   图只能引用 FIGURE_FILES 中实际存在的文件(路径相对 work 目录根, 形如 "figs/paper1_figure_1_p3.png");
   无合适图就不放图, 不画占位图、不生成虚构图。
6. 每页演讲备注 60–250 字, 按 200 字/分钟(中文)/130 词/分钟(英文)匹配该页 time_sec;
   备注末尾用 evidence 定位出处。
7. 每页 evidence 至少 1 条(除 title/agenda/section/appendix/thankyou):
   `{"kind": "text|figure|table", "locator": "paper1 §3.2 Figure 3 / p5", "anchor": "≤140 字的原文短引"}`。
   anchor 必须能从论文原文中找到(允许去除连字符折行)。
8. 编辑模式: slides 只列要改的页, edit_ops 一一对应; 未列出的页保持原样;
   动作用词限于 set_title / set_bullets / set_notes / add_figure / replace_figure /
   delete_picture / shrink_to_fit / keep, 并写 reason。
9. 不确定处写入 uncertainties: {"item", "level": "low|medium|high", "handling"}。
10. 时间: 各页 time_sec 之和 ≈ 总时长 × 60 秒(±20%)。

## 输出: 仅输出 plan.json 内容(合法 JSON, 无注释、无多余文字)

```json
{
  "case_id": "从 case_summary 抄",
  "mode": "build",
  "language": "zh",
  "title": "整稿标题",
  "slides": [
    {
      "index": 1,
      "role": "title",
      "title": "页面标题",
      "claim": "本页主张(一句)",
      "bullets": [
        {"text": "要点", "level": 0, "source": "paper1 §2.1", "derived": false, "basis": ""}
      ],
      "figures": [
        {"file": "figs/paper1_figure_1_p3.png", "source_label": "Figure 1",
         "caption": "论文图注原文", "position": "right", "max_width_in": 4.5}
      ],
      "notes": "演讲备注",
      "time_sec": 90,
      "evidence": [
        {"kind": "text", "locator": "paper1 §3.2 Figure 3", "anchor": "原文短引"}
      ]
    }
  ],
  "edit_ops": [],
  "uncertainties": []
}
```

role 枚举: title, agenda, motivation, background, question, method, result,
discussion, limitation, conclusion, appendix, section, thankyou。
