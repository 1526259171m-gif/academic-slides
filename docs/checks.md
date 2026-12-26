# 检查项与判定标准（复核说明）

所有检查由脚本确定性执行，判据如下。任何人不依赖本技能作者即可复跑。

## A. 内容正确性检查（validate_plan.py / export_check.py 复跑）

| 检查 | 判定标准 | 证据位置 |
|-|-|-|
| 数字逐字 | 页面 title/claim/bullets 中的每个数字 token（含单位）归一化后必须作为子串出现在论文全文文本（`work/papers/*.txt`）中；推算值必须带 `derived:true` 与 `basis` | plan_validation.json `number` 项 |
| 图注逐字 | figure.caption 归一化后必须与论文文本层提取的图注（papers[].captions[].text）互为子串 | plan_validation.json `figures` 项 |
| 证据定位 | 每页（结果/方法/讨论/局限/结论等）≥1 条 evidence，locator 指向实际存在的 paperN，anchor 可在论文全文检索到 | plan_validation.json `evidence` 项 |
| 页数 | 恰好等于 case 要求页数 | slide_count 检查 |
| 时间预算 | Σtime_sec ≤ 时长×60s×1.10 | time_budget 检查 |
| 编辑范围 | edit_ops 的页号在起始 deck 页数内；未列入的页不动 | edit_ops 检查 |

## B. 模板与结构检查（build_deck.py + export_check.py）

| 检查 | 判定标准 |
|-|-|
| 母版继承 | 每页由模板 layout 生成（build_log 记录 layout_idx/name）；不写主题、不改母版 |
| 可编辑性 | 文本位于模板占位符（或 deck 已有文本框），图是包内真实文件（pptx 包 ppt/media/ 存在） |
| 溢出预防 | 按占位符真实盒宽高估算文本高度，超限自动降字号（build_log body.font_pt/fits）；export 阶段用真实尺寸重估并列出可能溢出页 |
| 版本可回退 | 覆盖前旧版存 `work/versions/`；change_record.json 逐页记录 action/before/after/reason |

## C. 导出渲染检查（export_check.py）

| 检查 | 判定标准 |
|-|-|
| export_pdf | soffice（或 PowerPoint COM）实际导出且文件非空 |
| page_count | PDF 页数 == pptx 页数 |
| slides_nonblank | 每页 PNG 预览文件 >8KB（明显空页阈值） |
| fonts | pdffonts 实际字体清单如实入报告（不声称"嵌入成功"，除非工具能证明） |
| figures_present | plan 引用的图文件出现在 pptx 包内 |

## D. 状态与例外

- result.json.status：所有 check pass 且无 exceptions → complete；否则 partial；主产物缺失 → failed。
- exceptions 逐条记录：缺图、模板缺失（用默认母版）、导出器缺失、编辑模式缺 deck 降级为新建等。
- uncertainties：plan 中每个不确定点注明级别与处理方式，原样写入 result.json。

## 复跑方式

```bash
python3 scripts/prepare_case.py          # 解析输入
python3 scripts/validate_plan.py         # 校验 plan.json
python3 scripts/build_deck.py            # 构建 pptx
python3 scripts/export_check.py          # 导出 + 检查 + result.json
# 全部产物与日志在 /app/work 与 /app/output；run.log 记录每步。
```
