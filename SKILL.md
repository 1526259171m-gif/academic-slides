---
name: academic-slides
description: 把科研论文/材料按真实模板生成或编辑可核验的学术演示稿。解析案例约束、论文 PDF(文本层+图区)与 PPTX 模板(母版/版式/占位符),规划"一页一主张"的页级结构与证据映射,构建可编辑 PPTX(数字与图注逐字核验),导出 PDF/PNG 并做渲染一致性检查,产出 result.json 与版本记录。适用:组会、开题、答辩、项目评审等学术汇报;不适于:无模板无材料的凭空设计、科研绘图算法本身、论文写作润色。
---

# academic-slides：学术 PPT 生成与编辑

本技能把「论文 → 可讲、可核对的演示稿」做成确定性流水线：**你只负责按提示模板产出内容规划
`plan.json`，其余解析、构建、导出、核验全部由本目录下的脚本完成**。脚本不联网、不改论文事实、
不覆盖模板母版，所有数字与图注逐字核对，每步留可复核记录。

## 执行环境约定

- 案例输入目录 `/input`（case.json、material.json、artifacts/slide-workorder.json、模板 pptx、
  编辑模式的起始 deck pptx、论文 PDF 均为**实际文件**）。
- 工作目录 `/app/work`；交付目录 `/app/output`。
- 预算：每案例 ≤64 次模型请求、900 秒。**尽早保存部分成果**，先跑通再精修。
- 技能目录 `SKILL_DIR`：默认 `/skills/weekly-skill`；若不存在，用
  `find / -name "prepare_case.py" -path "*scripts*" 2>/dev/null` 定位后以其所在 `scripts/` 的
  上级目录作为 SKILL_DIR。脚本统一用 `python3 $SKILL_DIR/scripts/<name>.py` 调用。

## 必读顺序（每案例）

1. **读实际输入**：读 `/input/case.json`；若存在 `material.json` 与
   `artifacts/slide-workorder.json` 也要读。记下：模式(build/edit)、页数、时长、受众、语言、
   output_contract 字段名。
2. 跑 `python3 $SKILL_DIR/scripts/prepare_case.py`。它自动定位全部文件并解析
   （PDF 文本/图注/图区裁剪、模板版式、deck 结构），产出 `work/case_summary.json`、
   `work/prepared.json`、`work/papers/*.compact.txt`。
   若 case_summary 中 mode/slide_count/duration 为空，以你第 1 步读到的原文为准。
3. 读 `work/papers/*.compact.txt`（论文精读骨架）与 `work/case_summary.json` 的
   `unrecognized`/`workorder` 字段。若某案例提供的是散装研究材料而非论文 PDF，compact 文件
   会较短——直接读原始材料文件，不得按标签臆造内容。
4. 按 `$SKILL_DIR/prompts/plan_prompt.md` 的规则与 schema 写 `work/plan.json`。**页数必须恰好
   等于 case 要求；数字与图注必须逐字来自原文；图文件必须真实存在**（清单见
   `work/prepared.json` → papers[].captions[].crop_file / page_images / image_files，
   路径相对 work 目录根写，如 `figs/paper1_figure_1_p3.png`）。
5. 校验：`python3 $SKILL_DIR/scripts/validate_plan.py`。**有 error 必须修改 plan.json 重跑，
   直到 0 error**（warning 可保留但尽量处理）。
6. 构建：`python3 $SKILL_DIR/scripts/build_deck.py`。它写入 `output/presentation.pptx` 与
   `output/content_map.json`，并把上一版存入 `work/versions/`。
7. 导出与汇总：`python3 $SKILL_DIR/scripts/export_check.py`。它生成 `output/export.pdf`、
   `output/previews/page-*.png`、`output/records/*` 与 `output/result.json`。
8. 复核：读 `output/records/check_report.json` 与 `output/result.json`，确认 status、
   compliance_checks、exceptions 与实际情况一致；确认 result.json 含 case 要求的全部
   output_contract 字段。发现失败项时按失败原因回到第 4/6 步修复（同一策略失败两次就换法
   或如实记录）。

## 硬性规则

- **不编造**：论文里没有的数字、图、结论一律不上页面。缺图/缺数据时页面只用文字+证据定位，
  并在 result.json.exceptions 说明。
- **不动母版**：只用模板 layout 与占位符，不新增字体/配色覆盖；模板缺失时才用内置默认母版并
  记录 exceptions。
- **编辑模式只改要求改的页**：未列入 edit_ops 的页保持原样；起始 deck 先复制进
  `work/versions/` 作为 v0。
- **诚实状态**：任何一步失败都不伪造成功；result.json.status 用 complete/partial/failed，
  exceptions 逐条说明。运行到最后也要保留已产出的部分成果。
- 脚本无 python-pptx 时会自动走纯 XML 兜底并记录 degraded；无 LibreOffice 时导出步骤如实失败。
  不要手工修改脚本产出的 pptx 结果文件冒充可编辑性。

## 失败与异常处理速查

| 现象 | 处理 |
|-|-|
| prepare_case 找不到模板/论文 | 读 /input 实际目录结构，用实际文件名写 `work/overrides.json`（见下）后重跑 |
| plan 校验报数字不逐字 | 把页面数字改成论文原值，或标 derived:true 并写 basis |
| plan 校验报图注不一致 | caption 换成 compact 文本中 FIGURES/TABLES 的原文 |
| 图文件不存在 | 换用 page_images 整页图(标明页码)或去掉该图 |
| build/export 脚本报错 | 读 `work/run.log` 尾部定位；修复 plan 后重跑对应脚本 |
| 页数不足/超页 | 合并或拆分 slide，重跑 5–7 步 |

`work/overrides.json` 可覆盖路径探测，格式：
`{"template_path": "/input/xxx.pptx", "deck_path": "/input/yyy.pptx", "slide_count_target": 12}`。

## 交付清单（每案例 /app/output 下）

- `presentation.pptx`（可编辑源文件，页数=要求，含演讲备注与证据定位）
- `export.pdf`（实际导出件）与 `previews/page-*.png`（渲染预览）
- `content_map.json`（页级主张/要点/图/证据映射）、`result.json`（case 输出契约全字段）
- `records/`（plan、validation、change_record、check_report、case_summary、prepared、run.log）
