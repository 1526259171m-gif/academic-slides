# academic-slides 使用与方法说明

把科研论文或研究材料组织成**结构清楚、证据可追溯、可编辑、符合模板要求**的学术演示稿的可复用
Agent Skill。对应五个方向中的「学术页面生成 + 图表插入 + 模板约束与导出渲染」，并以逐字证据
核对与版本记录支撑「内容编辑 / 演示稿迭代」的可核验性。

## 输入 / 输出 / 完成标准

- **输入**（由平台案例提供，技能只读）：
  - `/input/case.json`：模式（build 新建整稿 / edit 修改起始 deck）、页数、时长、受众、语言、
    output_contract 字段名；
  - 材料：论文 PDF（实际文件，文本层由脚本现场解析）或散装研究材料；
  - `target-template.pptx`（真实母版/版式模板）；编辑模式另有起始 deck；
  - `artifacts/slide-workorder.json`（编辑模式的具体修改要求）。
- **输出**（`/app/output`）：`presentation.pptx`、`export.pdf`、`previews/page-*.png`、
  `content_map.json`、`result.json`、`records/`（plan、校验报告、修改记录、运行日志等）。
- **完成标准**：
  1. pptx 可打开、可编辑、页数=要求、每页一个主张、有演讲备注；
  2. 页面数字/图注与论文原文逐字一致（脚本核验），每页证据定位到论文章节/图/表；
  3. 继承模板母版与版式，导出 PDF 页数一致、渲染预览无空页、正文按占位符盒尺寸自适应字号；
  4. result.json 含案例 output_contract 全部字段，status/exceptions 如实。

## 关键方法

1. **输入解析**（`scripts/prepare_case.py`）：pdftotext `-layout` 取全文、`-bbox-layout` 取词级
   坐标、`pdfimages` 取内嵌位图、`pdftoppm` 栅格化页面；按图注文本坐标裁剪图区（图注下方、
   表注下方）并自动裁白边；python-pptx 读模板版式/占位符/主题字体。无 poppler 时 PyMuPDF 兜底。
2. **内容规划**（Agent 按 `prompts/plan_prompt.md` 产出 `plan.json`）：一页一主张、页序=讲解序、
   每条要点带来源，数字/图注只允许逐字引文，推算值必须显式声明依据。
3. **规划校验**（`scripts/validate_plan.py`）：数字逐字核对（归一化子串匹配）、图注逐字核对、
   证据存在性、页数/时长/编辑范围硬约束。
4. **确定性构建**（`scripts/build_deck.py`）：按页面角色在模板中选择得分最高的版式，仅填
   占位符；图按纵横比缩放插入并附逐字图注；正文按占位符真实盒尺寸估算并自动缩字号防溢出；
   编辑模式仅改 edit_ops 指定页，其余页不动；覆盖前旧版入 `work/versions/`，逐页写修改记录。
   python-pptx 缺失时走 `scripts/pptx_nolib.py` 纯 XML 降级路径并如实标注。
5. **导出与检查**（`scripts/export_check.py`）：LibreOffice 无头导出 PDF（Windows 可用
   PowerPoint COM），pdftoppm 渲染 PNG 预览，pdffonts 报告实际字体，检查 PDF 页数一致、
   空页、图包内存在性、溢出重估，复跑 plan 校验，汇总 result.json。

## 依赖与版本

- Python ≥3.8（标准库为主）；推荐 python-pptx≥0.6.21、Pillow≥8；
- poppler-utils（pdftotext/pdftoppm/pdfimages/pdfinfo/pdffonts）或 PyMuPDF；
- LibreOffice（soffice）用于导出；Windows 可退回 PowerPoint COM。
- 脚本会自动探测可用工具并在记录中如实报告缺项；无任何第三方库时构建走纯 XML 兜底。

## 适用边界

- 适用：组会/开题/答辩/项目评审等「已有科研材料 → 成稿」场景；build 与 edit 两种模式；
  中英文材料；综述/实验/理论型论文均可（图多的论文收益最大）。
- 不适用：无任何材料或模板的凭空设计；论文精读综述与写作润色；科研绘图算法本身；对
  矢量图进行数据重绘（本技能只引用原图区域，不重绘）。

## 已知问题与失败处理

- 图区裁剪是坐标启发式：双栏跨栏图或图注被分页时可能裁偏，此时用整页图（含页码）代替并
  在 exceptions 说明；
- 溢出检查是排版估算（0.52em 字符宽近似），极端字号/窄栏下以导出预览复核为准；
- 表格以整块图像引用（不重排单元格）；需要单元格级数据时由人工补充并在 notes 标注。

## 最小调用示例（示意，非正式案例结果）

> 输入 `work/plan.json`（节选，内容为示意）：
> ```json
> {"case_id":"DEMO","mode":"build","language":"zh","title":"演示",
>  "slides":[{"index":1,"role":"title","title":"题目页","claim":"开场即点题",
>   "bullets":[{"text":"要点一","level":0,"source":"paper1 §1","derived":false}],
>   "figures":[],"notes":"欢迎页备注……","time_sec":30,
>   "evidence":[]}]}
> ```
> 依次运行 prepare_case.py → validate_plan.py → build_deck.py → export_check.py，
> `/app/output/` 即得到 presentation.pptx、export.pdf、previews/、result.json 等交付物。
> 此示例仅说明接口与流程，不冒充任何正式案例结果。

## 文件清单

```
SKILL.md                 技能入口(触发条件/流程/规则)
README.md                本说明
SUBMISSION.md            作品自述(好任务/好作品/好效果)
docs/checks.md           检查项与判定标准(复核依据)
prompts/plan_prompt.md   内容规划提示模板与 schema
scripts/skill_lib.py     公共库(JSON/子进程/数字核对/排版估算/日志)
scripts/prepare_case.py  输入解析(案例约束/PDF/模板/deck)
scripts/validate_plan.py 规划校验(数字/图注/证据/页数/时长)
scripts/build_deck.py    构建与编辑(模板版式/占位符/图/备注/版本)
scripts/pptx_nolib.py    纯 XML 降级构建器(无 python-pptx 时)
scripts/export_check.py  导出 PDF/PNG + 渲染检查 + result.json
```
