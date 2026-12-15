---
name: weekly-skill
description: 将论文、科研材料和现有学术演示稿组织为可编辑 PPT，按指定母版与占位符新建或迁移并逐页核验证据、讲稿和导出。用于组会、答辩、论文汇报、模板适配；不用于虚构研究或纯海报。
---

# 学术汇报：先核证据，再进模板

## 1. 锁定运行契约

先读 `/input/case.json`、题面及实际输入文件（本地用对应路径），找出指定模板、起始稿、必读材料、目标受众、语言、时间、确切页数、必须覆盖的图表和输出字段。以文件实质而不是目录名、领域标签、文件名推断事实。哈希记录源、模板、起始稿；不要改输入。使用 `/app/work` 保存取证和计划，由 `/app/output` 收录最终产物。无效/空计划或缺失模板等异常尽量写结构化 `result.json`（`partial`/`failed`），状态别名同步。先查 `environment/resources.yaml` 和现成程序；无需联网。先检查依赖与路径，确保在预算内保留可打开的部分交付。

```sh
python /skills/weekly-skill/scripts/deck.py inspect --deck TEMPLATE.pptx --out template.json --assets work-assets
python /skills/weekly-skill/scripts/deck.py inspect --deck START.pptx --out start.json --assets work-assets
python /skills/weekly-skill/scripts/deck.py extract --input PAPER.pdf --out paper.json
python /skills/weekly-skill/scripts/deck.py crop --input PAPER.pdf --page 4 --rect 72 96 540 420 --out work-assets/figure-2.png
```

`inspect` 给出零基母版、版式，按一基显示页码，列出占位符 idx/类型、矩形、主题字体、逐页文字、图、表、内嵌图表和备注。读起始稿全文而不只看封面；必要时另行渲染旧稿辨认分组、图例和装饰。`extract` 的 PDF 页码是物理页码（从 1 开始），不要当成印刷页码。扫描件用平台本地 OCR 并复核原图；表、图、两栏顺序需对照原页。论文图用 `crop`（物理页码和 PDF 左上角坐标 pt）取得含轴、单位、图例的图，不用截图冒充可编辑页面。所有核心输入均应阅读，缺失的逐项列出。

开发版 0.4 会在结构化证据中逐条比对可提取的 PDF/TXT 数值与单位、图表编号，再与每页可见文字和备注核对。PDF 证据须指向一个物理页，TXT 证据按全文检索；缺少可提取文本、扫描件和复杂证据关联须人工复核。明确的单位/数值冲突、无支持关键数字、错引图号会生成 issue；单位换算、比较组与条件归属、纯定性主张和因果语义仍须人工核对，不自动宣称科学正确。

## 2. 制定逐页可复核计划

- 建证据账本，再写页标题：研究问题 → 设计/对象/比较/指标 → 主要结果 → 局限与外推边界 → 结论。按任务调整结构，不强插致谢或目录。标题表达单一问题或结论；正文留必要比较、方向、单位、样本/区间与条件；细节与转场放真实讲者备注。分配每页 `seconds`，合计到要求时长。覆盖证据但不堆段落。
- 每页 `evidence` 包含 `source`、精确 `locator`（物理页、节、图/表/面板、行列或旧页/对象）、忠实 `excerpt`（可接受范围、数值原样、表格值或可靠转述），以及该条支持的 `supports`（映射到具体主张、数字或图）。给 `uncertainty` 写清作者限制、材料未报告或解释边界，区别 `missing`、`uncertain` 和运行失败。观察性关联不写成因果；未经验证的数值不能用占位数据补齐。结论页也逐条回链。
- 迁移用 `start` 指定真实旧稿，用 `migration` 为每张旧页记录 `old_page`、`new_pages`（可拆、并、重排或空）、`action`、`reason`；每张新页还能看到来源。核对旧稿文字、图、表、备注，用旧形状 ID 在 `start.json` 查 `images[].path`，把导出的本地文件作为 `figures[].path`（从计划目录解析），在 locator 中记录旧页与形状 ID；显式记录更新、删除和不支持的对象。旧稿仅是起点，冲突以原材料为准。迁移默认从**目标包**重建所有目标页，不复制旧布局、不贴整页截图；如题目要求保留动画或原始对象身份，不能把语义重建冒称原位保留。
- 从 inventory 选最契合的目标 `[master,layout]`；模板限制严时逐页显式填 `slots`。若正文与图共用一个占位符，给两者不重叠的 `boxes`；若要两图，将布局内容区域分配给 `figures`，保留完整坐标与图例。避免覆盖模板的固定装饰、logo、边带和页脚。背景/主题颜色保持继承，检查深浅底对比与 CJK 字形。长标题先改写（语义不变），然后调整版式；不要压到字号底限以下硬塞。

- 每条 PDF 证据只写一个物理页。将图号、比较对象、条件和数值放在同一条证据里，正文与备注都按原文保留单位和精度。明确写出子图字母。核对方向、分母与区间后再下结论。
- `boxes` 默认是正文，手写标题和页脚须标 `role` 为 `title`、`footer`。固定文本框设置 `locked: true`，整册固定设 `constraints.fixed_geometry: true`。核对 `slides[].repairs`、`science.review` 与 `layout_audit.review`，按修订后的版式重新核对有风险的页。

## 3. 生成、复核、交付

按 [SUBMISSION.md](SUBMISSION.md) 的 JSON 接口写 `plan.json`。至少提供 `case_id`、`template`、`pages`；需要约束时设置 `constraints`。正式运行务必提供 `case` 指向 `/input/case.json`。输入文件相对计划文件解析；`plan.used.json` 保留 `base_dir`，移机后需调整。每张 `figures` 填 `path`、英寸坐标 `box`、`fit`（默认 contain，crop 为居中等比裁切）和 `ref`（如 `图2`），保证图号同时出现在可见文字与证据定位。`inspect --assets` 只导出内嵌图片，不会把图表或组转成图片。

```sh
python /skills/weekly-skill/scripts/deck.py build --plan /app/work/plan.json --out /app/output
```

导出器从生成的 PPTX 而不是另画幻灯片导 PDF，随后由 PDF 逐页栅格化。Windows COM 引擎按注册表登记的本地服务器可执行路径判断身份（只读注册表，不启动探测实例）；可确证时分别标注 PowerPoint COM 或 WPS COM，无法确证则标注 unknown Office COM，不冒称 PowerPoint。真实渲染依赖本机 LibreOffice 或可用 Office COM。先读 `result.json`：逐页找 `issues`、检查 `pptx` 原生文本/图表、占位符 idx 和目标版式链，打开所有 `previews/` 或 PDF 对照每页标题、数字、图号、截断、丢图、替代字体、表格、页码与备注；视觉检查不能用脚本通过替代。记录真实视觉核验、修订轮次、无法核验范围到结果，问题页修计划后在新的输出目录重跑，复查整册才替换原有交付。复核包含 PPTX 形状几何、母版/版式固定装饰及同版式页一致性，并按 PDF 中的真实文字字框与图像位置再次核查；旋转、组合和转换后的对象若无法可靠归属会标未验证。文字宽度/换行高度仍是估算。仅当普通正文框被判为高度溢出，且扩大后不越画布、不碰装饰或其他形状时才自动增高；不缩字号、不删内容、不改标题/锁定框，剩余问题须人工修订重跑。科学检查仅比对可提取文本标记，不判断定性语义、单位换算或因果推断；必须逐页人工核看 PDF/PNG、科学事实、字体和图像内容。找不到工具时保留 PPTX 并报告失败；绝不把合成图或空 PDF 当预览。

**契约最后一关**：逐字比较原始 `output_contract`，把字段和值类型按原样补全；脚本校验深层 `type`（boolean/integer 严格区分、number）、`enum` 与 `required`。`result_fields` 只能补充字段，不能覆盖核心事实字段、产物路径或页数（覆盖尝试会被拒绝并记为问题，结果不会标为完成）；复杂字段按真实产物补写 `result.json`。把附加文件按题面要求命名、加入，并核对路径存在、实际页数、每页 notes/evidence、真实导出和不确定性。保留结构化 `case_id`、状态、主结果、来源、版本和修改记录；若材料缺、无法判断、运行失败分别说清，不要把分析计划冒充结果。输出前另存可复跑计划；带走必要中间图或记录能复现它的 PDF 裁切坐标/旧页 ID。
