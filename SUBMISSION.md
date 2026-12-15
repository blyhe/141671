# weekly-skill：学术演示模板适配

## 好任务

把论文或起始稿迁到指定模板时，整页截图无法继续编辑，直接复制旧页又可能沿用旧母版。这里从目标模板重建可编辑页，将证据、讲稿、旧页去向与导出件一并交付，便于复核每页数字、图号和改动。

## 好作品

平台加载 `SKILL.md`。运行目录 `/app/work`，脚本目录 `/skills/weekly-skill/scripts`。Windows COM 按注册表登记的本地服务器可执行路径判断身份（只读注册表，不启动探测实例），可核实为 Microsoft PowerPoint 或 WPS 时标注对应引擎；身份无法确证时标注 `unknown Office COM`，非 Windows 不提供 COM。真实渲染依赖本机 LibreOffice 或可用 Office COM；无引擎时保留 PPTX 并如实返回 unavailable/partial，不声称完成 PDF 渲染。先读题面、`/input/case.json` 和全部实际材料，核对资源清单与字体；只处理可信文件，不覆盖原件。用目标 PPTX（含真实母版、主题和版式，不是截图）作为 `template`，需要迁移时另给 `start`。模板样例幻灯片被移除，不会继承仅画在样例页上的装饰。先盘点再由 Agent 逐页写计划，不会自动推断科研结论。

```sh
cd /app/work
python /skills/weekly-skill/scripts/deck.py inspect --deck /input/template.pptx --out template.json
python /skills/weekly-skill/scripts/deck.py inspect --deck /input/start.pptx --out start.json --assets assets
python /skills/weekly-skill/scripts/deck.py extract --input /input/paper.pdf --out paper.json
python /skills/weekly-skill/scripts/deck.py crop --input /input/paper.pdf --page 2 --rect 72 96 540 420 --out assets/fig1.png
python /skills/weekly-skill/scripts/deck.py build --plan /app/work/plan.json --out /app/output
```

文件名、页码和坐标均需按实际输入替换；无旧稿或不需裁图时跳过相应命令。`render.py`、`sources.py` 与 `deck.py` 优先导入 `pymupdf`，缺失时回退 `fitz`；PyMuPDF 2.1 下 `fitz` 仍可用但已弃用。`inspect` 盘点母版、主题、版式、占位符、组、表、图表缓存和备注；`--assets` 将内嵌图片按内容哈希导出，依据 `slides[].shapes[].images[].path` 选用，组内再查 `children`。不抓取外链。`extract` 读取 PDF 全文或 UTF-8 文本；证据 locator 中注明的物理 PDF 页码会对存在且可读的 PDF 核验范围，越界记录 issue（推荐“物理页 2 / physical page 2 / PDF 第 2 页”，每条只读首个明确物理页，跨页拆成多条）；扫描件另行本地 OCR 并比对原页。`crop` 的页码从 1 开始，矩形为 PDF 左上角起算的 x0 y0 x1 y1（pt），生成 300 dpi PNG，越界报错。

### 最小示例（仅示意，不是正式案例或实测输出）

假定案例 ID 为 demo，契约要求 `pptx_path` 和 `audience`；目标母版 0 版式 1 有标题和正文占位符，旧稿一页，论文第 2 页有图 1。`plan.json`：

```json
{
  "case_id": "demo", "case": "/input/case.json",
  "template": "/input/template.pptx", "start": "/input/start.pptx",
  "sources": ["/input/paper.pdf"], "constraints": {"slide_count": 1, "seconds": 30, "min_font_pt": 12},
  "migration": [{"old_page": 1, "new_pages": [1], "action": "adapt", "reason": "保留问题，改用目标版式"}],
  "pages": [{
    "layout": [0, 1], "title": "图1：如何设置比较组？", "seconds": 30,
    "boxes": [{"x": 0.6, "y": 1.8, "w": 3.8, "h": 1, "text": "比较两组的测量流程", "font_size": 18}],
    "figures": [{"path": "assets/fig1.png", "ref": "图1", "fit": "contain", "box": {"x": 4.6, "y": 1.8, "w": 4.7, "h": 3.2}}],
    "notes": "先指出两组，再说明流程图不能推断效果。",
    "evidence": [{"source": "/input/paper.pdf", "locator": "物理页2，Fig. 1", "excerpt": "两组测量流程", "supports": ["图1", "比较设计"], "uncertainty": "不涉及效果"}]
  }],
  "uncertainty": [], "result_fields": {"audience": "课题组"}
}
```

示意 `result.json` 节选：`{"case_id":"demo","pptx_path":"/app/output/presentation.pptx","audience":"课题组","main_result":{"pages":1,"pptx":"/app/output/presentation.pptx","pdf":null},"status":"partial"}`（假设导出不可用）。

### 计划与交付约定

- 输入路径相对计划文件，留存计划用 `base_dir` 指向原目录。`case` 指向真实契约，案例 ID 以原始文件为准。每条 `evidence.source` 写实际文件路径；`sources` 可补列其他材料。每页给非空 `notes` 和证据，`supports` 用字符串数组。可选 `constraints` 按示例检查总页数、总秒数和最小字号；受众、领域、语言与证据可靠性由 Agent 核验。
- `layout` 接受 `[母版序号, 版式序号]` 或该母版内的序号/唯一名称，`master` 默认 0，均从零开始。无匹配则记录问题并暂用首版式。`slots` 如 `{"0":"标题","1":"正文"}`，按 idx 写入，显式槽优先于 `title`。缺标题槽时不要传 `title`，改用显式框。`title_font_size`、`font_size` 默认 28、18 pt，框可单独设 `font_size`；继承主题字体与颜色。`boxes`、`figures[].box` 的 x/y/w/h 为英寸。`contain` 等比居中留白；`crop` 等比居中裁边，记录裁切比例，务必核对坐标轴。图号 `ref` 须出现在可见文字与 locator；常见中英文单个图表编号可比对，范围、面板、跨文献重号须手核。
- 迁移时每张旧页一条 `migration`，页码从 1 起；拆分列多个 `new_pages`，合并用多条指向同页。删除写 `action: delete` 和空数组，新增写 `action: add` 和 `old_page: null`，均写原因。新旧页分别检查；`deleted_pages` 只列明确删除页。其他修订放 `changes` 数组。无旧稿可省略 `start` 和 `migration`。
- `result.json` 顶层含标识、状态、`main_result`、`artifacts`、`page_evidence`、`sources`、`render`、`issues`、`uncertainty`、`change_record`、`version` 等。原 `output_contract` 按字段表、名称列表或 `properties` 等读取，支持深层 object/array、string、boolean、integer、number、enum 与 required 校验；`result_fields` 仅补充非核心字段，不得覆盖身份、状态、产物路径、主结果或页数；覆盖尝试（含 `pptxPath`、`slideCount` 等驼峰写法）会被拒绝并记为 `protected_field_override_rejected`。未映射字段留 null 并报问题。无效计划、空计划、缺失/无效模板等失败尽量生成结构化 `result.json`，顶层 `status` 与 `run_status`、`runstatus`、`state`（若存在）保持一致，并以 `failed` 或 `partial` 如实报告。
- 输出 `presentation.pptx`、`plan.used.json`、`template.json`、可选 `start.json`、`migration.csv`、`evidence.csv`、`preflight.json`、`run.json` 和 `result.json`。在独立空目录复跑，复制必要中间图或保留提取坐标。重开 PPTX 查继承链、矩形越界/重叠、字号和溢出估算；开发版另检查固定装饰及同版式跨页差异、PDF 实际字框/图像位置，以及可提取文字中的数值和图号是否可回链。仅安全时扩高普通正文框，不缩字；不能自动核验的科学语义、扫描页及复杂图像须人工复核。优先 LibreOffice，Windows 可回退 PowerPoint COM；真实导出 `presentation.pdf`，核页数、段落和字体清单，由 PDF 生成 `previews/page-001.png` 等。导出失败保留 PPTX 并报 `partial`。模板无法读取、计划无效等致命错误时根据报错修正输入；不能修复时另交诚实失败记录，缺失材料与无法判断分别列出。

### 0.4 核查与修订

- `boxes` 默认视为正文。标题或页脚另标 `role` 为 `title` 或 `footer`。固定框设 `locked: true`，整册禁止改尺寸时设 `constraints.fixed_geometry: true`。仅单纯高度不足时尝试一次向下增高，保留 12 pt 页底和 3 pt 下方间隔。查看 `slides[].repairs` 的前后高度和 `change_record`。没有安全空间就保留原框并报告问题。
- 查看 `slides[].science.checked`、`science.review` 和 `layout_audit.review`。逐条核对原始单位、区间、面板和比较对象。自动检查只在对应 PDF 页或整份 TXT 中查找文字标记，不能判定同页数据属于哪个组。证据不足的数字会报问题。图号相同但图片内容不同须看原图。
- 对 `pdf_text_overflow` 先减少重复措辞或更换版式。对 `pdf_image_mismatch` 对照原图和导出页，检查裁剪、丢图或转矢量。保留前次结果，在新目录重新构建，对比问题页和整册页数、字体、备注及所有预览。

### 资源和限制

开发版脚本版本 `weekly-skill-offline-0.4`。新增基于实际 PDF 字框/图片位置的渲染复核、母版与版式固定装饰/跨页一致性检查、PDF/TXT 文本证据数值和图号核对，以及冲突安全的普通正文框增高。使用平台 Python 3.10+，依赖来自 PyPI 的 python-pptx 1.0.2、Pillow 10+、PyMuPDF 1.24+，Windows COM 另需 pywin32 和已授权的桌面 PowerPoint。优先使用预装包，否则从获准的本地轮包目录安装：`python -m pip install --no-index --find-links /path/to/wheels python-pptx==1.0.2 'Pillow>=10' 'PyMuPDF>=1.24'`，Windows 另装 `pywin32`。非 Windows 需系统已有 LibreOffice Impress（建议 7+，`soffice` 在 PATH）。按模板主题与中英文字体准备本地授权字体，核对 PDF 字体和全部预览，不以技术通过代替视觉、科学核验。文字与备注可编辑，插图为图片，不承诺旧稿动画、图表、SmartArt、组和嵌入对象原位迁移；旋转和分组的外接矩形只能提示遮挡风险。固定装饰检查覆盖模板中的文本与图片对象，不含纯色矢量装饰。PDF 中图片位置匹配不能证明图片内容正确。TXT 证据暂按全文检索，无法自动限定行号或比较组；PDF 才按指定单页核对。若多个证据复用同一整图 locator，仍须人工确认每个 claim 与对应子图/表行的数据绑定，不能仅依靠自动标记检查。

## 好效果

可逐页对比起始稿盘点、实际版式链、来源与迁移记录，检查漏页、错引和溢出，按页修订后重新导出。`complete` 只代表脚本所查项目通过，不代表图像、字体或科学结论已人工确认。未获平台固定案例和基础 Agent 对照，不声称质量分或节时增益。
