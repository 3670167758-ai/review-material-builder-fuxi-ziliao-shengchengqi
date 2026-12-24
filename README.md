# review-material-builder｜复习资料生成器

> 把已经审校的讲义、笔记与题库，做成可打印、可检查、可维护的成册复习资料。

![version](https://img.shields.io/badge/version-v1.0.0-blue) ![license](https://img.shields.io/badge/license-MIT-green) ![python](https://img.shields.io/badge/python-3.12-3776AB) ![platform](https://img.shields.io/badge/platform-Windows%2010%2F11-lightgrey)

`review-material-builder` 是一个**配置驱动的中文复习资料排版引擎**。它把「概念要讲清、重点要醒目、题目要能练、答案要能核对」做成一套可重复使用的版式与验收流程：白底正文保持好读，重点只在需要处上色，答案解析紧跟题目，分页尽量不拆散题目。

本仓库只包含通用引擎与原创虚构迷你示例，不包含任何真实课程资料。它不是自动出书机：新资料仍需要基于有授权且已核对的来源重新编写、验算与审校。

## 一眼看懂

| 项目 | 原创迷你示例实测 |
|---|---:|
| 输出页数 | 22 页 A4 |
| 内容结构 | 使用说明、考前速览、2 章精讲、10 类题库、附录 |
| 自编题目 | 26 题，每题答案与解析紧邻题后 |
| 目录定位 | 41 条，自动回填真实页码，校验 0 错位 |
| 排版检查 | 题干整页可定位、客观题选项均在答案前、0 替换乱码 |
| 打开方式 | 普通 PDF 阅读器；也适合直接打印 |

示例是虚构的《高效学习与时间管理》，仅用于展示结构。

| 封面 | 章节精讲 | 计算题 |
|:---:|:---:|:---:|
| ![原始示例封面](docs/preview-cover.png) | ![章节精讲预览](docs/preview-chapter.png) | ![计算题预览](docs/preview-calc.png) |

## 功能特点

- **通用命名、配置驱动**：课程名、页眉、封面、目录标题、各部分标题与说明都由 `project.json` 控制。换一份资料不需要改排版代码。
- **章节精讲模板**：每章固定“逻辑框架 → 核心概念 → 重点掌握 → 难点解析 → 常考数据速记”，兼顾理解、记忆与解题。
- **十类题型可独立使用**：名词解释、单选、多选、填空、简答、论述、计算、综合、是非判断、画图。数量不设死，未用的题型可保留为空数组。
- **答案放在每题最后**：视觉上先读题、选项，再看到绿色答案与蓝色解析；计算题将公式、步骤、结果、易错提醒依次呈现。
- **有选择地强调**：红色只留给少量“必须优先记住”的定义、公式或判据；普通概念名使用较稳重粗体。绿色表结论、紫色表公式、橙色表易错/条件，避免整页都在喊重点。
- **纸面友好**：白底、深色正文、局部浅色标注、对比明确的粗体标题；A4 排版带页眉与自动页码。
- **自动回填目录**：先打印、从正文标题实际所在页反查页码，再重排打印目录，不手填易错页码。
- **发布前验收**：校验目录定位、题干是否完整留在同一页、题数与数据一致、客观题选项顺序、替换字符、PDF 元数据等，失败时以非零退出码停止发布。
- **本地运行**：不收集遥测，不上传内容；仅使用本机文件、Python 包与 Edge。

## 快速开始

### 运行环境

- Windows 10/11；需要已安装 **Microsoft Edge**。
- Python 3.10+；建议 3.12。v1.0.0 在 Windows 11、Python 3.12.14 上完整验证。
- 中文 Windows 字体：宋体（SimSun）、黑体（SimHei）、楷体（KaiTi），正文使用 Times New Roman 搭配中文；字体未打包在本仓库。
- 依赖见 [requirements.txt](requirements.txt)：`python-docx`、`playwright`、`pypdf`、`reportlab`。

已实测组合为：python-docx 1.2.0、playwright 1.66.1、pypdf 7.4.2、reportlab 5.1.3。只需安装 Python 依赖；程序直接调用系统 Edge，不需要额外下载浏览器内核。

### 三步运行

在 Windows PowerShell 中进入仓库根目录：

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
python tools/run.py
```

最终成品：`output/minimal-course-review.pdf`。中间文件在 `build/`，可随时删除后重建。

只想运行无第三方依赖的数据检查：

```powershell
python -m unittest discover -s tests -v
```

### 可选环境变量

| 变量 | 用途 |
|---|---|
| `RMB_PY_LIBS` | 若依赖安装在隔离目录，可指向该目录的绝对路径，由脚本临时加入 `sys.path`。 |
| `RMB_EDGE` | 若自动找不到 Edge，可显式指向 `msedge.exe` 的完整路径。 |

PowerShell 示例：

```powershell
$env:RMB_EDGE = 'D:\Apps\Edge\Application\msedge.exe'
python tools/run.py
```

### 验证独立生成结果

`reference/reference-output.pdf` 是本仓库原始示例的文本基准。若没有改写示例，可以核对重建结果：

```powershell
python tools/verify_reference.py
```

通过时输出 `TEXT_IDENTICAL_TO_REFERENCE`。比较的是逐页可提取文字，不要求不同字体环境下的 PDF 字节完全相同。

> 如果你的目标是改编成新课程，不要用新内容覆盖原始基准来“骗过”验证。`reference/` 仅用于原始虚构示例的回归测试；新项目请运行通用 `tools/validate.py`，并为自己的内容建立新的测试与审校流程。

## 工作流程

```text
有授权的资料/笔记
        ↓ 提炼、讲解、出题、验算、审校【内容工作】
project.json + content/*.md + content/q_*.json
        ↓ tools/run.py
build/book.docx → build/book_print.html → Edge 打印
        ↓ 定位标题真实页码 → 重排目录 → 写入 output/*.pdf
output/<output_stem>.pdf
        ↓ tools/validate.py
结构验收报告；人工复核内容与打印样张
```

**引擎负责“排得清、检得出”；作者负责“讲得对、算得准、来源合规”。** 对真实课程，请优先按任课教师最新要求校对范围与口径；本工具不是官方押题或评分标准。

## 仓库结构

```text
review-material-builder-复习资料生成器/
├─ project.json              # 项目与版式信息配置
├─ content/                  # 原创迷你示例源稿（可整体替换）
│  ├─ 00_usage.md            # 使用说明
│  ├─ 00_keypoints.md        # 考前速览
│  ├─ ch01_goals.md          # 第1章（文件名自由，由 chapters 引用）
│  ├─ ch02_recall.md
│  ├─ appendix.md            # 速查/对照/清单
│  └─ q_*.json               # 十类题库
├─ tools/
│  ├─ run.py                 # 一键入口
│  ├─ build_docx.py          # 配置与JSON → 结构化 Word 中间稿
│  ├─ layout.py              # 版式基础类与带角色配色的段落/表格
│  ├─ render_html.py         # DOCX → 白底、局部着色的打印 HTML/CSS
│  ├─ export_pdf.py          # Edge 打印、回填目录页、写 PDF 元数据
│  ├─ validate.py            # 发布前结构验收
│  └─ verify_reference.py    # 原始示例基准文本对比（可选）
├─ tests/test_schema.py      # 不依赖第三方包的 schema 测试
├─ output/                   # 最终 PDF
├─ reference/                # 原始示例已验收 PDF 基准
├─ docs/                     # README 预览图
├─ build/                    # 构建缓存（不纳入版本库）
├─ requirements.txt
├─ LICENSE                   # MIT
└─ 其它开源协作文件
```

## 换成你的课程：编辑顺序

1. **确认来源与范围**：使用有授权、可复核的材料；记下课程名称、版本、授课/考试口径。不要把受版权保护的原文大段复制进去，更不要提交私密内容到公开仓库。
2. **规划章节与题型**：给每一章写清“本章回答什么问题、与前后章如何衔接”；保留哪些题型由实际需要决定。
3. **改 `project.json`**：课程名、封面、页眉、页脚、metadata、目录总览、标题和说明。`output_stem` 也改成新项目的英文文件名。
4. **替换 `content/` 内容**：至少保留 `q_terms.json` 等十个题库文件（没有题时可用 `[]`）；`front_matter`、`chapters`、`appendix` 的文件名要与实际一致。
5. **写内容与出题**：优先保证解释正确、公式符号单位自洽、解析说明为什么；需要红色【必背】时只给少数真正要背的内容。
6. **运行与审校**：`python tools/run.py`，检查终端验收结果；人眼抽看封面、目录、各章开头、公式题、跨页表格与最后一页。
7. **建立你自己的基准**：确认定稿后，可以把你的成品和源稿归档到自己的项目中；不要修改本仓库原始示例的 `reference/` 来混用。

### `project.json` 关键字段

| 字段 | 作用 |
|---|---|
| `schema_version` | 当前为 `1`。 |
| `project_id` / `description` | 项目标识与作者备忘，不参与题目判分。 |
| `output_stem` | 输出 PDF 文件名，不含 `.pdf`。 |
| `html_title` / `header` | HTML 标题、页眉文字；页眉可包含 `&nbsp;` 控制留白。 |
| `cover` | 封面：`top`、`title`、`subtitle`、`types`（字符串数组）、`coverage`（数组）、`basis`、`footer`。 |
| `metadata` | PDF/Word 标题、主题、作者、关键词与 DOCX 中间稿元数据。 |
| `front_matter` | 正文前的 Markdown 文件列表，例如使用说明与速览。 |
| `part_one_title` | 章节精讲总标题；会与首个一级标题排在同一页。 |
| `chapters` | 正文章节 Markdown 文件名（不含 `.md`），按顺序生成。 |
| `topics` | 可选附加专题 Markdown 文件数组；无专题写 `[]`。 |
| `appendix` | 附录 Markdown 文件列表。 |
| `overview_title` | 目录后方的结构总览标题，也是导出器定位目录结束的标记，请保留。 |
| `overview_rows` | 结构总览表：第一行为表头，固定 3 列；题量需自行与 JSON 同步。 |
| `parts` | 启用的题型键：`terms, choice, fill, short, essay, calc, synth, tf, draw`；`choice` 同时输出单选和多选。 |
| `parts.<键>` | 各部分的 `title`、`note`；`terms`/`short` 还有分组 `groups: [[起始题号, 结束题号, 小标题], ...]`；`choice` 有 `single_title`、`multi_title`。 |

### Markdown 写法

章节与附录由 `tools/layout.py::parse_generic` 解析，推荐使用：

```markdown
# 第一部分标题            # 由配置生成，不写进章节md
## 一、本章逻辑框架       # H2 小节
### 1. 一个具体考点       # H3 考点
普通段落支持 **粗体**；普通加粗适合概念名、关键条件。

- 这是一个普通要点，适合分点解释、例题步骤。
- 【必背】仅给真正必须优先记住的定义、判据或公式。
- 【辨析】易混点。
- 【注意】条件与口径提醒。

> 浅蓝说明框：适合放资料依据、范围、题前要求或方法提示。

| 表头1 | 表头2 | 表头3 |
|---|---|---|
| 行1 | 内容 | 说明 |
```

- 行首或行内的 `【必背】` 使用红色浅底，`【易错】/【辨析】/【注意】` 使用橙色浅底，`公式：`/`结果：`等有约定配色；其他行首彩色标签见 `layout.py::LABELS`。
- 红色必须克制且有语义：个别高度凝练的结论用 `【必背】`；解释、推导、普通概念不要再全部标红。
- 表格用于对照、数据、速查，不要把整段讲义塞进一列；过长单元格会降低打印可读性。
- 数学式可用 Unicode 符号与上下标；部分变量下划线会在 HTML 中转为真下标，发布前请目视检查公式。
- 不要用原始 HTML/JavaScript 编写内容；仓库以 `project.json`、Markdown、JSON 为源。

### 题库 JSON 字段

所有文件均为 UTF-8 JSON，顶层是数组，顺序即 `1.` 开始的编号；不要在 JSON 中写注释。

| 文件 | 每题字段 | 说明 |
|---|---|---|
| `q_terms.json` | `{"term","a","tip"}` | 名词；答案、辨析。 |
| `q_single.json` / `q_multi.json` | `{"q","opts","ans","exp"}` | 恰好 4 个不同选项；单选 `ans` 为一个 A–D 字母，多选为至少两个不重复字母（按字母顺序）。 |
| `q_fill.json` | `{"q","ans","exp"}` | 题干用连续下划线 `____` 表示空；答案与解析紧跟题干。 |
| `q_short.json` | `{"q","a","tip"}` | `a` 是答案段落字符串数组；`tip` 是答题提示。 |
| `q_essay.json` | `{"q","a","tip"}` | 同上；用于论点更完整的论述题。 |
| `q_calc.json` | `{"q","formula","steps","answer","tip"}` | 三个数组/字符串分别是公式数组、编号步骤数组、最终结果、易错提醒。 |
| `q_synth.json` | `{"q","template","answer","tip"}` | `template` 是解题思路列表，`answer` 是分点参考作答段落列表。 |
| `q_tf.json` | 数组 `[题干, true/false, 理由]` | 布尔值决定“正确/错误”的符号与文字，`理由` 写成一句依据。 |
| `q_draw.json` | `{"q","draw","conclusion","tip"}` | `draw` 是画法/标注步骤数组，另含结论和易错（判分）提醒。 |

示例片段：

```json
{"q":"下列哪项最接近可执行目标？","opts":["选项A","选项B","选项C","选项D"],"ans":"C","exp":"C包含行动、标准与期限；其余只有愿望。"}
```

写入时还需同步：各部分标题里的题数、`overview_rows` 的体量、`tests/test_schema.py` 的示例计数（如改的是本仓库原示例）。引擎不会替你自动完成这些人工文字。

## 版式与写作规范

这是一套**白底、纸面优先**的教学资料风格，而不是满页彩卡：

1. **层级靠标题和留白**：藏蓝一级标题带细蓝线；H2/H3 字号递减；正文宋体类衬线、1.5 倍行距为阅读主体。
2. **正文先清楚，再上色**：普通解释黑色；概念名可加粗；真正必须背的才用红色强调。红色【必背】普通句自动只加粗冒号前的概念名，解释继续用常规字重。
3. **语义色一致**：绿色 = 答案/结论，蓝色 = 解析，紫色 = 公式，橙色 = 易错/条件/口径，浅蓝说明框 = 方法提示。不要同一颜色在不同章节反复改义。
4. **每题答案放题后**：选择题先四选项后答案+解析；简答/论述先题后参考答案与提示；计算题公式→步骤→结果→易错。不要把答案集中放在书末而不在题后核对。
5. **一道题和所属标题尽量整组换页**：HTML 阶段将题干、选项、答案、解析包为 `.qgroup`；H2/H3 与紧随内容包为 `.keephead`，使用 `break-inside: avoid`，防止孤题干、孤答案标签。
6. **接受适度留白**：防拆组可能让页底留白，这是纸面清晰的可读性取舍；若内容过大无法装进一页，应裁成两道小问或调整结构，而不是把答案拆开。
7. **先验算再成稿**：校验器不懂学科，不会替你发现公式量纲、数值、事实、题干歧义或版权问题。作者必须独立验算并人工复核样张。

## 验收器实际检查什么

`tools/validate.py` 对生成后的 PDF 与其内部构建记录做检查：

- PDF 总页数与导出记录一致；每个目录条目按对应页码确实找到标题；
- 所有识别为编号题干的文本（含 `1.` 前缀）都能在某一整页完整提取，防止题干跨页；
- 题头总数等于各题库 JSON 的条目总数；
- “第三部分”中的每道选择题有且仅有 4 个选项且在答案/解析之前出现；单选和多选都由相同规则检查；
- PDF 中替换字符（U+FFFD）数为 0；
- PDF 元数据标题等于 `project.json.metadata.title`，最后打印 SHA-256。

它**不**检查：内容正确性、答案是否真的正确、来源授权、题目标注的题型数是否与 `overview_rows` 一致、表格可读性、打印色彩。发布前仍需人工审校。

## 已知限制

- **平台**：v1.0.0 仅实测 Windows 10/11 + Microsoft Edge 的打印流程；Linux/macOS 未测试，Edge 定位及中文字体搭配可能需要移植。
- **字体**：PDF 依赖本机中文字体和浏览器版本。未装相应字体时即使生成成功也可能出现替代字体、分页变化或方框；机器未随仓库分发字体。
- **无内容生成**：仓库不调用大模型，也不自动从课件抽取知识、求解或保证试题原创性；内容生成与核实是使用者的责任。
- **校验非万能**：自动校验针对结构，不能替代学科审稿、数值复算、版权审查与打印打样。
- **页数会变化**：增加文案、改题量、换字体或浏览器版本都可能改变页数和留白。README 的 22 页是原始示例实测值；用 `verify_reference.py` 比文字而非字节/页数的跨环境兼容承诺。
- **超长题**：极长且必须整组不拆的题可能超过一页导致留白或溢出边缘；请拆成子题或适量精简。
- **Word 中间稿**：`build/book.docx` 用于结构化转换，最终交付以 HTML/Edge 打印的 PDF 为准，不承诺 Word 手工编辑后的样式回流。

## 隐私、版权与内容声明

- 本仓库所有示例内容为原创虚构，人物“小岚”和所有数值仅用于演示，不是真实课程、研究数据、考试范围或押题。
- 开源不代表可复用他人课件/真题。使用者应确保输入合法、引用适当、输出符合学校/机构要求。
- 不要在 issue、邮件、PR 或公开 fork 中提交个人数据、未授权课件、内部题库或真题回忆。
- 仓库仅含代码、原创示例、预览图和来源清楚的自动生成示例 PDF；没有外部下载的教材、教师讲义、课件或题库。

## 贡献

欢迎改进字体/平台适配、分页健壮性、可访问性和文档。请先读 [CONTRIBUTING.md](CONTRIBUTING.md) 与 [CODE_OF_CONDUCT.md](CODE_OF_CONDUCT.md)。一般变更跑 `python -m unittest discover -s tests -v`；涉及生成结果的变化需说明环境并重新产出自编示例，公开 PR 不要带入私密学科资料。

## 许可证

代码、文档与原创示例按 [MIT License](LICENSE) 发布。第三方 Python 包、Microsoft Edge、系统字体不在本仓库内，也各自遵循其许可证；MIT 不授予这些第三方组件的权利。

---

English overview: [README.en.md](README.en.md). Version history: [CHANGELOG.md](CHANGELOG.md).
