# academic-docx-kit

面向中文学位论文与期刊论文的 **Word（DOCX / OMML）排版、图表中文化与写作准出工具箱**。既可以作为 Python CLI 使用，也可以直接作为 AI 编程助手的 **Agent Skill（`SKILL.md`）** 加载，实现“即开即用、高速、低 Token 消耗、完全复现”。

## 核心能力一览

- **公式排版闭环（`formula`）**
  - 三栏无边框固定布局表（左留白 / 中栏公式 / 右栏独立编号），总宽严格等于版心宽；编号在右栏单元格右对齐且垂直居中，**从结构上杜绝长公式把编号挤到下一行居中**。
  - 原生 `<m:oMathPara>` 并显式写 `<m:jc>`，覆盖文档全局 `defJc=centerGroup`——解决 WPS/Word 把独立公式段强制居中的问题。
  - 自校准 12pt 几何宽度模型（积分上下限纵向叠放、上下标共享宽度、括号实宽）+ 词法块合并 + **动态规划全局最优断行**（`m:eqArr`），不拆函数名与参数、不拆积分系数与积分号、不出现孤立 `+` 或裸 `P` 行。
  - 超宽求和体 `nary/m:e` 与扁平条件大括号内部窄化；既有分段矩阵分支只按逗号拆，保证分支完整。
  - 首行“**符号=**”规则自动触发逐行左对齐（行间左端严格齐平、整体块居中、行间 `keepNext` 防跨页）。
  - 无头 LibreOffice 命令行转 PDF + `pdfminer` 逐字符实测做**严格准出闭环**，自动为 Word/WPS 比 LibreOffice 宽的排版留足宽度余量（默认最宽单行 ≤ 版心约 65%），不达标绝不交付。
- **三线表与表宽自适应（`tables`）**
  - 三线表边框（上下粗线 + 表头栏目细线、竖线全清）、列宽按内容视觉权重自适应分配版心宽、单元格 `noWrap` 单行显示、去 `tcFitText`、清首行缩进、跨页重复表头与防跨页断行。
  - 自动跳过公式布局表，不碰数学内容；超宽风险如实报告（可配 `font_size_pt` 或 `strict_no_overflow`）。
- **表格拆分与智能重编号（`split-table`）**
  - 按列值分组（如工况 1/2/3）或按行区间拆成独立编号子表，可去掉冗余分组列、继承样式模板表。
  - 先定位后拆分再统一改号：同章后续表号整体后移、正文引用**单遍正则替换绝不级联**，支持 `keep` / `first` / `range` 自引用策略与精确替换字典；拆表前后数据 100% 守恒。
- **位图英文中文化与写回（`raster` / `media` / `text`）**
  - 图片像素护栏（保护区逐像素相同、擦除区外 0 差异、中文不越界不重叠、不降低 DPI 与原图尺寸）；macOS 本地 Vision OCR 内容哈希缓存，只把待审核图片拼成一张联系表给模型看，大幅省 Token。
  - 媒体写回严格格式一致（PNG 不灌进 `.emf` 部件；`allow_part_rename` 可安全换格式新建部件并同步 rels 与 `[Content_Types]`），像素尺寸与 DPI 不低于原图。
- **批量文本事务与缓存（`text`）**
  - 正文段落、局部子串、题注、表头、图片的单次清单事务；只改非数学 `w:t`，`m:t` 逐字守恒；失败零半截落盘；SHA-256 输出防篡改缓存（二次运行毫秒级）。
- **写作 DNA 蒸馏与去代码化准出（`style-distill` / `style-check`）**
  - 从参考毕业论文蒸馏句长分布、常用学术连接词词频和**英文专业缩写白名单**（只存统计与词表，不存原文段落，保护隐私版权）。
  - 自动拦截 `paraId`/`eqArr`/`limit_tw`/`twips` 等蛇形命名、驼峰代码标识符与排版术语、超长句；参考论文里出现过的专业缩写（`PCA`、`Hankel` 等）自动豁免。
- **自包含 OOXML 校验（`verify`）**
  - 内置 Apache-2.0 ISO/IEC 29500 XSD schemas，自带 MCE 预处理（`mc:Ignorable` 词法作用域与 `mc:AlternateContent` 取 `Fallback`），无需安装任何特定插件。
  - 额外检查 `w14:paraId` 唯一、书签配对与位置、域代码 begin/end 平衡、关系 ID 与目标部件存在、`[Content_Types]` 覆盖，以及与基线对比的新增错误和 `m:t` 数学序列守恒。

## 快速开始（三种方式任选）

### 方式 A：免安装直接用（推荐）

仓库根目录自带可执行脚本 `./adk`：

```bash
git clone git@github.com:billy480/academic-docx-kit.git
cd academic-docx-kit
./install.sh                # 检查并补齐依赖（已装依赖则秒过）
./adk --version
python3 examples/demo_all.py # 一键全链路演示（约 3–10 秒，自带合成数据，无需外部文件）
```

### 方式 B：安装为命令行工具 `adk`

```bash
python3 -m pip install -e .
adk --version
```

### 方式 C：作为 Agent Skill 安装（给 Kimi / Claude Code 等使用）

将整个仓库放到智能体的 skills 目录（例如 `~/.claude/skills/academic-docx-kit` 或你的 Kimi skills 目录），并确保 `SKILL.md` 在目录根部。`SKILL.md` 与 `AGENTS.md` 已内置低 Token 操作纪律、路由表和准出阈值，模型加载后可直接按规程执行。

## 环境要求

- Python ≥ 3.10，依赖：`lxml`, `pillow`, `pdfminer.six`, `numpy`, `matplotlib`（见 `requirements.txt`）。
- **LibreOffice / `soffice`**：公式 PDF 实测闭环必需（macOS 默认路径 `/Applications/LibreOffice.app/Contents/MacOS/soffice` 会自动识别，也可用 `PATH` 里的 `soffice`）。全程无窗口无头运行，不打开 Word/WPS。
- **`pdftoppm`（poppler，可选）**：用于把准出稿含公式的页面渲染成 110dpi PNG 供抽查视觉美观；缺失时只跳过 PNG 渲染，不影响几何准出与 XSD 校验。
- **macOS Vision OCR（可选）**：仅 `media ingest` 图片 OCR 使用；不用 OCR 功能不需要 Swift。

## 统一 CLI 一览

所有命令都支持把复杂 JSON 参数写成文件传入（也可直接传内联 JSON 字符串）。默认标准输出只有**一行紧凑摘要**，详细数据只在显式给 `--report` 时写盘。

```bash
./adk verify        -i out.docx --baseline before.docx --expect-math-unchanged
./adk inspect       -i out.docx --contains "关键词" --max-chars 2000
./adk formula       -i before.docx -o out.docx --spec spec.json --work-dir /tmp/fw --max-iter 6
./adk formula-build -i before.docx -o out.docx --spec spec.json        # 只构建一次，不跑 PDF 闭环
./adk tables        -i before.docx -o out.docx --spec spec.json
./adk split-table   -i before.docx -o out.docx --spec spec.json
./adk text          -i before.docx -o out.docx --manifest manifest.json --report tx_report.json
./adk style-distill -r ref1.docx -r ref2.docx -o style_profile.json
./adk style-check   -i out.docx --profile style_profile.json --report style_report.json
```

图片与 PPT 相关直通命令（底层调用经过实战验证的 `thesis_fast` 隔离子进程，避免模块名冲突）：

```bash
./adk raster manifest.json --report raster_report.json
./adk media ingest 图1.png 图2.png --id 图1 --id 图2 --report ingest.json
./adk media sheet --pending --output pending.jpg
./adk media review 图1.png --note "标签审核结论" --tag cn_done
./adk media query --contains "剥离" --max-chars 1500
./adk fast-docx manifest_unpacked_dir.json --report tx.json
./adk fast-pipeline pipeline_manifest.json --report pipe.json
./adk render-ppt ...   # PPT 预览渲染（严禁当作 Word 验证）
```

### Python API 直接调用

```python
from adk.formula_pipeline import run_formula_pipeline
from adk.tables_docx import format_tables
from adk.split_table_docx import split_tables
from adk.text_docx import run_text_manifest
from adk.style_gate import distill_style, check_style
from adk.verify_ooxml import verify_docx

r = run_formula_pipeline("before.docx", "after_formula.docx", spec={"number_mode": "preserve"})
assert r["ok"]
v = verify_docx("after_formula.docx", baseline="before.docx", expect_math_unchanged=True)
assert v["ok"] and v["math_equal"]
```

## 规格参数速查

### `formula` 常用 `spec` 键

| 键 | 默认值 | 说明 |
|---|---|---|
| `number_mode` | `"preserve"` | 保留原编号文本；`"sequential"` 按章连续重编（注意核对正文引用） |
| `num_pattern` | `(章.序)` 或 `(序)` 正则 | 编号匹配正则，非数学文本完整匹配 |
| `allow_unnumbered` | `false` | 是否纳入无编号纯公式段（纳入后用 sequential 补齐或右栏留空） |
| `text_width_twips` | 自动读 `sectPr` | 版心宽（twips）；读不到默认 9070（453.5pt） |
| `col_widths` | 按比例 `(500, mid, 1100)` 缩放 | 显式三栏宽 `[左, 中, 右]`，和必须等于 `text_width_twips` |
| `sz_pt` | `12.0` | 公式与编号字号（磅），对应小四正文 |
| `limit_tw` / `inner_limit_tw` / `nary_limit_tw` | `5800` / `5600` / `4400`（随版心缩放） | 外层行预算 / 内层矩阵与条件行预算 / 求和体内部预算 |
| `left_align_sym_eq` | `true` | 首行“符号=”多行公式逐行左对齐（原生 `m:jc=left`） |
| `overrides` | `{}` | 按编号字符串覆盖单式参数，如 `{"(4.27)": {"limit": 5200}}` |
| `backup` | `true` | 若 `output` 已存在先备份到其所在目录 `backups/` |

`formula` 默认严格准出阈值（按版心比例 `scale` 自动缩放，均可用 `spec` 改）：

- 编号右缘与版心右界偏差 `≤ 10 twips`，且编号左缘在中栏右界右侧；
- 公式左墨迹 `fx0` 不越左版心（普通式 ≥540 twips 缩放值，左对齐式 ≥1000 twips 缩放值）；
- 公式右墨迹 `fx1` 距中栏右界至少 `180 twips`（缩放后）安全余量，绝不侵入编号栏；
- 单行最大墨迹宽 `max_line_w` `≤ 5900 twips`（缩放后）——为 Word/WPS 比 LibreOffice 宽 25%–40% 的排版预留硬余量；
- 公式与编号最小净白隙 `≥ 400 twips`（缩放后）；
- 编号相对公式块垂直居中（`require_num_vert`，默认 `true`）；
- `verify_docx` XSD 与语义零新增错误、全局 `m:t` 逐字等于基线。

### `tables` 常用 `spec` 键

- 选择器：`chapter`（如 `4`）、`caption_regex`（如 `r"^表\s*4\."`）、`table_indices`（0-based 列表）。默认跳过含数学对象的公式布局表（除非显式 `include_math_tables: true`）。
- 边框：`border_top_sz`（默认 `12`）、`border_bottom_sz`（`12`）、`border_header_sz`（`4`）。
- 宽度与字体：`width_mode`（`"dxa"` 默认或 `"pct"`）、`text_width_tw`（可选覆盖）、`cell_margins`（默认左右紧凑边距）、`font_size_pt`（默认 `null` 不改字号）、`min_col_tw`、`strict_no_overflow`（默认 `false`，超宽风险在返回 `overflow_risk` 如实列出）。

### `split-table` 常用 `spec` 键

- 支持顶层单表配置或 `{"splits": [...]}` 多表一次拆。
- 定位：`caption_match` + `match_type`（`"auto"`/`"exact"`/`"regex"`）或 `table_index`。
- 分组：`group_by_col` + `groups`（`"auto"` 或 `[{"label":...,"value":...}]`）或 `row_ranges`（相对不含表头数据行的半开区间）。
- 其他：`drop_group_col`（默认 `true`）、`captions`（可选显式新题注列表）、`caption_template`、`style_template_caption`、`self_ref_policy`（`keep`/`first`/`range`）、`ref_overrides`、`table_label_char`（默认 `"表"`）。
- 注意：若按列分组，请确保 `groups` 覆盖全部原数据行（工具会防呆拒绝静默丢行）。

## 实测性能基准（Mac，单进程无 GUI）

以下为实际测量数据（不同机器与文档复杂度略有浮动）：

| 操作 | 文档规模 | 耗时 |
|---|---|---|
| `verify` 自包含 XSD+语义+`m:t` 校验 | 真实硕论（61 张三栏公式表、百余页） | **0.15–0.32 s** |
| `inspect` 段落检索 | 同上 | **~0.025 s** |
| `text` 单次事务冷构建（含完整 XSD 与基线守恒） | 同上 | **~0.51 s** |
| `text` 第二次相同事务（哈希缓存命中） | 同上 | **~0.005 s** |
| `tables` 整章数据表三线表+自适应（9 张表） | 同上 | **~0.54 s** |
| `formula` 合成 6 式全流程闭环 | 含超宽积分/概率/分段矩阵 | **~2.2 s**（1 轮收敛） |
| `formula` 真实硕论 61 个公式全流程闭环 | 默认 `spec={}`，2 轮自动收敛 | **~25 s**（`maxlw=5221`，编号右缘偏差 ≤1 twip，`m:t` 100% 守恒） |

### 为什么比“让大模型反复改 XML/开软件看效果”省 Token 且稳定？

1. **一次脚本代替上百次对话往返**：构建、XSD、转 PDF、逐字符测量、参数微调全部在一个 Python 进程与 shell 循环里完成，每轮不经过 LLM。
2. **宽余量准出而非卡边**：不把公式排到刚好卡满中栏，而是把最宽单行限制在中栏宽度的约 65%–70%，使 Word/WPS 更宽的字体度量也有硬余量。
3. **跨引擎数学区对齐显式化**：显式 `m:oMathPara/m:jc` 消除全局 `defJc` 引起的引擎差异。
4. **内容与文件防篡改**：所有事务带输出 SHA-256 状态记录与乐观原文匹配，重复执行不会重复劳动，也不会越改越乱。

## 测试

```bash
# 核心公式/表格/文本/风格/端到端演示测试（纯 unittest 即可，24 项，全部用合成数据）
python3 -m unittest discover -s tests -p "test_*.py" -q

# 完整测试（需 pytest，共 54 项，另含 thesis_fast 像素护栏/缓存/OCR 安全测试，FakeOCR 注入）
python3 -m pytest tests -q
```

## 仓库结构

```text
academic-docx-kit/
├── adk                       # 免安装可执行入口（./adk）
├── install.sh                # 依赖检查与自检脚本（支持 --venv）
├── pyproject.toml            # pip install -e . 配置，安装后提供 adk 命令
├── SKILL.md                  # Agent Skill 规程（路由、命令、准出标准）
├── AGENTS.md                 # AI 智能体执行红线与低 Token 工作纪律
├── src/
│   ├── adk/                  # 核心模块（公式、表格、拆表、文本、风格、XSD 校验）
│   └── thesis_fast/          # 位图中文化像素护栏、OCR 缓存索引、PPT 预览、解包目录事务
├── schemas/                  # Apache-2.0 ISO/ECMA XSD schemas（含 LICENSE 与 NOTICE）
├── docs/                     # 公式版式标准与写作 DNA 风格指南
├── examples/demo_all.py      # 全链路一键演示（自带合成数据）
└── tests/                    # 全合成夹具单元测试与端到端测试
```

## 已知边界

- 公式断行只在最外层安全算符或因子边界进行，**绝不拆开单个分式 `m:f` 内部或删改任何数学字符**；若某稿存在单个极端超宽且内部无安全断点的分式，闭环会返回结构化 `ok=False` 而不会硬塞一版越界稿（此时建议人工微调该式换行结构后重跑）。
- 默认 `number_mode="preserve"` 不改动正文中的交叉引用编号；若你选择 `sequential` 对全文公式重编号，请同步核对正文 `式(x.y)` 引用。
- LibreOffice 对原稿 MathType 转换遗留的某些特殊前置上下标结构可能显示占位小方框 `□`，这是 LO StarMath 的显示特性，不影响 `m:t` 守恒，在 Word/WPS 中按原样显示。
- 若文档含 `SEQ` 自动题注域或 `TOC` 目录域，拆表工具会把新子表题注落成干净纯文本编号并在返回结果中标记 `ref_fields_notice=True`；交付前按 F9 更新目录/域即可。

## 许可证

本仓库自有代码采用 [MIT License](LICENSE)。随附的 XSD schemas 遵循 Apache-2.0（见 `schemas/LICENSE-Apache-2.0.txt`、`schemas/NOTICE.md`）。详见 [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md)。

## 能力目录与增量优化入口（2026-12 新增）

```bash
./adk caps                      # <2KB 紧凑 JSON 列出全部 18 项能力，支持 --name <id> 单查
./adk layout ...                # 题注纯黑/单倍行距/邻主体0磅/图片段后0磅/PNG白边安全裁剪
./adk citations ...             # 跨 run 安全文本替换与上标 [1-3] 引文插入（公式/超链接边界保护）
./adk refs-check ...            # GB/T 7714 文献[n]连续性/类型标识/年份/查重/总数准出
./adk achievements ...          # 成果页作者全名/本人加粗/标签括号重建（保留 sectPr）
```

- 共享执行底座 `adk.fast_exec`：PDF 渲染内容寻址缓存（`PdfRenderCache`）、PDF 单遍解析磁盘缓存（`get_pdf_model`）、外部篡改与 Office 锁检测及去重备份（`StateGuard`）、原始字节级 `w:t` 替换（`replace_text_in_docx`，未改 XML 字节零变化）。
- 精简操作卡见 `SKILL.md`；完整参数说明按需查阅 `docs/cli-reference.md`；智能体执行纪律见 `AGENTS.md`。
