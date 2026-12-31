---
name: academic-docx-kit
description: 面向中文学位论文与期刊论文的 Word（.docx / OMML）排版与写作工具箱。用于公式自动断行、编号严格右对齐、“符号=”首行左对齐、三线表与表宽自适应单行、多工况表拆分与自动重编号引用同步、英文图片中文化并写回、正文/题注/表头批量修改、参考论文写作 DNA 蒸馏与去代码化文风准出，以及自包含 ISO XSD 与数学内容守恒校验。全程不打开 Word/WPS，命令行 PDF 闭环验证，低 Token 消耗。
---

# Academic DOCX Kit 技能规程

## 启动与定位

本技能根目录记为 `SKILL_DIR`（即本文件所在目录）。所有命令默认通过免安装入口调用：

```bash
python3 "$SKILL_DIR/adk" <子命令> ...
```

首次使用若提示缺 Python 依赖，运行 `bash "$SKILL_DIR/install.sh"`（仅在依赖缺失时安装；也可 `install.sh --venv` 创建独立环境）。
公式 PDF 准出闭环需要 LibreOffice（`soffice`）命令行；视觉抽查 PNG 需要 `pdftoppm`（poppler，可选，缺失时自动跳过截图但几何准出仍执行）。

## 不可违反的执行纪律

1. **绝不打开 Microsoft Word 或 WPS 界面**做保存、打印或 AppleScript 操作。渲染验证只用 LibreOffice headless 转 PDF。
2. **绝不覆盖原稿**：永远给不同的 `--input` 与 `--output`（所有模块强制检查两者不同）。覆盖已有交付路径前确保有备份（各流水线默认自动备份到 `backups/`）。
3. **不把 XML 读进上下文**：用 `inspect`（带 `--max-chars`）或写 Python 脚本提取需要的几条数据；详细 JSON 报告写 `--report` 落盘。
4. **未过准出不交付**：每个模块都在内存/临时文件验证通过后原子落盘。若返回 `FAIL` 或 `ok=false` / `pass=false`，先分析失败原因再调整参数重跑，不要跳过校验直接交付。
5. **交付后提醒用户**：若用户曾在 WPS/Word 打开同名旧文件，先关闭旧标签页且不保存再重开，并更新域（全选后 F9）。

## 任务路由表（选对子命令，一次跑对）

| 需求场景 | 命令 / Python API | 核心保证与准出 |
|---|---|---|
| 公式编号右对齐、长公式断行、首行“符号=”左对齐、公式超宽越界 | `formula`（`adk.formula_pipeline.run_formula_pipeline`） | 三栏无边框表、原生 `m:oMathPara` 显式 `m:jc`、闭环实测净白隙与最宽行余量、`m:t` 100% 不变 |
| 三线表、表宽自适应、同一格文字一行、表头跨页重复 | `tables`（`adk.tables_docx.format_tables`） | top/bottom 线 + 首行栏目线、去竖线、列宽按内容权重分配、noWrap、零首行缩进、自动跳过公式表 |
| 一张多工况表拆成 N 个独立编号子表（如按工况 1/2/3） | `split-table`（`adk.split_table_docx.split_tables`） | 数据行 100% 守恒、后续表号顺序重编、正文引用单遍替换不级联、提示更新 SEQ/TOC 域 |
| 正文段落/局部短语/题注/表头/图片部件批量替换 | `text`（`adk.text_docx.run_text_manifest`） | 只改非数学 `w:t`、`m:t` 守恒、EMF/PNG 格式护栏、内容哈希缓存命中 ~5ms、防篡改 |
| 图片上有英文标签需改中文并替换回 Word | `media` → `raster` → `text`（或源码重画后用 `replace_media`） | 有源工程优先改源码；无源码走 OCR 缓存+像素护栏（保护区零像素差） |
| 蒸馏参考论文写作风格并对当前稿做去代码化/文风准出 | `style-distill` + `style-check`（`adk.style_gate`） | 只存统计与词频白名单（不存原文段落）、拦 `snake_case`/`camelCase`/`twips` 等代码词、超长句 |
| 自包含 XSD + 书签/域/图片关系/数学守恒校验 | `verify`（`adk.verify_ooxml.verify_docx`） | 内置 Apache-2.0 ISO XSD，MCE 预处理，单次约 0.15–0.3s |
| 按编号/子串找段落（低 Token 查询） | `inspect` | 默认返回受 3000 字符预算截断的短列表 |

## 高频标准流程与示例命令

### 1. 公式排版闭环（最常用）

```bash
python3 "$SKILL_DIR/adk" formula \
  -i baseline.docx -o thesis_formula_fixed.docx \
  --spec '{"number_mode":"preserve"}' \
  --work-dir /tmp/adk_f_work --max-iter 6
```

- 默认 `number_mode: "preserve"` 保留原有编号文本（支持 `(2.1)`、`（2.1）`、`(1)` 等编号段；原缺编号的独立公式自动补标准 `(章.序)` 编号）。若希望全篇按章连续重编为 `(2.1)..(2.19)`，传 `{"number_mode":"sequential"}`（注意正文若按编号交叉引用，sequential 重编后要核对引用）。
- 默认自动检测公式段：body 直属 `<w:p>`、含数学文本且非数学文本只含编号（或空且 `allow_unnumbered: true`）、不在已有表格内（重复运行不会嵌套表）。
- 常用 spec 覆盖键：
  - `num_pattern`：自定义编号正则（默认匹配 `(章.序)` 或 `(序)`）。
  - `left_align_sym_eq`：默认 `true`，首行去空白以 `=` 结尾的多行公式全部行严格左对齐（原生 `m:jc=left`），整体块居中。
  - `sz_pt`：默认 `12.0`（正文小四对应公式字号）；`limit_tw`（默认 5800）、`inner_limit_tw`（5600）、`nary_limit_tw`（4400）可在版心宽非标准时由 `scale = text_width/9070` 自动缩放，无需手动调。
  - `overrides`：`{"(4.27)": {"limit": 5000, "nary_limit": 4000}}` 单独给某式指定预算（闭环也会自动写）。
  - `render_qa`：默认 `true`，在 `<work_dir>/qa_pages/` 输出 110dpi 页面 PNG。闭环返回后，**用视觉工具抽查最宽与左对齐的 3–6 张图**确认美观即可，不必全看。

### 2. 三线表 + 表宽自适应单行 + 自动跳公式表

```bash
python3 "$SKILL_DIR/adk" tables \
  -i step1.docx -o step2.docx \
  --spec '{"chapter": 4, "font_size_pt": 10.5, "strict_no_overflow": false}'
```

- 选择器三选一：`chapter: 4`（选 `表 4.` 开头题注下的表）、`caption_regex`（正则）、`table_indices`（body 直属表 0-based 索引）。
- 默认 `border_top_sz=12`（1.5pt）、`border_bottom_sz=12`、`border_header_sz=4`（0.5pt），竖线全 `nil`；首行 `tblHeader` 跨页重复、所有行 `cantSplit`。
- 列宽按各列最大字符视觉权重（CJK=1、ASCII≈0.55、上下标/空格折算）分配版心宽；若返回 `overflow_risk_count > 0`，说明某些格在指定字号下单行偏紧，可设 `font_size_pt: 10.5` 或查看报告中的具体单元格，不要盲目强压。

### 3. 表格按工况拆成独立编号子表

```bash
python3 "$SKILL_DIR/adk" split-table \
  -i step2.docx -o step3.docx \
  --spec '{
    "caption_match": "表 4.7  离线最优决策变量与成本率",
    "group_by_col": 0, "groups": "auto", "drop_group_col": true,
    "self_ref_policy": "keep"
  }'
```

- `groups` 也可显式写 `[{"label": "工况 1", "value": "工况 1"}, ...]`；或用 `row_ranges: [[0,2],[2,4]]`（相对不含表头的数据行区间）按行拆。
- `captions` 可显式给新题注数组；不给则自动生成带组标签的新题注。
- 编号规则：原 `表 X.Y` 拆成 K 个 → `X.Y … X.(Y+K-1)`；同章后续未拆表序号整体后移 K−1；跨章不动。正文引用单遍正则替换绝不级联（如 `表 4.8`→`表 4.10` 不会再被二次加 2）。
- `self_ref_policy`：对指向被拆原表的引用，`keep`（默认，保持指向首个同号子表）/`first`/`range`（改成区间如 `表 4.7–4.9`），也可用 `ref_overrides` 精确指定。
- 若返回 `ref_fields_notice: true`，提醒用户在 Word/WPS 里按 F9 更新目录/自动编号域。

### 4. 文本、题注、表头、图片写回（带缓存）

```bash
python3 "$SKILL_DIR/adk" text -i step3.docx -o step4.docx --manifest manifest.json
```

`manifest.json` 常用操作：
- `{"op": "replace_paragraph", "para_id": "0A1B2C3D", "new_text": "润色后的中文段落。"}`（**段落含公式时拒绝整段覆盖**；纯文本段保留 runs）。
- `{"op": "replace_span", "contains": "定位短语", "old": "旧词", "new": "新词", "count": 1}`（含公式段也安全，只动非数学 `w:t`）。
- `{"op": "replace_caption", "old": "表 4.7  旧题注", "new": "表 4.7  新题注"}`。
- `{"op": "replace_table_headers", "caption_match": "表 4.1", "headers": ["工况", "阈值", "成本率"]}`。
- `{"op": "replace_media", "target_part": "word/media/image12.png", "source": "cn.png"}`：强制同后缀同格式（PNG→PNG、JPG→JPG），像素与 DPI 不低于原图；若原图是 `.emf/.wmf` 要换 PNG，加 `"allow_part_rename": true`（自动新建正确扩展名部件、改 rels 与 `[Content_Types]`，不把 PNG 字节灌进 `.emf`）。

### 5. 图片中文化推荐流程（低 Token）

1. 若图片由 Python/MATLAB/PPT 绘制：优先改源码中的标签为中文字体并重导出 300dpi 图片，再用 `text` 的 `replace_media` 写回。
2. 只有位图无源码：
   - `./adk media ingest 原图1.png --id 图2-2 --report /tmp/media_ingest.json`（macOS 本地 Vision OCR，内容哈希缓存）；
   - `./adk media sheet --pending --output /tmp/pending.jpg`：**只看这一张拼贴图**审核标签与擦除范围；
   - 用 `media review` 记录审核备注（换路径也继承缓存）；
   - 写 `raster` 清单（设 `protect` 保护区、`erase` 擦除矩形、`background_guards` 背景色护栏、`labels` 中文文字与 `bounds`），跑 `./adk raster manifest.json`——像素护栏确保保护区 0 差异、中文不越界；
   - 用 `text` 的 `replace_media` 写回文档。

### 6. 写作风格蒸馏与去代码化准出

```bash
python3 "$SKILL_DIR/adk" style-distill -r 参考论文A.docx -r 参考论文B.docx -o /tmp/style_profile.json
python3 "$SKILL_DIR/adk" style-check -i 当前稿.docx --profile /tmp/style_profile.json \
  --spec '{"include_regex": "paraId|twips|eqArr|code"}' --report /tmp/style_issues.json
```

- 硬违规（默认要求 `hard_violations == 0` 才 `pass`）：`snake_case`（豁免 `x_1` 类数学下标）、`camelCase` 代码标识符（如 `paraId`, `eqArr`）、内置代码/排版词表（`twips`, `dxa`, `tblPr` 等；`Python`/`MATLAB` 默认豁免）、超过 `max_sentence_chars`（默认 180）的超长句。
- 参考论文中出现过的英文 token 自动加入白名单（如 `PCA`, `Hankel`, `DIPR`），所以专业缩写不会被误伤；`extra_whitelist` 可手动补充。
- `top_issues` 最多返回 8 条且每条 ≤80 字，省 Token；需全部问题列表时用 `--report` 落盘后用脚本统计类型。

## 验收基线（所有改动完成后统一执行）

```bash
python3 "$SKILL_DIR/adk" verify -i 最终稿.docx --baseline 修改前稿.docx --expect-math-unchanged
```

返回 `PASS cmd=verify ... math_equal=True` 且 `xsd_new=0 sem_new=0` 方可交付。

## 自检与演示

不确定环境是否正常时，运行仓库自带合成数据演示（约 3–10 秒，无需任何外部文件）：

```bash
python3 "$SKILL_DIR/examples/demo_all.py"
```
