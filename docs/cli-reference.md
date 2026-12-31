# Academic DOCX Kit 详细参数与进阶参考（按需懒加载，平时无需全文读入）

日常选命令优先执行 `./adk caps` 或 `./adk caps --name <能力ID>`（单行紧凑 JSON）。本文件仅在需要查询具体 spec 字段时阅读对应小节。

## 目录
1. 高频标准流程与示例（formula / tables / split-table / text / 图片中文化 / style）
2. 新增通用模块（layout / citations / refs-check / achievements）
3. 学位论文项目专属确定性流水线（main_pipeline / thesis_ops patch/verify）

---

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


## 新增通用模块（adk 原生子命令）

### 7. 能力目录渐进式查询（最优先执行的发现入口）
```bash
python3 "$SKILL_DIR/adk" caps                      # 全部能力的 id + 一行用法（<2KB）
python3 "$SKILL_DIR/adk" caps --name layout        # 单能力详情（含准出门禁说明）
```

### 8. 题注与图片紧凑排版（layout）
```bash
python3 "$SKILL_DIR/adk" layout -i in.docx -o out.docx --spec '{
  "color": "000000", "line": 240, "line_rule": "auto",
  "remove_highlight": true, "adjacent_zero": true, "image_para_after_zero": true,
  "trim_images": {"enabled": true, "threshold": 245, "pad_px": 6, "min_margin_px": 12}
}'
```
- 自动识别 `图 x.y`/`表 x.y` 或样式名为 `图题注`/`表题注`（兼容 WPS 重存后的数字 styleId）。
- 图题注在图片下方：图题注 `before=0` 且图片段 `after=0`；表题注在表格上方：表题注 `after=0`。
- 白边裁剪只处理内嵌 PNG/JPG/JPEG，不动 EMF/WMF/SVG 或已有 `a:srcRect` 的图片；保持物理宽度 `cx` 不变、高度 `cy` 按比例缩放，绝不拉伸变形。
- 落盘前必须通过 `verify_docx`（ISO XSD + `m:t` 数学守恒）才原子替换输出。

### 9. 上标引文与跨 run 安全替换（citations）
```bash
python3 "$SKILL_DIR/adk" citations -i in.docx -o out.docx --manifest '{
  "ops": [
    {"op": "replace_plain_span", "para_contains": "定位短语", "old": "跨run旧文", "new": "新文"},
    {"op": "insert_sup_cite", "para_contains": "定位短语", "anchor": "引文点前的锚点文字", "nums": [3, 1, 2], "occurrence": 1}
  ]
}'
```
- `nums` 自动排序压缩：`[1,2,3,7,9,10,11]` → 上标 `[1-3,7,9-11]`。
- 遇到 `m:oMath`/`m:oMathPara`/`hyperlink`/`sdt` 边界自动断开分组，绝不跨越公式合并文本；锚点缺失或重复命中未指定时直接报错且不落盘。

### 10. GB/T 7714 参考文献格式准出（refs-check）
```bash
python3 "$SKILL_DIR/adk" refs-check -i out.docx --heading 参考文献 --expected-count 92 --report /tmp/refs.json
```
- 检查 `[n]` 是否严格从 1 连续递增、文献类型标识 `[J]/[C]/[D]/[M]/[EB/OL]` 等是否存在、是否含 4 位年份、规范化标题指纹是否重复、总数是否等于 `--expected-count`。任一不满足返回非零退出码。

### 11. 攻读学位成果页结构化重建（achievements）
```bash
python3 "$SKILL_DIR/adk" achievements -i in.docx -o out.docx --spec spec.json
```
`spec.json`：
```json
{
  "heading": "攻读硕士学位期间取得的研究成果",
  "end_regex": "^\\s*致\\s*谢",
  "self_name": "Beilin Xu",
  "sz": 21, "line": 240, "line_rule": "auto",
  "items": [
    {"authors": ["Full Name A", "Beilin Xu"], "body": "Title[J]. Ocean Engineering, 2025, 300: 1-12.", "tag": "（第二作者，Q1，IF: 8.1）"},
    {"text_segments": [["手工分段文本，", false], ["Beilin Xu", true], [" 等.", false]]}
  ]
}
```
- 自动将 `self_name` 对应作者的 run 加粗（其余不加粗）、全名连排、追加指标/CCF 括号标签、清除新段落高亮与底纹；保留原节 `sectPr` 分节符并通过 XSD+数学守恒后原子输出。

## 学位论文项目专属流水线（bh_final_essay）
当工作目录为 `bh_final_essay` 且处理 `硕士学位论文-徐贝林` 系列稿件时，优先用以下已绑定 37 项内容与版式门禁的入口，而非手工拼装上述子命令：

```bash
# 一词/短语纯文本增量修改（默认目标为正式稿；自动锁检测/外部篡改检测/去重备份；37门禁+XSD+页码不变校验；失败零污染）
python3 work_edit/final_ref_format/scripts/thesis_ops.py patch --find 旧文本 --replace 新文本

# 免重建全门禁复检（PDF 渲染缓存+单遍 PDF 模型缓存命中时约 1s）
python3 work_edit/final_ref_format/scripts/thesis_ops.py verify

# 全量确定性重建（默认继承上次页码种子，仍执行不动点校验；--cold 强制无种子冷启动；--full 输出旧版冗长 JSON）
python3 work_edit/final_ref_format/scripts/main_pipeline.py [--cold] [--full]

# 多操作合并一次补丁（推荐：把多处文本修改写进同一个 JSON，一次调用完成）
python3 work_edit/final_ref_format/scripts/thesis_ops.py patch --spec '[{"find":"...","replace":"...","count":1}]'
```

共享底座 `adk/fast_exec.py` 也可被任意新项目脚本 import：
- `PdfRenderCache(cache_dir)`：按 docx SHA256 缓存 LibreOffice PDF，跨进程 `flock` 防并发损坏，命中即复制。
- `get_pdf_model(pdf_path)`：一次 `pdfminer.extract_pages` 同时产出段落/字符行/图片 bbox 并磁盘缓存，替代多次重复解析。
- `StateGuard(state_path, backup_dir)`：识别外部软件重存导致的 sha 变化（`external_modified`）、按内容去重备份（`backup_once`）。
- `replace_text_in_docx(src, dst, old, new, expect_count=1)`：lxml 定位校验后做原始字节 splice，未改动的 XML 字节 100% 不变。
