# AGENTS.md — 给 AI 智能体的执行纪律（必读）

本仓库的所有 DOCX 处理都设计为**低 Token、确定性脚本优先、零 GUI 自动化**。请严格遵守以下纪律，不要把人类手工点软件那套搬回来：

## 1. 严禁事项（红线）
- **严禁打开 Microsoft Word 或 WPS 界面做排版/保存/打印**。不要使用 AppleScript 控制 Word/WPS，不要模拟鼠标键盘，不要打开打印面板截图。
- **严禁用 LibreOffice 替代 Word 验证 PPT 的最终还原效果**；`render-ppt` 仅用于 PPT 预览缓存。
- **严禁把解包后的整个 `word/document.xml` 或完整 XML dump 读进上下文**（一次就是几万 Token 且极易撑爆窗口）。查段落一律用 `./adk inspect` 并限制 `--max-chars`。
- **严禁原地覆盖用户唯一的原稿**。所有入口函数和 CLI 都拒绝 `--input == --output`，你也不要手动绕过它去复制覆盖而不留备份。
- **严禁在未通过准出前把候选稿交付给用户**。`ok=False` / `pass=False` 就必须先定位原因或调参循环，直到全过。

## 2. 推荐标准工作流
1. **备份**：涉及已有稿件修改前，先复制一份到项目的 `backups/` 目录（公式闭环内置 `backup=True`；手工流程请显式 `cp` 备份）。
2. **精确定位**：`./adk inspect -i 稿件.docx --contains "关键词" --max-chars 2000` 或 `--para-id` 获取段落定位与短摘要；需要全量明细时加 `--report /tmp/r.json` 落盘后用脚本处理，只把统计/前几项读进上下文。
3. **写 JSON 清单/规范**：把复杂参数写进临时 `.json` 文件传给 `--spec` / `--manifest`，避免命令行里拼几百字转义字符串。
4. **执行 CLI**：优先用 `./adk`（免安装）或 `python -m adk.cli`（`pip install -e .` 后直接用 `adk`）。终端默认只回传一行紧凑摘要。
5. **严格验收**：用 `./adk verify -i 新稿.docx --baseline 原稿.docx --expect-math-unchanged` 做自包含 ISO XSD + 书签/域/关系守恒 + `m:t` 逐字相等校验。
6. **视觉抽查（仅必要时看少量图）**：公式闭环会自动在 `work_dir/qa_pages/` 渲染 110dpi PNG。只挑最宽/最复杂/左对齐的几页用视觉工具查看；不要把几十页图一次性全塞进上下文。`style-check` / `text` 等确定性检查不需要逐张看图。
7. **交付提醒**：如果用户可能在 WPS/Word 中打开了同名旧文件，明确提醒用户：**先关闭旧标签页且不保存，再重新打开新文件**，并按 `Ctrl+A` → `F9`（Mac 上 `Fn+F9`）更新目录与域。

## 3. 速度与 Token 优化经验
- 公式宽度问题优先让 `formula` 闭环自动调参（`--max-iter 6`），不要自己写多轮 XML 补丁循环。
- 图片英文改中文：有源 Python/MATLAB/PPT 工程时**优先改源码重画**（最干净）；无源码时用 `media ingest` → `media sheet --pending`（只看一张拼贴图）→ `media review` 记结论 → `raster` 像素护栏渲染 → `fast-pipeline` 或 `text`（`replace_media`）写回。已审核过的图片结论有内容哈希缓存，绝不重复 OCR/重看原图。
- 风格润色：先用 `style-distill` 生成画像（只一次），再对段落改写用 `style-check` 机检硬违规；模型只在 `style-check` 报出的具体段落上做定点修改，不要每次全文重新通读润色。

- **能力发现先查 `caps`，不读 README/SKILL 全文**：先跑 `./adk caps` 或 `./adk caps --name <id>`；确需某模块具体字段时再读 `docs/cli-reference.md` 对应小节。
- **缓存与增量优先**：重复渲染同一 docx 必须走 `adk.fast_exec.PdfRenderCache`（按内容 SHA256 命中）；同一 PDF 的页数/行 bbox/图 bbox 检查统一用 `get_pdf_model` 单遍解析缓存，禁止每个检查函数各自 `extract_pages` 一遍。学位论文项目的局部纯文本改动优先用 `thesis_ops.py patch`（自动全门禁+页码不变+失败回滚），多处改动用 `--spec` 合并为一次调用；仅页码变化/跨 run 结构改动才跑全量重建。
- **原子替换与外部篡改防线**：覆盖用户正式交付稿前检查 Office 锁文件（`~$...` / `.~lock...#`）与 `StateGuard` 记录的 sha；检测到外部修改默认拒绝覆盖并先做内容去重备份，除非用户明确确认在其手改基础上叠加。
