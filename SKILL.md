---
name: academic-docx-kit
description: 中文学位/期刊论文 Word（.docx/OMML）低 Token 排版工具箱：公式右编号断行与“符号=”左对齐、三线表自适应与拆表重编号、题注纯黑单倍行距与邻主体0磅、图片白边裁剪、英文图中文化、跨run文本与上标引文、GB/T7714文献准出、成果页本人加粗排版、写作DNA蒸馏与ISO XSD/数学守恒校验。全程禁开 Word/WPS。
---

# Academic DOCX Kit（精简操作卡）

详细 spec 字段与示例按需读 `docs/cli-reference.md` 对应小节，**不要预读全文**。

## 启动与 5 条红线
- 免安装入口：`python3 "$SKILL_DIR/adk" <子命令>`（或 `./adk`）。缺依赖时运行 `bash "$SKILL_DIR/install.sh"`。PDF 闭环用 LibreOffice headless `soffice`。
1. **禁开 Word/WPS 界面**，禁用 AppleScript/鼠标键盘；只用 Python+lxml 改 OOXML、LibreOffice 命令行转 PDF、`pdfminer`/`pdftoppm` 验证。
2. **禁整份 XML 入上下文**：查段落用 `./adk inspect ... --max-chars 2000`；复杂参数写 `--spec`/`--manifest` JSON 文件。
3. **通用 adk 命令禁原地覆盖原稿**（`-i` 与 `-o` 必须不同，模块强制检查）；覆盖交付稿前先备份并查锁文件。
4. **未过准出不交付**：返回 `ok=false`/`FAIL` 必须修正重跑；写回函数均已内置 XSD+`m:t` 数学守恒后才原子落盘。
5. **外部修改保护**：若稿件可能被 WPS/Word 重存，先用 `fast_exec.StateGuard` 或 `./adk verify` 核对，禁止盲覆盖。

## 发现入口（替代通读文档）
```bash
./adk caps                 # 18 项能力 id+一行用法（<2KB）
./adk caps --name <能力ID>  # 查单能力用法与准出
```

## 任务路由表
| 场景 | 子命令 | 关键准出 |
|---|---|---|
| 公式右编号、断行、首行“符号=”左对齐、超宽 | `formula` | `m:t` 100% 不变；最宽行余量实测；抽查少量 PNG |
| 三线表、表宽自适应、格内单行 | `tables` | 三线边框；自动跳公式表；overflow 风险报告 |
| 多工况表拆成独立编号子表 | `split-table` | 行数据守恒；后续表号与正文引用同步不级联 |
| 正文/题注/表头/图片批量替换 | `text` | 只动非数学 `w:t`；媒体格式护栏；哈希缓存 |
| 题注纯黑、单倍行距、邻主体0磅、图段后0磅、去白边 | `layout` | XSD+数学守恒；不动矢量图/srcRect；宽不变高按比例 |
| 跨 run 短语替换、插入上标 `[1-3]` 引文 | `citations` | 绕开公式/超链接边界；锚点唯一性校验 |
| 参考文献 `[n]` 连续、类型标识、年份、查重、总数 | `refs-check` | 全项通过才退出码 0 |
| 成果页全名连排、本人加粗、指标/CCF 标签、去高亮 | `achievements` | 保留 `sectPr`；本人 run 加粗；XSD+数学守恒 |
| 英文图片中文化（无源码） | `media` → `raster` → `text` | 有源码优先改源码重画；OCR 缓存；保护区 0 像素差 |
| 写作风格蒸馏与去代码化机检 | `style-distill` / `style-check` | `snake_case`/`camelCase`/代码词硬违规=0 |
| 段落定位 / 最终结构验收 | `inspect` / `verify` | 输出预算截断；ISO XSD + `math_equal=True` |

## 最常用命令速查
```bash
./adk formula -i in.docx -o out.docx --spec '{"number_mode":"preserve"}' --work-dir /tmp/fw
./adk tables  -i in.docx -o out.docx --spec '{"chapter":4,"font_size_pt":10.5}'
./adk verify  -i out.docx --baseline in.docx --expect-math-unchanged
```

## 学位论文全量稿的确定性流水线（bh_final_essay）
- 局部文本修改优先 `python3 work_edit/final_ref_format/scripts/thesis_ops.py patch --find 旧 --replace 新`（在 `bh_final_essay` 目录下执行；自动跑 37 门禁+XSD+页码不变校验，失败回滚，多重修改用 `--spec` 合并成一次调用）。
- 免重建快速复检：`python3 work_edit/final_ref_format/scripts/thesis_ops.py verify`（缓存命中约 1s）。
- 引起页码变动或跨 run 的结构改动：用 `main_pipeline.py` 全量重建（带页码种子缓存与不动点校验）。

## 自检
环境自检运行：`python3 "$SKILL_DIR/examples/demo_all.py"`。
