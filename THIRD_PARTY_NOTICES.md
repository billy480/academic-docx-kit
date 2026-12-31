# Third-Party Notices

1. **ISO/IEC 29500 / ECMA-376 XSD Schemas** (`schemas/` 目录)
   - 随仓库附带 `schemas/LICENSE-Apache-2.0.txt` 与 `schemas/NOTICE.md`。
   - 用途：自包含 MCE 预处理后的 XML Schema 合法性校验（`src/adk/verify_ooxml.py`），不依赖任何外部插件私有路径。

2. **公式三栏编号表布局与 `m:eqArr` 安全断行思路**
   - 思路参考开源社区方案：
     - `Gostyan/docx-skill-4-cn-paper`（三栏无边框表：左留白 / 中栏公式 / 右栏独立右对齐编号，从结构上避免长公式把编号挤到下一行居中）。
     - `TLE-11/nsfc-md2docx` 的 `equation_layout.py`（超宽行在运算符处断行为 `m:eqArr` 而不破坏数学内容）。
   - 本仓库 `src/adk/math_wrap.py` 与 `src/adk/formula_*.py` 在此基础上做了大幅重构与扩展：自研 12pt 几何宽度模型（积分上下限纵向叠放、上下标共享宽度、括号定界符实宽）、词法块合并 + 动态规划全局最优断行、求和体 `nary/m:e` 内层矩阵窄化、首行“符号=”独立 `m:oMathPara(m:jc=left)` 左对齐规则、原生 `m:jc` 覆盖全局 `defJc` 的跨引擎兼容以及命令行 PDF 逐字符实测准出闭环。

3. **运行时 Python 依赖**
   - `lxml`（BSD）、`Pillow`（MIT-CMU）、`pdfminer.six`（MIT）、`numpy`（BSD）、`matplotlib`（PSF），均为开源标准库级依赖，请遵守各自许可证。
