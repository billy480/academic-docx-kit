"""Unified capability registry for progressive disclosure (low-token discovery).

`adk caps` returns a compact JSON list of {id, u} (usage) by default; `--name <id>` or
`--full` expands a single capability's description and gates without reading SKILL/README.
"""
from __future__ import annotations

CAPABILITY_REGISTRY: list[dict] = [
    {"id": "caps", "title": "能力目录渐进式查询（替代读 README/SKILL 全文）",
     "usage": "./adk caps [--name 能力ID] [--full] [--report out.json]",
     "gates": "无外部调用，纯本地毫秒级"},
    {"id": "formula", "title": "公式三栏右编号/长式断行/首行符号=左对齐/字号与超宽闭环",
     "usage": "./adk formula -i in.docx -o out.docx --spec spec.json --work-dir /tmp/fw",
     "gates": "m:t 逐字守恒；净白隙与最宽行余量实测；抽查 qa_pages PNG"},
    {"id": "tables", "title": "三线表/表宽自适应/单元格单行 noWrap/跨页重复表头/自动跳过公式表",
     "usage": "./adk tables -i in.docx -o out.docx --spec spec.json",
     "gates": "三线表边框；overflow_risk_count 报告；XSD 通过"},
    {"id": "split-table", "title": "按工况/列值/行区间拆表并自动重编号同步正文引用",
     "usage": "./adk split-table -i in.docx -o out.docx --spec spec.json",
     "gates": "数据行守恒；引用单遍替换不级联"},
    {"id": "text", "title": "正文/题注/表头/图片部件批量事务替换（带哈希缓存与防篡改）",
     "usage": "./adk text -i in.docx -o out.docx --manifest m.json --report r.json",
     "gates": "只动非数学 w:t；m:t 守恒；同格式媒体护栏；缓存命中毫秒级"},
    {"id": "layout", "title": "题注纯黑单倍行距/朝向主体侧0磅/图片段后0磅/PNG白边安全裁剪",
     "usage": "./adk layout -i in.docx -o out.docx --spec '{\"trim_images\":{\"enabled\":true}}'",
     "gates": "XSD+数学守恒；不动 EMF/WMF/含 srcRect 图；宽不变高按比例"},
    {"id": "citations", "title": "跨 run 安全正文片段替换与上标引文[n]/[1-3]插入（绕开公式与超链接）",
     "usage": "./adk citations -i in.docx -o out.docx --manifest m.json",
     "gates": "anchor 命中数校验；m:oMath 边界阻断；XSD+数学守恒后原子落盘"},
    {"id": "refs-check", "title": "GB/T 7714 文献表[n]连续编号/类型标识/年份/查重与总数准出",
     "usage": "./adk refs-check -i in.docx --heading 参考文献 --expected-count 92",
     "gates": "seq_ok+count_ok+零格式缺项+零重复才 ok=true"},
    {"id": "achievements", "title": "攻读学位成果页结构化重建（作者全名/本人加粗/指标或CCF标签括号/零高亮）",
     "usage": "./adk achievements -i in.docx -o out.docx --spec spec.json",
     "gates": "保留 sectPr 分节符；XSD+数学守恒；新段落零高亮"},
    {"id": "media-cn", "title": "图片英文标签中文化（源码重画优先；无源码走 OCR 缓存+像素护栏）",
     "usage": "./adk media ingest ...; ./adk media sheet --pending; ./adk raster m.json; ./adk text ...",
     "gates": "保护区像素零差异；审核结论内容哈希缓存免重看原图"},
    {"id": "raster", "title": "位图局部擦除与中文标注像素护栏渲染",
     "usage": "./adk raster manifest.json",
     "gates": "protect 区 0 像素差；labels bounds 越界拦截"},
    {"id": "style", "title": "参考论文写作 DNA 蒸馏与去代码化文风机检",
     "usage": "./adk style-distill -r ref.docx -o p.json; ./adk style-check -i cur.docx --profile p.json",
     "gates": "snake_case/camelCase/排版代码词硬违规=0；超长句拦截"},
    {"id": "verify", "title": "自包含 ISO XSD + 书签/域/关系守恒 + m:t 数学守恒校验",
     "usage": "./adk verify -i out.docx [--baseline base.docx --expect-math-unchanged] --report v.json",
     "gates": "ok=true 且 xsd_new=0 sem_new=0"},
    {"id": "inspect", "title": "受 max-chars 预算约束的段落定位（严禁整份 XML 入上下文）",
     "usage": "./adk inspect -i in.docx --contains 关键词 --max-chars 2000",
     "gates": "输出长度受预算硬截断"},
    {"id": "fast-exec", "title": "共享执行底座：PDF 内容寻址缓存/单遍 PDF 模型缓存/外部篡改与锁检测/去重备份/原始字节替换",
     "usage": "Python: from adk.fast_exec import PdfRenderCache, get_pdf_model, StateGuard, replace_text_in_docx",
     "gates": "SHA256 校验缓存命中；跨进程 flock 串行化 soffice；原始字节 splice 不改动无关 XML 字节"},
    {"id": "thesis-full", "title": "【学位论文项目流水线】确定性全量重建+92文献+附录A+TOC/PAGEREF 不动点缓存+37门禁",
     "usage": "在 bh_final_essay 下: python3 work_edit/final_ref_format/scripts/main_pipeline.py [--cold]",
     "gates": "37 项内容与版式门禁全 True + XSD；page_map 不动点收敛；仅全绿后提交 state.json"},
    {"id": "thesis-patch", "title": "【学位论文项目流水线】一词/短语增量补丁（免全量重建，全门禁+页码不变+失败回滚）",
     "usage": "在 bh_final_essay 下: python3 work_edit/final_ref_format/scripts/thesis_ops.py patch --find 旧文 --replace 新文",
     "gates": "拒绝跨 run 与 Office 锁；默认目标外部篡改拦截；37+XSD 全过且 page_map 不变才原子替换"},
    {"id": "thesis-verify", "title": "【学位论文项目流水线】免重建全门禁快速复检（命中 PDF 缓存与单遍模型缓存约 1s）",
     "usage": "在 bh_final_essay 下: python3 work_edit/final_ref_format/scripts/thesis_ops.py verify [-i file.docx]",
     "gates": "同一套 37 项门禁 + ISO XSD；输出单行紧凑 JSON 回执"},
]


def get_caps(name: str | None = None, full: bool = False) -> dict:
    if name:
        for c in CAPABILITY_REGISTRY:
            if c["id"] == name:
                return c if full else {"id": c["id"], "title": c["title"], "usage": c["usage"]}
        return {"ok": False, "error": f"unknown capability: {name}"}
    if full:
        return {"count": len(CAPABILITY_REGISTRY), "capabilities": CAPABILITY_REGISTRY}
    return {"count": len(CAPABILITY_REGISTRY),
            "capabilities": [{"id": c["id"], "u": c["usage"]} for c in CAPABILITY_REGISTRY]}
