"""改编自 TLE-11/nsfc-md2docx 的 equation_layout.py（lxml 版本），增加因子边界回退断行与 m:m 矩阵行展开。
原则：只在最外层二元运算符或因子边界断行，不拆任何结构节点内部，绝不改动或重排任何 m:t 文本顺序。
"""
from lxml import etree
import copy, unicodedata

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
M = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"


def tname(el):
    q = etree.QName(el)
    return ('m:' if q.namespace == M[1:-1] else 'w:' if q.namespace == W[1:-1] else q.namespace) + q.localname


def children(node, suffix=None):
    if node is None:
        return []
    if suffix is None:
        return [c for c in node if isinstance(c.tag, str)]
    ns, local = suffix.split(':')
    uri = M[1:-1] if ns == 'm' else W[1:-1]
    return [c for c in node if c.tag == '{%s}%s' % (uri, local)]


def child(node, suffix):
    ch = children(node, suffix)
    return ch[0] if ch else None


def number(node, attr, default=0):
    v = node.get(W + attr) if node is not None else None
    return float(v) if v else default


def text(node):
    return ''.join((t.text or '') for t in node.iter(M + 't'))


def glyph_width(value, em):
    import re as _re
    value = _re.sub(r' {2,}', ' ', value)
    width = 0.0
    for char in value:
        if unicodedata.combining(char):
            continue
        if char == ' ':
            width += 0.25 * em
        elif char in 'ilI.,;:\'|!':
            width += 0.30 * em
        elif char in '()[]':
            width += 0.34 * em
        elif char in 'MW':
            width += 0.90 * em
        elif char in '+−-=<>≤≥≈≠≡∈×':
            width += 0.95 * em
        elif char.isdigit():
            width += 0.50 * em
        elif unicodedata.east_asian_width(char) in ('W', 'F'):
            width += 1.0 * em
        elif char.isupper():
            width += 0.66 * em
        else:
            width += 0.50 * em
    return width


def math_width(node, em):
    tag = tname(node)
    if tag.startswith('m:') and tag.endswith('Pr'):
        return 0.0
    if tag == 'w:rPr' or tag == 'm:rPr':
        return 0.0
    if tag == 'm:ctrlPr':
        return 0.0
    if tag == 'm:r':
        size = child(child(node, 'w:rPr'), 'w:sz')
        em_local = number(size, 'val', em * 2) / 2
        # 修正：m:r 下找 w:rPr 需直接子节点
        rpr_w = [c for c in node if c.tag == W + 'rPr']
        size = child(rpr_w[0], 'w:sz') if rpr_w else None
        em_local = number(size, 'val', em * 2) / 2
        return sum(glyph_width((t.text or ''), em_local) for t in children(node, 'm:t'))
    if tag == 'm:sSub':
        e = child(node, 'm:e'); sub = child(node, 'm:sub')
        return (math_width(e, em) if e is not None else 0.0) + (math_width(sub, em * 0.68) if sub is not None else 0.0)
    if tag == 'm:sSup':
        e = child(node, 'm:e'); sup = child(node, 'm:sup')
        return (math_width(e, em) if e is not None else 0.0) + (math_width(sup, em * 0.68) if sup is not None else 0.0)
    if tag == 'm:sSubSup':
        e = child(node, 'm:e'); sub = child(node, 'm:sub'); sup = child(node, 'm:sup')
        sw = max(math_width(sub, em * 0.68) if sub is not None else 0.0,
                 math_width(sup, em * 0.68) if sup is not None else 0.0)
        return (math_width(e, em) if e is not None else 0.0) + sw + 0.08 * em
    if tag == 'm:sPre':
        base = child(node, 'm:e'); sub = child(node, 'm:sub'); sup = child(node, 'm:sup')
        sw = max(math_width(sub, em * 0.68) if sub is not None else 0.0,
                 math_width(sup, em * 0.68) if sup is not None else 0.0)
        return (math_width(base, em) if base is not None else 0.0) + sw
    if tag == 'm:f':
        return max((math_width(n, em * 0.94) for n in children(node) if tname(n) in ('m:num', 'm:den')), default=0.0) + 0.35 * em
    if tag == 'm:nary':
        # 积分/求和上下限默认纵向叠放在符号上下方，横向宽度取 max(下限宽, 上限宽, 符号宽) + 被积式宽
        sub = child(node, 'm:sub'); sup = child(node, 'm:sup'); e = child(node, 'm:e')
        lim_w = max(math_width(sub, em * 0.68) if sub is not None else 0.0,
                    math_width(sup, em * 0.68) if sup is not None else 0.0,
                    1.15 * em)
        e_w = math_width(e, em) if e is not None else 0.0
        return lim_w + e_w + 0.12 * em
    if tag == 'm:eqArr':
        return max((sum(math_width(n, em) for n in children(row) if tname(n) != 'm:rPr') for row in children(node, 'm:e')), default=0.0)
    if tag == 'm:m':
        rows = [children(n, 'm:e') for n in children(node, 'm:mr')]
        cols = max((len(r) for r in rows), default=0)
        return sum(max((math_width(r[i], em) for r in rows if i < len(r)), default=0.0) for i in range(cols)) + max(0, cols - 1) * 0.6 * em
    extra = {'m:d': 0.75, 'm:rad': 0.65, 'm:func': 0.2, 'm:borderBox': 0.4,
             'm:bar': 0.0, 'm:acc': 0.1}.get(tag, 0.0) * em
    return sum(math_width(n, em) for n in children(node)) + extra


def is_op_node(node, ops):
    if tname(node) != 'm:r':
        return False
    if child(child(node, 'm:rPr'), 'm:nor') is not None:
        return False
    return text(node).strip() in ops



REL_CHARS = ('=', '<', '>', '≤', '≥', '≈', '≠', '≡')
ADD_CHARS = ('+', '−', '-')
OPEN_RAW = ('(', '[', '{')
CLOSE_PUNCT = (')', ']', '}', ',', '.', ';', '，', '。', '；', '’', "'")
DIFF_WORDS = ('dt', 'dy', 'dz', 'du', 'dx', 'dtdy', 'dtdydz', 'dtdz', 'dydz', 'dt dz')


def _is_empty_r(node):
    return tname(node) == 'm:r' and text(node).strip() == '' and child(node, 'm:t') is not None



def build_chunks(nodes, em_pt):
    """把最外层子节点合并为不可拆的词法块（函数名+小括号参数、原始括号对、nary+被积函数头+参数、微分与结尾标点附着）。
    不修改任何 m:t，只返回节点分组的下标区间 [(a,b), ...]。"""
    n = len(nodes)
    if n == 0:
        return []
    def txt(idx):
        return text(nodes[idx]) if not _is_empty_r(nodes[idx]) else ''

    out = []
    raw_depth = 0
    cur = [0]
    for i in range(1, n):
        prev_i = i - 1
        while prev_i >= 0 and _is_empty_r(nodes[prev_i]):
            prev_i -= 1
        prev_t = txt(prev_i).strip() if prev_i >= 0 else ''
        cur_t = txt(i).strip()
        prev_tag = tname(nodes[i - 1])
        cur_tag = tname(nodes[i])
        merge = False
        if _is_empty_r(nodes[i]):
            merge = True
        elif raw_depth > 0 or prev_t.endswith(OPEN_RAW):
            merge = True
        elif cur_t.startswith(CLOSE_PUNCT) or cur_t.startswith("'") or cur_t in ('.', '。'):
            merge = True
        elif cur_t in DIFF_WORDS and cur_tag == 'm:r' and prev_tag in ('m:r', 'm:d', 'm:nary', 'm:sSub', 'm:sSup', 'm:sSubSup'):
            merge = True
        elif cur_tag == 'm:d' and prev_t in ('P', 'E'):
            merge = True
        elif cur_tag in ('m:sSup', 'm:sSub', 'm:sSubSup') and math_width(nodes[i], em_pt) < 160.0:
            b_el = child(nodes[i], 'm:e')
            b_is_paren = (b_el is not None and (tname(b_el) == 'm:d' or text(b_el).strip().startswith('(')))
            is_func_head = False
            if b_is_paren and prev_i >= 0:
                ptg = tname(nodes[prev_i])
                if ptg in ('m:sSub', 'm:sSubSup', 'm:sSup', 'm:nary'):
                    is_func_head = True
                elif ptg == 'm:r' and (len(prev_t) == 1 and prev_t.isalpha() or prev_t in ('sin', 'cos', 'exp')):
                    is_func_head = True
            merge = is_func_head
        elif cur_tag == 'm:d' and math_width(nodes[i], em_pt) < 180.0:
            is_func_head = False
            if prev_i >= 0:
                ptg = tname(nodes[prev_i])
                if ptg in ('m:sSub', 'm:sSubSup', 'm:sSup', 'm:nary'):
                    is_func_head = True
                elif ptg == 'm:r' and (prev_t in ('sin', 'cos', 'tan', 'exp', 'log', 'ln', 'arctan', 'arcsin', 'Φ', 'Ψ', 'π') or (len(prev_t) == 1 and prev_t.isalpha())):
                    is_func_head = True
            if is_func_head:
                merge = True
        elif prev_i >= 0 and tname(nodes[prev_i]) == 'm:nary':
            e_nodes = [c for c in nodes[prev_i] if tname(c) == 'm:e']
            e_w = math_width(e_nodes[0], em_pt) if e_nodes else 0.0
            if e_w < 40.0 and cur_tag in ('m:sSub', 'm:sSup', 'm:sSubSup', 'm:f', 'm:rad', 'm:r'):
                merge = True

        if not merge:
            out.append((cur[0], cur[-1] + 1))
            cur = [i]
        else:
            cur.append(i)
        if cur_tag == 'm:r':
            for ch in txt(i):
                if ch in '([{':
                    raw_depth += 1
                elif ch in ')]}':
                    raw_depth = max(0, raw_depth - 1)
    out.append((cur[0], cur[-1] + 1))
    return out


def boundary_penalty(nodes, b):
    """在节点下标 b（nodes[b-1] | nodes[b]）处断行的惩罚；None 为硬禁止。"""
    n = len(nodes)
    if b <= 0 or b >= n:
        return None
    prev = nodes[b - 1]
    cur = nodes[b]
    if _is_empty_r(prev) or _is_empty_r(cur):
        return None
    pt = text(prev).strip()
    ct = text(cur).strip()
    if not pt or not ct:
        return None
    # 左括号后不断，右括号/标点/微分前不断
    if pt.endswith(OPEN_RAW):
        return None
    # 裸左括号前不断行（防止把 B 与 (t) 拆开）
    if tname(cur) == 'm:r' and ct.startswith(OPEN_RAW):
        return None
    if ct.startswith(CLOSE_PUNCT) or ct.startswith("'"):
        return None
    if ct in DIFF_WORDS and tname(cur) == 'm:r':
        return None
    # 纯运算符开头新行（如 '=' 单独成 run）或上一行末尾是运算符
    last_ch = pt[-1]
    first_ch = ct[0]
    prev_is_r = tname(prev) == 'm:r' and child(child(prev, 'm:rPr'), 'm:nor') is None
    cur_is_r = tname(cur) == 'm:r' and child(child(cur, 'm:rPr'), 'm:nor') is None

    if last_ch in REL_CHARS and (prev_is_r or last_ch == '='):
        return 0.0
    if first_ch in REL_CHARS and cur_is_r and len(ct) <= 2:
        return 5.0
    if last_ch in ADD_CHARS and prev_is_r:
        return 40.0
    if first_ch in ADD_CHARS and cur_is_r and len(ct) <= 2:
        return 45.0
    if last_ch in (',', '，'):
        return 50.0
    # 积分与被积函数/系数之间不拆：积分号前是分数系数时禁止在分数与积分间断开
    if tname(cur) == 'm:nary' and tname(prev) in ('m:f', 'm:sSub', 'm:sSubSup'):
        # 检查 prev 是否为一个系数（前面是运算符或边界）
        if b >= 2:
            pt2 = text(nodes[b - 2]).strip()
            if pt2 and pt2[-1] in ('+', '−', '-', '=', '<', '>', ','):
                return None
        return 400.0
    # 概率/期望算子 P/E 与其条件括号不拆
    if pt in ('P', 'E') and tname(cur) == 'm:d':
        return None
    # 积分与积分之间断行较自然
    if tname(prev) == 'm:nary' and tname(cur) == 'm:nary':
        return 80.0
    # 定界框/矩阵/大括号之间的边界
    if tname(prev) in ('m:d', 'm:m') or tname(cur) in ('m:nary',):
        return 140.0
    return 260.0


def split_top_level(nodes, limit_pt, em_pt):
    """动态规划在最外层块边界选择全局最优断行（最小化超宽惩罚 + 断点类别惩罚 + 行宽不均衡惩罚）。"""
    # 过滤属性元素
    nodes = [c for c in nodes if not (tname(c).startswith('m:') and tname(c).endswith('Pr'))]
    if not nodes:
        return []
    # 由 chunks 保证内部绝无断点：先按 chunk 分组
    spans = build_chunks(nodes, em_pt)
    m = len(spans)
    if m <= 1:
        return [nodes]

    # 预计算每个 chunk 的首末原节点下标边界
    bounds = [spans[0][0]] + [s[1] for s in spans]
    # bounds 长度为 m+1：bounds[0]=0, bounds[m]=len(nodes)，且 bounds[k] 是第 k 个块的起始节点下标
    assert bounds[-1] == len(nodes), (bounds[-1], len(nodes))

    # 块宽度
    cw = [sum(math_width(nodes[idx], em_pt) for idx in range(spans[k][0], spans[k][1])) for k in range(m)]
    cum = [0.0]
    for w in cw:
        cum.append(cum[-1] + w)

    # boundary penalty 在 bounds[k]（1 <= k <= m-1）处计算
    bpen = [None] * (m + 1)
    bpen[0] = 0.0
    bpen[m] = 0.0
    for k in range(1, m):
        bpen[k] = boundary_penalty(nodes, bounds[k])

    T = max(30.0, limit_pt)
    INF = float('inf')
    dp = [INF] * (m + 1)
    back = [-1] * (m + 1)
    dp[0] = 0.0
    for j in range(1, m + 1):
        if bpen[j] is None and j != m:
            continue
        for i in range(j - 1, -1, -1):
            if i > 0 and bpen[i] is None:
                continue
            if dp[i] == INF:
                continue
            W = cum[j] - cum[i]
            seg_txt = ''.join(text(nodes[idx]) for idx in range(spans[i][0], spans[j - 1][1])).strip()
            if len(seg_txt) <= 3 and seg_txt and not any(ch.isalnum() for ch in seg_txt):
                continue
            is_single_oversize_chunk = (j - i == 1 and cw[i] > T)
            if W > T:
                over_pen = (W - T) * (8.0 if is_single_oversize_chunk else 900.0) + 300.0
            else:
                over_pen = 0.0
            # 行宽填充代价：偏短行平方惩罚
            fill_pen = ((T - W) / T) ** 2 * 160.0
            # 末行过短（不足预算 26%）且非唯一行时增加惩罚，避免孤字尾行
            short_last_pen = 0.0
            if j == m and W < 0.26 * T and i > 0:
                short_last_pen = 380.0
            # 每多一行固定成本（避免过度切碎成细长竖列）
            line_cost = 120.0
            cost = dp[i] + over_pen + fill_pen + short_last_pen + line_cost + (bpen[j] if j < m else 0.0)
            if cost < dp[j]:
                dp[j] = cost
                back[j] = i

    # 若因硬约束导致 dp[m] 仍 INF（理论上不会，因为 bpen 均可能非 None），回退到所有块边界
    if dp[m] == INF:
        parts = []
        for a, b in spans:
            parts.append(nodes[a:b])
        return parts

    cuts = []
    j = m
    while j > 0:
        i = back[j]
        cuts.append((i, j))
        j = i
    cuts.reverse()

    out = []
    for ci, cj in cuts:
        na, nb = bounds[ci], bounds[cj]
        out.append(nodes[na:nb])
    return [p for p in out if p]


def make_eqarr(rows_of_nodes, parent_for_props=None):
    eq = etree.Element(M + 'eqArr')
    pr = etree.SubElement(eq, M + 'eqArrPr')
    bj = etree.SubElement(pr, M + 'baseJc'); bj.set(M + 'val', 'center')
    for row_nodes in rows_of_nodes:
        e = etree.SubElement(eq, M + 'e')
        mr = etree.SubElement(e, M + 'r')
        mrpr = etree.SubElement(mr, M + 'rPr')
        etree.SubElement(mrpr, M + 'aln')
        for node in row_nodes:
            for aln in list(node.iter(M + 'aln')):
                par = aln.getparent()
                if par is not None:
                    par.remove(aln)
            e.append(node)
    return eq


def logical_rows_of(om):
    top = [c for c in om if isinstance(c.tag, str) and c.tag != M + 'oMathPr']
    logical_rows = None
    if len(top) == 1 and tname(top[0]) == 'm:m':
        mrs = children(top[0], 'm:mr')
        one_col = all(len(children(mr, 'm:e')) == 1 for mr in mrs)
        if one_col and len(mrs) >= 1:
            logical_rows = []
            for mr in mrs:
                e = children(mr, 'm:e')[0]
                logical_rows.append([c for c in children(e) if not (tname(c).startswith('m:') and tname(c).endswith('Pr'))])
    if logical_rows is None:
        logical_rows = [top]
    return logical_rows


def build_rows_for_om(om, limit_twips, em_pt=12.0, cal_scale=1.0):
    logical_rows = logical_rows_of(om)
    limit_pt = limit_twips / 20.0
    out_rows = []
    eff_limit = limit_pt / max(0.2, cal_scale)
    for row_nodes in logical_rows:
        parts = split_top_level(row_nodes, eff_limit, em_pt)
        for p in parts:
            if p:
                out_rows.append(p)
    # 若每个逻辑行的节点序列与原始完全一致（未拆任何行），保留原 OMML 结构
    same = len(out_rows) == len(logical_rows) and all(
        [id(x) for x in a] == [id(x) for x in b] for a, b in zip(out_rows, logical_rows)
    )
    wrapped = not same
    return out_rows, wrapped


def split_children_at_comma_bounds(nodes, limit_pt, em_pt, allow_dp_fallback=True):
    """内层行拆行：优先在顶层逗号处拆分并满足宽度预算；若逗号不足或仍超预算，回退到完整 DP（加号/因子边界）。"""
    nodes = [c for c in nodes if not tname(c).endswith('Pr') and tname(c) != 'm:ctrlPr']
    n = len(nodes)
    if n <= 1:
        return [nodes]
    widths = [math_width(x, em_pt) for x in nodes]
    cum = [0.0]
    for w in widths:
        cum.append(cum[-1] + w)

    comma_breaks = []
    raw_d = 0
    for i in range(1, n):
        prev_txt_raw = text(nodes[i - 1]) if tname(nodes[i - 1]) == 'm:r' else ''
        if raw_d == 0 and tname(nodes[i - 1]) == 'm:r' and not _is_empty_r(nodes[i - 1]):
            prev_t = text(nodes[i - 1]).strip()
            if prev_t.endswith(',') or prev_t.endswith('，'):
                nxt_t = text(nodes[i]).strip()
                if nxt_t and not nxt_t.startswith(CLOSE_PUNCT):
                    comma_breaks.append(i)
        if tname(nodes[i - 1]) == 'm:r':
            for ch in prev_txt_raw:
                if ch in '([{':
                    raw_d += 1
                elif ch in ')]}':
                    raw_d = max(0, raw_d - 1)

    segs = None
    if comma_breaks:
        pts = [0] + comma_breaks + [n]
        K = len(pts)
        dp = [float('inf')] * K
        back = [-1] * K
        dp[0] = 0.0
        for j in range(1, K):
            for i in range(j - 1, -1, -1):
                if dp[i] == float('inf'):
                    continue
                W = cum[pts[j]] - cum[pts[i]]
                pen = (W - limit_pt) * 600.0 if W > limit_pt else ((limit_pt - W) / limit_pt) ** 2 * 100.0
                c = dp[i] + pen + 80.0
                if c < dp[j]:
                    dp[j] = c
                    back[j] = i
        segs = []
        j = K - 1
        while j > 0:
            i = back[j]
            segs.append(nodes[pts[i]:pts[j]])
            j = i
        segs.reverse()

    if segs:
        max_seg_w = max(sum(math_width(x, em_pt) for x in seg) for seg in segs)
        if max_seg_w <= limit_pt * 1.08:
            return segs

    if not allow_dp_fallback:
        return segs if segs and len(segs) > 1 else [nodes]
    dp_parts = split_top_level(nodes, limit_pt, em_pt)
    return dp_parts if len(dp_parts) > 1 else [nodes]


def narrow_inner_matrices(om, limit_twips, cal_scale=1.0, em_pt=12.0):
    """仅当单列条件矩阵某行超阈值时按安全断点拆行。"""
    eff_limit_pt = (limit_twips / 20.0) / max(0.2, cal_scale)
    added = 0
    matrices = list(om.iter(M + 'm'))[::-1]
    for mm in matrices:
        mrs = children(mm, 'm:mr')
        for mr in list(mrs):
            if mr.getparent() is not mm:
                continue
            cells = children(mr, 'm:e')
            if len(cells) != 1:
                continue
            e = cells[0]
            nodes = [c for c in children(e) if not tname(c).endswith('Pr') and tname(c) != 'm:ctrlPr']
            est_w_pt = sum(math_width(x, em_pt) for x in nodes)
            if est_w_pt <= eff_limit_pt:
                continue
            parts = split_children_at_comma_bounds(nodes, eff_limit_pt, em_pt, allow_dp_fallback=False)
            if len(parts) <= 1:
                continue
            idx_mr = list(mm).index(mr)
            mrpr = child(mr, 'm:mrPr')
            for offset, part in enumerate(parts):
                new_mr = etree.Element(M + 'mr')
                if mrpr is not None:
                    new_mr.append(copy.deepcopy(mrpr))
                new_e = etree.SubElement(new_mr, M + 'e')
                for x in part:
                    new_e.append(x)
                mm.insert(idx_mr + offset, new_mr)
            if not list(mr.iter(M + 't')):
                mm.remove(mr)
            added += len(parts) - 1
    return added


def narrow_inner_conditions(om, limit_twips, cal_scale=1.0, em_pt=12.0):
    """处理 m:d 定界符内超宽的扁平多条件/多算子列表：把 m:e 子节点拆成若干行并包入单列 m:m，所有 m:t 顺序完全不变。"""
    eff_limit_pt = (limit_twips / 20.0) / max(0.2, cal_scale)
    added = 0
    dels = list(om.iter(M + 'd'))[::-1]
    for dd in dels:
        if dd.getparent() is None:
            continue
        es = children(dd, 'm:e')
        if len(es) != 1:
            continue
        e = es[0]
        tags = [tname(c) for c in e if isinstance(c.tag, str) and not tname(c).endswith('Pr')]
        if 'm:m' in tags or 'm:eqArr' in tags:
            continue
        nodes = [c for c in e if isinstance(c.tag, str) and not tname(c).endswith('Pr') and tname(c) != 'm:ctrlPr']
        if len(nodes) < 2:
            continue
        est_w_pt = sum(math_width(x, em_pt) for x in nodes)
        if est_w_pt <= eff_limit_pt:
            continue
        parts = split_children_at_comma_bounds(nodes, eff_limit_pt, em_pt)
        if len(parts) <= 1:
            continue
        mm = etree.Element(M + 'm')
        for part in parts:
            mr = etree.SubElement(mm, M + 'mr')
            me = etree.SubElement(mr, M + 'e')
            for x in part:
                me.append(x)
        remain = [c for c in e if isinstance(c.tag, str) and not tname(c).endswith('Pr') and tname(c) != 'm:ctrlPr']
        if remain:
            back_nodes = []
            for mr in mm.findall(M + 'mr'):
                me = mr.find(M + 'e')
                back_nodes.extend(list(me))
            for x in back_nodes:
                e.append(x)
            continue
        cpr = e.find(M + 'ctrlPr')
        if cpr is not None:
            cpr.addprevious(mm)
        else:
            e.append(mm)
        added += len(parts) - 1
    return added


def narrow_wide_nary_e(om, limit_twips, em_pt=12.0):
    """处理 m:nary（求和/积分）的 m:e 求和体本身过宽：在其内部按最外层加号/因子边界断行并包入单列 m:m 矩阵，
    使 m:e 宽度紧贴最大行宽（避免右侧定界符被撑出多余空白），整体收窄 m:nary。所有 m:t 文本与顺序完全不变。"""
    eff_limit_pt = limit_twips / 20.0
    narys = list(om.iter(M + 'nary'))[::-1]
    added = 0
    for nn in narys:
        if nn.getparent() is None:
            continue
        es = children(nn, 'm:e')
        if len(es) != 1:
            continue
        e = es[0]
        tags = [tname(c) for c in e if isinstance(c.tag, str) and not tname(c).endswith('Pr')]
        if 'm:eqArr' in tags or 'm:m' in tags:
            continue
        nodes = [c for c in e if isinstance(c.tag, str) and not tname(c).endswith('Pr') and tname(c) != 'm:ctrlPr']
        if len(nodes) < 2:
            continue
        est_w_pt = sum(math_width(x, em_pt) for x in nodes)
        if est_w_pt <= eff_limit_pt:
            continue
        parts = split_top_level(nodes, eff_limit_pt, em_pt)
        if len(parts) <= 1:
            continue
        mt_count_before = len(list(e.iter(M + 't')))
        mm = etree.Element(M + 'm')
        for part in parts:
            mr = etree.SubElement(mm, M + 'mr')
            me = etree.SubElement(mr, M + 'e')
            for x in part:
                me.append(x)
        remain = [c for c in e if isinstance(c.tag, str) and not tname(c).endswith('Pr') and tname(c) != 'm:ctrlPr']
        if remain:
            back_nodes = []
            for mr in mm.findall(M + 'mr'):
                me = mr.find(M + 'e')
                back_nodes.extend(list(me))
            for x in back_nodes:
                e.append(x)
            continue
        cpr = e.find(M + 'ctrlPr')
        if cpr is not None:
            cpr.addprevious(mm)
        else:
            e.append(mm)
        assert mt_count_before == len(list(e.iter(M + 't'))), "nary m:e m:t count changed"
        added += len(parts) - 1
    return added
