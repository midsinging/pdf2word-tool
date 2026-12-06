# -*- coding: utf-8 -*-
"""
段落合并 + 表格修正 算法模块
针对 PDF 视觉换行误判段落、表格列数错位、标题被吞进表格三个问题
"""

import re

# ---------------------------------------------------------------- 段落合并

# 中文段首标识：这些开头几乎一定是新段落
NEW_PARA_STARTERS = (
    "第", "一、", "二、", "三、", "四、", "五、", "六、", "七、", "八、", "九、", "十、",
    "（一）", "（二）", "（三）", "（四）", "（五）", "（六）", "（七）", "（八）", "（九）",
    "(一)", "(二)", "(三)", "(四)", "(五)", "(六)", "(七)", "(八)", "(九)",
    "1.", "2.", "3.", "4.", "5.", "1、", "2、", "3、", "4、", "5、",
    "附件", "特此", "此致", "抄送", "印发",
)

# 句末标点：上一行以这些结尾，说明段落还没完
SENTENCE_END = "。！？；：,，、"
# 明显是段落结束的标点
HARD_END = "。！？"


def is_new_para_start(text):
    """判断该行文本是否以新段落标识开头"""
    t = text.lstrip()
    if not t:
        return False
    for s in NEW_PARA_STARTERS:
        if t.startswith(s):
            # "第" 需要更严格：必须是"第X条/章/款/项"
            if s == "第":
                return bool(re.match(r"^第[一二三四五六七八九十百零\d]+[条章节款项篇]", t))
            return True
    return False


def should_merge(prev, cur, page_width, right_margin_ratio=0.80,
                 is_ocr=False):
    """
    判断 prev 行与 cur 行是否属于同一段落。

    prev/cur: dict，含 text / x0 / x1 / top / bottom / size / align
    is_ocr: 扫描件模式，标题/元信息行需要更严格地区分
    返回 (是否合并, 原因)
    """
    pt = prev["text"].rstrip()
    ct = cur["text"].lstrip()

    # 0. 居中行（标题、红头、落款）通常不与上下行合并；
    #    但**标题本身跨行时会读成多个居中段**（河北住房核查实测：机关名一行、
    #    事由一行，被拆成 4 段），所以同字号、行距正常的居中行要并回一段。
    #    日期行单独排除：落款单位与日期都是居中/右对齐，并起来就成了"单位+日期"一行。
    if prev.get("align") == "center" or cur.get("align") == "center":
        if (
            prev.get("align") == cur.get("align") == "center"
            and abs(prev["size"] - cur["size"]) <= 2.0
            and not re.match(r"^[\d\s年月日]+$", ct)
            and cur["top"] - prev["bottom"] <= max(prev["size"], 10.0) * 2.2
            and not is_new_para_start(ct)
        ):
            return True, "centered_continuation"
        return False, "centered_line"

    # 1. 上一行以硬句末标点结尾 -> 段落已结束，不合并
    if pt and pt[-1] in HARD_END:
        return False, "prev_ends_sentence"

    # 2. 当前行以新段落标识开头 -> 不合并
    if is_new_para_start(ct):
        return False, "cur_starts_new"

    # 3. 当前行是公文的称谓行/落款行 -> 不合并
    if re.match(r"^[一-龥]{2,12}(：|:)$", ct):
        return False, "salutation_line"
    if re.match(r"^[\d\s年月日]+$", ct) or "（" in ct and ct.endswith("）") and len(ct) < 20:
        return False, "date_or_issuer"

    # 4. 上一行右端接近右边距 -> 段内续行，合并
    # 但续行的左端应与上一行相当：右移一大截的是**独立块**（落款单位、日期），
    # 实测附件清单行（右端 0.86）会把缩进 130px 的落款单位名并进来（2026-12-05）。
    prev_reach = prev["x1"] / page_width
    if prev_reach >= right_margin_ratio:
        indent = cur["x0"] - prev["x0"]
        if indent > 40:
            return False, f"cur_far_indent({indent:.0f})"
        if indent > 18 and prev_reach >= 0.92:
            return True, f"prev_full_right({prev_reach:.2f})"
        return True, f"prev_reaches_right({prev_reach:.2f})"

    # 5. 上一行未满，但当前行有明显缩进 -> 新段落
    if cur["x0"] - prev["x0"] > 15:
        return False, "cur_indented"

    # 6. 行距过大 -> 新段落
    gap = cur["top"] - prev["bottom"]
    if gap > prev["size"] * 1.6:
        return False, f"large_gap({gap:.1f})"

    # 7. 字号变化明显 -> 不同层级，不合并
    if abs(cur["size"] - prev["size"]) > 1.5:
        return False, "size_changed"

    # 8. 对齐方式不同 -> 不合并
    if prev.get("align") != cur.get("align"):
        return False, "align_changed"

    # 9. 上一行以软标点结尾 -> 语义上未完，合并
    if pt and pt[-1] in SENTENCE_END:
        return True, "prev_ends_soft"

    # 10. 左边界对齐且行距正常 -> 连续流，合并
    if abs(cur["x0"] - prev["x0"]) <= 6 and gap <= prev["size"] * 0.9:
        return True, "continuous_flow"

    return False, "no_signal"


def merge_lines(lines, page_width, is_ocr=False):
    """
    把行列表合并成段落列表。
    lines: [{text,x0,x1,top,bottom,size,align,bold,color}]
    返回 [{text, x0, x1, size, align, bold, color, line_count, lines}]
    """
    paras = []
    debug = []
    if not lines:
        return paras, debug

    cur = {
        "text": lines[0]["text"],
        "x0": lines[0]["x0"], "x1": lines[0]["x1"],
        "top": lines[0]["top"], "bottom": lines[0]["bottom"],
        "size": lines[0]["size"], "align": lines[0].get("align"),
        "bold": lines[0].get("bold", False),
        "color": lines[0].get("color"),
        "line_count": 1,
        "lines": [lines[0]],
    }

    for ln in lines[1:]:
        ok, reason = should_merge(cur, ln, page_width, is_ocr=is_ocr)
        debug.append((cur["text"][-18:], ln["text"][:18], ok, reason))
        if ok:
            # 中文续行：直接拼接，不加空格
            cur["text"] += ln["text"]
            cur["x1"] = max(cur["x1"], ln["x1"])
            cur["bottom"] = ln["bottom"]
            cur["line_count"] += 1
            cur["lines"].append(ln)
        else:
            paras.append(cur)
            cur = {
                "text": ln["text"],
                "x0": ln["x0"], "x1": ln["x1"],
                "top": ln["top"], "bottom": ln["bottom"],
                "size": ln["size"], "align": ln.get("align"),
                "bold": ln.get("bold", False),
                "color": ln.get("color"),
                "line_count": 1,
                "lines": [ln],
            }
    paras.append(cur)
    return paras, debug


# ---------------------------------------------------------------- 表格修正

def clean_table(data):
    """
    修正表格数据：
    1. 删除全空行/全空列
    2. 合并被拆开的列（相邻空列且内容明显属于同一逻辑列）
    返回 (修正后的数据, 修正记录)
    """
    if not data:
        return data, []
    fixes = []

    # 1. 删除全空行
    rows = []
    for r in data:
        if any((c or "").strip() for c in r):
            rows.append(list(r))
        else:
            fixes.append("删除全空行")
    if not rows:
        return [], fixes

    n_cols = max(len(r) for r in rows)
    rows = [r + [None] * (n_cols - len(r)) for r in rows]

    # 2. 找出全空列（表头有字的列不删，见 _protected_cols）
    protected = _protected_cols(rows)
    empty_cols = []
    for j in range(n_cols):
        if j in protected:
            continue
        if all(not (r[j] or "").strip() for r in rows):
            empty_cols.append(j)

    # 3. 删除全空列
    if empty_cols:
        keep = [j for j in range(n_cols) if j not in empty_cols]
        rows = [[r[j] for j in keep] for r in rows]
        fixes.append(f"删除 {len(empty_cols)} 个全空列 (原{n_cols}列->{len(keep)}列)")

    return rows, fixes


def split_title_from_table(data, table_bbox=None, page=None):
    """
    检测表格首行是否是误吞的标题/元信息行。
    判据：
      - 首行有效单元格数 <= 2（真表头通常每个列都有内容）
      - 且首行内容符合标题/元信息特征：章节号开头、或含"整理日期/来源/发布时间"等元信息
      - 且第二行看起来像真表头（每列都有内容）
    返回 (标题文本 or None, 剩余表格数据)
    """
    if not data or len(data) < 2:
        return None, data

    first = data[0]
    second = data[1]

    first_non_empty = [(c or "").strip() for c in first if (c or "").strip()]
    second_non_empty = [(c or "").strip() for c in second if (c or "").strip()]

    if len(first_non_empty) > 2:
        return None, data

    title = " ".join(first_non_empty)
    if not title:
        return None, data

    # 标题特征
    is_section = bool(re.match(r"^[一二三四五六七八九十]+、", title))
    meta_markers = ("整理日期", "来源：", "发布时间", "编制日期", "制表")
    is_meta = any(m in title for m in meta_markers)
    # 首行内容跨列（合并单元格）但文字量大，也是标题特征
    is_long_title = len(title) > 20 and len(first_non_empty) <= 2

    # 第二行必须像真表头：非空单元格数明显多于首行
    looks_like_header = len(second_non_empty) >= 3 or (
        len(second_non_empty) > len(first_non_empty)
    )

    if (is_section or is_meta or is_long_title) and looks_like_header:
        return title, data[1:]

    return None, data


def detect_orphan_title_rows(data):
    """
    检测表格中间夹着的章节标题行（被边框线误包进来）。
    特征：整行只有 1~2 个单元格有内容，且以"一、"等章节号开头
    """
    idxs = []
    for i, row in enumerate(data):
        non_empty = [(c or "").strip() for c in row if (c or "").strip()]
        if 1 <= len(non_empty) <= 2:
            t = " ".join(non_empty)
            if re.match(r"^[一二三四五六七八九十]+、", t) and len(t) <= 40:
                idxs.append(i)
    return idxs


def _protected_cols(rows):
    """
    表头（首行）有字的列 = 表结构定义了的列，任何"空列清理"都不许删。

    2026-12-06 实测：地价表「地区 + 区片1..区片10」共 11 列，多数行只填到区片3、4，
    区片5~10 整列为空。按"全空列"规则删掉后，11 列变 6 列，用户看到的是缺列的表。
    空单元格是数据（没这个区片价），不是结构；表头写了这一列，就说明这一列存在。
    """
    if not rows:
        return set()
    head = rows[0]
    return {j for j, c in enumerate(head) if (c or "").strip()}


def drop_sparse_columns(rows, min_fill=0.15):
    """
    删除"稀疏列"：该列绝大多数单元格为空。
    解决表格被识别多出一列空列的问题。
    与全空列不同，稀疏列允许个别行有内容（如分隔线被误判）。
    表头有字的列不删（见 _protected_cols）。
    """
    if not rows:
        return rows, []
    n_cols = max(len(r) for r in rows)
    rows = [r + [None] * (n_cols - len(r)) for r in rows]

    protected = _protected_cols(rows)

    # 统计每列的填充率与内容长度
    col_stats = []
    for j in range(n_cols):
        vals = [(r[j] or "").strip() for r in rows]
        filled = sum(1 for v in vals if v)
        max_len = max((len(v) for v in vals), default=0)
        col_stats.append((j, filled / len(rows), max_len))

    drop = set()
    for j, rate, max_len in col_stats:
        if j in protected:
            continue
        # 填充率低且内容都很短 -> 判定为伪列（分隔线/边框噪声）
        if rate <= min_fill and max_len <= 8:
            drop.add(j)

    if not drop:
        return rows, []

    keep = [j for j in range(n_cols) if j not in drop]
    new_rows = [[r[j] for j in keep] for r in rows]
    return new_rows, [f"删除 {len(drop)} 个稀疏列 (原{n_cols}列->{len(keep)}列)"]


def drop_empty_columns_strict(rows):
    """
    删除"结构性空列"：该列在所有行中都为空。
    与稀疏列的区别：稀疏列允许个别行有短内容，
    结构性空列则是完全无内容，通常是两个不同表格被合并识别所致。
    表头有字的列不删（见 _protected_cols）。
    """
    if not rows:
        return rows, []
    n_cols = max(len(r) for r in rows)
    rows = [r + [None] * (n_cols - len(r)) for r in rows]

    protected = _protected_cols(rows)
    empty = set()
    for j in range(n_cols):
        if j in protected:
            continue
        if all(not (r[j] or "").strip() for r in rows):
            empty.add(j)

    if not empty:
        return rows, []

    keep = [j for j in range(n_cols) if j not in empty]
    new_rows = [[r[j] for j in keep] for r in rows]
    return new_rows, [f"删除 {len(empty)} 个全空列 (原{n_cols}列->{len(keep)}列)"]


def split_inconsistent_table(rows):
    """
    按"行单元格数"把被误合并的表格拆成多个。

    场景：PDF 中上下两个列数不同的表格，因边框线相连被识别成一个。
    这种"被合并"的物理信号是**行长度不同**（4 列的表和 7 列的表，行长度分别是 4 和 7）。

    2026-12-05 修正：原判据是"哪些格子非空"（有效列索引集合），
    遇到台账这类"备注列大部分为空"的表，每行有效列集合都在变，
    于是一张 45 行的表被切成 20 段、丢掉 24 行（实测，见 samples/）。
    空单元格是正常现象，不能当作结构差异；改用 pdfplumber 给出的原始行长度，
    并且要求至少两段、每段不少于 3 行才拆，避免把合计行/小标题当成新表。

    返回 [表格1数据, 表格2数据, ...]
    """
    if not rows or len(rows) < 4:
        return [rows]

    lens = [len(r) for r in rows]
    if len(set(lens)) == 1:
        # 行长度完全一致 -> 就是一张表，空单元格多少都不影响结构
        return [rows]

    # 按行长度切连续段
    segments = []
    start = 0
    for i in range(1, len(rows) + 1):
        if i == len(rows) or lens[i] != lens[start]:
            segments.append((lens[start], rows[start:i]))
            start = i

    # 单行段并入前一段：合计行、小标题常常只有一行，单独成表没有意义
    merged = []
    for length, seg in segments:
        if len(seg) == 1 and merged:
            merged[-1] = (merged[-1][0], merged[-1][1] + seg)
        else:
            merged.append((length, seg))

    if len(merged) < 2 or any(len(seg) < 3 for _len, seg in merged):
        return [rows]

    # 吸收单行段之后列数又变一致了，说明本来就是一张表（合计行、小标题作怪）
    if len({length for length, _seg in merged}) == 1:
        return [rows]

    out = []
    for length, seg in merged:
        padded = [list(r) + [None] * (length - len(r)) for r in seg]
        padded, _ = drop_empty_columns_strict(padded)
        out.append(padded)
    return out


def fix_table(data):
    """
    表格综合修正主流程
    返回 dict:
      titles: 从表格中剥离出的标题
      tables: 修正后的表格数据列表（可能被拆成多个）
      fixes: 修正记录
    """
    fixes = []
    titles = []
    tables = []

    if not data:
        return {"titles": [], "tables": [], "fixes": []}

    work = [list(r) for r in data]

    # 剥离首行标题
    title, work = split_title_from_table(work)
    if title:
        titles.append(title)
        fixes.append(f"剥离首行标题: {title[:24]}")

    # 剥离中间夹着的章节标题行
    orphan = detect_orphan_title_rows(work)
    if orphan:
        for i in sorted(orphan, reverse=True):
            row = work[i]
            non_empty = [(c or "").strip() for c in row if (c or "").strip()]
            titles.append(" ".join(non_empty))
            fixes.append(f"剥离中间章节标题: {' '.join(non_empty)[:24]}")
            del work[i]

    # 按列结构一致性拆分被误合并的表格
    segments = split_inconsistent_table(work)
    if len(segments) > 1:
        fixes.append(f"按列结构拆分为 {len(segments)} 个表格")

    for seg in segments:
        # 删除稀疏列（伪列）
        seg, sparse_fixes = drop_sparse_columns(seg)
        fixes.extend(sparse_fixes)
        # 清理空行空列
        seg, clean_fixes = clean_table(seg)
        fixes.extend(clean_fixes)
        if seg and len(seg) >= 2:
            tables.append(seg)

    return {"titles": titles, "tables": tables, "fixes": fixes}


# ---------------------------------------------------------------- 表格识别参数调优

def is_real_table(data):
    """
    判断提取出的结构是否是"真表格"。
    核心判据是结构，而非内容长度：
      - 必须 >= 2 列（1 列通常是误判的段落/文本框）
      - 必须 >= 2 行
      - 填充率不能太低
      - 平均单元格长度不能过长（段落被框进来的典型特征）
    注意：单个长单元格是允许的（公文表格里常有整段内容），
         只有"平均长度"过长才说明整体是段落。
    返回 (是否真表格, 原因)
    """
    if not data:
        return False, "empty"

    n_rows = len(data)
    n_cols = max((len(r) for r in data), default=0)

    if n_cols <= 1:
        return False, f"only_{n_cols}_col"
    if n_rows <= 1:
        return False, f"only_{n_rows}_row"

    filled = 0
    total = 0
    lengths = []
    for row in data:
        for c in row:
            total += 1
            t = (c or "").strip()
            if t:
                filled += 1
                lengths.append(len(t))

    if not lengths:
        return False, "all_empty"

    avg_len = sum(lengths) / len(lengths)

    # 平均长度过长 -> 整体是段落被框进来
    if avg_len > 90:
        return False, f"avg_len_too_long({avg_len:.0f})"

    # 填充率过低 -> 误框。但"表头齐全的数据表"除外：
    # 2026-12-06 实测地价表（18 行 × 11 列）填充率只有 0.26 —— 多数区片没有报价，
    # 空格子本身就是数据。表头 11 个格子全写了列名，结构是明确的，不能按密度判伪。
    fill_rate = filled / total if total else 0
    header_cells = [(c or "").strip() for c in data[0]]
    header_fill = sum(1 for c in header_cells if c) / max(len(header_cells), 1)
    if fill_rate < 0.35 and header_fill < 0.5:
        return False, f"low_fill({fill_rate:.2f})"

    # 关键：真表格应该有多个非空列。若只有 1~2 列有内容、其余全空，说明是文本块
    non_empty_cols = 0
    for j in range(n_cols):
        if any((r[j] or "").strip() for r in data if j < len(r)):
            non_empty_cols += 1
    if non_empty_cols <= 1:
        return False, f"only_{non_empty_cols}_col_filled"

    return True, "ok"


def find_tables_robust(page, strategies=None):
    """
    多策略尝试表格识别，按"策略分级"取结果（不是按评分混合排序）。

    2026-12-06 修正：原实现把所有策略的候选放一起评
    `fill_rate*10 + 3(lines 加分) - 数量惩罚`。问题在于**填充率对"少认列"有系统性偏好**：
    文字对齐策略认不出空列，格子少了、空格也少了，填充率反而虚高。
    实测地价表（地区 + 区片1..10 共 11 列）：lines 策略 14 行 × 11 列 / 填充 0.46 得分 7.10，
    text 策略 12 行 × 6 列 / 填充 0.76 得分 7.14 —— 以 0.04 之差胜出，
    结果 11 列被砍成 6 列，表头还被挤出表格变成正文。

    真实边框一定比"按文字位置猜"可靠，所以改成**分级**：上一级策略只要产出
    通过校验的表，就不再看下一级；只有在上一级什么都拿不到时才降级。
    同一级内仍然按填充率选（填充率在同级之间比较才有意义）。
    """
    if strategies is None:
        # lines 策略基于真实边框线，最准确，优先
        # text 策略靠文字对齐推断，容易把段落误判成表格，仅作补充
        strategies = [
            ("lines", {"vertical_strategy": "lines", "horizontal_strategy": "lines"}),
            ("lines_snap", {"vertical_strategy": "lines", "horizontal_strategy": "lines",
                            "snap_tolerance": 4, "join_tolerance": 4}),
            ("text", {"vertical_strategy": "text", "horizontal_strategy": "lines",
                      "min_words_vertical": 2}),
        ]

    rejected = []

    for name, st in strategies:
        try:
            tables = page.find_tables(table_settings=st)
        except Exception:
            continue
        if not tables:
            continue

        valid = []
        for t in tables:
            try:
                d = t.extract()
            except Exception:
                continue
            ok, reason = is_real_table(d)
            if ok:
                valid.append(t)
            else:
                rejected.append(reason)

        if not valid:
            continue

        # 本级策略有效——在本级内按填充率取最优，不再降级尝试
        best_in_tier = None
        best_fill = -1.0
        for t in valid:
            try:
                d = t.extract()
            except Exception:
                continue
            total_cells = 0
            filled = 0
            for row in d:
                for c in row:
                    total_cells += 1
                    if (c or "").strip():
                        filled += 1
            if total_cells == 0:
                continue
            fill_rate = filled / total_cells
            if fill_rate > best_fill:
                best_fill = fill_rate
                best_in_tier = t
        if best_in_tier is not None:
            # 一页多表：本级策略认出的所有合法表一起返回（各自独立建表）
            return valid, st, best_fill, rejected

    return [], None, 0.0, rejected
