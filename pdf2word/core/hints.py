# -*- coding: utf-8 -*-
"""
转换后的分档提示语。

需求要求按文档类型分档告知用户识别结果的可信程度：
  文字版                -> 不提示
  打印体扫描件           -> 提示"建议抽查"
  拍照/翻拍件            -> 提示"需人工校对"
  含手写或严重模糊        -> 提示"无法可靠识别"

分档依据两个实测指标：
  1. OCR 平均置信度
  2. 页面"翻拍特征"得分（光照不均匀度 + 纸面占比，见 scanpage.estimate_photo_likelihood）

阈值来自 2026-12-04 五份真实样本的实测值：
  F 红头公文（打印体扫描）  置信度 0.79   翻拍特征 0.02
  D 影像说明（扫描）        置信度 0.82   翻拍特征 0.72
  C 用地申请表（拍照+手写）  置信度 0.71   翻拍特征 0.37

两点必须说清楚的局限：
  - 翻拍特征是经验指标，会把"页面里有大幅暗色图片"误判成翻拍件。
    所以提示语只说"可能"，并且宁可多提醒，不漏提醒。
  - 手写内容无法被可靠检测。只能对疑似翻拍件主动提醒"手写部分无法识别"，
    不能保证发现所有手写。
"""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import List

# 打印体扫描件：置信度达到这个水平且无翻拍特征 -> 建议抽查即可
OCR_PRINT_OK = 0.75
# 低于这个水平 -> 整体不可靠
OCR_ACCEPTABLE = 0.70
# 翻拍特征得分达到这个水平 -> 按拍照件处理
PHOTO_LIKELY = 0.30

LEVEL_NONE = "none"  # 纯文字版，无需提示
LEVEL_OK = "ok"  # 打印体扫描件，建议抽查
LEVEL_CHECK = "check"  # 疑似拍照/翻拍件，需人工校对
LEVEL_UNRELIABLE = "unreliable"  # 置信度偏低，无法可靠识别

LEVEL_LABELS = {
    LEVEL_NONE: "文字版",
    LEVEL_OK: "打印体扫描件",
    LEVEL_CHECK: "疑似拍照/翻拍件",
    LEVEL_UNRELIABLE: "识别不可靠",
}


@dataclass
class Hints:
    """一个文件的提示结论。"""

    level: str = LEVEL_NONE
    messages: List[str] = field(default_factory=list)

    @property
    def label(self) -> str:
        return LEVEL_LABELS.get(self.level, self.level)

    @property
    def needs_attention(self) -> bool:
        return self.level in (LEVEL_CHECK, LEVEL_UNRELIABLE)

    def as_dict(self) -> dict:
        return {"level": self.level, "label": self.label, "messages": list(self.messages)}


# 扫描件表格重建失败原因 -> 给用户看的话
_SCAN_FAIL_LABELS = {
    "skewed": "页面倾斜",
    "no_grid": "未检出表格线",
    "too_few_text": "文字块太少",
    "few_text_in_grid": "表内文字太少",
    "low_fill": "格子内容过少",
    "grid_too_small": "网格太小",
    "grid_too_dense": "网格过密",
    "table_too_narrow": "表格过窄",
    "table_too_short": "表格过矮",
    "image_too_small": "图像分辨率不足",
    "error": "处理出错",
}


def _scan_table_messages(stats: dict) -> List[str]:
    """
    扫描件表格的提示语。

    能重建就报数，不能重建就报"几页、为什么" —— 绝不允许沉默。
    扫描件表格是需求 3.3 的一期边界，用户必须知道自己拿到了什么。
    """
    if stats.get("mode") == "text":
        # 用户主动选的"仅提取文字"，不是"表格没转出来"，别用失败口径吓人
        return ["已按「仅提取文字」处理：未还原表格，全部内容按阅读顺序输出为文字段落。"]

    rebuilt = stats.get("scan_tables", 0) or 0
    failed = stats.get("scan_table_failed") or {}
    cells = stats.get("scan_table_cells", 0) or 0
    messages: List[str] = []

    rotated = stats.get("rotated_pages", 0) or 0
    if rotated:
        messages.append(
            f"有 {rotated} 页扫描件是横排内容被竖着扫进来的，已自动转正后识别，请核对表格方向与栏位。"
        )

    # 二期：歪页先转正再找表（原来 >1.5° 直接拒绝）。告诉用户"做了什么"，
    # 因为转正用了插值，字会比原件略糊一点。
    deskewed = stats.get("deskewed_pages", 0) or 0
    if deskewed:
        angles = stats.get("deskew_angles") or []
        detail = ""
        if angles:
            shown = "、".join(f"{a:+.1f}°" for a in angles[:5])
            detail = f"（{shown}{' 等' if len(angles) > 5 else ''}）"
        messages.append(
            f"有 {deskewed} 页扫描件是歪的{detail}，已自动转正后识别，请核对这几页的表格与行位。"
        )

    if rebuilt:
        messages.append(
            f"已把 {rebuilt} 张扫描件表格重建为 Word 表格（共 {cells} 个格子）；"
            "合并单元格已按线缺失还原，表头与跨行内容请核对。"
        )
    if failed:
        total = sum(failed.values())
        detail = "、".join(
            f"{_SCAN_FAIL_LABELS.get(k, k)} {v} 页"
            for k, v in sorted(failed.items(), key=lambda kv: -kv[1])
        )
        messages.append(
            f"另有 {total} 页疑似表格未能重建（{detail}），这些页的表格内容以文字形式呈现，需要手工重排。"
        )
    if not rebuilt and not failed:
        messages.append("扫描件中的表格不会重建为 Word 表格，会以文字形式呈现，需要手工重排。")
    return messages


def _level_of(stats: dict) -> str:
    """按 OCR 置信度与翻拍特征定档。两处（Word / Excel）共用同一套阈值。"""
    scanned = stats.get("scanned_pages", 0) or 0
    if scanned <= 0:
        return LEVEL_NONE

    ocr_avg = stats.get("ocr_avg")
    photo = stats.get("photo_avg")
    is_photo = photo is not None and photo >= PHOTO_LIKELY

    if ocr_avg is None or ocr_avg < OCR_ACCEPTABLE:
        return LEVEL_UNRELIABLE
    if is_photo or ocr_avg < OCR_PRINT_OK:
        return LEVEL_CHECK
    return LEVEL_OK


def _image_messages(stats: dict) -> List[str]:
    """
    插图的提示语。

    插图是"用户能直接看出来缺了东西"的一项，所以插了几张、跳过几张、
    为什么跳过都要说清楚。跳到原因用同一个标签表，避免这里自创说法。
    """
    from .images import REASON_LABELS

    added = stats.get("images_added", 0) or 0
    photos = stats.get("scan_photos", 0) or 0
    seals = stats.get("scan_seals", 0) or 0
    reasons = stats.get("image_skip_reasons") or {}
    skipped = sum(reasons.values())

    messages: List[str] = []
    if added:
        messages.append(
            f"已插入 {added} 张图片（按原文位置顺序单独成行，压缩后嵌入），"
            "请核对位置与清晰度是否够用。"
        )
    if photos or seals:
        detail = "、".join(
            part for part in (f"{photos} 张照片" if photos else "", f"{seals} 个印章" if seals else "") if part
        )
        messages.append(
            f"扫描件里识别出并插入了 {detail}（压缩为 JPEG，细节会比原件略糊），"
            "识别依据是「成块的非文字区域 / 红色印章」，请重点核对有没有该插没插、或把版面装饰当成了图。"
        )
    if skipped:
        detail = "、".join(
            f"{REASON_LABELS.get(k, k)} {v} 张" for k, v in sorted(reasons.items(), key=lambda kv: -kv[1])
        )
        messages.append(f"另有 {skipped} 张图未插入（{detail}），需要的话请从原件复制。")
    return messages


def _typography_messages(stats: dict) -> List[str]:
    """
    版式还原的提示语（四期）。

    字号/加粗/对齐是从 OCR 框推的，不是从原件读的，所以要主动交代
    "还原了几档字号、几行按加粗处理"，让用户知道哪些地方可能不准。
    """
    sizes = stats.get("type_sizes") or {}
    heavy = stats.get("heavy_lines", 0) or 0
    dedup = stats.get("dedup_paragraphs", 0) or 0
    upscaled = stats.get("upscaled_pages", 0) or 0

    messages: List[str] = []
    if sizes or heavy:
        detail = f"字号按行高还原为 {len(sizes)} 档"
        if heavy:
            detail += f"，{heavy} 行按黑体/加粗处理"
        messages.append(
            f"{detail}。字号、加粗、居中都是从扫描图像推断的，"
            "不是从原件读取的；请核对标题与落款是否与原件一致。"
        )
    if dedup:
        messages.append(f"有 {dedup} 处重复识别（红头/标题被拆成两遍）已自动合并，可省去手工删重。")
    if upscaled:
        messages.append(
            f"有 {upscaled} 页判定为小字页，已按 3 倍分辨率重新识别（耗时略增，字更全）。"
        )
    rescanned = stats.get("rescanned_lines", 0) or 0
    if rescanned:
        messages.append(
            f"有 {rescanned} 行原文没被识别出来（整页检测漏框，常见于淡字/密集页），"
            "已逐行补识别补回。补识别是绕开检测器直接读整行，偶尔会多出或看错一两个字，"
            "请对这类页扫一眼。"
        )
    return messages


def build_hints(stats: dict) -> Hints:
    """根据转换统计生成分档提示。"""
    scanned = stats.get("scanned_pages", 0) or 0
    images = _image_messages(stats)
    if scanned <= 0:
        # 文字版：除了插图以外不提示（插图也要说，用户会数图）
        return Hints(level=LEVEL_NONE, messages=images)

    ocr_avg = stats.get("ocr_avg")
    photo = stats.get("photo_avg")
    low_lines = stats.get("ocr_low_lines", 0) or 0

    is_photo = photo is not None and photo >= PHOTO_LIKELY
    level = _level_of(stats)

    messages: List[str] = []

    if level == LEVEL_OK:
        messages.append(
            f"含 {scanned} 页扫描件，识别置信度 {ocr_avg:.2f}，"
            "未发现翻拍特征，文字基本可信，建议抽看一遍。"
        )
    elif level == LEVEL_CHECK:
        if is_photo:
            messages.append(
                f"含 {scanned} 页扫描件，识别置信度 {ocr_avg:.2f}，"
                f"页面特征得分 {photo:.2f} 提示可能是拍照或翻拍件（也可能是页内有大幅图片），"
                "结果需要人工校对，重点核对数字、金额、专有名词与断句。"
            )
            messages.append("拍照件常含手写内容，手写部分无法可靠识别，请对照原件补录。")
        else:
            messages.append(
                f"含 {scanned} 页扫描件，识别置信度 {ocr_avg:.2f}，"
                "结果需要人工校对，重点核对数字、金额、专有名词与断句。"
            )
    else:
        avg_txt = f"{ocr_avg:.2f}" if ocr_avg is not None else "未知"
        messages.append(
            f"含 {scanned} 页扫描件，识别置信度 {avg_txt} 偏低，"
            "可能含手写或模糊内容，这部分无法可靠识别，请对照原件核对。"
        )

    if low_lines > 0:
        messages.append(
            f"有 {low_lines} 处内容识别置信度低于 50%，疑似手写或污损，无法可靠识别。"
        )

    # 表格：一期能重建"带框扫描表格"，失败时必须明说，不能让用户以为表已经好了
    messages.extend(_scan_table_messages(stats))

    # 横版页面：这几页在 Word 里是横放的（照 WPS 的做法），方向变了要说一声
    landscape = stats.get("landscape_pages", 0) or 0
    if landscape:
        messages.append(
            f"有 {landscape} 页内容是横版（含被竖着扫进来的横版表格），"
            "Word 里这几页已按横版页面排版（页面横放），请核对页面方向。"
        )

    messages.extend(_typography_messages(stats))
    messages.extend(images)
    return Hints(level=level, messages=messages)


def build_xlsx_hints(stats: dict) -> Hints:
    """
    「PDF 转 Excel」的提示语。

    与 Word 路径共用分档阈值，但话要说得更具体：Excel 的结果是要拿去算的，
    所以扫描件必须点名"核对数字与编码"，合并过续表要说清并了几处，
    没识别到表的页也要报数 —— 用户看到的是"少了几行"，而不是"少了几页表"。
    """
    tables = stats.get("tables", 0) or 0
    sheets = stats.get("sheets", 0) or 0
    merged = stats.get("merged_tables", 0) or 0
    scanned = stats.get("scanned_pages", 0) or 0
    no_table_pages = stats.get("pages_without_table", 0) or 0
    scan_tables = stats.get("scan_tables", 0) or 0
    rows = stats.get("data_rows", 0) or 0
    ocr_avg = stats.get("ocr_avg")
    failed = stats.get("scan_table_failed") or {}
    failed_total = sum(failed.values())

    level = _level_of(stats)
    messages: List[str] = []

    if sheets:
        head = f"已把正文与 {tables} 张表按原文顺序导出到同一张工作表（共 {rows} 行）"
        if merged:
            head += f"，其中 {merged} 处跨页续表已合并（重复表头已去掉）"
        messages.append(head + "。红头、标题、落款也在表内，可对照原件核对。")

    ambiguous = stats.get("ambiguous_continuations", 0) or 0
    if ambiguous:
        messages.append(
            f"另有 {ambiguous} 处相邻两页的表格列数相同、但下一页没有重印表头，"
            "已按两张表分别导出、没有合并（不猜）。"
            "如果其实是同一张表，把后一段的内容粘到前一段下面即可。"
        )

    if scanned:
        if level == LEVEL_OK:
            messages.append(
                f"含 {scanned} 页扫描件，识别置信度 {ocr_avg:.2f}，"
                "文字基本可信，建议打开抽看一遍再拿去算。"
            )
        elif level == LEVEL_CHECK:
            messages.append(
                f"含 {scanned} 页扫描件，识别置信度 {ocr_avg:.2f}，"
                "结果需要人工校对，重点核对数字、金额、编码与专有名词 —— 这些字段错了会直接影响汇总。"
            )
        else:
            avg_txt = f"{ocr_avg:.2f}" if ocr_avg is not None else "未知"
            messages.append(
                f"含 {scanned} 页扫描件，识别置信度 {avg_txt} 偏低，"
                "可能含手写或模糊内容，表格数字无法保证准确，请对照原件核对。"
            )
        if scan_tables:
            messages.append(
                f"其中 {scan_tables} 张表是从扫描件图像里重建的（合并单元格已还原），"
                "跨行跨列的内容请核对。"
            )
        if failed:
            detail = "、".join(
                f"{_SCAN_FAIL_LABELS.get(k, k)} {v} 页"
                for k, v in sorted(failed.items(), key=lambda kv: -kv[1])
            )
            messages.append(
                f"另有 {failed_total} 页疑似表格未能重建（{detail}），这些页的内容没有导出到 Excel。"
            )

    # 正文与表格混排的页：内容现在都会导出（照 WPS），提示从"没导出"改成
    # "按原文顺序一并导出" —— 用户最关心的就是"我那段正文/落款进没进表"。
    mixed = stats.get("mixed_pages", 0) or 0
    if mixed and tables:
        messages.append(
            f"其中 {mixed} 页是正文与表格混排，已按原文顺序一并导出"
            "（正文在表格前后，找起来直观）。"
        )

    # 扫描件"疑似有表但没重建出来"的页，上面已经单独解释过一次。
    # pages_without_table 把这类页也算进去了，这里减掉，否则同一页被两条
    # 提示各报一次，用户会以为有问题的页数凭空多一倍。
    bare_pages = max(no_table_pages - failed_total, 0)
    if bare_pages and tables:
        messages.append(
            f"另有 {bare_pages} 页没有识别到表格，这些页的正文已按文字形式导出。"
        )

    long_cells = stats.get("long_cells", 0) or 0
    if long_cells:
        messages.append(
            f"有 {long_cells} 个单元格超过 Excel 的 32767 字符上限，超出部分会被截断，"
            "完整内容请回原件查看。"
        )
    return Hints(level=level, messages=messages)
