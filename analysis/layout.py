"""
版面分析工具

职责：
    - 识别填充矩形的类型（全宽背景条 / 细线装饰 / 普通矩形）
    - 将背景填充与文字块关联（判断某段文字是否有背景色）
    - 检测文字对齐方式（居中 / 左对齐 / 右对齐）
    - 计算文字内容的边界框（用于设置 Word 页边距）

为什么需要版面分析：
    PDF 中的文字和图形是分开存储的。想还原"章节标题有蓝色背景"这种效果，
    就需要找到"哪个填充矩形在哪段文字的下方"，然后把颜色赋给那段文字。
"""
from __future__ import annotations

from typing import List, Dict, Any, Optional, Tuple

from core.model import Shading


def classify_fills(
    fills: List[Dict[str, Any]],
    page_width_pt: float,
    full_width_ratio: float = 0.7,
    thin_line_threshold_pt: float = 2.0,
) -> List[Dict[str, Any]]:
    """
    对填充矩形进行分类，给每个填充加上类型标签。

    分类规则：
        is_full_width = True  → 全宽背景条（通常是章节标题背景色）
        is_thin_line  = True  → 细线（链接下划线、装饰分割线）
        其余          → 普通装饰矩形

    参数：
        fills: 填充矩形列表，每个元素包含 rect 和 color
        page_width_pt: 页面宽度（磅）
        full_width_ratio: 判断"全宽"的宽度比例阈值
        thin_line_threshold_pt: 判断"细线"的高度阈值（磅）

    返回值：
        加上了分类标签的填充列表（原列表的副本，不修改原始数据）
    """
    classified = []
    for fill in fills:
        rect = fill["rect"]  # [x0, y0, x1, y1]
        rect_width = rect[2] - rect[0]
        rect_height = rect[3] - rect[1]

        classified.append({
            **fill,
            "is_full_width": rect_width > page_width_pt * full_width_ratio,
            "is_thin_line": rect_height < thin_line_threshold_pt,
        })
    return classified


def find_shading_for_block(
    block_bbox: List[float],
    fills: List[Dict[str, Any]],
) -> Optional[Shading]:
    """
    查找与文字块在垂直方向重叠的全宽填充，作为该文字块的背景底纹。

    参数：
        block_bbox: 文字块的坐标 [x0, y0, x1, y1]（磅）
        fills: 已分类的填充矩形列表（需包含 is_full_width 和 is_thin_line 字段）

    返回值：
        Shading 对象（如果找到了背景填充），否则 None

    工作原理：
        遍历所有全宽填充矩形，检查哪个和文字块在 y 方向上重叠。
        重叠说明这个填充就是该行文字的背景色。

    为什么只检查"全宽"填充：
        只有全宽填充才是章节标题背景这类结构性背景色。
        细线（链接下划线）和小矩形是装饰元素，不作为段落背景。
    """
    block_y0, block_y1 = block_bbox[1], block_bbox[3]

    for fill in fills:
        # 只关心全宽填充，跳过细线和普通小矩形
        if not fill.get("is_full_width", False):
            continue
        if fill.get("is_thin_line", False):
            continue

        fill_rect = fill["rect"]
        fill_y0, fill_y1 = fill_rect[1], fill_rect[3]

        # 检查垂直方向是否重叠
        # 使用 2pt 容忍值，处理 PDF 坐标的浮点精度问题
        tolerance = 2.0
        if block_y0 <= fill_y1 + tolerance and block_y1 >= fill_y0 - tolerance:
            # 找到了与此文字块重叠的全宽背景填充
            return Shading(fill=fill["color"])

    return None


def detect_alignment(
    line_bbox: List[float],
    page_width_pt: float,
    margin_estimate_pt: float,
    tolerance: float = 30.0,
) -> str:
    """
    根据文字行的 bbox 推断对齐方式。

    参数：
        line_bbox: 文字行坐标 [x0, y0, x1, y1]（磅）
        page_width_pt: 页面宽度（磅）
        margin_estimate_pt: 估算的页边距（通常用该块的 x0 值）
        tolerance: 居中判断容忍值（磅）

    返回值：
        'left' | 'center' | 'right'

    算法说明：
        计算文字左侧留白（text_left - margin）和右侧留白（page_right_edge - text_right）。
        如果左右留白差异在容忍值内，且左侧留白不是极小值（说明文字确实不在左边缘），
        则认为是居中对齐；
        如果左侧留白明显大于右侧，认为是右对齐；
        其他情况默认左对齐。
    """
    x0, x1 = line_bbox[0], line_bbox[2]
    text_width = x1 - x0

    # 用页面边距估算"有效文字区域"的边界
    effective_left = margin_estimate_pt
    effective_right = page_width_pt - margin_estimate_pt

    left_space = x0 - effective_left      # 文字左侧的空白
    right_space = effective_right - x1    # 文字右侧的空白

    # 居中：左右空白相差不大，且左侧空白不是0（说明不是顶格左对齐）
    if abs(left_space - right_space) < tolerance and left_space > 5:
        return "center"

    # 右对齐：左侧空白明显大于右侧
    if left_space > right_space + tolerance:
        return "right"

    return "left"


def compute_content_bbox(
    blocks: List[Dict[str, Any]],
) -> Optional[List[float]]:
    """
    计算所有文字块的整体边界框（用于推算页边距）。

    参数：
        blocks: PyMuPDF 文字块列表

    返回值：
        [min_x0, min_y0, max_x1, max_y1]（磅），如果没有文字块则返回 None

    用途：
        通过计算文字内容的实际区域，反推出原 PDF 的页边距，
        然后在 Word 文档中设置相同的页边距，让输出更接近原件。
    """
    x0_list, y0_list, x1_list, y1_list = [], [], [], []

    for block in blocks:
        if block.get("type") != 0:  # 只处理文字块（type=0）
            continue
        bbox = block.get("bbox")
        if not bbox:
            continue
        x0_list.append(bbox[0])
        y0_list.append(bbox[1])
        x1_list.append(bbox[2])
        y1_list.append(bbox[3])

    if not x0_list:
        return None

    return [min(x0_list), min(y0_list), max(x1_list), max(y1_list)]


def group_blocks_by_vertical_gap(
    blocks: List[Dict[str, Any]],
    gap_threshold_pt: float = 12.0,
) -> List[List[Dict[str, Any]]]:
    """
    按垂直间距将文字块分组（用于后续的章节检测）。

    当两个相邻文字块之间的 y 方向间距超过 gap_threshold_pt 时，
    认为它们属于不同的"视觉组"，将其分组。

    参数：
        blocks: 文字块列表（按 y 坐标排序）
        gap_threshold_pt: 分组间距阈值（磅）

    返回值：
        分组后的块列表，每个组是一个列表

    注意：Phase 1 暂时不使用这个函数，预留给 Phase 2 的章节检测。
    """
    if not blocks:
        return []

    groups: List[List[Dict[str, Any]]] = []
    current_group = [blocks[0]]

    for i in range(1, len(blocks)):
        prev_bbox = blocks[i - 1].get("bbox", [0, 0, 0, 0])
        curr_bbox = blocks[i].get("bbox", [0, 0, 0, 0])

        # 两个块之间的 y 方向间距
        gap = curr_bbox[1] - prev_bbox[3]

        if gap > gap_threshold_pt:
            # 间距超过阈值，开始新的组
            groups.append(current_group)
            current_group = [blocks[i]]
        else:
            current_group.append(blocks[i])

    if current_group:
        groups.append(current_group)

    return groups
