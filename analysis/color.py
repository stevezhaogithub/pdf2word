"""
颜色处理工具

职责：
    - 将各种来源的颜色格式统一转换为 '#rrggbb' 十六进制字符串
    - 颜色量化（将视觉相近的颜色合并，减少噪音）
    - 颜色距离计算

颜色来源和格式说明：
    - PyMuPDF span（文字颜色）：Python int，格式为 0xRRGGBB
        例：0（黑色）、255（纯蓝 0x0000FF）
    - PyMuPDF drawing（填充颜色）：(r, g, b) 浮点元组，各值在 0.0~1.0
        例：(0.906, 0.945, 0.980) 表示浅蓝色
    - Word / 统一输出格式：'#rrggbb' 小写字符串
        例：'#000000'（黑）、'#e7f1fa'（浅蓝）
"""
from __future__ import annotations

import math
from typing import Tuple, Optional, List


def int_color_to_hex(color_int: int) -> str:
    """
    将 PyMuPDF span 的颜色（整数，0xRRGGBB 编码）转换为十六进制字符串。

    参数：
        color_int: 整数颜色，例如 0 = 黑色，255 = 纯蓝，16711680 = 纯红

    返回值：
        '#rrggbb' 格式字符串，例如 '#000000'、'#0000ff'

    原理：
        0xRRGGBB 整数中，高16位是红色，中8位是绿色，低8位是蓝色。
        用位运算取出各分量，再格式化为两位十六进制。
    """
    r = (color_int >> 16) & 0xFF    # 取红色分量（高16位中的低8位）
    g = (color_int >> 8) & 0xFF     # 取绿色分量（中间8位）
    b = color_int & 0xFF            # 取蓝色分量（低8位）
    return f"#{r:02x}{g:02x}{b:02x}"


def fitz_color_to_hex(fitz_color: Tuple[float, float, float]) -> str:
    """
    将 PyMuPDF drawing 填充颜色（浮点 RGB，各分量在 0.0~1.0）转换为十六进制字符串。

    参数：
        fitz_color: (r, g, b) 元组，每个值在 0.0 到 1.0 之间

    返回值：
        '#rrggbb' 格式字符串

    注意：
        使用 round() 而不是 int() 是为了避免浮点精度导致的颜色偏差。
        例如：0.9803921... × 255 = 249.99...，int() 会得到 249，round() 得到 250。
    """
    r = max(0, min(255, int(round(fitz_color[0] * 255))))
    g = max(0, min(255, int(round(fitz_color[1] * 255))))
    b = max(0, min(255, int(round(fitz_color[2] * 255))))
    return f"#{r:02x}{g:02x}{b:02x}"


def hex_to_rgb(hex_color: str) -> Tuple[int, int, int]:
    """
    将十六进制颜色字符串转换为 (r, g, b) 整数元组。

    参数：
        hex_color: '#rrggbb' 格式，带不带 '#' 都可以

    返回值：
        (r, g, b) 元组，各值在 0~255 之间
    """
    h = hex_color.lstrip("#")
    return int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)


def color_distance(color1: str, color2: str) -> float:
    """
    计算两个十六进制颜色的欧氏距离（RGB 色彩空间）。

    参数：
        color1, color2: '#rrggbb' 格式颜色

    返回值：
        距离值，范围 0~441.67：
            0      = 完全相同
            441.67 = 黑（#000000）和白（#ffffff）之间的最大距离

    为什么用欧氏距离：
        在 RGB 空间中，欧氏距离能较直观地反映颜色的视觉差异。
        经验上，距离 < 15 时人眼几乎无法区分两种颜色。
    """
    r1, g1, b1 = hex_to_rgb(color1)
    r2, g2, b2 = hex_to_rgb(color2)
    return math.sqrt((r1 - r2) ** 2 + (g1 - g2) ** 2 + (b1 - b2) ** 2)


def normalize_color(
    hex_color: str,
    palette: Optional[List[str]] = None,
    threshold: float = 15.0,
) -> str:
    """
    颜色量化：如果 hex_color 与调色板中某个颜色很相近，返回调色板颜色。

    参数：
        hex_color: 要量化的颜色
        palette: 参考调色板（已知颜色列表），为 None 则直接返回原颜色
        threshold: 距离阈值，小于此值认为是同一种颜色

    返回值：
        量化后的颜色字符串

    使用场景：
        扫描件 OCR 或低质量 PDF 中，同一设计色可能出现细微偏差，
        量化后输出更整洁，避免生成出几十种几乎相同的颜色。
    """
    if palette is None:
        return hex_color

    best_match = hex_color
    best_dist = float("inf")

    for ref_color in palette:
        dist = color_distance(hex_color, ref_color)
        if dist < best_dist:
            best_dist = dist
            best_match = ref_color

    # 只有距离足够小才吸附，否则保留原始颜色
    return best_match if best_dist < threshold else hex_color


def is_dark_color(hex_color: str, threshold: int = 128) -> bool:
    """
    判断一个颜色是否为"深色"。

    参数：
        hex_color: '#rrggbb' 格式颜色
        threshold: 亮度阈值（0~255），低于此值视为深色

    返回值：
        True 表示深色（文字在上面应用白色），False 表示浅色

    原理：
        使用感知亮度公式（人眼对绿色最敏感，对蓝色最不敏感）：
        L = 0.299×R + 0.587×G + 0.114×B
        这比简单平均 (R+G+B)/3 更接近人眼感知。
    """
    r, g, b = hex_to_rgb(hex_color)
    luminance = 0.299 * r + 0.587 * g + 0.114 * b
    return luminance < threshold
