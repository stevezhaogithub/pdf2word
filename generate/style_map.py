"""
样式映射模块

职责：
    将 IR（中间表示）中的样式信息转换为 python-docx 能理解的格式。

    具体包括：
        - hex 颜色字符串 → python-docx 的 RGBColor 对象
        - pt 字号 → python-docx 的 Pt() 对象
        - 字体名 → 考虑回退表后的实际字体名
        - 粗体/斜体/对齐方式的映射

为什么单独抽一个模块：
    将"逻辑"（IR是什么）与"格式转换"（如何写入docx）分离，
    使得 docx_builder.py 更简洁，也方便日后添加新格式（如 HTML/PDF 输出）。
"""
from __future__ import annotations

from typing import Optional, Tuple

from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

from core.config import get_config, get_font_fallback
from core.model import RunStyle


def hex_to_rgbcolor(hex_color: str) -> RGBColor:
    """
    将 #RRGGBB 十六进制颜色字符串转换为 python-docx 的 RGBColor 对象。

    参数：
        hex_color: 如 '#e7f1fa' 或 '#E7F1FA'

    返回值：
        python-docx RGBColor 对象，可直接赋给 run.font.color.rgb

    注意：
        如果颜色字符串格式不对，默认返回黑色（#000000），
        避免因为一个颜色出错导致整个转换失败。
    """
    try:
        h = hex_color.lstrip("#")
        if len(h) != 6:
            raise ValueError(f"颜色格式不对：{hex_color}")
        r = int(h[0:2], 16)
        g = int(h[2:4], 16)
        b = int(h[4:6], 16)
        return RGBColor(r, g, b)
    except Exception:
        # 发生任何错误，退回到黑色，打印警告
        print(f"[样式映射][警告] 无法解析颜色 '{hex_color}'，使用黑色代替")
        return RGBColor(0, 0, 0)


def hex_to_rgb_tuple(hex_color: str) -> Tuple[int, int, int]:
    """
    将 #RRGGBB 颜色字符串转换为 (R, G, B) 整数元组。

    用于需要直接操作 OpenXML 的场景（比如 <w:shd> 底纹设置），
    因为 OpenXML 需要纯 6 位十六进制字符串，而非 RGBColor 对象。
    """
    try:
        h = hex_color.lstrip("#")
        return (int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))
    except Exception:
        return (0, 0, 0)


def hex_to_openxml_color(hex_color: str) -> str:
    """
    将 #RRGGBB 颜色字符串转换为 OpenXML 需要的 6 位大写十六进制字符串。

    OpenXML 中颜色格式要求不含 '#' 前缀，且通常用大写，
    例如：<w:shd w:fill="E7F1FA" .../>

    参数：
        hex_color: '#e7f1fa' 或 '#E7F1FA' 格式

    返回值：
        'E7F1FA'（大写，不含#）
    """
    return hex_color.lstrip("#").upper()


def resolve_font_name(font: str) -> str:
    """
    查询字体回退表，如果字体名在回退表中有对应值则替换，否则原样返回。

    为什么需要字体回退：
        PDF/PPTX 中的字体（如 MicrosoftYaHei）在 macOS 上可能没有安装，
        但 macOS 上有等效字体（如 PingFang SC）。
        通过配置文件中的回退表做映射，避免 Word 中出现字体缺失的情况。

    参数：
        font: 已归一化的字体名（已去掉 -Bold/-Regular 等后缀）

    返回值：
        映射后的字体名（或原字体名）
    """
    fallback_map = get_font_fallback()
    # fallback_map 结构：{"MicrosoftYaHei": "PingFang SC", ...}
    return fallback_map.get(font, font)


def map_alignment(align: str) -> WD_ALIGN_PARAGRAPH:
    """
    将 IR 对齐字符串映射为 python-docx 的对齐枚举值。

    参数：
        align: 'left' / 'center' / 'right' / 'justify'

    返回值：
        WD_ALIGN_PARAGRAPH 枚举值
    """
    _mapping = {
        "left": WD_ALIGN_PARAGRAPH.LEFT,
        "center": WD_ALIGN_PARAGRAPH.CENTER,
        "right": WD_ALIGN_PARAGRAPH.RIGHT,
        "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
    }
    # 找不到时默认左对齐（最安全的选择）
    return _mapping.get(align.lower(), WD_ALIGN_PARAGRAPH.LEFT)


def apply_run_style(docx_run, style: RunStyle) -> None:
    """
    将 IR RunStyle 中的样式属性应用到 python-docx 的 Run 对象上。

    参数：
        docx_run: python-docx 的 Run 对象（即一段格式相同的文字）
        style: IR 中的 RunStyle 样式对象

    注意：
        None 值的属性会跳过，不会覆盖已有样式，
        这样可以安全地应用"部分样式"。
    """
    font = docx_run.font

    # 字体名：先经过回退表映射，再赋值
    if style.font:
        font.name = resolve_font_name(style.font)

    # 字号：Pt() 把磅值包装成 python-docx 能识别的对象
    if style.size_pt is not None:
        font.size = Pt(style.size_pt)

    # 颜色
    if style.color:
        font.color.rgb = hex_to_rgbcolor(style.color)

    # 粗体（None 表示"继承文档样式"，True/False 表示"明确指定"）
    if style.bold is not None:
        font.bold = style.bold

    # 斜体
    if style.italic is not None:
        font.italic = style.italic

    # 下划线：简历中超链接、姓名强调等场景会用到
    if style.underline:
        font.underline = True

    # 删除线（简历中较少用，但 IR 模型支持，一并处理）
    if style.strike:
        font.strike = True
