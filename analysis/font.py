"""
字体归一化工具

职责：
    - 将 PDF/PPTX 中的字体名归一化为标准形式（去除 -Bold/-Regular 等后缀）
    - 将字号吸附到标准字号表（避免 9.6pt 和 10pt 这类细微差异）
    - 检测字体名中是否隐含了粗体/斜体信息
    - 根据字体回退配置解析最终输出字体名

字体名规范化的必要性：
    同一个字体，不同 PDF 工具可能用不同名称表示：
        "MicrosoftYaHei"    ← Windows 常见
        "Microsoft YaHei"   ← Word 标准名
        "MicrosoftYaHei-Bold" ← PyMuPDF 有时这样命名
    归一化后统一用 "Microsoft YaHei" 表示，再通过回退表找到本机可用字体。
"""
from __future__ import annotations

import re
from typing import Optional, Tuple, List, Dict, Any


# 需要从字体名末尾剥离的后缀（不区分大小写）
# 为什么要剥离：这些后缀是字重/样式信息，应该用 bold/italic 属性表示，不是字体名的一部分
_STRIP_SUFFIXES = [
    "-bolditalic", "-boldoblique",
    "-bold",
    "-italic", "-oblique",
    "-regular", "-roman",
    "-light", "-thin", "-medium", "-semibold", "-extrabold", "-black",
    "-condensed", "-expanded",
    "mt",       # ArialMT → Arial
    "ps",       # 部分 PostScript 字体名带 PS 后缀
]

# 字体名中包含这些关键词时，表示该字体是粗体
_BOLD_KEYWORDS = [
    "bold", "heavy", "black", "extrabold", "demibold", "semibold", "demi",
]

# 字体名中包含这些关键词时，表示该字体是斜体
_ITALIC_KEYWORDS = [
    "italic", "oblique", "slanted",
]


def is_bold_font_name(font_name: str) -> bool:
    """
    判断字体名是否隐含了粗体信息。

    有些 PDF 中，粗体通过字体名（如 MicrosoftYaHei-Bold）而不是 flags 位来表达，
    我们需要两者都检查。

    参数：
        font_name: 原始字体名，如 "MicrosoftYaHei-Bold"

    返回值：
        True 表示字体名中包含粗体信息
    """
    name_lower = font_name.lower()
    return any(kw in name_lower for kw in _BOLD_KEYWORDS)


def is_italic_font_name(font_name: str) -> bool:
    """
    判断字体名是否隐含了斜体信息。

    参数：
        font_name: 原始字体名，如 "TimesNewRoman-Italic"

    返回值：
        True 表示字体名中包含斜体信息
    """
    name_lower = font_name.lower()
    return any(kw in name_lower for kw in _ITALIC_KEYWORDS)


def normalize_font_name(font_name: str) -> str:
    """
    归一化字体名：去除后缀（-Bold/-Regular 等），还原为基础字体名。

    参数：
        font_name: 原始字体名，如 "MicrosoftYaHei-Bold"、"ArialMT"

    返回值：
        归一化后的字体名，如 "MicrosoftYaHei"、"Arial"

    注意：
        这里只做字体名的文本清理，不做字体回退（回退由 resolve_font 完成）。
        粗体/斜体信息从名称中提取后，应该设置到 RunStyle.bold/italic 属性，
        而不是保留在字体名里。
    """
    if not font_name:
        return font_name

    # 去掉字体名中常见的数字和加号前缀（PDF 字体名有时有 "ABCDEF+FontName" 形式）
    # 例如 "AAAAAA+MicrosoftYaHei" → "MicrosoftYaHei"
    if "+" in font_name:
        font_name = font_name.split("+", 1)[1]

    # 逐一检查并剥离已知后缀（不区分大小写）
    name_lower = font_name.lower()
    for suffix in _STRIP_SUFFIXES:
        if name_lower.endswith(suffix):
            font_name = font_name[: len(font_name) - len(suffix)]
            break  # 每次只剥离一个后缀，避免过度剥离

    # 去除末尾可能留下的连字符
    font_name = font_name.rstrip("-").strip()

    return font_name if font_name else "Arial"  # 万一全被剥掉了，用 Arial 兜底


def snap_font_size(
    size_pt: float,
    standard_sizes: List[float],
    threshold: float = 0.8,
) -> float:
    """
    将字号吸附到最近的标准字号值。

    参数：
        size_pt: 原始字号（磅），如 9.6
        standard_sizes: 标准字号表，如 [9, 9.5, 10, 10.5, 11, 12, ...]
        threshold: 吸附阈值（磅），只有差距小于此值才吸附

    返回值：
        吸附后的字号，如 10.0（9.6 吸附到 10）

    为什么需要字号吸附：
        PDF 中字号往往是浮点数（如 9.6、10.08），这是由 PDF 内部的字体矩阵
        计算而来，并非设计师的真实意图。将其吸附到标准字号后，
        Word 文档中的字号更整洁，也更接近原设计意图。
    """
    if not standard_sizes:
        return round(size_pt, 1)

    # 找到距离最近的标准字号
    nearest = min(standard_sizes, key=lambda s: abs(s - size_pt))

    # 只有差距在阈值内才吸附，超出阈值则保留原值
    if abs(nearest - size_pt) <= threshold:
        return nearest
    return round(size_pt, 1)


def resolve_font(
    font_name: str,
    font_fallback: Dict[str, Any],
) -> Tuple[str, bool, bool]:
    """
    根据字体回退配置，解析出最终应用的字体名、是否强制加粗、是否强制斜体。

    参数：
        font_name: 归一化后的字体名（已去掉 -Bold 等后缀）
        font_fallback: 字体回退配置字典（来自 font_fallback.yaml）

    返回值：
        (resolved_font_name, force_bold, force_italic) 元组

    工作流程：
        1. 在回退表中查找原始字体名
        2. 找到了 → 返回 preferred 字体名（以及可能的 bold/italic 覆盖）
        3. 没找到 → 根据语言特征选择兜底字体（中文用 PingFang SC，西文用 Helvetica Neue）

    为什么不直接用原始字体名：
        Windows 字体（如 MicrosoftYaHei）在 macOS 上可能没有，需要用 PingFang SC 替代。
        回退表让这个映射关系可配置，而不是写死在代码里。
    """
    mappings = font_fallback.get("mappings", {})

    if font_name in mappings:
        entry = mappings[font_name]
        resolved = entry.get("preferred", font_name)
        force_bold = bool(entry.get("bold", False))
        force_italic = bool(entry.get("italic", False))
        return resolved, force_bold, force_italic

    # 没有找到精确匹配，根据字符特征选择兜底字体
    # 判断字体名是否表示中文字体（包含 Chinese/CJK 关键字，或常见中文字体名）
    cjk_patterns = [
        "yahei", "simhei", "simsun", "fangsong", "kaiti", "heiti",
        "songti", "pingfang", "noto.*cjk", "source han",
    ]
    is_cjk = any(
        re.search(p, font_name, re.IGNORECASE) for p in cjk_patterns
    )

    if is_cjk:
        default = font_fallback.get("default_cjk_fallback", "PingFang SC")
    else:
        default = font_fallback.get("default_sans_fallback", "Helvetica Neue")

    return default, False, False
