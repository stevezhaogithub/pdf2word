"""
配置加载模块

职责：
    从 YAML 配置文件加载所有参数，以结构化对象提供给其他模块使用。

为什么用配置文件而不直接写在代码里：
    - 修改参数不需要改代码，降低出错风险
    - 不同场景（高精度模式/快速模式）可以使用不同配置文件
    - 符合"开闭原则"——行为可通过配置改变，代码本身不需要修改
    - 让非开发者也能调整参数

使用示例：
    from core.config import get_config
    cfg = get_config()
    print(cfg.standard_sizes)   # 标准字号列表
    print(cfg.layout.full_width_ratio)  # 全宽填充判断比例
"""
from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, List, Optional, Any

import yaml


# ============================================================
# 子配置数据类（分组管理不同领域的参数）
# ============================================================

@dataclass
class LayoutConfig:
    """版面分析相关参数"""
    # 两个元素 x 坐标差超过此值认为属于不同列（单位：pt，1inch=72pt）
    column_gap_threshold_pt: float = 72.0
    # 列最小宽度，小于此值不认为是独立列
    min_column_width_pt: float = 72.0
    # 填充矩形宽度超过页宽此比例 → 认为是全宽背景条
    full_width_ratio: float = 0.7
    # 填充矩形高度小于此值 → 认为是细线（如链接下划线）
    thin_line_threshold_pt: float = 2.0
    # 居中判断容忍值：左右空白差异小于此值视为居中
    center_alignment_tolerance_pt: float = 30.0
    # 段间距检测阈值：块间 y 方向间距超过此值视为明显段落分隔
    block_gap_threshold_pt: float = 4.0


@dataclass
class ImageConfig:
    """图像处理参数（用于图片/扫描 PDF 输入路径）"""
    # OCR 前的最低 DPI，低于此值先上采样
    min_dpi_for_ocr: int = 150
    # 颜色采样时 bbox 外扩像素数（取背景色用）
    color_sample_margin_px: int = 3
    # 上采样目标 DPI
    target_dpi_for_upscale: int = 300


@dataclass
class DocxConfig:
    """Word 文档生成参数"""
    # 默认页面边距（pt）
    default_margin_pt: float = 72.0
    # 默认行距倍数（1.0 = 单倍行距）
    default_line_spacing: float = 1.0
    # 是否将字号吸附到标准字号表
    snap_font_sizes: bool = True
    # 多栏布局中列与列之间的间距（pt）
    table_column_spacing_pt: float = 12.0


@dataclass
class AppConfig:
    """
    应用全局配置（聚合所有子配置）。

    这是整个程序的"配置中心"，所有模块通过 get_config() 获取同一份配置实例。
    """
    # 标准字号表：PDF 中的字号会被"吸附"到表中最近的值
    standard_sizes: List[float] = field(default_factory=lambda: [
        6, 7, 8, 9, 9.5, 10, 10.5, 11, 12, 13, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72
    ])
    # 字号吸附阈值（pt）：超出此距离不吸附，保留原始值
    size_snap_threshold: float = 0.8
    # 颜色量化阈值（RGB 欧氏距离）：距离小于此值视为同一颜色
    color_quantize_threshold: int = 15
    # 装饰元素策略：rasterize | unicode_map | ignore
    icon_strategy: str = "rasterize"
    # 版面分析配置
    layout: LayoutConfig = field(default_factory=LayoutConfig)
    # 图像处理配置
    image: ImageConfig = field(default_factory=ImageConfig)
    # Word 生成配置
    docx: DocxConfig = field(default_factory=DocxConfig)
    # 页面尺寸映射（名称 → [宽pt, 高pt]）
    page_sizes: Dict[str, List[float]] = field(default_factory=lambda: {
        "A4": [595.28, 841.89],
        "Letter": [612.0, 792.0],
    })


# ============================================================
# 加载函数
# ============================================================

def load_config(config_path: Optional[str] = None) -> AppConfig:
    """
    加载配置文件，返回 AppConfig 对象。

    参数：
        config_path: YAML 配置文件路径。None 时自动查找 config/default.yaml。

    为什么要自动查找：
        方便开发时直接运行，不需要手动指定路径。
        自动查找策略：从本文件向上找项目根目录，再找 config/default.yaml。
    """
    if config_path is None:
        # __file__ 是本模块文件，parent.parent 是项目根目录
        project_root = Path(__file__).parent.parent
        config_path = project_root / "config" / "default.yaml"

    config_path = Path(config_path)
    if not config_path.exists():
        # 配置文件不存在时使用全默认值，不报错（方便单元测试）
        return AppConfig()

    with open(config_path, "r", encoding="utf-8") as f:
        data: Dict[str, Any] = yaml.safe_load(f) or {}

    # 从 YAML 字典逐层构建配置对象
    layout_data = data.get("layout", {})
    image_data = data.get("image", {})
    docx_data = data.get("docx", {})

    return AppConfig(
        standard_sizes=data.get("standard_sizes", [
            6, 7, 8, 9, 9.5, 10, 10.5, 11, 12, 14, 16, 18, 20, 22, 24, 28, 36, 48, 72
        ]),
        size_snap_threshold=float(data.get("size_snap_threshold", 0.8)),
        color_quantize_threshold=int(data.get("color_quantize_threshold", 15)),
        icon_strategy=data.get("icon_strategy", "rasterize"),
        page_sizes=data.get("page_sizes", {"A4": [595.28, 841.89], "Letter": [612.0, 792.0]}),
        layout=LayoutConfig(
            column_gap_threshold_pt=float(layout_data.get("column_gap_threshold_pt", 72.0)),
            min_column_width_pt=float(layout_data.get("min_column_width_pt", 72.0)),
            full_width_ratio=float(layout_data.get("full_width_ratio", 0.7)),
            thin_line_threshold_pt=float(layout_data.get("thin_line_threshold_pt", 2.0)),
            center_alignment_tolerance_pt=float(layout_data.get("center_alignment_tolerance_pt", 30.0)),
            block_gap_threshold_pt=float(layout_data.get("block_gap_threshold_pt", 4.0)),
        ),
        image=ImageConfig(
            min_dpi_for_ocr=int(image_data.get("min_dpi_for_ocr", 150)),
            color_sample_margin_px=int(image_data.get("color_sample_margin_px", 3)),
            target_dpi_for_upscale=int(image_data.get("target_dpi_for_upscale", 300)),
        ),
        docx=DocxConfig(
            default_margin_pt=float(docx_data.get("default_margin_pt", 72.0)),
            default_line_spacing=float(docx_data.get("default_line_spacing", 1.0)),
            snap_font_sizes=bool(docx_data.get("snap_font_sizes", True)),
            table_column_spacing_pt=float(docx_data.get("table_column_spacing_pt", 12.0)),
        ),
    )


def load_font_fallback(config_path: Optional[str] = None) -> Dict[str, str]:
    """
    加载字体回退映射表，返回扁平字典（原始字体名 → 首选替代字体名）。

    YAML 文件中每个字体有 preferred/fallback/bold/italic 多个字段，
    这里只提取 preferred（首选替代字体），简化为 {原始字体名: 替代字体名} 格式，
    方便调用方直接用 fallback_map.get(font_name, font_name) 查找替代字体。

    为什么单独放一个文件：
        字体回退映射随项目使用场景增多会扩展，独立文件方便用户自定义。
    """
    if config_path is None:
        project_root = Path(__file__).parent.parent
        config_path = project_root / "config" / "font_fallback.yaml"

    config_path = Path(config_path)
    if not config_path.exists():
        return {}

    with open(config_path, "r", encoding="utf-8") as f:
        data = yaml.safe_load(f) or {}

    # YAML 结构：data["mappings"] = {字体名: {preferred: ..., fallback: ...}}
    # 这里提取为扁平字典：{字体名: preferred} 便于直接查询
    mappings_raw = data.get("mappings", {})
    result: Dict[str, str] = {}
    for font_name, entry in mappings_raw.items():
        if isinstance(entry, dict) and "preferred" in entry:
            result[font_name] = entry["preferred"]
        elif isinstance(entry, str):
            # 兼容简写格式（直接写替代字体名）
            result[font_name] = entry
    return result


# ============================================================
# 全局单例（只加载一次，避免重复 IO）
# ============================================================
# 为什么用全局变量而不是每次都 load：
#   配置文件在运行期间不会变，多次加载浪费时间。
#   用单例确保全程使用同一份配置。
_default_config: Optional[AppConfig] = None
_font_fallback_cache: Optional[Dict[str, str]] = None


def get_config() -> AppConfig:
    """获取全局默认配置（单例模式）"""
    global _default_config
    if _default_config is None:
        _default_config = load_config()
    return _default_config


def get_font_fallback() -> Dict[str, str]:
    """获取全局字体回退映射（单例模式）"""
    global _font_fallback_cache
    if _font_fallback_cache is None:
        _font_fallback_cache = load_font_fallback()
    return _font_fallback_cache


def reset_config_cache() -> None:
    """
    清除配置缓存（主要用于单元测试，让测试可以用不同配置）。
    正常运行时不需要调用这个函数。
    """
    global _default_config, _font_fallback_cache
    _default_config = None
    _font_fallback_cache = None
