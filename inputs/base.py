"""
解析器接口与注册表

这个模块定义了所有输入解析器必须遵守的接口（抽象基类），
并提供一个"注册表"，把文件扩展名映射到对应的解析器类。

为什么使用注册表模式（符合开闭原则）：
    当需要新增支持的格式（如 DOCX、TXT）时：
        - 不需要修改这里的代码（关闭修改）
        - 只需新建一个解析器文件，并调用 register_parser 注册（开放扩展）
    这样新增功能不会影响已有功能，降低了引入 bug 的风险。

使用示例：
    from inputs.base import get_parser
    parser = get_parser("resume.pdf")
    if parser:
        ir_doc = parser.parse("resume.pdf")
"""
from __future__ import annotations

from abc import ABC, abstractmethod
from pathlib import Path
from typing import Dict, List, Optional, Type

from core.model import IRDocument


class InputParser(ABC):
    """
    解析器抽象基类。

    所有输入格式的解析器都必须继承这个类，并实现 parse() 和 supports() 方法。
    "抽象基类"的意思是：这个类不能直接实例化，只能被继承后使用。

    好处：
        保证了所有解析器都有统一的接口，调用方不需要关心是哪种格式，
        只需调用 parser.parse(path) 就能得到标准的 IRDocument。
    """

    @abstractmethod
    def parse(self, path: str) -> IRDocument:
        """
        解析输入文件，返回中间表示文档。

        参数：
            path: 输入文件路径

        返回值：
            IRDocument 对象

        注意：
            实现时应处理文件不存在、格式损坏等异常，
            并以用户能理解的中文错误信息抛出异常。
        """
        ...

    @abstractmethod
    def supports(self, path: str) -> bool:
        """
        判断本解析器是否支持该文件。

        参数：
            path: 文件路径

        返回值：
            True 表示支持，False 表示不支持
        """
        ...


# ============================================================
# 全局注册表
# ============================================================
# 字典：文件扩展名（小写，含点）→ 解析器类
# 例如：{".pdf": PDFParser, ".pptx": PPTXParser, ".png": ImageParser}
# 注意：这里存的是类本身（Type[InputParser]），不是实例
_registry: Dict[str, Type[InputParser]] = {}


def register_parser(extensions: List[str], parser_class: Type[InputParser]) -> None:
    """
    向注册表注册一个解析器。

    参数：
        extensions: 支持的文件扩展名列表，如 [".pdf"] 或 [".png", ".jpg", ".jpeg"]
        parser_class: 解析器类（传入类本身，不是实例）

    使用示例：
        from inputs.base import register_parser
        register_parser([".pdf"], PDFParser)  # 在 pdf_parser.py 末尾调用

    注意：
        通常在解析器模块（如 pdf_parser.py）的末尾调用，
        使得导入该模块时自动完成注册。
    """
    for ext in extensions:
        _registry[ext.lower()] = parser_class


def get_parser(path: str) -> Optional[InputParser]:
    """
    根据文件扩展名从注册表找到合适的解析器并实例化。

    参数：
        path: 文件路径

    返回值：
        InputParser 实例，如果没有匹配的解析器则返回 None

    使用示例：
        parser = get_parser("resume.pdf")
        if parser is None:
            print("不支持此格式")
        else:
            ir = parser.parse("resume.pdf")
    """
    ext = Path(path).suffix.lower()
    parser_class = _registry.get(ext)
    if parser_class is None:
        return None
    return parser_class()


def list_supported_formats() -> List[str]:
    """返回所有已注册的支持格式列表（扩展名）"""
    return sorted(_registry.keys())
