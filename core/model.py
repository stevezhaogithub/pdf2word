"""
中间表示（IR）数据模型

这是整个系统的"通用语言"。
解析器（PDF/PPTX/图片）把输入转成 IRDocument，生成器再从 IRDocument 生成 Word。

把解析和生成用中间格式隔开，有三个关键好处：
    1. 调试方便：可以把 IR 导出为 JSON，人工检查内容是否正确，有问题直接改 JSON
    2. 解耦合：解析器和生成器互不依赖，各自只和 IR 交互
    3. 可扩展：新增输入格式只需产出 IR，不需要改生成代码

数据结构嵌套关系（从大到小）：
    IRDocument
        ├── DocumentMeta（元数据：来源文件、页面大小等）
        ├── List[Section]（区段：页面的逻辑分区）
        │       └── List[Column]（列：单栏或双栏中的一列）
        │               └── List[Block]（文本块：对应一个 Word 段落）
        │                       └── List[Line]（行）
        │                               └── List[Run]（文本片段：格式相同的连续文字）
        └── List[Decoration]（装饰元素：分割线、图标等非文字内容）
"""
from __future__ import annotations

from dataclasses import dataclass, field, asdict
from typing import List, Optional, Dict, Any

import json


@dataclass
class RunStyle:
    """
    文本片段（Run）的样式，对应 Word 中的 run-level 属性（<w:rPr>）。

    所有字段都是 Optional：None 表示"继承段落样式或使用 Word 默认值"。
    color 格式：'#rrggbb'，例如 '#000000' 表示黑色。
    size_pt 是磅值（pt），例如 18.0 表示 18 磅。
    """
    font: Optional[str] = None              # 字体名，如 "MicrosoftYaHei"
    size_pt: Optional[float] = None         # 字号（磅），如 18.0
    color: Optional[str] = None             # 文字颜色，格式 '#rrggbb'
    bold: bool = False                      # 是否加粗
    italic: bool = False                    # 是否斜体
    underline: bool = False                 # 是否下划线
    underline_color: Optional[str] = None   # 下划线颜色（用于超链接等）
    strike: bool = False                    # 是否删除线


@dataclass
class Run:
    """
    文本片段，对应 Word 中的 <w:r> 元素。
    同一个 Run 内的所有字符具有完全相同的样式。
    """
    text: str                               # 文字内容
    style: RunStyle = field(default_factory=RunStyle)


@dataclass
class Line:
    """
    文本行，包含若干 Run（每个 Run 可以有不同样式）。

    设计说明：
        一个 Line 通常对应 Word 中的一个段落（<w:p>）。
        我们不在段落内部用软换行（<w:br>），因为那样每行无法独立设置样式。
        把每一行单独作为一个段落，控制起来更精确。
    """
    runs: List[Run] = field(default_factory=list)
    bbox_pt: Optional[List[float]] = None   # 原始坐标 [x0,y0,x1,y1]，仅调试用


@dataclass
class Shading:
    """
    底纹（背景色），对应 Word 中的 <w:shd> 元素。

    Word 底纹的两个颜色说明：
        fill：背景色（我们主要用这个设置段落/单元格背景）
        color：前景色（底纹图案的颜色，通常设为 "auto"）
    pattern = "clear" 表示纯色填充（最常用的方式）。
    """
    fill: str = "#ffffff"       # 背景填充色，hex 格式，如 '#e7f1fa'
    color: str = "auto"         # 前景色，通常用 "auto" 让 Word 自动决定
    pattern: str = "clear"      # 底纹样式，"clear" = 纯色


@dataclass
class Border:
    """
    段落或表格边框，对应 Word 中的 <w:pBdr> 或 <w:tblBorders> 子元素。
    """
    style: str = "single"       # 线型：single | double | dashed | dotted
    color: str = "#000000"      # 颜色，hex
    width_pt: float = 0.5       # 线宽（磅）
    space_pt: float = 0.0       # 边框与文字的间距（磅）


@dataclass
class Block:
    """
    文本块，对应 Word 中的一个段落（<w:p>）。

    为什么用 List[Line] 而不是直接用 List[Run]：
        PDF 中一个"文本块"内部可能包含多行，每行的对齐方式可能不同。
        把每行对应一个 Word 段落，样式控制更精确，也更符合 Word 的排版逻辑。

    注意：Block 里的 lines 列表中通常只有一个 Line（一行 = 一段落）。
    如果有多个 Line，它们会被生成为连续的多个 Word 段落。
    """
    type: str = "paragraph"                 # 类型：paragraph | heading | list_item
    lines: List[Line] = field(default_factory=list)
    align: str = "left"                     # 对齐：left | center | right | justify
    shading: Optional[Shading] = None       # 段落背景色（通过 <w:shd> 实现）
    level: int = 0                          # 标题级别或列表缩进级别
    space_before_pt: float = 0.0            # 段前间距（磅）
    space_after_pt: float = 2.0             # 段后间距（磅，保留少量间距使文字不过于拥挤）
    line_spacing_pt: Optional[float] = None # 行间距（磅），None 表示单倍行距
    left_indent_pt: float = 0.0             # 左缩进（磅）
    right_indent_pt: float = 0.0            # 右缩进（磅）
    border_bottom: Optional[Border] = None  # 段落底部边框（用于模拟分割线）
    border_top: Optional[Border] = None     # 段落顶部边框


@dataclass
class Column:
    """
    页面列，包含若干文本块（Block）。

    单栏简历：整个页面是一个 Column。
    双栏简历：左右各一个 Column，在 Word 中用无边框表格来实现。
    为什么不用文本框：文本框在不同 Word 版本/系统上渲染差异很大，不稳定。
    """
    x_pt: float                             # 列左边界（原始坐标，磅）
    width_pt: float                         # 列宽（磅）
    blocks: List[Block] = field(default_factory=list)
    shading: Optional[Shading] = None       # 列背景色（用于双栏简历的有色侧栏）


@dataclass
class Section:
    """
    页面区段，包含若干列（Column）。

    一页简历通常可以分成若干逻辑区段：
        - 页眉区（姓名、联系方式）
        - 主体区（教育、工作经历等，可能是多栏）
    Phase 1 暂时把整页作为一个 Section。
    """
    id: str                                 # 区段 ID，如 "header", "page_1"
    columns: List[Column] = field(default_factory=list)
    shading: Optional[Shading] = None       # 区段背景色


@dataclass
class Decoration:
    """
    装饰元素（非文字内容）：分割线、背景矩形、图标等。

    这些元素会尽力还原，但不保证与原件完全一致。
    对于精准转换，文字内容比装饰元素优先级更高。

    kind 取值：
        hline    - 水平分割线
        vline    - 垂直分割线（双栏间的竖线）
        rect     - 普通填充矩形
        image    - 图片/图标
        underline - 链接下划线
    """
    kind: str                               # 类型
    rect_pt: List[float]                    # 坐标 [x0, y0, x1, y1]（磅）
    color: Optional[str] = None             # 描边颜色，hex
    fill: Optional[str] = None             # 填充颜色，hex
    confidence: float = 1.0                 # 识别置信度（0~1），OCR 路径才有意义


@dataclass
class DocumentMeta:
    """文档元数据，记录转换来源和页面基本信息"""
    source: str                             # 源文件路径
    page_size_pt: List[float]              # 页面尺寸 [宽pt, 高pt]
    dpi: Optional[float] = None            # 分辨率（仅图片输入有值）
    page_count: int = 1                    # 总页数（Phase 1 只处理第一页）
    source_type: str = "unknown"           # 来源类型：pdf | pptx | image
    content_bbox_pt: Optional[List[float]] = None  # 文字内容区域 [x0,y0,x1,y1]


@dataclass
class IRDocument:
    """
    中间表示文档，是整个转换流水线的核心数据结构。

    典型用法（两步式转换）：
        # 第一步：解析，得到 IR
        parser = PDFParser()
        ir = parser.parse("resume.pdf")

        # （可选）将 IR 导出为 JSON，方便人工检查和修正
        ir.save_json("resume.ir.json")

        # 第二步：生成
        builder = DocxBuilder()
        builder.build(ir, "resume.docx")
    """
    meta: DocumentMeta
    sections: List[Section] = field(default_factory=list)
    decorations: List[Decoration] = field(default_factory=list)

    def to_dict(self) -> Dict[str, Any]:
        """
        转为字典格式（方便序列化为 JSON）。
        dataclasses.asdict 会递归转换所有嵌套的 dataclass 为普通字典。
        """
        return asdict(self)

    def to_json(self, indent: int = 2) -> str:
        """
        转为 JSON 字符串。
        ensure_ascii=False 确保中文字符不会被转义为 \\uXXXX 格式，
        这样 JSON 文件可以直接用文本编辑器查看中文内容。
        """
        return json.dumps(self.to_dict(), ensure_ascii=False, indent=indent)

    def save_json(self, path: str) -> None:
        """
        保存 IR 为 JSON 文件（两步式转换中用于人工校对的中间文件）。
        使用 UTF-8 编码确保中文正确保存。
        """
        with open(path, "w", encoding="utf-8") as f:
            f.write(self.to_json())
