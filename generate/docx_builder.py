"""
Word 文档生成器（docx_builder）

职责：
    读取 IRDocument（中间表示），生成 Microsoft Word 格式的 .docx 文件。

技术选型：
    - 基础操作使用 python-docx（创建文档、段落、Run、表格等）
    - 高级样式使用直接 OpenXML/lxml 注入（段落底纹、边框等 python-docx 不支持的功能）

为什么需要两种方式并用：
    python-docx 提供简洁的 Python API，但它不支持所有 Word 特性。
    例如，段落背景色（<w:shd>）就没有对应的 python-docx API，
    必须直接修改底层的 XML 元素来实现。
    通过 paragraph._element 可以访问 python-docx 段落背景的 lxml 元素，
    然后手动插入 OpenXML XML 片段。

OpenXML 基础知识（帮助理解代码）：
    - 所有 Word XML 元素都在命名空间 "w:" 下
      完整命名空间 URI：http://schemas.openxmlformats.org/wordprocessingml/2006/main
    - 段落属性放在 <w:pPr> 元素内
    - 段落底纹：<w:shd w:val="clear" w:color="auto" w:fill="HEXCOLOR"/>
    - 命名空间声明写法：{http://...}elementName
"""
from __future__ import annotations

from pathlib import Path
from typing import Optional
from lxml import etree

import docx
from docx import Document
from docx.shared import Cm, Pt
from docx.oxml.ns import qn

from core.model import IRDocument, Section, Column, Block, Line, Run
from core.config import AppConfig, get_config
from generate.style_map import (
    hex_to_openxml_color, map_alignment, apply_run_style,
)

# Word XML 命名空间 URI（所有 Word 元素都在这个命名空间下）
# 这个字符串很长但不能改动，是 Office Open XML 标准规定的
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


class DocxBuilder:
    """
    Word 文档构建器。

    使用方法：
        builder = DocxBuilder()
        builder.build(ir_doc, "output/resume.docx")

    工作流程：
        1. 创建新的 Word 文档
        2. 设置页面大小和边距（A4，从 IR meta 读取）
        3. 遍历 Section → Column → Block → Line → Run
        4. 每个 Line 转换为一个 Word 段落
        5. 段落有底纹时，注入 <w:shd> XML 元素
        6. 每个 Run 应用字体/字号/颜色等样式
        7. 保存文档
    """

    # A4 纸张尺寸（厘米）
    # Word 的 docx 使用 EMU（English Metric Units）内部单位，
    # python-docx 的 Cm() 会自动完成转换
    A4_WIDTH_CM = 21.0
    A4_HEIGHT_CM = 29.7

    def __init__(self, config: Optional[AppConfig] = None):
        self.config = config or get_config()

    def build(self, ir_doc: IRDocument, output_path: str) -> str:
        """
        将 IRDocument 转换为 Word 文件并保存。

        参数：
            ir_doc: 中间表示文档对象
            output_path: 输出文件路径（.docx 扩展名）

        返回值：
            实际保存的文件路径（字符串）
        """
        # 确保输出目录存在（如果不存在就创建）
        out_path = Path(output_path)
        out_path.parent.mkdir(parents=True, exist_ok=True)

        # 创建一个新的空 Word 文档
        doc = Document()

        # 设置页面为 A4，并删除 python-docx 自动创建的默认空段落
        self._setup_page(doc, ir_doc)
        self._remove_default_paragraph(doc)

        # 遍历 IR 结构，将内容写入 Word 文档
        for section in ir_doc.sections:
            self._write_section(doc, section)

        doc.save(str(output_path))
        return str(output_path)

    def _setup_page(self, doc: Document, ir_doc: IRDocument) -> None:
        """
        设置 Word 文档的页面大小和边距。

        Word 文档的页面设置存放在 document.sections（Word 的 Section，
        注意这里的 Section 是 Word 自己的概念，跟我们 IR 里的 Section 不同）。
        每个 Word Section 对应一段连续内容的页面设置。
        """
        # doc.sections[0] 是 Word 文档的第一个（也是默认的）页面设置对象
        ws = doc.sections[0]

        # 设置 A4 纸张大小
        ws.page_width = Cm(self.A4_WIDTH_CM)
        ws.page_height = Cm(self.A4_HEIGHT_CM)

        # 从 IR meta 中读取页边距
        # content_bbox_pt 是文字内容的实际范围 [x0, y0, x1, y1]（磅值）
        bbox = ir_doc.meta.content_bbox_pt
        page_w_pt, page_h_pt = ir_doc.meta.page_size_pt

        if bbox and all(v is not None for v in bbox):
            # 用内容边界框推算页边距
            # 磅（pt）→ 厘米换算：1pt = 0.03527777... cm
            PT_TO_CM = 0.03527777

            left_margin_pt = max(bbox[0], 0)
            top_margin_pt = max(bbox[1], 0)
            right_margin_pt = max(page_w_pt - bbox[2], 0)
            bottom_margin_pt = max(page_h_pt - bbox[3], 0)

            # 限制最小边距：使用配置中的 default_margin_pt 的一半作为下限
            min_margin_cm = (self.config.docx.default_margin_pt * PT_TO_CM) * 0.5
            ws.left_margin = Cm(max(left_margin_pt * PT_TO_CM, min_margin_cm))
            ws.top_margin = Cm(max(top_margin_pt * PT_TO_CM, min_margin_cm))
            ws.right_margin = Cm(max(right_margin_pt * PT_TO_CM, min_margin_cm))
            ws.bottom_margin = Cm(max(bottom_margin_pt * PT_TO_CM, min_margin_cm))
        else:
            # 没有 bbox 信息时，使用配置中的默认边距
            PT_TO_CM = 0.03527777
            default_cm = self.config.docx.default_margin_pt * PT_TO_CM
            ws.left_margin = Cm(default_cm)
            ws.top_margin = Cm(default_cm)
            ws.right_margin = Cm(default_cm)
            ws.bottom_margin = Cm(default_cm)

    def _remove_default_paragraph(self, doc: Document) -> None:
        """
        删除 python-docx 创建新文档时自动生成的空段落。

        python-docx 在 Document() 时会自动添加一个空段落，
        如果不删除，文档开头会多出一个空行。
        通过直接操作底层 XML（lxml）来删除这个段落。
        """
        # doc.element.body 是整个文档正文的 XML 元素（<w:body>）
        body = doc.element.body

        # 找到所有段落元素（<w:p>）
        # qn("w:p") 将 "w:p" 转换为带命名空间的完整标签名
        para_elements = body.findall(qn("w:p"))
        if para_elements:
            # 只删除第一个段落（即默认的空段落）
            body.remove(para_elements[0])

    def _write_section(self, doc: Document, section) -> None:
        """
        将一个 IR Section 写入 Word 文档。

        Phase 1：单栏，直接把所有内容写入主文档流
        Phase 2：多栏时，这里会改为创建无边框表格
        """
        for column in section.columns:
            self._write_column(doc, column)

    def _write_column(self, doc: Document, column: Column) -> None:
        """将一个 IR Column 内的所有 Block 写入 Word 文档"""
        for block in column.blocks:
            self._write_block(doc, block)

    def _write_block(self, doc: Document, block: Block) -> None:
        """
        将一个 IR Block（段落块）写入 Word 文档。

        一个 Block 里可能有多行（Line），每行生成一个 Word 段落（Paragraph）。
        如果 Block 有背景色（shading），每个段落都要设置背景色。

        注意：
            这里用 doc.add_paragraph() 添加段落，
            python-docx 的 add_paragraph() 会在文档末尾追加一个新段落，
            所以遍历 lines 的顺序决定了段落在 Word 中的顺序。
        """
        if block.type != "paragraph":
            # Phase 1 只处理 paragraph 类型，其他类型（如 image）暂时跳过
            return

        for line in block.lines:
            self._write_line(doc, line, block)

    def _write_line(self, doc: Document, line: Line, block: Block) -> None:
        """
        将一个 IR Line 转换为一个 Word 段落。

        步骤：
            1. 添加空段落
            2. 如果有背景色，注入 <w:shd> XML
            3. 设置对齐方式
            4. 设置行距
            5. 遍历 Runs，依次添加文字和样式

        关于 <w:shd>（段落底纹/背景色）：
            python-docx 没有直接设置段落背景色的 API，
            必须手动操作底层 XML。
            Word 的段落属性（<w:pPr>）里可以包含 <w:shd> 元素：
            <w:shd w:val="clear" w:color="auto" w:fill="E7F1FA"/>
            其中 w:fill 是背景色的十六进制值（不含#，大写）。
        """
        # 添加一个新的空段落（不带任何样式）
        para = doc.add_paragraph()

        # 设置对齐方式（左/居中/右）
        if block.align:
            para.alignment = map_alignment(block.align)

        # 设置段后间距（控制段落之间的间距）
        if block.space_after_pt is not None:
            para.paragraph_format.space_after = Pt(block.space_after_pt)

        # 设置段前间距（默认为0，避免段落间隙过大）
        para.paragraph_format.space_before = Pt(0)

        # 如果 block 有背景色（shading），注入 <w:shd> XML 元素
        if block.shading and block.shading.fill:
            self._apply_paragraph_shading(para, block.shading.fill)

        # 添加每个 Run（一段格式相同的文字）
        for ir_run in line.runs:
            docx_run = para.add_run(ir_run.text)
            if ir_run.style:
                apply_run_style(docx_run, ir_run.style)

    def _apply_paragraph_shading(self, para, hex_fill: str) -> None:
        """
        通过直接注入 OpenXML 为段落设置背景底纹颜色。

        为什么要手动注入 XML：
            python-docx 的高级 API 不支持段落背景色，
            但 Word 的 OpenXML 格式是完全可编程的。
            通过 python-docx 暴露的 _element（lxml 元素）直接操作 XML，
            可以实现 python-docx API 不支持的功能。

        XML 结构（注入后效果）：
            <w:p>
              <w:pPr>
                <w:shd w:val="clear" w:color="auto" w:fill="E7F1FA"/>
                ...其他段落属性...
              </w:pPr>
              <w:r>...文字内容...</w:r>
            </w:p>

        参数：
            para: python-docx Paragraph 对象
            hex_fill: '#E7F1FA' 格式的十六进制颜色字符串
        """
        # 将颜色转换为 OpenXML 需要的 6 位大写十六进制（不含 #）
        fill_val = hex_to_openxml_color(hex_fill)

        # 获取段落的底层 XML 元素（<w:p> 元素，类型是 lxml 的 etree 元素）
        p_elem = para._element

        # 获取或创建段落属性元素 <w:pPr>
        # pPr = paragraph Properties（段落属性的缩写）
        pPr = p_elem.find(qn("w:pPr"))
        if pPr is None:
            # 如果还没有 <w:pPr> 元素，就创建一个并放在 <w:p> 的最前面
            pPr = etree.SubElement(p_elem, qn("w:pPr"))
            p_elem.insert(0, pPr)

        # 检查是否已经有 <w:shd> 元素，避免重复插入
        existing_shd = pPr.find(qn("w:shd"))
        if existing_shd is not None:
            pPr.remove(existing_shd)

        # 创建 <w:shd> 元素并设置属性
        # w:val="clear" 表示清除（透明覆盖），让 fill 颜色实际可见
        # w:color="auto" 表示自动（前景色，不影响底纹填充）
        # w:fill 是背景填充颜色
        shd = etree.SubElement(pPr, qn("w:shd"))
        shd.set(qn("w:val"), "clear")
        shd.set(qn("w:color"), "auto")
        shd.set(qn("w:fill"), fill_val)
