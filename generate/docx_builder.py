"""
Word 文档生成器（docx_builder）

职责：
    读取 IRDocument（中间表示），生成 Microsoft Word 格式的 .docx 文件。

技术选型：
    - 基础操作使用 python-docx（创建文档、段落、Run、表格等）
    - 高级样式使用直接 OpenXML/lxml 注入（段落底纹、表格边框、单元格着色等）

为什么需要两种方式并用：
    python-docx 提供简洁的 Python API，但它不支持所有 Word 特性。
    例如，段落背景色（<w:shd>）和完全透明表格边框就没有对应的 python-docx API，
    必须直接修改底层的 XML 元素来实现。

多栏布局实现原理：
    双栏简历（如 PPTX 带侧栏的设计）使用"无边框表格"模拟：
        - 创建 1 行 × N 列的 Word 表格
        - 给每列设置精确宽度（按 IR 中的 Column.width_pt 比例缩放）
        - 将所有边框设为"不显示"（<w:val="none">）
        - 左侧栏单元格设置背景色（<w:shd>）
        - 每列里的段落依次写入单元格

OpenXML 基础知识：
    - 所有 Word XML 元素都在命名空间 "w:" 下
    - 段落属性：<w:pPr>；Run 属性：<w:rPr>
    - 段落底纹：<w:shd w:val="clear" w:color="auto" w:fill="HEXCOLOR"/>
    - 表格边框：<w:tblBorders> 下的 <w:top/left/bottom/right/insideH/insideV>
    - 单元格属性：<w:tc><w:tcPr>...</w:tcPr>...</w:tc>
"""
from __future__ import annotations

from pathlib import Path
from typing import Optional, List, Union
from lxml import etree

from docx import Document
from docx.shared import Cm, Pt
from docx.oxml.ns import qn

from core.model import IRDocument, Section, Column, Block, Decoration, Border
from core.config import AppConfig, get_config
from generate.style_map import (
    hex_to_openxml_color, map_alignment, apply_run_style,
)

# Word XML 命名空间 URI（所有 Word 元素都在这个命名空间下）
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

# 磅 → 厘米换算常量（1pt = 0.03527777...cm）
PT_TO_CM = 0.03527777


class DocxBuilder:
    """
    Word 文档构建器（支持单栏和多栏布局）。

    使用方法：
        builder = DocxBuilder()
        builder.build(ir_doc, "output/resume.docx")

    单栏布局（PDF 输出）：
        Section 只有 1 个 Column → 直接输出段落，不建表格
        段落背景色通过 <w:shd> 注入实现

    多栏布局（PPTX 双栏输出）：
        Section 有 2+ 个 Column → 建"无边框表格"（1行×N列）
        每列对应一个单元格，单元格背景色通过 <w:shd> 注入
        这是业界标准做法，比文本框稳定得多
    """

    A4_WIDTH_CM = 21.0
    A4_HEIGHT_CM = 29.7

    def __init__(self, config: Optional[AppConfig] = None):
        self.config = config or get_config()

    # ================================================================
    # 公开接口
    # ================================================================

    def build(self, ir_doc: IRDocument, output_path: str) -> str:
        """将 IRDocument 转换为 Word 文件并保存，返回输出路径。"""
        Path(output_path).parent.mkdir(parents=True, exist_ok=True)

        doc = Document()
        self._setup_page(doc, ir_doc)
        self._remove_default_paragraph(doc)

        for section in ir_doc.sections:
            self._write_section(doc, section)

        # 追加装饰元素（分割线/小色块）
        # 说明：装饰优先级低于文字编辑性，所以放在正文之后追加，避免破坏主排版。
        self._write_decorations(doc, ir_doc.decorations)

        doc.save(str(output_path))
        return str(output_path)

    # ================================================================
    # 页面设置
    # ================================================================

    def _setup_page(self, doc: Document, ir_doc: IRDocument) -> None:
        """
        设置 Word 文档的页面大小和边距。

        对于来自 PPTX 的 IR（content_bbox_pt=None），使用很小的边距，
        让双栏表格尽量贴近页边，还原 PPTX 的全幅侧栏效果。
        对于 PDF，根据 content_bbox_pt 推算实际边距。
        """
        ws = doc.sections[0]
        ws.page_width = Cm(self.A4_WIDTH_CM)
        ws.page_height = Cm(self.A4_HEIGHT_CM)

        bbox = ir_doc.meta.content_bbox_pt
        page_w_pt, page_h_pt = ir_doc.meta.page_size_pt

        # PPTX 等来源没有 content_bbox，使用极小边距（0.3cm）还原全幅效果
        if not bbox:
            min_cm = 0.3
            ws.left_margin = Cm(min_cm)
            ws.top_margin = Cm(min_cm)
            ws.right_margin = Cm(min_cm)
            ws.bottom_margin = Cm(min_cm)
            return

        # PDF 来源：用内容边界框反推页边距
        left_pt = max(bbox[0], 0)
        top_pt = max(bbox[1], 0)
        right_pt = max(page_w_pt - bbox[2], 0)
        bottom_pt = max(page_h_pt - bbox[3], 0)

        min_margin_cm = (self.config.docx.default_margin_pt * PT_TO_CM) * 0.5
        ws.left_margin = Cm(max(left_pt * PT_TO_CM, min_margin_cm))
        ws.top_margin = Cm(max(top_pt * PT_TO_CM, min_margin_cm))
        ws.right_margin = Cm(max(right_pt * PT_TO_CM, min_margin_cm))
        ws.bottom_margin = Cm(max(bottom_pt * PT_TO_CM, min_margin_cm))

    def _remove_default_paragraph(self, doc: Document) -> None:
        """删除 python-docx 创建新文档时自动生成的空段落，避免开头多余空行。"""
        body = doc.element.body
        para_elements = body.findall(qn("w:p"))
        if para_elements:
            body.remove(para_elements[0])

    # ================================================================
    # Section 路由：单栏 vs 多栏
    # ================================================================

    def _write_section(self, doc: Document, section: Section) -> None:
        """
        根据 Section 的列数选择渲染策略：
            1 列 → 直接追加段落（适合简单单栏 PDF）
            2+ 列 → 创建无边框表格（适合双栏 PPTX 侧栏简历）

        这里是多栏支持的核心分支点。
        开闭原则：后续支持 3 栏只需扩展 _write_multi_column_section，
        不需要修改 _write_section 本身。
        """
        if len(section.columns) == 1 and not section.columns[0].shading:
            # 单栏且无列背景色：直接写段落（最轻量的路径）
            for block in section.columns[0].blocks:
                self._write_block_to_container(doc, block)
        else:
            # 多栏（或有列级背景色的单栏）：用无边框表格
            self._write_multi_column_section(doc, section)

    # ================================================================
    # 多栏：无边框表格
    # ================================================================

    def _write_multi_column_section(self, doc: Document, section: Section) -> None:
        """
        用无边框表格渲染多栏 Section。

        为什么用表格而非文本框：
            Word 文本框在不同版本、不同操作系统上渲染差异大，
            无边框表格是业界标准的多栏布局方案，兼容性最好。

        步骤：
            1. 计算页面可用宽度
            2. 按 Column.width_pt 比例分配表格各列宽度
            3. 建 1 行 × N 列的表格
            4. 清除所有边框（设为 none）
            5. 每列单元格：先设背景色，再写入段落
        """
        col_count = len(section.columns)
        if col_count == 0:
            return

        # 计算页面内容宽度（pt）：用于按比例缩放列宽
        ws = doc.sections[0]
        content_width_pt = (ws.page_width - ws.left_margin - ws.right_margin) / 12700  # EMU→pt

        # 各列原始宽度之和（用于计算比例）
        total_ir_width = sum(col.width_pt for col in section.columns) or content_width_pt

        # 创建表格（1 行 × N 列）
        table = doc.add_table(rows=1, cols=col_count)

        # 移除所有表格边框（无边框表格）
        self._remove_table_borders(table)

        # 设置每列宽度并写入内容
        row = table.rows[0]
        for i, (col_ir, cell) in enumerate(zip(section.columns, row.cells)):
            # 按比例计算该列在 Word 文档中的实际宽度
            ratio = col_ir.width_pt / total_ir_width
            cell_width_pt = content_width_pt * ratio
            table.columns[i].width = Pt(cell_width_pt)

            # 如果该列有背景色（如 PPTX 的灰色侧栏），注入单元格底纹
            if col_ir.shading and col_ir.shading.fill:
                self._apply_cell_shading(cell, col_ir.shading.fill)

            # 清空单元格中 python-docx 自动创建的空段落
            tc = cell._tc
            for auto_p in tc.findall(qn("w:p")):
                tc.remove(auto_p)

            # 将该列的所有 Block 写入单元格
            for block in col_ir.blocks:
                self._write_block_to_container(cell, block)

            # 确保单元格末尾至少有一个段落（Word 格式要求）
            if not tc.findall(qn("w:p")):
                tc.append(etree.Element(qn("w:p")))

    def _remove_table_borders(self, table) -> None:
        """
        通过 OpenXML 注入将表格所有边框设为不可见。

        Word 表格边框的 XML 结构：
            <w:tblPr>
              <w:tblBorders>
                <w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>
                <w:left .../>  <w:bottom .../>  <w:right .../>
                <w:insideH .../>  <w:insideV .../>
              </w:tblBorders>
            </w:tblPr>
        "insideH" 和 "insideV" 控制行列之间的内部分隔线。
        """
        tbl = table._tbl
        tblPr = tbl.find(qn("w:tblPr"))
        if tblPr is None:
            tblPr = etree.SubElement(tbl, qn("w:tblPr"))
            tbl.insert(0, tblPr)

        # 删除可能已存在的边框设置，重新创建
        existing = tblPr.find(qn("w:tblBorders"))
        if existing is not None:
            tblPr.remove(existing)

        tblBorders = etree.SubElement(tblPr, qn("w:tblBorders"))
        for border_name in ("top", "left", "bottom", "right", "insideH", "insideV"):
            b = etree.SubElement(tblBorders, qn(f"w:{border_name}"))
            b.set(qn("w:val"), "none")
            b.set(qn("w:sz"), "0")
            b.set(qn("w:space"), "0")
            b.set(qn("w:color"), "auto")

    def _apply_cell_shading(self, cell, hex_fill: str) -> None:
        """
        通过 OpenXML 注入为表格单元格设置背景底纹。

        单元格背景色的 XML 结构（注入到 <w:tc> 的 <w:tcPr> 中）：
            <w:tc>
              <w:tcPr>
                <w:shd w:val="clear" w:color="auto" w:fill="ECEDEE"/>
              </w:tcPr>
              <w:p>...</w:p>
            </w:tc>

        注意：单元格底纹会填满整个单元格，不像段落底纹只覆盖文字宽度。
        这正是我们需要的效果（全高度侧栏背景色）。
        """
        fill_val = hex_to_openxml_color(hex_fill)
        tc = cell._tc

        tcPr = tc.find(qn("w:tcPr"))
        if tcPr is None:
            tcPr = etree.Element(qn("w:tcPr"))
            tc.insert(0, tcPr)

        existing = tcPr.find(qn("w:shd"))
        if existing is not None:
            tcPr.remove(existing)

        shd = etree.SubElement(tcPr, qn("w:shd"))
        shd.set(qn("w:val"), "clear")
        shd.set(qn("w:color"), "auto")
        shd.set(qn("w:fill"), fill_val)

    # ================================================================
    # 通用段落写入（供文档主流和表格单元格共用）
    # ================================================================

    def _write_block_to_container(
        self,
        container: Union[Document, object],  # Document 或 Cell
        block: Block,
    ) -> None:
        """
        将一个 IR Block 写入容器（文档主体或表格单元格）。

        "容器"可以是 python-docx 的 Document 对象（add_paragraph 追加到主体），
        也可以是 Cell 对象（add_paragraph 追加到单元格）。
        两者都支持 .add_paragraph() 方法，因此这里用统一接口处理。

        每个 Block 的每一行生成一个 Word 段落。
        """
        if block.type != "paragraph":
            return  # Phase 2 只处理 paragraph 类型

        for line in block.lines:
            para = container.add_paragraph()

            if block.align:
                para.alignment = map_alignment(block.align)

            # 段前/段后间距
            if block.space_after_pt is not None:
                para.paragraph_format.space_after = Pt(block.space_after_pt)
            para.paragraph_format.space_before = Pt(block.space_before_pt or 0)

            # 行间距（固定值，单位磅）；None 表示保持 Word 默认单倍行距
            if block.line_spacing_pt is not None:
                from docx.enum.text import WD_LINE_SPACING
                para.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
                para.paragraph_format.line_spacing = Pt(block.line_spacing_pt)

            # 左缩进（用于列表条目的悬挂缩进等场景）
            if block.left_indent_pt:
                para.paragraph_format.left_indent = Pt(block.left_indent_pt)

            # 右缩进
            if block.right_indent_pt:
                para.paragraph_format.right_indent = Pt(block.right_indent_pt)

            # 段落背景色（对于 PDF 来源的章节标题背景条）
            if block.shading and block.shading.fill:
                self._apply_paragraph_shading(para, block.shading.fill)

            # 段落边框（顶部/底部分割线，如 PDF 中的装饰线）
            if block.border_top or block.border_bottom:
                self._apply_paragraph_border(para, block.border_top, block.border_bottom)

            for ir_run in line.runs:
                docx_run = para.add_run(ir_run.text)
                if ir_run.style:
                    apply_run_style(docx_run, ir_run.style)

    # ================================================================
    # OpenXML 注入：段落底纹
    # ================================================================

    def _write_decorations(self, doc: Document, decorations: List[Decoration]) -> None:
        """
        将 IR 装饰元素写入 Word 文档。

        配置策略（config.icon_strategy）：
            - ignore: 完全忽略装饰
            - unicode_map: 用可编辑字符近似图标（小方块）
            - rasterize: 用线框/底纹段落近似装饰图形（当前默认）

        设计取舍：
            1. 装饰不是核心编辑内容，优先保证正文结构稳定
            2. Word 对绝对定位图形支持复杂，当前版本用"段落视觉近似"保证跨版本稳定
        """
        if not decorations:
            return
        if self.config.icon_strategy == "ignore":
            return

        # 按页面位置排序，保证输出顺序与原视觉从上到下一致
        ordered = sorted(decorations, key=lambda d: (d.rect_pt[1], d.rect_pt[0]))

        for deco in ordered:
            color = deco.color or deco.fill or "#999999"
            x0, y0, x1, y1 = deco.rect_pt
            width_pt = max(0.0, x1 - x0)
            height_pt = max(0.0, y1 - y0)

            # hline / underline / vline：转成段落边框（最稳定）
            if deco.kind in ("hline", "underline", "vline"):
                # 排除过短噪点线条，避免污染正文
                if width_pt < 6.0 and height_pt < 6.0:
                    continue

                para = doc.add_paragraph()
                para.add_run(" ")  # 保证段落存在可渲染内容
                para.paragraph_format.space_before = Pt(0)
                para.paragraph_format.space_after = Pt(1.0)

                border = Border(
                    style="single",
                    color=color,
                    width_pt=self._estimate_deco_line_width(height_pt, width_pt),
                    space_pt=0.0,
                )
                self._apply_paragraph_border(para, None, border)
                continue

            # rect：按策略做不同近似
            if deco.kind == "rect":
                # 超大矩形通常是版式背景，不在装饰层重复绘制
                if width_pt * height_pt > 4000:
                    continue

                para = doc.add_paragraph()
                para.paragraph_format.space_before = Pt(0)
                para.paragraph_format.space_after = Pt(1.0)

                if self.config.icon_strategy == "unicode_map":
                    # 可编辑字符近似（适合强调“可改字”而非视觉完全一致）
                    para.add_run("■")
                else:
                    # rasterize 策略：小块底纹 + 细边框模拟图标底色
                    para.add_run(" ")
                    self._apply_paragraph_shading(para, color)
                    border = Border(style="single", color=color, width_pt=0.5, space_pt=0.0)
                    self._apply_paragraph_border(para, border, border)

    def _estimate_deco_line_width(self, height_pt: float, width_pt: float) -> float:
        """
        根据装饰矩形尺寸估算线宽（pt）。

        规则：
            - 横线优先看高度
            - 竖线优先看宽度
            - 限制在 [0.5, 2.0]，避免过粗或不可见
        """
        # 横线通常 height 更小，竖线通常 width 更小
        if width_pt >= height_pt:
            base = height_pt if height_pt > 0 else 0.8
        else:
            base = width_pt if width_pt > 0 else 0.8
        return min(2.0, max(0.5, base))

    def _apply_paragraph_shading(self, para, hex_fill: str) -> None:
        """
        通过直接注入 OpenXML 为段落设置背景底纹颜色。

        段落底纹与单元格底纹的区别：
            - 段落底纹（<w:pPr><w:shd>）只覆盖该段文字所在的宽度
              适合 PDF 章节标题背景（背景条随文字宽度变化）
            - 单元格底纹（<w:tcPr><w:shd>）覆盖整个单元格高度和宽度
              适合 PPTX 侧栏背景（整列都有背景色）

        XML 结构：
            <w:p>
              <w:pPr>
                <w:shd w:val="clear" w:color="auto" w:fill="E7F1FA"/>
              </w:pPr>
            </w:p>
        """
        fill_val = hex_to_openxml_color(hex_fill)
        p_elem = para._element

        pPr = p_elem.find(qn("w:pPr"))
        if pPr is None:
            pPr = etree.SubElement(p_elem, qn("w:pPr"))
            p_elem.insert(0, pPr)

        existing_shd = pPr.find(qn("w:shd"))
        if existing_shd is not None:
            pPr.remove(existing_shd)

        shd = etree.SubElement(pPr, qn("w:shd"))
        shd.set(qn("w:val"), "clear")
        shd.set(qn("w:color"), "auto")
        shd.set(qn("w:fill"), fill_val)

    def _apply_paragraph_border(self, para, border_top, border_bottom) -> None:
        """
        通过 OpenXML 注入为段落添加顶部/底部边框（用于模拟分割线）。

        段落边框 XML 结构示例：
            <w:pPr>
              <w:pBdr>
                <w:top    w:val="single" w:sz="4" w:space="1" w:color="4472C4"/>
                <w:bottom w:val="single" w:sz="4" w:space="1" w:color="4472C4"/>
              </w:pBdr>
            </w:pPr>

        w:sz 单位是 1/8 磅，所以 0.5pt 对应 w:sz="4"。
        w:space 是边框与文字的间距（磅）。
        """
        from core.model import Border

        p_elem = para._element
        pPr = p_elem.find(qn("w:pPr"))
        if pPr is None:
            pPr = etree.SubElement(p_elem, qn("w:pPr"))
            p_elem.insert(0, pPr)

        # 删除已有的 pBdr，重新创建（避免重复）
        existing_pBdr = pPr.find(qn("w:pBdr"))
        if existing_pBdr is not None:
            pPr.remove(existing_pBdr)

        pBdr = etree.SubElement(pPr, qn("w:pBdr"))

        def _add_border_side(tag: str, border: Border) -> None:
            """辅助函数：把一个 Border 对象转成 XML 属性写入 <w:pBdr>"""
            b_elem = etree.SubElement(pBdr, qn(f"w:{tag}"))
            b_elem.set(qn("w:val"), border.style)
            # sz 单位是 1/8 磅，width_pt × 8 转换
            sz = max(1, int(round(border.width_pt * 8)))
            b_elem.set(qn("w:sz"), str(sz))
            space = max(0, int(round(border.space_pt)))
            b_elem.set(qn("w:space"), str(space))
            b_elem.set(qn("w:color"), hex_to_openxml_color(border.color))

        if border_top:
            _add_border_side("top", border_top)
        if border_bottom:
            _add_border_side("bottom", border_bottom)
