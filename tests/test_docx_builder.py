"""
docx_builder 单元测试

测试目标：
    generate/docx_builder.py（DocxBuilder）

测试策略：
    - 用手工构造的最简 IRDocument 测试生成器逻辑，不依赖真实样本文件
    - 验证生成的 .docx 是合法的 Word 文档（能用 python-docx 打开，不报错）
    - 验证关键样式：字体名、字号、颜色、背景色（shading）
    - 验证多栏（无边框表格）生成

测试运行：
    cd pdf2word && PYTHONPATH=. pytest tests/test_docx_builder.py -v
"""
from __future__ import annotations

from pathlib import Path
import pytest

from docx import Document as DocxDocument
from docx.shared import Pt

from core.model import (
    IRDocument, DocumentMeta, Section, Column, Block, Line, Run,
    RunStyle, Shading, Border, Decoration,
)
from generate.docx_builder import DocxBuilder


# ---- 辅助：构造最小 IRDocument ----

def make_run(text: str, font: str = "Arial", size_pt: float = 12.0,
             color: str = "#000000", bold: bool = False) -> Run:
    """快速创建一个带完整样式的 Run"""
    return Run(text=text, style=RunStyle(font=font, size_pt=size_pt, color=color, bold=bold))


def make_block(text: str, shading_fill: str = None, align: str = "left",
               line_spacing_pt: float = None, border_bottom: Border = None) -> Block:
    """快速创建一个只含单行的 Block"""
    run = make_run(text)
    blk = Block(
        lines=[Line(runs=[run])],
        align=align,
        line_spacing_pt=line_spacing_pt,
        border_bottom=border_bottom,
    )
    if shading_fill:
        blk.shading = Shading(fill=shading_fill)
    return blk


def make_simple_ir(text: str = "Hello World") -> IRDocument:
    """构造最小单栏 IRDocument（用于基础测试）"""
    return IRDocument(
        meta=DocumentMeta(
            source="test.pdf",
            page_size_pt=[595.0, 842.0],
            source_type="pdf",
            content_bbox_pt=[36.0, 36.0, 559.0, 806.0],
        ),
        sections=[
            Section(
                id="main",
                columns=[
                    Column(
                        x_pt=36.0,
                        width_pt=523.0,
                        blocks=[make_block(text)],
                    )
                ],
            )
        ],
    )


class TestDocxBuilderBasic:
    """基础生成测试"""

    def test_build_returns_path(self, output_dir):
        """build() 返回输出文件的路径字符串"""
        ir = make_simple_ir("测试文字")
        out_path = str(output_dir / "test.docx")
        builder = DocxBuilder()
        result = builder.build(ir, out_path)
        assert result == out_path

    def test_output_file_exists(self, output_dir):
        """生成后文件确实存在于磁盘"""
        ir = make_simple_ir("Test content")
        out_path = str(output_dir / "exists.docx")
        DocxBuilder().build(ir, out_path)
        assert Path(out_path).exists(), "生成的 .docx 文件不存在"

    def test_output_is_valid_docx(self, output_dir):
        """
        生成的文件能被 python-docx 正常打开（说明是合法的 Word 格式）。
        python-docx 打开时会做 ZIP 和 XML 结构校验，无效文件会抛出异常。
        """
        ir = make_simple_ir("Valid Word document")
        out_path = str(output_dir / "valid.docx")
        DocxBuilder().build(ir, out_path)

        doc = DocxDocument(out_path)
        assert doc is not None

    def test_text_content_in_output(self, output_dir):
        """
        输出文档中包含输入的文字内容。
        这是最关键的验证：转换后文字不能丢失。
        """
        unique_text = "UNIQUE_TEST_CONTENT_12345"
        ir = make_simple_ir(unique_text)
        out_path = str(output_dir / "content.docx")
        DocxBuilder().build(ir, out_path)

        doc = DocxDocument(out_path)
        full_text = " ".join(p.text for p in doc.paragraphs)
        assert unique_text in full_text, f"输出文档中找不到文字：{unique_text!r}"

    def test_empty_sections(self, output_dir):
        """边界情况：没有任何 Section 时应能正常生成（不报错）"""
        ir = IRDocument(
            meta=DocumentMeta(source="empty.pdf", page_size_pt=[595.0, 842.0]),
            sections=[],
        )
        out_path = str(output_dir / "empty.docx")
        DocxBuilder().build(ir, out_path)
        assert Path(out_path).exists()


class TestDocxBuilderStyle:
    """样式生成测试"""

    def test_font_name_applied(self, output_dir):
        """
        指定字体名后，输出文档的段落字体名应匹配（经过 fallback 映射后）。
        注意：字体回退表可能把某些字体名映射到其他字体，所以检查的是非 None。
        """
        run = Run(text="Styled", style=RunStyle(font="Arial", size_pt=14.0))
        blk = Block(lines=[Line(runs=[run])])
        ir = IRDocument(
            meta=DocumentMeta(source="test.pdf", page_size_pt=[595.0, 842.0]),
            sections=[Section(id="s", columns=[Column(x_pt=36, width_pt=500, blocks=[blk])])],
        )
        out_path = str(output_dir / "font.docx")
        DocxBuilder().build(ir, out_path)

        doc = DocxDocument(out_path)
        # 找到有文字的段落
        para = next((p for p in doc.paragraphs if p.text.strip()), None)
        assert para is not None, "输出文档中没有段落"
        # 验证字体名被设置（不为 None）
        for docx_run in para.runs:
            if docx_run.text:
                assert docx_run.font.name is not None, "字体名未被设置"

    def test_bold_applied(self, output_dir):
        """加粗属性应被正确传递到输出文档"""
        run = Run(text="Bold Text", style=RunStyle(font="Arial", size_pt=12, bold=True))
        blk = Block(lines=[Line(runs=[run])])
        ir = IRDocument(
            meta=DocumentMeta(source="t.pdf", page_size_pt=[595.0, 842.0]),
            sections=[Section(id="s", columns=[Column(x_pt=0, width_pt=500, blocks=[blk])])],
        )
        out_path = str(output_dir / "bold.docx")
        DocxBuilder().build(ir, out_path)

        doc = DocxDocument(out_path)
        para = next((p for p in doc.paragraphs if "Bold Text" in p.text), None)
        assert para is not None
        assert any(r.bold for r in para.runs if r.text), "加粗未生效"

    def test_paragraph_shading(self, output_dir):
        """
        有 shading 的段落，生成的 XML 中应包含 <w:shd> 元素。
        这是段落背景色的核心验证。
        """
        from docx.oxml.ns import qn
        blk = make_block("Shaded Paragraph", shading_fill="#E7F1FA")
        ir = IRDocument(
            meta=DocumentMeta(source="t.pdf", page_size_pt=[595.0, 842.0]),
            sections=[Section(id="s", columns=[Column(x_pt=0, width_pt=500, blocks=[blk])])],
        )
        out_path = str(output_dir / "shaded.docx")
        DocxBuilder().build(ir, out_path)

        doc = DocxDocument(out_path)
        # 检查是否有段落含 <w:shd> 元素
        shd_found = False
        for para in doc.paragraphs:
            pPr = para._element.find(qn("w:pPr"))
            if pPr is not None and pPr.find(qn("w:shd")) is not None:
                shd_found = True
                # 验证 fill 值
                shd = pPr.find(qn("w:shd"))
                fill = shd.get(qn("w:fill"), "")
                assert fill.upper() == "E7F1FA", f"fill 值不对：{fill}"
                break
        assert shd_found, "输出文档中没有找到段落底纹（<w:shd>）"


class TestDocxBuilderMultiColumn:
    """多栏（无边框表格）生成测试"""

    def test_two_column_creates_table(self, output_dir):
        """
        2 列 Section 应生成一个无边框表格（而不是两组段落）。
        这是多栏布局还原的核心逻辑。
        """
        # 构造一个 2 列的 Section（模拟侧栏 + 内容区）
        left_col = Column(
            x_pt=0.0, width_pt=150.0,
            shading=Shading(fill="#ECEDEE"),
            blocks=[make_block("左侧栏文字")],
        )
        right_col = Column(
            x_pt=150.0, width_pt=400.0,
            blocks=[make_block("右侧内容区文字")],
        )
        ir = IRDocument(
            meta=DocumentMeta(
                source="pptx.pptx", page_size_pt=[595.0, 842.0], source_type="pptx"
            ),
            sections=[Section(id="main", columns=[left_col, right_col])],
        )
        out_path = str(output_dir / "two_col.docx")
        DocxBuilder().build(ir, out_path)

        doc = DocxDocument(out_path)
        # 应该至少有一个表格
        assert len(doc.tables) >= 1, "双栏输出中没有表格"

    def test_table_has_no_visible_borders(self, output_dir):
        """
        生成的表格所有边框应设置为 none（不可见），
        这是"无边框表格"模拟多栏布局的关键。
        """
        from docx.oxml.ns import qn

        left_col = Column(x_pt=0, width_pt=150, blocks=[make_block("L")])
        right_col = Column(x_pt=150, width_pt=400, blocks=[make_block("R")])
        ir = IRDocument(
            meta=DocumentMeta(source="t.pptx", page_size_pt=[595.0, 842.0], source_type="pptx"),
            sections=[Section(id="s", columns=[left_col, right_col])],
        )
        out_path = str(output_dir / "no_border.docx")
        DocxBuilder().build(ir, out_path)

        doc = DocxDocument(out_path)
        table = doc.tables[0]
        tblPr = table._tbl.find(qn("w:tblPr"))
        assert tblPr is not None, "表格没有 tblPr 属性"

        tblBorders = tblPr.find(qn("w:tblBorders"))
        assert tblBorders is not None, "表格没有 tblBorders 设置"

        for border_name in ("top", "left", "bottom", "right", "insideH", "insideV"):
            b = tblBorders.find(qn(f"w:{border_name}"))
            assert b is not None, f"缺少 {border_name} 边框设置"
            val = b.get(qn("w:val"), "")
            assert val == "none", f"{border_name} 边框应为 none，实际：{val}"

    def test_cell_shading(self, output_dir):
        """
        侧栏列（有 shading）对应的单元格应有 <w:shd> 注入。
        """
        from docx.oxml.ns import qn

        left_col = Column(
            x_pt=0, width_pt=150,
            shading=Shading(fill="#1B1B1A"),
            blocks=[make_block("侧栏")],
        )
        right_col = Column(x_pt=150, width_pt=400, blocks=[make_block("内容")])
        ir = IRDocument(
            meta=DocumentMeta(source="t.pptx", page_size_pt=[595.0, 842.0], source_type="pptx"),
            sections=[Section(id="s", columns=[left_col, right_col])],
        )
        out_path = str(output_dir / "cell_shd.docx")
        DocxBuilder().build(ir, out_path)

        doc = DocxDocument(out_path)
        table = doc.tables[0]
        # 第一列（侧栏）的单元格应有 <w:shd>
        first_cell = table.rows[0].cells[0]
        tc = first_cell._tc
        tcPr = tc.find(qn("w:tcPr"))
        assert tcPr is not None
        shd = tcPr.find(qn("w:shd"))
        assert shd is not None, "侧栏单元格没有背景色设置（<w:shd>）"
        fill = shd.get(qn("w:fill"), "")
        assert fill.upper() == "1B1B1A", f"fill 值不对：{fill}"


class TestDocxBuilderLineSpacingAndIndent:
    """行间距和缩进测试"""

    def test_line_spacing_applied(self, output_dir):
        """
        指定 line_spacing_pt 后，生成的段落应有对应的行间距设置。
        """
        blk = make_block("行间距测试", line_spacing_pt=18.0)
        ir = IRDocument(
            meta=DocumentMeta(source="t.pdf", page_size_pt=[595.0, 842.0]),
            sections=[Section(id="s", columns=[Column(x_pt=0, width_pt=500, blocks=[blk])])],
        )
        out_path = str(output_dir / "ls.docx")
        DocxBuilder().build(ir, out_path)

        doc = DocxDocument(out_path)
        para = next((p for p in doc.paragraphs if p.text.strip()), None)
        assert para is not None
        # line_spacing 被设置后不为 None（具体值以 twips 为单位）
        assert para.paragraph_format.line_spacing is not None, "行间距未被设置"

    def test_paragraph_border_bottom(self, output_dir):
        """
        指定 border_bottom 后，段落的 <w:pBdr> 中应有 <w:bottom> 元素。
        """
        from docx.oxml.ns import qn

        border = Border(style="single", color="#4472C4", width_pt=0.5)
        blk = make_block("有底部边框的段落", border_bottom=border)
        ir = IRDocument(
            meta=DocumentMeta(source="t.pdf", page_size_pt=[595.0, 842.0]),
            sections=[Section(id="s", columns=[Column(x_pt=0, width_pt=500, blocks=[blk])])],
        )
        out_path = str(output_dir / "border.docx")
        DocxBuilder().build(ir, out_path)

        doc = DocxDocument(out_path)
        para = next((p for p in doc.paragraphs if p.text.strip()), None)
        assert para is not None

        pPr = para._element.find(qn("w:pPr"))
        assert pPr is not None
        pBdr = pPr.find(qn("w:pBdr"))
        assert pBdr is not None, "段落没有 pBdr 边框设置"
        bottom = pBdr.find(qn("w:bottom"))
        assert bottom is not None, "段落没有底部边框（<w:bottom>）"


class TestDocxBuilderDecorations:
    """装饰元素（Decoration）写入测试"""

    def test_hline_decoration_writes_border_paragraph(self, output_dir):
        """
        当 IR 中存在 hline decoration 时，输出文档应新增带段落边框的装饰段落。
        """
        from docx.oxml.ns import qn

        ir = make_simple_ir("正文内容")
        ir.decorations = [
            Decoration(kind="hline", rect_pt=[20.0, 100.0, 200.0, 101.0], color="#4472C4")
        ]
        out_path = str(output_dir / "deco_hline.docx")
        DocxBuilder().build(ir, out_path)

        doc = DocxDocument(out_path)
        has_border_para = False
        for para in doc.paragraphs:
            pPr = para._element.find(qn("w:pPr"))
            if pPr is None:
                continue
            pBdr = pPr.find(qn("w:pBdr"))
            if pBdr is None:
                continue
            bottom = pBdr.find(qn("w:bottom"))
            if bottom is not None:
                has_border_para = True
                break
        assert has_border_para, "未写入装饰线段落（缺少 w:pBdr/w:bottom）"
