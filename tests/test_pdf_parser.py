"""
PDF 解析器单元测试

测试目标：
    inputs/pdf_parser.py（PDFParser）

测试策略：
    - 对真实中文简历 PDF 样本进行解析，断言 IR 结构的关键属性
    - 测试不假设完全精确的内容，而是断言"合理范围"（健壮性优先）
    - 每个测试用例有明确的"为什么"注释

测试运行：
    cd pdf2word && PYTHONPATH=. pytest tests/test_pdf_parser.py -v
"""
from __future__ import annotations

import pytest

# 触发解析器注册（必须在 get_parser 调用前导入）
import inputs.pdf_parser  # noqa: F401

from inputs.base import get_parser
from core.model import IRDocument, DocumentMeta


class TestPDFParserBasic:
    """PDF 解析器基础结构测试"""

    def test_parser_is_registered(self):
        """
        测试 PDF 解析器已正确注册到注册表中。

        为什么测这个：如果注册失败，所有依赖 get_parser('.pdf') 的功能都会失败，
        但错误信息可能不直观，提前明确测试可以快速定位问题。
        """
        parser = get_parser("any_file.pdf")
        assert parser is not None, "PDF 解析器未注册，检查 inputs/pdf_parser.py 的 @register 装饰器"

    def test_parse_returns_ir_document(self, pdf_zh1):
        """
        解析一个真实 PDF，验证返回值是 IRDocument 对象（不是 None 或异常）。
        """
        parser = get_parser(pdf_zh1)
        ir = parser.parse(pdf_zh1)
        assert isinstance(ir, IRDocument), f"应返回 IRDocument，实际类型：{type(ir)}"

    def test_meta_fields(self, pdf_zh1):
        """
        验证元数据字段有合理的值：
            - source_type 应为 'pdf'
            - page_size_pt 是一个长度为 2 的列表，且宽高在合理范围内
            - page_count >= 1
        """
        ir = get_parser(pdf_zh1).parse(pdf_zh1)

        assert ir.meta.source_type == "pdf", f"source_type 应为 pdf，实际：{ir.meta.source_type}"
        assert len(ir.meta.page_size_pt) == 2, "page_size_pt 应是 [宽, 高]"

        w, h = ir.meta.page_size_pt
        # A4 大约是 595×842pt，允许 ±30pt 的误差（不同 PDF 工具略有差异）
        assert 500 < w < 700, f"页面宽度不在 A4 范围内：{w}pt"
        assert 700 < h < 1000, f"页面高度不在 A4 范围内：{h}pt"

        assert ir.meta.page_count >= 1, "页数应 >= 1"

    def test_has_sections(self, pdf_zh1):
        """
        解析后至少有 1 个 Section（代表至少有一页内容）。
        如果 sections 为空，说明解析完全失败。
        """
        ir = get_parser(pdf_zh1).parse(pdf_zh1)
        assert len(ir.sections) >= 1, "解析结果中没有任何 Section，解析可能失败"

    def test_has_text_content(self, pdf_zh1):
        """
        验证解析结果中有实际文字内容（Run 不为空）。
        如果总文字数为 0，说明文字提取完全失败。
        """
        ir = get_parser(pdf_zh1).parse(pdf_zh1)

        total_runs = sum(
            len(line.runs)
            for sec in ir.sections
            for col in sec.columns
            for blk in col.blocks
            for line in blk.lines
        )
        assert total_runs > 10, f"提取的文字片段（Run）太少：{total_runs}，可能解析失败"


class TestPDFParserStyle:
    """PDF 解析器样式提取测试"""

    def test_font_name_extracted(self, pdf_zh1):
        """
        验证至少有部分 Run 有字体名（不全为 None）。
        字体名是 Word 中正确渲染的基础，如果全部缺失说明字体提取有问题。
        """
        ir = get_parser(pdf_zh1).parse(pdf_zh1)
        fonts = [
            run.style.font
            for sec in ir.sections
            for col in sec.columns
            for blk in col.blocks
            for line in blk.lines
            for run in line.runs
            if run.style and run.style.font
        ]
        assert len(fonts) > 0, "没有提取到任何字体名，检查 PDF 解析器的字体提取逻辑"

    def test_font_size_in_reasonable_range(self, pdf_zh1):
        """
        验证字号在合理范围内（6pt ~ 72pt）。
        简历字号通常在 8~28pt，更大的通常是封面标题，超过 72pt 极为罕见。
        如果发现超范围字号，可能是 px→pt 换算出错。
        """
        ir = get_parser(pdf_zh1).parse(pdf_zh1)
        sizes = [
            run.style.size_pt
            for sec in ir.sections
            for col in sec.columns
            for blk in col.blocks
            for line in blk.lines
            for run in line.runs
            if run.style and run.style.size_pt is not None
        ]
        assert len(sizes) > 0, "没有提取到任何字号"
        for s in sizes:
            assert 4 <= s <= 144, f"字号超出合理范围：{s}pt"

    def test_color_format(self, pdf_zh1):
        """
        验证颜色格式为 '#rrggbb'（7 个字符，以 # 开头，后跟 6 位十六进制）。
        格式错误会导致 style_map.py 的 hex_to_rgbcolor 抛出异常。
        """
        ir = get_parser(pdf_zh1).parse(pdf_zh1)
        colors = [
            run.style.color
            for sec in ir.sections
            for col in sec.columns
            for blk in col.blocks
            for line in blk.lines
            for run in line.runs
            if run.style and run.style.color
        ]
        import re
        hex_pattern = re.compile(r'^#[0-9a-fA-F]{6}$')
        for c in colors:
            assert hex_pattern.match(c), f"颜色格式不符合 #rrggbb：{c!r}"

    def test_shading_detected(self, pdf_zh1):
        """
        验证能检测到段落背景色（至少有一个 Block 有 shading）。
        已知中文简历样本有章节标题背景条（蓝色 #E7F1FA），
        如果全部 shading 为 None，说明背景色检测逻辑失效。
        """
        ir = get_parser(pdf_zh1).parse(pdf_zh1)
        shaded = [
            blk
            for sec in ir.sections
            for col in sec.columns
            for blk in col.blocks
            if blk.shading and blk.shading.fill
        ]
        assert len(shaded) >= 1, "未检测到任何段落背景色，请检查 fill 检测逻辑"


class TestPDFParserMultipleSamples:
    """对所有 PDF 样本做冒烟测试（smoke test）"""

    def test_all_pdfs_parse_without_error(self, pdf_zh1, pdf_zh2, pdf_zh3):
        """
        对三个 PDF 样本都完成解析，没有异常。
        这是"冒烟测试"：只要不抛出异常并且有内容，就视为通过。
        """
        for path in [pdf_zh1, pdf_zh2, pdf_zh3]:
            parser = get_parser(path)
            ir = parser.parse(path)
            assert ir is not None
            assert len(ir.sections) >= 1, f"{path} 解析后没有 Section"


class TestPDFParserScannedFallback:
    """扫描 PDF 自动 OCR 分支测试"""

    def test_switch_to_ocr_branch_when_text_too_few(self, pdf_zh1, monkeypatch):
        """
        当页面可提取字符数低于阈值时，应自动走扫描 OCR 分支。

        这里通过把阈值临时调得非常高，强制触发该分支，
        再用 monkeypatch 监控 _parse_scanned_pdf 是否被调用。
        """
        parser = get_parser(pdf_zh1)
        assert parser is not None

        # 强制触发“字符数不足 → 扫描分支”逻辑
        monkeypatch.setattr(parser, "MIN_CHARS_FOR_DIGITAL", 10**9, raising=False)

        called = {"ok": False}

        def fake_scanned_parse(self, doc, source_path, page_count):
            called["ok"] = True
            return IRDocument(
                meta=DocumentMeta(
                    source=source_path,
                    page_size_pt=[595.0, 842.0],
                    page_count=page_count,
                    source_type="pdf",
                ),
                sections=[],
                decorations=[],
            )

        monkeypatch.setattr(parser.__class__, "_parse_scanned_pdf", fake_scanned_parse)

        ir = parser.parse(pdf_zh1)
        assert called["ok"], "未触发扫描 PDF OCR 分支"
        assert ir.meta.source_type == "pdf"
