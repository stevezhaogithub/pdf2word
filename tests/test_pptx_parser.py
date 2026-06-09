"""
PPTX 解析器单元测试

测试目标：
    inputs/pptx_parser.py（PPTXParser）

测试策略：
    - 验证 PPTX 多栏解析（双栏简历中的侧栏检测）
    - 验证 run 级别的字体/字号/颜色提取
    - 验证 GROUP 递归（组合形状内的文字也能提取）
    - 验证侧栏背景色（shading）检测

测试运行：
    cd pdf2word && PYTHONPATH=. pytest tests/test_pptx_parser.py -v
"""
from __future__ import annotations

import pytest

import inputs.pptx_parser  # noqa: F401  触发注册

from inputs.base import get_parser
from core.model import IRDocument


class TestPPTXParserBasic:
    """PPTX 解析器基础结构测试"""

    def test_parser_is_registered(self):
        """测试 PPTX 解析器已成功注册"""
        parser = get_parser("file.pptx")
        assert parser is not None, "PPTX 解析器未注册"

    def test_returns_ir_document(self, pptx_cv1):
        """解析 PPTX 返回 IRDocument"""
        ir = get_parser(pptx_cv1).parse(pptx_cv1)
        assert isinstance(ir, IRDocument)

    def test_meta_source_type(self, pptx_cv1):
        """source_type 应为 'pptx'"""
        ir = get_parser(pptx_cv1).parse(pptx_cv1)
        assert ir.meta.source_type == "pptx", f"实际 source_type：{ir.meta.source_type}"

    def test_meta_page_size(self, pptx_cv1):
        """
        页面尺寸应在 A4 范围内。
        PPTX 以英寸存储，解析器需要换算为磅（1英寸=72pt）。
        """
        ir = get_parser(pptx_cv1).parse(pptx_cv1)
        w, h = ir.meta.page_size_pt
        assert 400 < w < 700, f"页面宽度不合理：{w}pt"
        assert 500 < h < 1000, f"页面高度不合理：{h}pt"

    def test_has_content(self, pptx_cv1):
        """解析后有文字内容"""
        ir = get_parser(pptx_cv1).parse(pptx_cv1)
        total_runs = sum(
            len(line.runs)
            for sec in ir.sections
            for col in sec.columns
            for blk in col.blocks
            for line in blk.lines
        )
        assert total_runs > 5, f"文字内容太少：{total_runs} runs"


class TestPPTXParserLayout:
    """PPTX 版面布局检测测试（双栏侧栏）"""

    def test_multicolumn_detected(self, pptx_cv1):
        """
        双栏 PPTX 应该解析出 2 列或以上的 Section。
        已知 Job-Winning-CV-11844.pptx 是标准双栏简历（左侧栏 + 右侧内容区）。
        如果只有 1 列，说明列检测逻辑失败。
        """
        ir = get_parser(pptx_cv1).parse(pptx_cv1)
        max_cols = max(len(sec.columns) for sec in ir.sections)
        assert max_cols >= 2, f"未检测到双栏布局，最大列数：{max_cols}"

    def test_sidebar_has_shading(self, pptx_cv2):
        """
        双栏简历的侧栏列应有背景色（shading）。
        Professional-Curriculum-Vitae-13148.pptx 的侧栏为灰色背景 #ECEDEE。
        注意：Job-Winning-CV 使用 BACKGROUND (5) 填充（透明），无显式 shading，
        只有 Professional CV 这类有明确填充色的模板才能测到此属性。
        """
        ir = get_parser(pptx_cv2).parse(pptx_cv2)
        # 找包含 2+ 列的 Section，检查是否有列带 shading
        shaded_cols = [
            col
            for sec in ir.sections
            if len(sec.columns) >= 2
            for col in sec.columns
            if col.shading and col.shading.fill
        ]
        assert len(shaded_cols) >= 1, "未检测到侧栏背景色（Professional CV 应有灰色侧栏）"

    def test_column_width_positive(self, pptx_cv1):
        """所有列的宽度都应大于 0"""
        ir = get_parser(pptx_cv1).parse(pptx_cv1)
        for sec in ir.sections:
            for col in sec.columns:
                assert col.width_pt > 0, f"列宽为 0 或负数：{col.width_pt}"


class TestPPTXParserStyle:
    """PPTX 字体/字号/颜色提取测试"""

    def test_font_size_range(self, pptx_cv1):
        """字号在 4~144pt 之间"""
        ir = get_parser(pptx_cv1).parse(pptx_cv1)
        sizes = [
            run.style.size_pt
            for sec in ir.sections
            for col in sec.columns
            for blk in col.blocks
            for line in blk.lines
            for run in line.runs
            if run.style and run.style.size_pt is not None
        ]
        assert len(sizes) > 0, "未提取到任何字号"
        for s in sizes:
            assert 4 <= s <= 144, f"字号超出合理范围：{s}pt"

    def test_color_format_hex(self, pptx_cv1):
        """颜色格式为 #rrggbb"""
        import re
        ir = get_parser(pptx_cv1).parse(pptx_cv1)
        hex_re = re.compile(r'^#[0-9a-fA-F]{6}$')
        colors = [
            run.style.color
            for sec in ir.sections
            for col in sec.columns
            for blk in col.blocks
            for line in blk.lines
            for run in line.runs
            if run.style and run.style.color
        ]
        for c in colors:
            assert hex_re.match(c), f"颜色格式错误：{c!r}"

    def test_second_pptx_parses(self, pptx_cv2):
        """
        对第二个 PPTX 样本（Professional CV）做冒烟测试。
        该文件有不同的形状结构，用于验证解析器的健壮性。
        """
        ir = get_parser(pptx_cv2).parse(pptx_cv2)
        assert len(ir.sections) >= 1
        total_runs = sum(
            len(line.runs)
            for sec in ir.sections
            for col in sec.columns
            for blk in col.blocks
            for line in blk.lines
        )
        assert total_runs > 0, "Professional CV 解析后没有文字内容"

    def test_decorations_extracted(self, pptx_cv2):
        """
        专业模板中存在装饰小色块，解析后应得到 decorations。
        这是 Phase 3 装饰元素支持的回归测试。
        """
        ir = get_parser(pptx_cv2).parse(pptx_cv2)
        assert isinstance(ir.decorations, list)
        assert len(ir.decorations) >= 1, "未提取到任何装饰元素（decorations）"
