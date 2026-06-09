"""
集成测试：完整转换流水线

测试目标：
    end-to-end 管道：真实输入文件 → 解析 → 生成 → 合法的 .docx 输出

测试策略：
    - 对每种输入格式（PDF/PPTX/图片）各做一次完整转换
    - 验证输出文件存在且是合法的 Word 文档
    - 验证文字内容没有丢失（runs 数量 > 0）
    - 验证生成的 IR JSON 合法（--save-ir 路径）

测试运行：
    cd pdf2word && PYTHONPATH=. pytest tests/test_integration.py -v
    # 只跑快速测试（跳过图片 OCR）：
    cd pdf2word && PYTHONPATH=. pytest tests/test_integration.py -v -m "not slow"
"""
from __future__ import annotations

import json
from pathlib import Path
import pytest

# 触发所有解析器注册（集成测试需要完整的注册表）
import inputs.pdf_parser    # noqa: F401
import inputs.pptx_parser   # noqa: F401
import inputs.image_parser  # noqa: F401

from inputs.base import get_parser
from generate.docx_builder import DocxBuilder
from docx import Document as DocxDocument


def run_pipeline(input_path: str, output_path: str, save_ir: bool = False) -> dict:
    """
    执行完整转换流水线，返回包含结果统计的字典。

    这个函数模拟 CLI 的核心逻辑，供多个测试复用：
        1. 根据文件类型选择解析器
        2. 解析 → IR
        3. 生成 .docx
        4. （可选）保存 IR JSON

    返回值示例：
        {
            "ir": <IRDocument>,
            "output_path": "...",
            "total_runs": 120,
            "ir_json_path": "..." 或 None
        }
    """
    parser = get_parser(input_path)
    assert parser is not None, f"找不到支持 {Path(input_path).suffix} 的解析器"

    ir = parser.parse(input_path)
    assert ir is not None

    builder = DocxBuilder()
    saved = builder.build(ir, output_path)

    total_runs = sum(
        len(line.runs)
        for sec in ir.sections
        for col in sec.columns
        for blk in col.blocks
        for line in blk.lines
    )

    ir_json_path = None
    if save_ir:
        ir_json_path = str(Path(output_path).with_suffix(".ir.json"))
        ir.save_json(ir_json_path)

    return {
        "ir": ir,
        "output_path": saved,
        "total_runs": total_runs,
        "ir_json_path": ir_json_path,
    }


class TestPDFIntegration:
    """PDF 完整转换集成测试"""

    def test_pdf_to_docx_full_pipeline(self, pdf_zh1, output_dir):
        """
        完整管道：赵晓虎简历.pdf → .docx
        这是最核心的集成测试，验证 PDF 转换全流程可以端到端运行。
        """
        out = str(output_dir / "zh1.docx")
        result = run_pipeline(pdf_zh1, out)

        # 输出文件存在
        assert Path(result["output_path"]).exists()

        # 文字内容不为空
        assert result["total_runs"] > 10, f"runs 太少：{result['total_runs']}"

        # 输出是合法的 Word 文档
        doc = DocxDocument(result["output_path"])
        assert doc is not None

    def test_pdf_save_ir_json(self, pdf_zh1, output_dir):
        """
        使用 save_ir=True，验证 IR JSON 被正确保存且是合法的 JSON 格式。
        """
        out = str(output_dir / "zh1_ir.docx")
        result = run_pipeline(pdf_zh1, out, save_ir=True)

        ir_path = result["ir_json_path"]
        assert ir_path is not None
        assert Path(ir_path).exists(), "IR JSON 文件未生成"

        # 验证是合法 JSON（能被 json.loads 解析，不抛出异常）
        with open(ir_path, encoding="utf-8") as f:
            data = json.load(f)

        # 验证 JSON 结构有必要字段
        assert "meta" in data, "IR JSON 缺少 meta 字段"
        assert "sections" in data, "IR JSON 缺少 sections 字段"

    def test_all_three_pdfs(self, pdf_zh1, pdf_zh2, pdf_zh3, output_dir):
        """
        三个 PDF 样本都能成功转换（冒烟测试）。
        任何一个失败都说明解析器对某些 PDF 特性不兼容。
        """
        for i, path in enumerate([pdf_zh1, pdf_zh2, pdf_zh3], 1):
            out = str(output_dir / f"pdf_{i}.docx")
            result = run_pipeline(path, out)
            assert Path(result["output_path"]).exists(), f"PDF {i} 转换后文件不存在"
            assert result["total_runs"] > 0, f"PDF {i} 转换后没有文字内容"


class TestPPTXIntegration:
    """PPTX 完整转换集成测试"""

    def test_pptx_to_docx_full_pipeline(self, pptx_cv1, output_dir):
        """
        完整管道：双栏 PPTX → .docx
        验证 PPTX 解析 + 多栏表格生成全流程。
        """
        out = str(output_dir / "cv1.docx")
        result = run_pipeline(pptx_cv1, out)

        assert Path(result["output_path"]).exists()
        assert result["total_runs"] > 5

        doc = DocxDocument(result["output_path"])
        # 双栏 PPTX 应生成至少一个表格
        assert len(doc.tables) >= 1, "双栏 PPTX 转换后没有表格"

    def test_second_pptx_pipeline(self, pptx_cv2, output_dir):
        """第二个 PPTX 样本的完整转换测试"""
        out = str(output_dir / "cv2.docx")
        result = run_pipeline(pptx_cv2, out)
        assert Path(result["output_path"]).exists()
        assert result["total_runs"] > 0


@pytest.mark.slow
class TestImageIntegration:
    """
    图片完整转换集成测试
    
    标记为 slow：图片路径需要调用 Apple Vision OCR，
    在 CI 环境或没有 OCR 工具时会较慢或跳过。
    运行：pytest tests/test_integration.py -m slow
    """

    def test_jpg_to_docx(self, image_jpg, output_dir):
        """
        JPG 图片简历 → .docx
        图片路径会调用 OCR，如果 ocr_helper 未编译会回退到空结果。
        测试只验证流程不报错，不强制要求文字内容（OCR 可能返回空）。
        """
        out = str(output_dir / "jpg.docx")
        # 允许图片输出 runs=0（OCR 未配置时正常退化）
        result = run_pipeline(image_jpg, out)
        assert Path(result["output_path"]).exists(), "图片转换后文件不存在"

    def test_png_slate_to_docx(self, image_png_slate, output_dir):
        """双栏 PNG 简历 → .docx，验证图片路径不崩溃"""
        out = str(output_dir / "slate.docx")
        result = run_pipeline(image_png_slate, out)
        assert Path(result["output_path"]).exists()


class TestOutputQuality:
    """输出质量验证（轻量级）"""

    def test_pdf_output_has_paragraphs(self, pdf_zh1, output_dir):
        """PDF 转换后的 Word 文档应有多个段落（不能是空文档）"""
        out = str(output_dir / "para_check.docx")
        run_pipeline(pdf_zh1, out)
        doc = DocxDocument(out)
        non_empty_paras = [p for p in doc.paragraphs if p.text.strip()]
        assert len(non_empty_paras) > 5, f"有效段落太少：{len(non_empty_paras)}"

    def test_pdf_output_no_table_by_default(self, pdf_zh1, output_dir):
        """
        单栏 PDF 转换后不应有表格（单栏不使用表格，直接用段落）。
        如果出现表格，说明单栏检测逻辑误触发了多栏路径。
        """
        out = str(output_dir / "no_table.docx")
        run_pipeline(pdf_zh1, out)
        doc = DocxDocument(out)
        assert len(doc.tables) == 0, f"单栏 PDF 不应有表格，实际有 {len(doc.tables)} 个"
