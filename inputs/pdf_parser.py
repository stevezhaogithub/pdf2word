"""
数字 PDF 解析器

职责：
    使用 PyMuPDF（fitz）解析数字型 PDF（非扫描件），
    提取文字、字体、字号、颜色、坐标、背景填充等信息，
    输出标准的中间表示（IRDocument）。

为什么选 PyMuPDF：
    - 直接从 PDF 向量层提取精确的字体名、磅值字号、RGB颜色，完全不需要 OCR
    - 支持提取矢量图形（分割线、背景色块），不会遗漏背景色
    - 对中文字体支持良好（能正确识别 MicrosoftYaHei 等中文字体名）
    - 坐标精度高（浮点磅值），方便后续版面分析

重要概念（PyMuPDF 术语）：
    block（块）：一个矩形区域内的文字集合，是 PDF 基本排版单元
    line（行）：块内的一行文字
    span（跨度）：行内格式相同的一段文字（同字体/同大小/同颜色）
    drawing（绘图）：PDF 中的矢量图形（线条、矩形、背景色块等）

Phase 1 限制：
    - 只处理第一页（多页支持在 Phase 3 添加）
    - 只处理单栏布局（多栏支持在 Phase 2 添加）
    - 扫描 PDF（图片型 PDF）走 ImageParser 路径（Phase 2 添加）
"""
from __future__ import annotations

from pathlib import Path
from typing import List, Dict, Any, Optional, Tuple
import tempfile

import fitz  # PyMuPDF，import 名是 fitz

from core.model import (
    IRDocument, DocumentMeta, Section, Column, Block,
    Line, Run, RunStyle, Shading, Decoration,
)
from core.config import AppConfig, get_config
from analysis.color import int_color_to_hex, fitz_color_to_hex
from analysis.font import (
    normalize_font_name, snap_font_size,
    is_bold_font_name, is_italic_font_name,
)
from analysis.layout import (
    classify_fills, find_shading_for_block,
    detect_alignment, compute_content_bbox,
)
from inputs.base import InputParser, register_parser


class PDFParser(InputParser):
    """
    数字 PDF 解析器。

    工作流程：
        1. 打开 PDF，获取页面基本信息
        2. 提取矢量填充矩形（背景色块等）并分类
        3. 提取文字内容（block → line → span 层级）
        4. 版面分析：将填充与文字块关联（哪些段落有背景色）
        5. 转换为 IRDocument

    注意：
        如果传入的是扫描型 PDF（文字很少），会有警告提示，
        应该使用 ImageParser 处理。
    """

    # 判断是否为数字型 PDF 的最小字符数阈值
    # 如果一页只有不到这么多字符，可能是扫描件
    MIN_CHARS_FOR_DIGITAL = 50

    def __init__(self, config: Optional[AppConfig] = None):
        # 如果没有传入配置，使用全局默认配置
        # 这样既支持自定义配置，也支持直接使用默认配置
        self.config = config or get_config()

    def supports(self, path: str) -> bool:
        """判断文件是否为 PDF 格式"""
        return Path(path).suffix.lower() == ".pdf"

    def parse(self, path: str) -> IRDocument:
        """
        解析数字 PDF 文件，返回 IRDocument。

        参数：
            path: PDF 文件路径

        返回值：
            IRDocument 对象

        异常：
            FileNotFoundError: 文件不存在
            ValueError: 文件不是有效的 PDF
        """
        path = str(path)

        if not Path(path).exists():
            raise FileNotFoundError(f"文件不存在：{path}")

        try:
            doc = fitz.open(path)
        except Exception as e:
            raise ValueError(f"无法打开 PDF 文件（可能已损坏）：{path}\n详情：{e}")

        page_count = len(doc)

        # Phase 1：只处理第一页
        page = doc[0]
        page_width_pt = page.rect.width
        page_height_pt = page.rect.height

        # ---- 步骤1：提取矢量填充矩形（背景色块、分割线等）----
        raw_fills = self._extract_raw_fills(page)

        # 对填充进行分类（全宽背景条 / 细线 / 普通矩形）
        fills = classify_fills(
            raw_fills,
            page_width_pt=page_width_pt,
            full_width_ratio=self.config.layout.full_width_ratio,
            thin_line_threshold_pt=self.config.layout.thin_line_threshold_pt,
        )

        # ---- 步骤2：提取文字内容 ----
        # get_text("dict") 返回结构化的文字信息（block/line/span 层级）
        text_data = page.get_text("dict")

        # 检测是否为扫描型 PDF（字符太少说明可能是扫描件）
        total_chars = sum(
            len(span.get("text", ""))
            for block in text_data.get("blocks", [])
            if block.get("type") == 0
            for line in block.get("lines", [])
            for span in line.get("spans", [])
        )
        if total_chars < self.MIN_CHARS_FOR_DIGITAL:
            print(
                f"[警告] 检测到的文字字符数（{total_chars}）较少，"
                f"该 PDF 可能是扫描件。将自动切换到 OCR 分支进行解析。"
            )
            scanned_ir = self._parse_scanned_pdf(
                doc=doc,
                source_path=path,
                page_count=page_count,
            )
            doc.close()
            return scanned_ir

        # ---- 步骤3：计算文字内容的边界框（用于推算页边距）----
        content_bbox = compute_content_bbox(text_data.get("blocks", []))

        # ---- 步骤4：将文字 + 填充组合成 IR Section 和 Decoration ----
        sections, decorations = self._build_sections_and_decorations(
            text_data=text_data,
            fills=fills,
            page_width_pt=page_width_pt,
        )

        doc.close()

        return IRDocument(
            meta=DocumentMeta(
                source=path,
                page_size_pt=[page_width_pt, page_height_pt],
                page_count=page_count,
                source_type="pdf",
                content_bbox_pt=content_bbox,
            ),
            sections=sections,
            decorations=decorations,
        )

    def _parse_scanned_pdf(
        self,
        doc: fitz.Document,
        source_path: str,
        page_count: int,
    ) -> IRDocument:
        """
        扫描型 PDF 的兜底解析分支：先把 PDF 页面渲染成图片，再复用 ImageParser 的 OCR 流程。

        设计原因（为什么这样做）：
            1. 数字 PDF 与扫描 PDF 的本质不同：扫描件没有可直接提取的文本向量层
            2. ImageParser 已经实现了 OCR、坐标换算、列检测和颜色采样逻辑
            3. 复用现有模块比在 PDFParser 里重复实现 OCR 流程更符合开闭原则

        实现步骤：
            - 用 PyMuPDF 把第一页渲染为高 DPI PNG（默认 300dpi）
            - 调用 ImageParser.parse() 获取 OCR 版 IR
            - 将元数据来源修正回原始 PDF 路径与类型（source_type='pdf'）
        """
        from inputs.image_parser import ImageParser

        page = doc[0]
        target_dpi = float(max(self.config.image.target_dpi_for_upscale, 150))
        zoom = target_dpi / 72.0  # PDF 的逻辑基准是 72dpi

        # 渲染成高分辨率位图，提升 OCR 准确率
        pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)

        tmp_png_path = ""
        with tempfile.NamedTemporaryFile(suffix=".png", delete=False) as tmp:
            tmp_png_path = tmp.name

        try:
            pix.save(tmp_png_path)

            # 复用 ImageParser（OCR + 颜色采样 + 列检测）
            image_parser = ImageParser(config=self.config)
            ir_doc = image_parser.parse(tmp_png_path)
        finally:
            # 临时文件必须清理，避免污染工作目录
            tmp_path_obj = Path(tmp_png_path)
            if tmp_path_obj.exists():
                tmp_path_obj.unlink()

        # 将来源信息恢复为原始 PDF，避免后续报告误判为 image 输入
        ir_doc.meta.source = source_path
        ir_doc.meta.source_type = "pdf"
        ir_doc.meta.page_count = page_count
        ir_doc.meta.page_size_pt = [page.rect.width, page.rect.height]
        ir_doc.meta.dpi = target_dpi

        return ir_doc

    # ================================================================
    # 内部辅助方法（方法名以 _ 开头表示"仅内部使用"）
    # ================================================================

    def _extract_raw_fills(self, page: fitz.Page) -> List[Dict[str, Any]]:
        """
        从页面提取所有有填充色的矢量图形。

        PyMuPDF 的 get_drawings() 返回页面上的所有矢量图形，
        每个图形包含：
            rect：矩形边界（fitz.Rect 对象）
            fill：填充颜色（(r, g, b) 浮点元组，None 表示无填充）
            color：描边颜色

        我们只保留有 fill 的图形（有背景色的矩形），
        无填充的图形（纯描边线条）暂时跳过。
        """
        raw_fills = []
        for drawing in page.get_drawings():
            fill_rgb = drawing.get("fill")
            if fill_rgb is None:
                # 没有填充色，跳过（只有描边的图形）
                continue

            rect = drawing["rect"]

            raw_fills.append({
                "rect": [rect.x0, rect.y0, rect.x1, rect.y1],
                "color": fitz_color_to_hex(fill_rgb),
            })

        return raw_fills

    def _build_sections_and_decorations(
        self,
        text_data: Dict[str, Any],
        fills: List[Dict[str, Any]],
        page_width_pt: float,
    ) -> Tuple[List[Section], List[Decoration]]:
        """
        将 PyMuPDF 文字数据和填充信息组合成 IR Section 列表和 Decoration 列表。

        说明：
            text_data["blocks"] 的格式：
                [
                  {
                    "type": 0,          ← 0=文字块，1=图片块
                    "bbox": [x0,y0,x1,y1],
                    "lines": [
                      {
                        "bbox": [x0,y0,x1,y1],
                        "spans": [
                          {
                            "text": "文字内容",
                            "font": "字体名",
                            "size": 字号(pt),
                            "color": 整数颜色(0xRRGGBB),
                            "flags": 字体属性位掩码,
                            "bbox": [x0,y0,x1,y1]
                          }, ...
                        ]
                      }, ...
                    ]
                  }, ...
                ]
        """
        all_blocks: List[Block] = []
        decorations: List[Decoration] = []

        # 将非全宽、非细线的填充记录为装饰元素
        for fill in fills:
            if fill.get("is_thin_line", False):
                # 细线：超链接下划线等
                decorations.append(Decoration(
                    kind="underline",
                    rect_pt=fill["rect"],
                    fill=fill["color"],
                ))
            elif not fill.get("is_full_width", False):
                # 普通装饰矩形（不是全宽背景条）
                decorations.append(Decoration(
                    kind="rect",
                    rect_pt=fill["rect"],
                    fill=fill["color"],
                ))
            # 全宽填充（is_full_width=True）会被 find_shading_for_block 关联到文字段落

        # 遍历所有文字块，逐行转换为 IR Block（每行 = 一个 Word 段落）
        for block in text_data.get("blocks", []):
            if block.get("type") != 0:
                # type=1 是图片块，Phase 1 暂不处理
                continue

            block_bbox = block["bbox"]

            # 查找与此文字块在垂直方向重叠的全宽填充（章节标题背景色）
            block_shading = find_shading_for_block(block_bbox, fills)

            for line_data in block.get("lines", []):
                ir_line = self._convert_line(line_data)

                # 跳过没有有效内容的空行（只有空格的行）
                if not ir_line.runs or all(
                    not r.text.strip() for r in ir_line.runs
                ):
                    continue

                # 用 block_bbox 的 x0 估算边距（用于对齐检测）
                margin_estimate = block_bbox[0]

                alignment = detect_alignment(
                    line_bbox=line_data.get("bbox", block_bbox),
                    page_width_pt=page_width_pt,
                    margin_estimate_pt=margin_estimate,
                    tolerance=self.config.layout.center_alignment_tolerance_pt,
                )

                ir_block = Block(
                    type="paragraph",
                    lines=[ir_line],
                    align=alignment,
                    shading=block_shading,
                    space_after_pt=1.5,  # 行间保留小间距，不至于太紧凑
                )
                all_blocks.append(ir_block)

        # Phase 1：单栏布局，所有 block 放入一个 Column
        column = Column(
            x_pt=0.0,
            width_pt=page_width_pt,
            blocks=all_blocks,
        )

        section = Section(id="page_1", columns=[column])
        return [section], decorations

    def _convert_line(self, line_data: Dict[str, Any]) -> Line:
        """
        将 PyMuPDF 行数据转换为 IR Line。

        PyMuPDF 一行 = 若干 span，每个 span 是同一字体/颜色/大小的连续文字。
        我们把每个 span 转换为一个 IR Run。

        flags 位掩码含义（PyMuPDF 文档定义）：
            bit 0 (1)  = 上标
            bit 1 (2)  = 斜体
            bit 2 (4)  = 有衬线字体
            bit 3 (8)  = 等宽字体
            bit 4 (16) = 粗体
        """
        runs: List[Run] = []

        for span in line_data.get("spans", []):
            text = span.get("text", "")
            if not text:
                continue

            font_name_raw = span.get("font", "")
            flags = span.get("flags", 0)
            size_raw = float(span.get("size", 12.0))
            color_int = span.get("color", 0)

            # 从 flags 位掩码中提取字体属性
            is_italic = bool(flags & 2)   # bit 1
            # 粗体：flags 中有 bit 4，或者字体名中含 "Bold"
            is_bold = bool(flags & 16) or is_bold_font_name(font_name_raw)

            # 归一化字体名（去掉 -Bold/-Regular 等后缀）
            normalized_font = normalize_font_name(font_name_raw)

            # 字号吸附：将浮点字号归一到标准字号表
            if self.config.docx.snap_font_sizes:
                snapped_size = snap_font_size(
                    size_raw,
                    self.config.standard_sizes,
                    self.config.size_snap_threshold,
                )
            else:
                snapped_size = round(size_raw, 1)

            # 整数颜色转十六进制字符串（0xRRGGBB → '#rrggbb'）
            hex_color = int_color_to_hex(color_int)

            run_style = RunStyle(
                font=normalized_font,
                size_pt=snapped_size,
                color=hex_color,
                bold=is_bold,
                italic=is_italic,
            )

            runs.append(Run(text=text, style=run_style))

        return Line(
            runs=runs,
            bbox_pt=line_data.get("bbox"),
        )


# ============================================================
# 自动注册
# ============================================================
# 在模块被导入时，自动把 PDFParser 注册到全局注册表
# 这样调用 get_parser("resume.pdf") 时就能找到 PDFParser
register_parser([".pdf"], PDFParser)
