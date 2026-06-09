"""
图片简历解析器（ImageParser）

职责：
    将 PNG/JPG/JPEG 等格式的简历图片解析为 IRDocument。
    核心步骤：
        1. 检测 DPI → 建立像素与磅值的换算关系
        2. （可选）上采样至目标 DPI 以提高 OCR 精度
        3. 调用 Apple Vision OCR（通过 OCRAdapter）识别文字
        4. 将归一化 bbox 转换为 pt 坐标
        5. 聚类：将相近 y 坐标的 OCR 结果合并为同一行
        6. 按 y 坐标排序，构建 IR Block 列表
        7. 检测双栏布局（若有明显 x 间隙）

OCR 结果的局限性（相比数字 PDF）：
    - 字体名无法识别（统一用默认字体）
    - 颜色只能通过像素采样估算（Phase 2 基本实现，Phase 3 完善）
    - 字号只能通过 bbox 高度估算（有误差）

坐标转换说明：
    Vision OCR 输出归一化坐标（原点左下角，y 轴朝上）
    需要转换为以左上角为原点、y 轴朝下的坐标系（pt 单位）：
        x_pt = norm_x * image_width_pt
        y_pt = (1 - norm_y - norm_h) * image_height_pt   ← 翻转 y 轴
        w_pt = norm_w * image_width_pt
        h_pt = norm_h * image_height_pt
    image_width_pt = image_width_px * 72 / dpi
"""
from __future__ import annotations

import os
import tempfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from PIL import Image

from core.model import (
    IRDocument, DocumentMeta, Section, Column, Block,
    Line, Run, RunStyle, Shading,
)
from core.config import AppConfig, get_config
from analysis.font import snap_font_size
from analysis.layout import detect_alignment
from inputs.base import InputParser, register_parser
from inputs.ocr_adapter import get_ocr_adapter

# 支持的图片格式
_SUPPORTED_EXTS = {".png", ".jpg", ".jpeg", ".bmp", ".tiff", ".tif", ".webp"}


class ImageParser(InputParser):
    """
    图片格式简历解析器。

    支持格式：PNG、JPG/JPEG、BMP、TIFF、WebP

    依赖：
        - Pillow：读取图片、获取 DPI、上采样
        - OCRAdapter（Swift Vision）：文字识别

    如果 OCR 不可用，返回只有元数据的空 IRDocument，
    不会抛出异常（允许降级使用）。
    """

    def __init__(self, config: Optional[AppConfig] = None):
        self.config = config or get_config()

    def supports(self, path: str) -> bool:
        """判断文件是否为支持的图片格式"""
        return Path(path).suffix.lower() in _SUPPORTED_EXTS

    def parse(self, path: str) -> IRDocument:
        """
        解析图片文件，返回 IRDocument。

        参数：
            path: 图片文件路径

        异常：
            FileNotFoundError: 文件不存在
            ValueError: 文件不是有效图片
        """
        path = str(path)
        if not Path(path).exists():
            raise FileNotFoundError(f"文件不存在：{path}")

        # ---- 步骤1：读取图片，获取尺寸和 DPI ----
        try:
            img = Image.open(path)
        except Exception as e:
            raise ValueError(f"无法打开图片（可能已损坏）：{path}\n详情：{e}")

        width_px, height_px = img.size

        # 尝试从 EXIF/元数据读取 DPI
        dpi = self._detect_dpi(img)
        print(f"[ImageParser] 图片尺寸: {width_px}×{height_px}px，DPI: {dpi:.0f}")

        # ---- 步骤2：如有必要，上采样提升 OCR 精度 ----
        ocr_img = img
        ocr_dpi = dpi
        if dpi < self.config.image.min_dpi_for_ocr:
            target_dpi = self.config.image.target_dpi_for_upscale
            scale = target_dpi / dpi
            new_w = int(width_px * scale)
            new_h = int(height_px * scale)
            print(f"[ImageParser] DPI 过低（{dpi:.0f}），上采样至 {target_dpi}dpi（{new_w}×{new_h}px）")
            ocr_img = img.resize((new_w, new_h), Image.LANCZOS)
            ocr_dpi = target_dpi

        # ---- 步骤3：调用 OCR ----
        adapter = get_ocr_adapter()
        if not adapter.is_available():
            print("[ImageParser][警告] OCR 不可用，返回空文档")
            return self._empty_document(path, width_px, height_px, dpi)

        # 将图片存为临时 PNG 文件（OCR 助手需要文件路径）
        with tempfile.NamedTemporaryFile(suffix=".png", delete=False) as tmp:
            tmp_path = tmp.name
            try:
                # 保存为 PNG 以确保颜色不失真
                ocr_img.convert("RGB").save(tmp_path, "PNG")
                ocr_results = adapter.recognize(tmp_path)
            finally:
                os.unlink(tmp_path)  # 清理临时文件

        print(f"[ImageParser] OCR 识别到 {len(ocr_results)} 个文字区域")

        if not ocr_results:
            print("[ImageParser][警告] OCR 未识别到任何文字")
            return self._empty_document(path, width_px, height_px, dpi)

        # ---- 步骤4：坐标转换（归一化 → pt）----
        # 磅值换算：width_pt = width_px * 72 / dpi
        # Vision 坐标系原点在左下角，y 轴朝上，需翻转
        width_pt = width_px * 72.0 / dpi
        height_pt = height_px * 72.0 / dpi

        converted = self._convert_ocr_coords(ocr_results, width_pt, height_pt)

        # ---- 步骤5：过滤低置信度结果 ----
        min_confidence = 0.3  # 低于此置信度的识别结果可能是噪点
        converted = [r for r in converted if r["confidence"] >= min_confidence]
        print(f"[ImageParser] 过滤后（置信度 ≥ {min_confidence}）: {len(converted)} 个文字区域")

        # ---- 步骤6：颜色采样（从原始图片采样文字颜色）----
        converted = self._sample_colors(img, converted, width_px, height_px, dpi)

        # ---- 步骤7：按 y 坐标聚类为行，再构建 Block ----
        line_clusters = self._cluster_into_lines(converted)
        blocks = self._lines_to_blocks(line_clusters, width_pt)

        # ---- 步骤8：双栏检测 ----
        col_sep = self._detect_column_separator(converted, width_pt)

        if col_sep is None:
            # 单栏
            column = Column(x_pt=0.0, width_pt=width_pt, blocks=blocks)
            sections = [Section(id="page_1", columns=[column])]
        else:
            # 双栏
            left_blocks = [b for b in blocks if b.lines and b.lines[0].bbox_pt and b.lines[0].bbox_pt[0] < col_sep]
            right_blocks = [b for b in blocks if b not in left_blocks]
            left_col = Column(x_pt=0.0, width_pt=col_sep, blocks=left_blocks)
            right_col = Column(x_pt=col_sep, width_pt=width_pt - col_sep, blocks=right_blocks)
            sections = [Section(id="page_1", columns=[left_col, right_col])]

        return IRDocument(
            meta=DocumentMeta(
                source=path,
                page_size_pt=[width_pt, height_pt],
                dpi=dpi,
                page_count=1,
                source_type="image",
                content_bbox_pt=None,
            ),
            sections=sections,
            decorations=[],
        )

    # ================================================================
    # 辅助方法
    # ================================================================

    def _detect_dpi(self, img: Image.Image) -> float:
        """
        从图片元数据中提取 DPI。

        Pillow 在 img.info['dpi'] 中存储 DPI 信息（如果有的话）。
        如果元数据中没有 DPI，默认使用 72（屏幕分辨率标准值）。

        注意：
            很多图片（尤其是从网页保存的）没有 DPI 元数据，
            会返回默认 72dpi。
        """
        dpi_info = img.info.get("dpi")
        if dpi_info and isinstance(dpi_info, (tuple, list)) and len(dpi_info) >= 1:
            v = float(dpi_info[0])
            if 20 < v < 2400:  # 合理范围：20dpi ~ 2400dpi
                return v

        # Pillow 有时在 PNG 中存储每米点数（ppm），而非每英寸
        # 需要换算：1 inch = 0.0254 meter，所以 dpi = ppm * 0.0254
        # 但 Pillow 通常已经处理了这个换算，所以这里直接用默认值
        return 72.0

    def _convert_ocr_coords(
        self,
        ocr_results: List[Dict[str, Any]],
        width_pt: float,
        height_pt: float,
    ) -> List[Dict[str, Any]]:
        """
        将 Vision OCR 归一化坐标转换为 pt 坐标（左上角原点系）。

        转换公式：
            x_pt = norm_x * width_pt
            y_pt = (1 - norm_y - norm_h) * height_pt  ← 翻转 y 轴（左下 → 左上）
            w_pt = norm_w * width_pt
            h_pt = norm_h * height_pt
        """
        converted = []
        for r in ocr_results:
            norm_x = r.get("norm_x", 0.0)
            norm_y = r.get("norm_y", 0.0)  # 从底部算起
            norm_w = r.get("norm_w", 0.0)
            norm_h = r.get("norm_h", 0.0)

            x_pt = norm_x * width_pt
            # 翻转 y 轴：Vision y=0 在底部，图像 y=0 在顶部
            y_pt = (1.0 - norm_y - norm_h) * height_pt
            w_pt = norm_w * width_pt
            h_pt = norm_h * height_pt

            # 从 bbox 高度估算字号（高度约等于字号的 80%）
            size_pt = h_pt * 0.8
            if self.config.docx.snap_font_sizes:
                size_pt = snap_font_size(
                    size_pt,
                    self.config.standard_sizes,
                    self.config.size_snap_threshold,
                )
            else:
                size_pt = round(size_pt, 1)

            converted.append({
                "text": r.get("text", ""),
                "confidence": r.get("confidence", 0.5),
                "x_pt": x_pt,
                "y_pt": y_pt,
                "w_pt": w_pt,
                "h_pt": h_pt,
                "size_pt": max(size_pt, 8.0),  # 最小 8pt，避免字号太小
                "color": "#000000",  # 默认黑色，颜色采样后会更新
            })
        return converted

    def _sample_colors(
        self,
        img: Image.Image,
        ocr_results: List[Dict[str, Any]],
        width_px: int,
        height_px: int,
        dpi: float,
    ) -> List[Dict[str, Any]]:
        """
        从原始图片像素中采样文字颜色。

        方法：
            对每个 OCR 文字区域，在 bbox 内采样若干像素，
            取最深的颜色（最暗的像素）作为文字颜色估计值。
            文字通常是深色的，背景是浅色的，所以最深色 ≈ 文字色。

        注意：
            这是粗略估算，对于彩色文字（如金色）可能不准确。
            Phase 3 可以改进为"与背景色对比度最大的颜色"。
        """
        try:
            rgb_img = img.convert("RGB")
        except Exception:
            return ocr_results  # 颜色采样失败，保留默认黑色

        pt_to_px = dpi / 72.0  # pt → px 换算

        for r in ocr_results:
            try:
                # 计算像素坐标
                x0 = int(max(r["x_pt"] * pt_to_px, 0))
                y0 = int(max(r["y_pt"] * pt_to_px, 0))
                x1 = int(min((r["x_pt"] + r["w_pt"]) * pt_to_px, width_px - 1))
                y1 = int(min((r["y_pt"] + r["h_pt"]) * pt_to_px, height_px - 1))

                if x1 <= x0 or y1 <= y0:
                    continue

                # 裁剪文字区域
                region = rgb_img.crop((x0, y0, x1, y1))

                # 找最深的像素（亮度最低 = 颜色最暗 = 文字色）
                pixels = list(region.getdata())
                if not pixels:
                    continue

                # 按亮度排序（亮度 = 0.299R + 0.587G + 0.114B）
                # 取最暗的 20% 像素的平均颜色
                sorted_by_brightness = sorted(
                    pixels,
                    key=lambda p: 0.299 * p[0] + 0.587 * p[1] + 0.114 * p[2],
                )
                n = max(1, len(sorted_by_brightness) // 5)
                darkest = sorted_by_brightness[:n]
                avg_r = int(sum(p[0] for p in darkest) / n)
                avg_g = int(sum(p[1] for p in darkest) / n)
                avg_b = int(sum(p[2] for p in darkest) / n)

                r["color"] = f"#{avg_r:02X}{avg_g:02X}{avg_b:02X}"

            except Exception:
                pass  # 采样失败时保留默认黑色

        return ocr_results

    def _cluster_into_lines(
        self,
        ocr_results: List[Dict[str, Any]],
        y_tolerance_ratio: float = 0.5,
    ) -> List[List[Dict[str, Any]]]:
        """
        将 OCR 结果按 y 坐标聚类为"行"。

        算法：
            1. 按 y_pt 排序
            2. 相邻 OCR 区域的 y 坐标差 < 其字号高度的 50%，认为是同一行
            3. 同一行内按 x_pt 排序（从左到右）

        为什么需要聚类：
            OCR 可能将同一行的文字识别为多个独立的区域，
            需要把它们合并成一行，才能在 Word 中正确排列。
        """
        if not ocr_results:
            return []

        # 按 y 坐标排序
        sorted_results = sorted(ocr_results, key=lambda r: r["y_pt"])

        lines: List[List[Dict[str, Any]]] = []
        current_line: List[Dict[str, Any]] = [sorted_results[0]]

        for item in sorted_results[1:]:
            # 与当前行最后一个元素的 y 距离
            prev = current_line[-1]
            y_distance = abs(item["y_pt"] - prev["y_pt"])
            line_height = max(item["h_pt"], prev["h_pt"])

            if y_distance < line_height * y_tolerance_ratio:
                # y 距离小于行高的一半 → 同一行
                current_line.append(item)
            else:
                # 新行
                lines.append(sorted(current_line, key=lambda r: r["x_pt"]))
                current_line = [item]

        if current_line:
            lines.append(sorted(current_line, key=lambda r: r["x_pt"]))

        return lines

    def _lines_to_blocks(
        self,
        line_clusters: List[List[Dict[str, Any]]],
        page_width_pt: float,
    ) -> List[Block]:
        """
        将行聚类转换为 IR Block 列表。

        每一行 → 一个 IR Block（包含一个 IR Line 和若干 IR Run）。
        相邻行间距超过一定阈值时，添加额外的 space_after_pt（模拟段落间距）。
        """
        blocks: List[Block] = []

        prev_y_bottom = 0.0

        for line_items in line_clusters:
            if not line_items:
                continue

            # 计算行的 bbox（用于对齐检测）
            x0 = min(item["x_pt"] for item in line_items)
            y0 = min(item["y_pt"] for item in line_items)
            x1 = max(item["x_pt"] + item["w_pt"] for item in line_items)
            y1 = max(item["y_pt"] + item["h_pt"] for item in line_items)

            # 检测对齐方式
            align = detect_alignment(
                line_bbox=[x0, y0, x1, y1],
                page_width_pt=page_width_pt,
                margin_estimate_pt=x0,
                tolerance=30.0,
            )

            # 构建 Runs（每个 OCR 区域 → 一个 Run）
            runs = []
            for item in line_items:
                style = RunStyle(
                    font=None,       # OCR 无法识别字体名，使用 Word 默认字体
                    size_pt=item["size_pt"],
                    color=item["color"],
                    bold=False,      # OCR 阶段无法可靠检测粗体，Phase 3 改进
                    italic=False,
                )
                runs.append(Run(text=item["text"], style=style))

            # 行间距处理：大间隙 → 更大的 space_after
            gap = y0 - prev_y_bottom
            line_height = y1 - y0
            space_after = max(line_height * 0.15, 1.5)  # 行高的 15% 或最少 1.5pt

            ir_line = Line(runs=runs, bbox_pt=[x0, y0, x1, y1])
            block = Block(
                type="paragraph",
                lines=[ir_line],
                align=align,
                space_after_pt=space_after,
            )
            blocks.append(block)

            prev_y_bottom = y1

        return blocks

    def _detect_column_separator(
        self,
        ocr_results: List[Dict[str, Any]],
        page_width_pt: float,
        min_gap_pt: float = 30.0,
    ) -> Optional[float]:
        """
        检测图片中是否存在双栏布局，如果是则返回列分隔线的 x 坐标。

        算法同 PPTX 的列检测：在 OCR 区域的 x 坐标分布中寻找最大间隙。

        参数：
            ocr_results: OCR 结果列表
            page_width_pt: 页面宽度（磅）
            min_gap_pt: 认为是列间隙的最小间距（磅）

        返回值：
            None → 单栏布局
            float → 列分隔线 x 坐标（pt）
        """
        if len(ocr_results) < 4:  # 内容太少，不做列检测
            return None

        x_positions = sorted(set(round(r["x_pt"], 1) for r in ocr_results))
        if len(x_positions) < 2:
            return None

        best_gap = 0.0
        best_sep = None

        for i in range(1, len(x_positions)):
            gap = x_positions[i] - x_positions[i - 1]
            if gap < min_gap_pt:
                continue

            left_count = sum(1 for r in ocr_results if r["x_pt"] < x_positions[i])
            right_count = sum(1 for r in ocr_results if r["x_pt"] >= x_positions[i])

            if left_count >= 2 and right_count >= 2 and gap > best_gap:
                best_gap = gap
                best_sep = (x_positions[i - 1] + x_positions[i]) / 2

        # 只有当分隔线在页面 20%~80% 范围内才算有效（避免边缘噪点）
        if best_sep and (0.2 * page_width_pt < best_sep < 0.8 * page_width_pt):
            return best_sep

        return None

    def _empty_document(
        self,
        path: str,
        width_px: int,
        height_px: int,
        dpi: float,
    ) -> IRDocument:
        """创建只有元数据的空 IRDocument（OCR 不可用时的降级处理）"""
        width_pt = width_px * 72.0 / dpi
        height_pt = height_px * 72.0 / dpi
        return IRDocument(
            meta=DocumentMeta(
                source=path,
                page_size_pt=[width_pt, height_pt],
                dpi=dpi,
                page_count=1,
                source_type="image",
                content_bbox_pt=None,
            ),
            sections=[
                Section(
                    id="page_1",
                    columns=[Column(x_pt=0.0, width_pt=width_pt, blocks=[])],
                )
            ],
            decorations=[],
        )


# ============================================================
# 自动注册
# ============================================================
register_parser([".png", ".jpg", ".jpeg", ".bmp", ".tiff", ".tif", ".webp"], ImageParser)
