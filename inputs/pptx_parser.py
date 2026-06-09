"""
PPTX 解析器

职责：
    使用 python-pptx 解析 PowerPoint (.pptx) 格式的简历模板，
    提取文字、字体、字号、颜色、位置信息，
    检测双栏布局（带有彩色侧栏的简历），
    输出标准的中间表示（IRDocument）。

PPTX 与 PDF 解析的主要区别：
    - PDF 通过矢量层直接读取精确信息（PyMuPDF）
    - PPTX 通过对象模型读取形状（Shapes），每个形状有绝对坐标
    - PPTX 中字体/颜色可能"继承"自主题或版式，需要处理 None 值
    - PPTX 常见双栏布局：左侧彩色侧栏 + 右侧主内容区

坐标单位说明：
    PPTX 使用 EMU（English Metric Units）作为内部单位：
        1 inch = 914400 EMU
        1 pt   = 12700 EMU
    本解析器统一转换为 pt 作为 IR 的坐标单位。

形状坐标系说明（重要！）：
    python-pptx 对于 GROUP 组合形状内的子形状，返回的 left/top 是
    "有效绝对坐标"（当 PPTX 文件使用默认坐标系时）。
    本解析器直接使用 shape.left / shape.top 作为绝对位置，
    不做组坐标系的额外变换。

Phase 2 限制：
    - 只处理第一张幻灯片（多页支持 Phase 3）
    - GROUP 形状递归展开，保留有文字的叶节点形状
    - 字号继承：run → 段落 → 默认 12pt
    - 颜色继承：run → 段落 → 默认 #000000（黑色）
"""
from __future__ import annotations

from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.util import Pt as PptxPt  # pptx.util.Pt 与 docx.shared.Pt 同名，需要区分

from core.model import (
    IRDocument, DocumentMeta, Section, Column, Block,
    Line, Run, RunStyle, Shading, Decoration,
)
from core.config import AppConfig, get_config
from analysis.font import normalize_font_name, snap_font_size, is_bold_font_name
from inputs.base import InputParser, register_parser

# EMU（English Metric Units）到磅（pt）的换算系数
# 1 inch = 914400 EMU = 72 pt，所以 1 EMU = 72/914400 pt = 1/12700 pt
EMU_TO_PT = 1.0 / 12700


class PPTXParser(InputParser):
    """
    PPTX 格式简历解析器。

    工作流程：
        1. 打开 PPTX，获取幻灯片尺寸
        2. 递归展开所有形状（GROUP → 叶节点形状）
        3. 检测背景矩形（有填充色的大面积矩形）
        4. 检测版面：是否有双栏布局，如果有，找到列分隔线
        5. 提取文字形状，按列分组并按 y 坐标排序
        6. 转换为 IRDocument
    """

    # 判断"全宽"的比例阈值（宽度超过幻灯片宽度此比例视为全宽横幅）
    FULL_WIDTH_RATIO = 0.60

    # 判断"侧栏背景"的条件：高度超过幻灯片高度此比例且宽度不超过页宽的 50%
    SIDEBAR_MIN_HEIGHT_RATIO = 0.5
    SIDEBAR_MAX_WIDTH_RATIO = 0.50

    # 列分隔线检测时，两列 x 坐标的最小间距（pt）
    MIN_COLUMN_GAP_PT = 20.0

    def __init__(self, config: Optional[AppConfig] = None):
        self.config = config or get_config()

    def supports(self, path: str) -> bool:
        """判断文件是否为 PPTX 格式"""
        return Path(path).suffix.lower() == ".pptx"

    def parse(self, path: str) -> IRDocument:
        """
        解析 PPTX 文件，返回 IRDocument。

        参数：
            path: PPTX 文件路径

        异常：
            FileNotFoundError: 文件不存在
            ValueError: 文件不是有效的 PPTX
        """
        path = str(path)
        if not Path(path).exists():
            raise FileNotFoundError(f"文件不存在：{path}")

        try:
            prs = Presentation(path)
        except Exception as e:
            raise ValueError(f"无法打开 PPTX 文件（可能已损坏）：{path}\n详情：{e}")

        # 幻灯片尺寸（pt）
        slide_w_pt = prs.slide_width * EMU_TO_PT
        slide_h_pt = prs.slide_height * EMU_TO_PT

        # Phase 2：只处理第一张幻灯片
        if not prs.slides:
            raise ValueError(f"PPTX 文件中没有幻灯片：{path}")

        slide = prs.slides[0]
        page_count = len(prs.slides)

        # ---- 步骤1：递归展开所有形状 ----
        # flat_shapes: 每个元素是 dict，包含 kind/left/top/width/height/content
        flat_shapes = []
        self._flatten_shapes(slide.shapes, flat_shapes, slide_w_pt, slide_h_pt)

        # ---- 步骤2：分离背景填充形状和文字形状 ----
        fill_shapes = [s for s in flat_shapes if s["kind"] == "fill"]
        line_shapes = [s for s in flat_shapes if s["kind"] == "line"]
        text_shapes = [s for s in flat_shapes if s["kind"] == "text" and s["paragraphs"]]

        # ---- 步骤3：查找侧栏背景（全高度、部分宽度、有填充色的矩形）----
        sidebar_info = self._find_sidebar(fill_shapes, slide_w_pt, slide_h_pt)

        # ---- 步骤4：查找横幅背景（全宽度、部分高度，如页眉背景）----
        header_fills = self._find_header_fills(fill_shapes, slide_w_pt, slide_h_pt)
        header_bottom_pt = max(
            (f["top"] + f["height"] for f in header_fills), default=0.0
        )

        # ---- 步骤5：按版面组织文字形状，构建 IR ----
        sections = self._build_sections(
            text_shapes=text_shapes,
            sidebar_info=sidebar_info,
            header_bottom_pt=header_bottom_pt,
            slide_w_pt=slide_w_pt,
        )

        # ---- 步骤6：提取装饰元素（分割线/小色块）----
        decorations = self._build_decorations(
            fill_shapes=fill_shapes,
            line_shapes=line_shapes,
            sidebar_info=sidebar_info,
            header_fills=header_fills,
            slide_w_pt=slide_w_pt,
            slide_h_pt=slide_h_pt,
        )

        return IRDocument(
            meta=DocumentMeta(
                source=path,
                page_size_pt=[slide_w_pt, slide_h_pt],
                page_count=page_count,
                source_type="pptx",
                content_bbox_pt=None,  # PPTX 无页边距概念，边距由 docx_builder 默认设置
            ),
            sections=sections,
            decorations=decorations,
        )

    # ================================================================
    # 形状展开（Flatten）
    # ================================================================

    def _flatten_shapes(
        self,
        shapes,
        result: List[Dict[str, Any]],
        slide_w_pt: float,
        slide_h_pt: float,
    ) -> None:
        """
        递归展开所有形状，将叶节点形状收集到 result 列表中。

        对每个形状：
            - 如果是 GROUP：递归处理子形状
            - 如果有 TextFrame：提取为 'text' 类型的形状记录
            - 如果有 Fill（且无文字）：提取为 'fill' 类型的形状记录（背景块）

        参数：
            shapes: 形状集合（slide.shapes 或 group.shapes）
            result: 输出列表（就地追加）
            slide_w_pt, slide_h_pt: 幻灯片宽高（磅），用于比例计算
        """
        for shape in shapes:
            try:
                # GROUP 形状：递归展开
                if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
                    self._flatten_shapes(
                        shape.shapes, result, slide_w_pt, slide_h_pt
                    )
                    continue

                # 跳过图片形状（Phase 2 暂不处理嵌入图片）
                if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                    continue

                # 读取形状绝对坐标（EMU → pt）
                # 注意：python-pptx 对于组内子形状，返回其在 PPTX 坐标系中的位置
                # 当 PPTX 使用标准坐标系（chOff == off）时，这些坐标即幻灯片绝对坐标
                left_pt = (shape.left or 0) * EMU_TO_PT
                top_pt = (shape.top or 0) * EMU_TO_PT
                width_pt = (shape.width or 0) * EMU_TO_PT
                height_pt = (shape.height or 0) * EMU_TO_PT

                # 有文字框的形状：提取文字内容
                if shape.has_text_frame:
                    paragraphs_data = self._extract_text_frame(shape.text_frame)
                    if paragraphs_data:
                        result.append({
                            "kind": "text",
                            "left": left_pt,
                            "top": top_pt,
                            "width": width_pt,
                            "height": height_pt,
                            "paragraphs": paragraphs_data,
                        })
                    else:
                        # TextFrame 存在但没有文字 → 可能是背景矩形
                        # （很多简历模板用带 TextFrame 的形状作为色块背景）
                        fill_color = self._get_shape_fill_color(shape)
                        if fill_color:
                            result.append({
                                "kind": "fill",
                                "left": left_pt,
                                "top": top_pt,
                                "width": width_pt,
                                "height": height_pt,
                                "color": fill_color,
                            })

                else:
                    # 纯图形形状（无文字框）：记录填充颜色
                    fill_color = self._get_shape_fill_color(shape)
                    if fill_color:
                        result.append({
                            "kind": "fill",
                            "left": left_pt,
                            "top": top_pt,
                            "width": width_pt,
                            "height": height_pt,
                            "color": fill_color,
                        })
                    else:
                        # 没有填充色时，再尝试提取线条信息（用于分割线装饰）
                        line_info = self._get_shape_line_info(shape)
                        if line_info:
                            result.append({
                                "kind": "line",
                                "left": left_pt,
                                "top": top_pt,
                                "width": width_pt,
                                "height": height_pt,
                                "color": line_info["color"],
                                "line_width_pt": line_info["line_width_pt"],
                                "orientation": line_info["orientation"],
                            })

            except Exception as e:
                # 跳过无法处理的形状，不中断整个解析
                print(f"[PPTX 解析][警告] 跳过形状 '{getattr(shape, 'name', '?')}': {e}")

    def _extract_text_frame(self, tf) -> List[Dict[str, Any]]:
        """
        从 TextFrame（文字框）提取段落和 Run 信息。

        返回值格式（每段落为一个 dict）：
            [
                {
                    "runs": [{"text": ..., "font": ..., "size_pt": ...,
                               "color": ..., "bold": ..., "italic": ...}],
                    "align": "left" | "center" | "right"
                }, ...
            ]

        字体继承链（从高到低优先级）：
            Run 级 → 段落级 → 形状默认 → 主题默认（暂用 12pt/#000000 兜底）
        """
        result = []

        for para in tf.paragraphs:
            runs_data = []
            # 段落级字体（作为 run 级的兜底）
            para_font_size = None
            para_font_color = None
            try:
                if para.font.size:
                    para_font_size = para.font.size * EMU_TO_PT
            except Exception:
                pass
            try:
                if para.font.color and para.font.color.type:
                    para_font_color = "#" + str(para.font.color.rgb)
            except Exception:
                pass

            for run in para.runs:
                text = run.text
                if not text:
                    continue

                # 字体名
                font_name = None
                try:
                    if run.font.name:
                        font_name = run.font.name
                except Exception:
                    pass

                # 字号（pt）：先 run 级，再段落级，最后默认 12pt
                size_pt: float = 12.0
                try:
                    if run.font.size:
                        size_pt = run.font.size * EMU_TO_PT
                    elif para_font_size:
                        size_pt = para_font_size
                except Exception:
                    pass

                # 颜色：先 run 级，再段落级，最后默认黑色
                color = "#000000"
                try:
                    if run.font.color and run.font.color.type:
                        color = "#" + str(run.font.color.rgb)
                    elif para_font_color:
                        color = para_font_color
                except Exception:
                    pass

                # 粗体和斜体（None 表示继承）
                bold = False
                try:
                    bold = bool(run.font.bold) or is_bold_font_name(font_name or "")
                except Exception:
                    pass

                italic = False
                try:
                    italic = bool(run.font.italic)
                except Exception:
                    pass

                # 字号吸附
                if self.config.docx.snap_font_sizes:
                    size_pt = snap_font_size(
                        size_pt,
                        self.config.standard_sizes,
                        self.config.size_snap_threshold,
                    )
                else:
                    size_pt = round(size_pt, 1)

                runs_data.append({
                    "text": text,
                    "font": normalize_font_name(font_name) if font_name else None,
                    "size_pt": size_pt,
                    "color": color,
                    "bold": bold,
                    "italic": italic,
                })

            if runs_data:
                # 段落对齐方式
                align = "left"
                try:
                    from pptx.enum.text import PP_ALIGN
                    al = para.alignment
                    if al == PP_ALIGN.CENTER:
                        align = "center"
                    elif al == PP_ALIGN.RIGHT:
                        align = "right"
                    elif al == PP_ALIGN.JUSTIFY:
                        align = "justify"
                except Exception:
                    pass

                result.append({"runs": runs_data, "align": align})

        return result

    def _get_shape_fill_color(self, shape) -> Optional[str]:
        """
        获取形状的填充颜色（十六进制字符串）。
        如果形状无填充或颜色无法读取，返回 None。

        PPTX 填充类型：
            MSO_FILL.SOLID → 纯色填充，可读取 fore_color.rgb
            MSO_FILL.PATTERN → 图案填充，暂不支持
            MSO_FILL.GRADIENT → 渐变，暂不支持
            None → 无填充
        """
        try:
            fill = shape.fill
            if fill and fill.fore_color and fill.fore_color.type:
                return "#" + str(fill.fore_color.rgb)
        except Exception:
            pass
        return None

    def _get_shape_line_info(self, shape) -> Optional[Dict[str, Any]]:
        """
        获取形状的描边线信息（颜色/线宽/方向）。

        为什么要提取线条：
            很多简历模板中的分割线没有填充色，只有 line（描边），
            如果只解析 fill 会遗漏这类视觉结构。
        """
        try:
            line = shape.line
            if not line:
                return None

            # 描边颜色：优先读取 line.color.rgb
            line_color = None
            if line.color and line.color.type:
                line_color = "#" + str(line.color.rgb)
            if not line_color:
                return None

            # 线宽（EMU → pt），没有就给一个保守默认值
            line_width_pt = 0.5
            if line.width:
                line_width_pt = max(float(line.width) * EMU_TO_PT, 0.25)

            # 粗略判断方向（用于后续生成 hline / vline）
            width_pt = (shape.width or 0) * EMU_TO_PT
            height_pt = (shape.height or 0) * EMU_TO_PT
            orientation = "hline" if width_pt >= height_pt else "vline"

            return {
                "color": line_color,
                "line_width_pt": line_width_pt,
                "orientation": orientation,
            }
        except Exception:
            return None

    # ================================================================
    # 版面检测
    # ================================================================

    def _find_sidebar(
        self,
        fill_shapes: List[Dict],
        slide_w_pt: float,
        slide_h_pt: float,
    ) -> Optional[Dict]:
        """
        在填充形状中查找"侧栏背景矩形"。

        侧栏的特征：
            - 高度超过幻灯片总高度的 50%（视觉上是一个高耸的竖向矩形）
            - 宽度不超过幻灯片总宽度的 50%（只占一侧）
            - 水平位置偏左（左侧侧栏比右侧更常见）
            - 有实心填充色

        返回值：
            None → 未检测到侧栏
            Dict → {'left', 'top', 'width', 'height', 'color', 'side': 'left'/'right'}
        """
        candidates = []

        for s in fill_shapes:
            h_ratio = s["height"] / slide_h_pt if slide_h_pt > 0 else 0
            w_ratio = s["width"] / slide_w_pt if slide_w_pt > 0 else 0

            if h_ratio >= self.SIDEBAR_MIN_HEIGHT_RATIO and w_ratio <= self.SIDEBAR_MAX_WIDTH_RATIO:
                # 判断是左侧还是右侧侧栏
                center_x = s["left"] + s["width"] / 2
                side = "left" if center_x < slide_w_pt / 2 else "right"
                candidates.append({**s, "side": side, "h_ratio": h_ratio})

        if not candidates:
            return None

        # 选择最高的候选（最可能是侧栏背景）
        return max(candidates, key=lambda c: c["h_ratio"])

    def _find_header_fills(
        self,
        fill_shapes: List[Dict],
        slide_w_pt: float,
        slide_h_pt: float,
    ) -> List[Dict]:
        """
        查找页眉横幅填充（全宽或接近全宽的水平色块，通常在顶部）。

        页眉横幅特征：
            - 宽度超过幻灯片宽度的 60%（接近全宽）
            - 高度小于幻灯片总高度的 40%（横向扁平）
            - 位置靠近页面顶部（y < 40% of page height）
        """
        result = []
        for s in fill_shapes:
            w_ratio = s["width"] / slide_w_pt if slide_w_pt > 0 else 0
            h_ratio = s["height"] / slide_h_pt if slide_h_pt > 0 else 0
            top_ratio = s["top"] / slide_h_pt if slide_h_pt > 0 else 0

            if w_ratio >= self.FULL_WIDTH_RATIO and h_ratio < 0.40 and top_ratio < 0.40:
                result.append(s)

        return result

    def _is_same_shape(self, a: Dict[str, Any], b: Dict[str, Any], tol: float = 2.0) -> bool:
        """
        判断两个形状是否可视为同一个矩形（用于从装饰列表中排除侧栏/页眉主背景）。

        使用容差比较是因为 PPTX 坐标常有浮点误差。
        """
        return (
            abs(a.get("left", 0) - b.get("left", 0)) <= tol
            and abs(a.get("top", 0) - b.get("top", 0)) <= tol
            and abs(a.get("width", 0) - b.get("width", 0)) <= tol
            and abs(a.get("height", 0) - b.get("height", 0)) <= tol
        )

    def _build_decorations(
        self,
        fill_shapes: List[Dict[str, Any]],
        line_shapes: List[Dict[str, Any]],
        sidebar_info: Optional[Dict[str, Any]],
        header_fills: List[Dict[str, Any]],
        slide_w_pt: float,
        slide_h_pt: float,
    ) -> List[Decoration]:
        """
        将 PPTX 形状转换为 IR 装饰元素（Decoration）。

        策略说明：
            1. 侧栏和页眉大色块已用于布局/底纹，不再重复作为 decoration
            2. 小色块（通常是图标底）保留为 rect decoration
            3. 细长线条保留为 hline / vline decoration
        """
        decorations: List[Decoration] = []

        def _is_layout_background(shape: Dict[str, Any]) -> bool:
            # 排除侧栏背景矩形
            if sidebar_info and self._is_same_shape(shape, sidebar_info):
                return True
            # 排除页眉横幅主背景
            for h in header_fills:
                if self._is_same_shape(shape, h):
                    return True
            return False

        # 1) 处理填充矩形
        for s in fill_shapes:
            if _is_layout_background(s):
                continue

            width_pt = float(s.get("width", 0))
            height_pt = float(s.get("height", 0))
            rect = [
                float(s.get("left", 0)),
                float(s.get("top", 0)),
                float(s.get("left", 0) + width_pt),
                float(s.get("top", 0) + height_pt),
            ]
            color = s.get("color")

            # 超大背景块通常是版式底图，避免转换成无意义装饰
            area_ratio = (width_pt * height_pt) / (slide_w_pt * slide_h_pt) if slide_w_pt * slide_h_pt else 0
            if area_ratio > 0.20:
                continue

            # 细长矩形当作线条
            if height_pt <= 2.0 and width_pt >= 8.0:
                decorations.append(Decoration(kind="hline", rect_pt=rect, color=color))
                continue
            if width_pt <= 2.0 and height_pt >= 8.0:
                decorations.append(Decoration(kind="vline", rect_pt=rect, color=color))
                continue

            # 小尺寸矩形（通常是图标背景/装饰块）保留
            if width_pt <= 40.0 and height_pt <= 40.0:
                decorations.append(Decoration(kind="rect", rect_pt=rect, fill=color))

        # 2) 处理线条形状
        for s in line_shapes:
            width_pt = float(s.get("width", 0))
            height_pt = float(s.get("height", 0))
            rect = [
                float(s.get("left", 0)),
                float(s.get("top", 0)),
                float(s.get("left", 0) + width_pt),
                float(s.get("top", 0) + height_pt),
            ]
            kind = s.get("orientation", "hline")
            color = s.get("color")
            if kind not in ("hline", "vline"):
                kind = "hline"
            decorations.append(Decoration(kind=kind, rect_pt=rect, color=color))

        return decorations

    def _find_column_separator(
        self,
        text_shapes: List[Dict],
        slide_w_pt: float,
        sidebar_info: Optional[Dict],
    ) -> Optional[float]:
        """
        检测双栏布局中的列分隔线 x 坐标（磅值）。

        检测策略：
            1. 如果已找到侧栏背景，用侧栏右边缘作为分隔线
            2. 否则，分析文字形状的 x 坐标分布，寻找最大间隙

        返回值：
            None → 单栏布局（没有明显列间隔）
            float → 列分隔线 x 坐标（pt），左列 x < 该值，右列 x >= 该值
        """
        # 策略1：利用已检测到的侧栏边缘
        if sidebar_info and sidebar_info["side"] == "left":
            sep = sidebar_info["left"] + sidebar_info["width"]
            # 验证：是否真的有文字形状在右侧
            right_shapes = [s for s in text_shapes if s["left"] >= sep - 5]
            left_shapes = [s for s in text_shapes if s["left"] < sep - 5]
            if right_shapes and left_shapes:
                return sep

        # 策略2：分析 x 坐标分布，寻找最大间隙
        if len(text_shapes) < 2:
            return None

        x_positions = sorted(set(round(s["left"], 1) for s in text_shapes))
        if len(x_positions) < 2:
            return None

        # 找相邻 x 值之间的最大间隙
        best_gap = 0.0
        best_sep = None
        for i in range(1, len(x_positions)):
            gap = x_positions[i] - x_positions[i - 1]
            if gap > best_gap and gap >= self.MIN_COLUMN_GAP_PT:
                # 检查两侧都有足够形状才算有效列分隔
                left_count = sum(1 for s in text_shapes if s["left"] < x_positions[i])
                right_count = sum(1 for s in text_shapes if s["left"] >= x_positions[i])
                if left_count >= 1 and right_count >= 1:
                    best_gap = gap
                    best_sep = (x_positions[i - 1] + x_positions[i]) / 2

        return best_sep  # None 表示单栏

    # ================================================================
    # IR 构建
    # ================================================================

    def _build_sections(
        self,
        text_shapes: List[Dict],
        sidebar_info: Optional[Dict],
        header_bottom_pt: float,
        slide_w_pt: float,
    ) -> List[Section]:
        """
        根据版面信息构建 IR Section 列表。

        版面分为两种情况：
            双栏（有侧栏）：
                Section 1（可选）：页眉区（全宽，有彩色背景）
                Section 2：主体区（两列：侧栏 + 主内容）

            单栏（无侧栏）：
                Section 1：全部内容（一列）
        """
        col_sep = self._find_column_separator(text_shapes, slide_w_pt, sidebar_info)

        if col_sep is None:
            # 单栏：所有形状按 top 排序放入一列
            all_sorted = sorted(text_shapes, key=lambda s: s["top"])
            blocks = self._shapes_to_blocks(all_sorted)
            column = Column(x_pt=0.0, width_pt=slide_w_pt, blocks=blocks)
            return [Section(id="page_1", columns=[column])]

        # 双栏：按列分隔线分组
        left_shapes = sorted(
            [s for s in text_shapes if s["left"] < col_sep],
            key=lambda s: s["top"],
        )
        right_shapes = sorted(
            [s for s in text_shapes if s["left"] >= col_sep],
            key=lambda s: s["top"],
        )

        # 左列宽度：优先用侧栏宽度，否则用分隔线位置
        left_width_pt = col_sep
        if sidebar_info and sidebar_info["side"] == "left":
            left_width_pt = sidebar_info["width"]
        right_width_pt = slide_w_pt - col_sep

        # 左列背景色（侧栏颜色）
        left_shading = None
        if sidebar_info and sidebar_info["side"] == "left":
            left_shading = Shading(fill=sidebar_info["color"])

        left_col = Column(
            x_pt=0.0,
            width_pt=left_width_pt,
            blocks=self._shapes_to_blocks(left_shapes),
            shading=left_shading,
        )
        right_col = Column(
            x_pt=col_sep,
            width_pt=right_width_pt,
            blocks=self._shapes_to_blocks(right_shapes),
        )

        return [Section(id="page_1", columns=[left_col, right_col])]

    def _shapes_to_blocks(self, shapes: List[Dict]) -> List[Block]:
        """
        将已排序的文字形状列表转换为 IR Block 列表。

        每个文字形状（TextFrame）可以包含多个段落，
        每个段落生成一个 IR Block（包含一个 Line）。
        形状之间添加少量间距。
        """
        blocks: List[Block] = []

        for shape in shapes:
            for para_data in shape["paragraphs"]:
                runs = self._para_data_to_runs(para_data)
                if not runs:
                    continue

                line = Line(runs=runs)
                block = Block(
                    type="paragraph",
                    lines=[line],
                    align=para_data.get("align", "left"),
                    space_after_pt=1.5,
                )
                blocks.append(block)

            # 形状结束后加一个小间距段落，模拟原始布局中的形状间空白
            if shape["paragraphs"] and blocks:
                blocks[-1] = Block(
                    type="paragraph",
                    lines=blocks[-1].lines,
                    align=blocks[-1].align,
                    shading=blocks[-1].shading,
                    space_after_pt=max(shape["height"] * 0.05, 3.0),  # 形状高度的 5% 或最少 3pt
                )

        return blocks

    def _para_data_to_runs(self, para_data: Dict) -> List[Run]:
        """将段落数据字典转换为 IR Run 对象列表"""
        runs = []
        for r in para_data.get("runs", []):
            style = RunStyle(
                font=r.get("font"),
                size_pt=r.get("size_pt"),
                color=r.get("color"),
                bold=r.get("bold", False),
                italic=r.get("italic", False),
            )
            runs.append(Run(text=r["text"], style=style))
        return runs


# ============================================================
# 自动注册
# ============================================================
register_parser([".pptx", ".ppt"], PPTXParser)
