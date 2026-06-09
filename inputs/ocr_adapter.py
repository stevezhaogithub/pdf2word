"""
OCR 适配器（OCRAdapter）

职责：
    管理 Swift Vision OCR 助手二进制文件，
    提供统一的 Python 接口供 ImageParser 调用。

为什么使用 Swift 子进程而非 PyObjC：
    - 当前环境未安装 PyObjC/Vision Python 绑定
    - Swift 可以直接调用 Apple Vision Framework
    - 编译一次后，后续调用速度快（无解释器启动开销）
    - Swift 更利于 macOS 应用打包/签名

OCR 结果坐标说明（Vision Framework 坐标系）：
    Vision 使用"归一化坐标"：
        - x, y, width, height 都在 [0, 1] 范围内
        - 原点在图片左下角（不是左上角！）
        - y 轴朝上（图片坐标系 y 轴朝下）
    Python 侧需要翻转 y 坐标：
        y_image_normalized = 1.0 - (norm_y + norm_h)
"""
from __future__ import annotations

import json
import os
import subprocess
import tempfile
from pathlib import Path
from typing import Any, Dict, List, Optional

# Swift OCR 助手的源文件和编译输出路径
# 相对于项目根目录（本文件的父目录）
_PROJECT_ROOT = Path(__file__).parent.parent
_SWIFT_SRC = _PROJECT_ROOT / "tools" / "ocr_helper.swift"
_SWIFT_BIN = _PROJECT_ROOT / "tools" / "ocr_helper"


class OCRAdapter:
    """
    封装 Swift Vision OCR 助手的调用。

    使用示例：
        adapter = OCRAdapter()
        results = adapter.recognize("image.png")
        for r in results:
            print(r['text'], r['norm_x'], r['norm_y'])

    OCR 结果格式（每个元素）：
        {
            "text": str,         # 识别到的文字
            "confidence": float, # 置信度 [0, 1]
            "norm_x": float,     # 归一化 x（左下角坐标系）
            "norm_y": float,     # 归一化 y（从底部算起）
            "norm_w": float,     # 归一化宽度
            "norm_h": float,     # 归一化高度
        }
    """

    def __init__(self):
        # OCR 是否可用（懒加载检查，首次调用时才编译）
        self._available: Optional[bool] = None

    def is_available(self) -> bool:
        """检查 OCR 功能是否可用（Swift 助手是否已编译）"""
        if self._available is None:
            self._available = self._ensure_binary()
        return self._available

    def recognize(self, image_path: str) -> List[Dict[str, Any]]:
        """
        对图片执行 OCR 文字识别。

        参数：
            image_path: 图片文件路径（PNG/JPG 等 macOS 支持的格式）

        返回值：
            OCR 结果列表，每个元素包含 text/confidence/norm_x/norm_y/norm_w/norm_h

        注意：
            如果 OCR 助手不可用，返回空列表（不抛出异常），
            调用方需要检查返回结果是否为空。
        """
        if not self.is_available():
            print("[OCR][警告] OCR 功能不可用，跳过文字识别")
            return []

        try:
            # 调用已编译的 Swift 助手
            result = subprocess.run(
                [str(_SWIFT_BIN), image_path],
                capture_output=True,
                text=True,
                timeout=60,  # 60秒超时（高分辨率图片可能稍慢）
            )

            if result.returncode != 0:
                print(f"[OCR][警告] OCR 助手返回错误：{result.stderr}")
                return []

            # 解析 JSON 输出
            data = json.loads(result.stdout)
            return data if isinstance(data, list) else []

        except subprocess.TimeoutExpired:
            print("[OCR][警告] OCR 超时（图片可能过大或分辨率过高）")
            return []
        except json.JSONDecodeError as e:
            print(f"[OCR][警告] OCR 输出 JSON 解析失败：{e}")
            return []
        except Exception as e:
            print(f"[OCR][警告] OCR 调用失败：{e}")
            return []

    def _ensure_binary(self) -> bool:
        """
        确保 Swift OCR 助手已编译。
        如果二进制文件不存在，尝试编译；编译失败则返回 False。

        编译命令：
            swiftc ocr_helper.swift -o ocr_helper -framework Foundation -framework Vision -framework AppKit
        """
        if _SWIFT_BIN.exists():
            return True  # 已编译，直接可用

        if not _SWIFT_SRC.exists():
            print(f"[OCR][警告] 找不到 Swift 源文件：{_SWIFT_SRC}")
            return False

        print("[OCR] 首次使用，正在编译 Swift OCR 助手（约需 10-30 秒）...")
        try:
            result = subprocess.run(
                [
                    "swiftc",
                    str(_SWIFT_SRC),
                    "-o", str(_SWIFT_BIN),
                    "-framework", "Foundation",
                    "-framework", "Vision",
                    "-framework", "AppKit",
                ],
                capture_output=True,
                text=True,
                timeout=120,  # 编译超时 120 秒
                cwd=str(_PROJECT_ROOT / "tools"),
            )

            if result.returncode == 0:
                print("[OCR] Swift OCR 助手编译成功！")
                return True
            else:
                print(f"[OCR][错误] 编译失败：{result.stderr}")
                return False

        except FileNotFoundError:
            print("[OCR][警告] 未找到 swiftc 命令，请确保已安装 Xcode 命令行工具")
            return False
        except subprocess.TimeoutExpired:
            print("[OCR][错误] 编译超时")
            return False


# 全局单例（避免重复编译检查）
_default_adapter: Optional[OCRAdapter] = None


def get_ocr_adapter() -> OCRAdapter:
    """获取全局 OCRAdapter 单例"""
    global _default_adapter
    if _default_adapter is None:
        _default_adapter = OCRAdapter()
    return _default_adapter
