"""
PySide6 图形界面（GUI）

功能：
    - 拖拽或选择输入文件（PDF / PPTX / PNG / JPG）
    - 一键转换为 Word .docx
    - 实时进度显示（控制台日志重定向到界面）
    - 可选：保存 IR JSON（调试用）
    - 支持打开输出文件夹

界面设计原则（面向非技术用户）：
    1. 一屏一操作：打开文件 → 点击转换 → 查看结果
    2. 状态反馈清晰：进度条 + 日志文本框 + 完成/失败提示
    3. 宽松的错误处理：失败时显示中文友好提示

技术说明：
    - 转换过程在独立的 WorkerThread 中运行（不阻塞 UI 线程）
    - 通过 Qt 信号/槽机制将日志输出和进度传回主线程
    - 拖拽使用 QDropEvent 实现，支持 file:// URI

使用方法：
    python3 ui/app.py
    或者：
    PYTHONPATH=. python3 ui/app.py
"""
from __future__ import annotations

import os
import sys
import subprocess
from pathlib import Path

# 将项目根目录加入 Python 模块搜索路径
# 这样可以直接 import inputs/core/generate 等包
sys.path.insert(0, str(Path(__file__).parent.parent))

import inputs.pdf_parser   # noqa: F401  注册 PDF 解析器
import inputs.pptx_parser  # noqa: F401  注册 PPTX 解析器
import inputs.image_parser  # noqa: F401  注册图片解析器

from PySide6.QtCore import (
    Qt, QThread, Signal, QObject, QMimeData,
)
from PySide6.QtGui import (
    QDragEnterEvent, QDropEvent, QIcon, QPalette, QColor,
)
from PySide6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QPushButton, QLabel, QTextEdit, QProgressBar, QFileDialog,
    QCheckBox, QFrame, QSizePolicy, QMessageBox,
)

from inputs.base import get_parser, list_supported_formats
from generate.docx_builder import DocxBuilder
from core.config import get_config


# ============================================================
# 后台转换线程（避免 UI 卡顿）
# ============================================================

class ConvertWorker(QObject):
    """
    在独立线程中执行文件转换。

    为什么需要独立线程：
        转换（尤其是图片 OCR）可能需要几秒甚至十几秒，
        如果在主线程（UI 线程）中执行，界面会"卡住"无响应。
        Qt 的线程模型要求：耗时操作 → Worker 线程；UI 更新 → 主线程。
        通过 Signal 信号将结果传回主线程。

    信号说明：
        log_message(str)   → 发送日志文字，主线程显示到文本框
        progress(int)      → 发送进度 0~100，主线程更新进度条
        finished(bool, str) → 转换完成，(成功与否, 输出文件路径/错误信息)
    """
    log_message = Signal(str)
    progress = Signal(int)
    finished = Signal(bool, str)

    def __init__(self, input_path: str, output_path: str, save_ir: bool):
        super().__init__()
        self.input_path = input_path
        self.output_path = output_path
        self.save_ir = save_ir

    def run(self) -> None:
        """执行转换的主逻辑"""
        try:
            self.log_message.emit(f"[1/4] 检查文件：{Path(self.input_path).name}")
            self.progress.emit(5)

            parser = get_parser(self.input_path)
            if parser is None:
                ext = Path(self.input_path).suffix
                self.finished.emit(False, f"不支持的文件格式：{ext}")
                return

            self.log_message.emit(f"[2/4] 解析中（{parser.__class__.__name__}）...")
            self.progress.emit(20)

            # 执行解析，捕获 print 输出作为日志
            import io
            import contextlib

            # 重定向 stdout 到信号
            class LogRedirector:
                def __init__(self, signal):
                    self._signal = signal
                    self._buf = ""
                def write(self, s):
                    s = s.strip()
                    if s:
                        self._signal.emit(s)
                def flush(self):
                    pass

            redirector = LogRedirector(self.log_message)

            old_stdout = sys.stdout
            sys.stdout = redirector
            try:
                ir_doc = parser.parse(self.input_path)
            finally:
                sys.stdout = old_stdout

            self.progress.emit(60)

            # 保存 IR JSON（可选）
            if self.save_ir:
                ir_path = str(Path(self.output_path).with_suffix(".ir.json"))
                ir_doc.save_json(ir_path)
                self.log_message.emit(f"[2.5] IR JSON 已保存：{Path(ir_path).name}")

            self.log_message.emit("[3/4] 生成 Word 文档...")
            self.progress.emit(75)

            config = get_config()
            builder = DocxBuilder(config=config)
            saved_path = builder.build(ir_doc, self.output_path)

            self.progress.emit(100)
            self.log_message.emit(f"[4/4] ✅ 完成！输出：{saved_path}")
            self.finished.emit(True, saved_path)

        except FileNotFoundError as e:
            self.finished.emit(False, f"文件不存在：{e}")
        except Exception as e:
            import traceback
            tb = traceback.format_exc()
            self.log_message.emit(f"[错误] {tb}")
            self.finished.emit(False, str(e))


# ============================================================
# 文件拖放区域组件
# ============================================================

class DropZone(QFrame):
    """
    支持拖放的文件选择区域。

    用户可以：
        1. 拖拽文件到这个区域
        2. 点击"选择文件"按钮通过对话框选择

    当文件被选中后，发出 file_selected 信号。
    """
    file_selected = Signal(str)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setAcceptDrops(True)
        self.setMinimumHeight(120)
        self._setup_ui()

    def _setup_ui(self) -> None:
        """创建拖放区域的内部控件"""
        self.setFrameShape(QFrame.Shape.StyledPanel)
        self.setStyleSheet("""
            DropZone {
                border: 2px dashed #aaaaaa;
                border-radius: 8px;
                background: #f8f9fa;
            }
            DropZone:hover {
                border-color: #0071e3;
                background: #e8f4fd;
            }
        """)

        layout = QVBoxLayout(self)
        layout.setAlignment(Qt.AlignmentFlag.AlignCenter)

        # 图标提示（用 emoji 代替真实图标，无需额外资源文件）
        icon_label = QLabel("📄", self)
        icon_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        icon_label.setStyleSheet("font-size: 32px; border: none;")

        self.hint_label = QLabel(
            "拖拽文件到这里\n或点击下方按钮选择文件",
            self
        )
        self.hint_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.hint_label.setStyleSheet("color: #666; font-size: 13px; border: none;")

        # 支持格式提示
        formats = " / ".join(sorted(_SUPPORTED_EXTS))
        fmt_label = QLabel(f"支持格式：{formats}", self)
        fmt_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        fmt_label.setStyleSheet("color: #999; font-size: 11px; border: none;")

        # 选择文件按钮
        self.select_btn = QPushButton("选择文件...", self)
        self.select_btn.setFixedWidth(120)
        self.select_btn.clicked.connect(self._open_file_dialog)

        layout.addWidget(icon_label)
        layout.addWidget(self.hint_label)
        layout.addWidget(fmt_label)
        layout.addSpacing(8)
        layout.addWidget(self.select_btn, alignment=Qt.AlignmentFlag.AlignCenter)

    def dragEnterEvent(self, event: QDragEnterEvent) -> None:
        """拖拽进入区域时：检查是否为文件，是则接受"""
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
            self.setStyleSheet(self.styleSheet().replace("#f8f9fa", "#d4edff"))
        else:
            event.ignore()

    def dragLeaveEvent(self, event) -> None:
        """拖拽离开区域时：恢复样式"""
        self.setStyleSheet(self.styleSheet().replace("#d4edff", "#f8f9fa"))

    def dropEvent(self, event: QDropEvent) -> None:
        """文件放下时：获取第一个文件的路径并发出信号"""
        self.setStyleSheet(self.styleSheet().replace("#d4edff", "#f8f9fa"))
        urls = event.mimeData().urls()
        if urls:
            file_path = urls[0].toLocalFile()
            if file_path:
                self._handle_file(file_path)

    def _open_file_dialog(self) -> None:
        """通过文件对话框选择文件"""
        supported = "支持的格式 (*.pdf *.pptx *.ppt *.png *.jpg *.jpeg *.bmp *.tiff *.webp)"
        path, _ = QFileDialog.getOpenFileName(
            self, "选择简历文件", "", supported
        )
        if path:
            self._handle_file(path)

    def _handle_file(self, path: str) -> None:
        """处理选中的文件"""
        ext = Path(path).suffix.lower()
        if ext not in _SUPPORTED_EXTS:
            # 不支持的格式，更新提示但不发信号
            self.hint_label.setText(f"⚠️ 不支持 {ext} 格式\n请选择 PDF/PPTX/图片")
            return

        # 更新提示文字
        name = Path(path).name
        self.hint_label.setText(f"✅ 已选择：\n{name}")
        self.hint_label.setStyleSheet("color: #0071e3; font-size: 13px; border: none;")
        self.file_selected.emit(path)


# ============================================================
# 主窗口
# ============================================================

# 所有支持的格式集合（用于判断是否可以转换）
_SUPPORTED_EXTS = set(list_supported_formats())


class MainWindow(QMainWindow):
    """
    应用主窗口。

    界面布局：
        ┌─────────────────────────────────┐
        │  标题栏                          │
        ├─────────────────────────────────┤
        │  [拖拽/选择文件区域]              │
        ├─────────────────────────────────┤
        │  输出目录：[路径] [选择...]        │
        │  □ 同时保存 IR JSON（调试用）      │
        ├─────────────────────────────────┤
        │  [开始转换]                       │
        ├─────────────────────────────────┤
        │  进度条                          │
        │  [日志文本框]                     │
        └─────────────────────────────────┘
    """

    def __init__(self):
        super().__init__()
        self.setWindowTitle("简历格式转换器 — PDF/PPTX/图片 → Word")
        self.setMinimumWidth(600)
        self.setMinimumHeight(500)
        self.resize(680, 620)

        self._input_path: str = ""
        self._worker_thread: QThread | None = None

        self._setup_ui()
        self._connect_signals()

    def _setup_ui(self) -> None:
        """创建所有界面组件"""
        central = QWidget()
        self.setCentralWidget(central)
        main_layout = QVBoxLayout(central)
        main_layout.setSpacing(12)
        main_layout.setContentsMargins(20, 20, 20, 20)

        # ---- 标题 ----
        title = QLabel("简历模板格式转换器")
        title.setStyleSheet("font-size: 20px; font-weight: bold; color: #333;")
        main_layout.addWidget(title)

        subtitle = QLabel("将 PDF / PPTX / 图片格式的简历模板转换为可编辑的 Word 文档")
        subtitle.setStyleSheet("font-size: 12px; color: #888;")
        main_layout.addWidget(subtitle)

        # ---- 分割线 ----
        line = QFrame()
        line.setFrameShape(QFrame.Shape.HLine)
        line.setStyleSheet("color: #ddd;")
        main_layout.addWidget(line)

        # ---- 文件拖放区 ----
        self.drop_zone = DropZone()
        main_layout.addWidget(self.drop_zone)

        # ---- 输出目录 ----
        out_layout = QHBoxLayout()
        out_label = QLabel("输出目录：")
        out_label.setFixedWidth(70)
        self.out_dir_label = QLabel(str(Path.cwd() / "output"))
        self.out_dir_label.setStyleSheet(
            "background: #f0f0f0; padding: 4px 8px; border-radius: 4px; font-size: 12px;"
        )
        self.out_dir_label.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Fixed)
        self.choose_out_btn = QPushButton("更改...")
        self.choose_out_btn.setFixedWidth(70)
        out_layout.addWidget(out_label)
        out_layout.addWidget(self.out_dir_label)
        out_layout.addWidget(self.choose_out_btn)
        main_layout.addLayout(out_layout)

        # ---- 选项 ----
        self.save_ir_check = QCheckBox("同时保存中间表示 JSON（调试用）")
        self.save_ir_check.setStyleSheet("color: #666; font-size: 12px;")
        main_layout.addWidget(self.save_ir_check)

        # ---- 转换按钮 ----
        self.convert_btn = QPushButton("▶  开始转换")
        self.convert_btn.setMinimumHeight(40)
        self.convert_btn.setEnabled(False)
        self.convert_btn.setStyleSheet("""
            QPushButton {
                background: #0071e3;
                color: white;
                border: none;
                border-radius: 8px;
                font-size: 15px;
                font-weight: bold;
            }
            QPushButton:hover { background: #005bbf; }
            QPushButton:disabled { background: #aaa; }
        """)
        main_layout.addWidget(self.convert_btn)

        # ---- 进度条 ----
        self.progress_bar = QProgressBar()
        self.progress_bar.setValue(0)
        self.progress_bar.setTextVisible(True)
        self.progress_bar.setStyleSheet("""
            QProgressBar {
                border: 1px solid #ddd;
                border-radius: 4px;
                text-align: center;
                height: 18px;
            }
            QProgressBar::chunk { background: #0071e3; border-radius: 3px; }
        """)
        main_layout.addWidget(self.progress_bar)

        # ---- 日志文本框 ----
        self.log_box = QTextEdit()
        self.log_box.setReadOnly(True)
        self.log_box.setMinimumHeight(120)
        self.log_box.setStyleSheet(
            "background: #1e1e1e; color: #d4d4d4; font-family: monospace; font-size: 12px;"
        )
        self.log_box.setPlaceholderText("转换日志将显示在这里...")
        main_layout.addWidget(self.log_box)

        # ---- 底部按钮行 ----
        bottom_layout = QHBoxLayout()
        self.open_folder_btn = QPushButton("📂 打开输出文件夹")
        self.open_folder_btn.setEnabled(False)
        self.clear_log_btn = QPushButton("清除日志")
        self.clear_log_btn.setFixedWidth(80)
        bottom_layout.addWidget(self.open_folder_btn)
        bottom_layout.addStretch()
        bottom_layout.addWidget(self.clear_log_btn)
        main_layout.addLayout(bottom_layout)

    def _connect_signals(self) -> None:
        """连接所有信号和槽（Qt 的事件处理机制）"""
        self.drop_zone.file_selected.connect(self._on_file_selected)
        self.convert_btn.clicked.connect(self._start_conversion)
        self.choose_out_btn.clicked.connect(self._choose_output_dir)
        self.open_folder_btn.clicked.connect(self._open_output_folder)
        self.clear_log_btn.clicked.connect(self.log_box.clear)

    # ================================================================
    # 事件处理
    # ================================================================

    def _on_file_selected(self, path: str) -> None:
        """文件选中后的处理：记录路径，启用转换按钮"""
        self._input_path = path
        self.convert_btn.setEnabled(True)
        self._log(f"已选择文件：{path}")

    def _choose_output_dir(self) -> None:
        """选择输出目录"""
        path = QFileDialog.getExistingDirectory(self, "选择输出目录", self.out_dir_label.text())
        if path:
            self.out_dir_label.setText(path)

    def _start_conversion(self) -> None:
        """开始转换：在后台线程中执行，更新 UI 状态"""
        if not self._input_path:
            return

        # 计算输出文件路径
        out_dir = Path(self.out_dir_label.text())
        out_dir.mkdir(parents=True, exist_ok=True)
        out_name = Path(self._input_path).stem + ".docx"
        output_path = str(out_dir / out_name)

        # 重置 UI 状态
        self.progress_bar.setValue(0)
        self.convert_btn.setEnabled(False)
        self.open_folder_btn.setEnabled(False)
        self._log(f"\n{'='*40}")
        self._log(f"开始转换：{Path(self._input_path).name}")

        # 创建并启动 Worker 线程
        # QThread 是 Qt 的线程类，Worker 在其中运行
        self._worker_thread = QThread()
        self._worker = ConvertWorker(
            input_path=self._input_path,
            output_path=output_path,
            save_ir=self.save_ir_check.isChecked(),
        )
        self._worker.moveToThread(self._worker_thread)

        # 连接信号：Worker → UI
        self._worker_thread.started.connect(self._worker.run)
        self._worker.log_message.connect(self._log)
        self._worker.progress.connect(self.progress_bar.setValue)
        self._worker.finished.connect(self._on_conversion_finished)
        self._worker.finished.connect(self._worker_thread.quit)
        self._worker_thread.finished.connect(self._worker_thread.deleteLater)

        self._worker_thread.start()

    def _on_conversion_finished(self, success: bool, message: str) -> None:
        """转换完成后的 UI 更新"""
        self.convert_btn.setEnabled(True)

        if success:
            self.open_folder_btn.setEnabled(True)
            self._last_output_path = message
            # 弹出成功提示
            QMessageBox.information(
                self,
                "转换完成",
                f"✅ Word 文档已生成：\n\n{message}\n\n点击\"打开输出文件夹\"查看文件",
            )
        else:
            self.progress_bar.setValue(0)
            QMessageBox.critical(
                self,
                "转换失败",
                f"❌ 转换失败：\n\n{message}",
            )

    def _open_output_folder(self) -> None:
        """在 Finder 中打开输出文件夹"""
        out_dir = self.out_dir_label.text()
        # macOS 用 open 命令打开 Finder
        subprocess.run(["open", out_dir], check=False)

    def _log(self, message: str) -> None:
        """向日志文本框追加一行消息"""
        self.log_box.append(message)
        # 自动滚动到最新日志
        self.log_box.verticalScrollBar().setValue(
            self.log_box.verticalScrollBar().maximum()
        )


# ============================================================
# 程序入口
# ============================================================

def run_app() -> int:
    """
    启动 PySide6 GUI 应用。

    返回值：退出码（0=正常，非0=错误）
    """
    app = QApplication(sys.argv)
    app.setApplicationName("简历格式转换器")
    app.setApplicationDisplayName("简历模板格式转换器")

    # macOS 样式提示（不影响其他平台）
    app.setStyle("macOS")

    window = MainWindow()
    window.show()

    return app.exec()


if __name__ == "__main__":
    sys.exit(run_app())
