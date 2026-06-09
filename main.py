#!/usr/bin/env python3
"""
简历模板格式转换器 — 根目录启动入口

智能选择启动模式：
    - 无参数（或 --gui）：启动图形用户界面（GUI），适合普通用户双击运行
    - 有文件参数：直接进入命令行转换（CLI），适合批量处理和脚本调用

使用示例：
    python main.py                            → 打开图形界面
    python main.py --gui                      → 明确指定打开图形界面
    python main.py template/resume.pdf        → CLI 直接转换单个文件
    python main.py template/resume.pdf -o out.docx    → 指定输出路径
    python main.py template/ --batch          → 批量处理整个目录
    python main.py --help                     → 显示完整帮助

设计说明：
    把 GUI 和 CLI 统一在一个入口，用户不需要记忆 ui/app.py 和 ui/cli.py 的区别。
    符合"面向普通用户"的原则：双击 main.py 就启动界面，
    对于有命令行需求的用户，带上文件路径就进入 CLI 模式。

开闭原则：
    实际逻辑分别在 ui/app.py 和 ui/cli.py 中，main.py 只做分发，
    未来新增模式（例如 web 服务）只需在这里加一个分支。
"""
from __future__ import annotations

import sys
from pathlib import Path


def _should_launch_gui() -> bool:
    """
    判断是否应该启动 GUI 模式。

    启动 GUI 的条件（满足任意一条）：
        1. 没有任何命令行参数
        2. 唯一的参数是 --gui

    所有其他情况（有文件路径、有 --batch、--help 等）走 CLI 模式。
    """
    args = sys.argv[1:]  # sys.argv[0] 是脚本本身，从 [1:] 开始看用户传的参数

    # 情况1：无参数
    if not args:
        return True

    # 情况2：只有 --gui 参数
    if args == ["--gui"]:
        return True

    return False


def launch_gui() -> None:
    """
    启动图形用户界面（PySide6）。

    把 --gui 参数从 sys.argv 里去掉，避免 PySide6 解析到它。
    PySide6/Qt 应用会自己解析剩余 argv（例如 -platform、-style 等 Qt 参数）。
    """
    # 清理 --gui 参数，让 Qt 只看到应用名
    sys.argv = [sys.argv[0]]

    # 延迟导入 ui.app：只有真正启动 GUI 时才加载 PySide6，
    # 这样在纯 CLI 环境中没有安装 PySide6 时也不会报错
    try:
        from ui.app import main as gui_main
        gui_main()
    except ImportError as e:
        print(f"[错误] 无法启动图形界面，缺少依赖：{e}")
        print("       请运行：pip install PySide6>=6.5.0")
        print("       或使用命令行模式：python main.py <input_file>")
        sys.exit(1)


def launch_cli() -> None:
    """
    启动命令行界面（CLI）。

    直接把控制权交给 ui/cli.py 的 main() 函数，
    sys.argv 保持原样，argparse 会解析剩余参数。
    """
    from ui.cli import main as cli_main
    sys.exit(cli_main())


def main() -> None:
    """程序主入口：根据参数选择 GUI 或 CLI 模式"""
    if _should_launch_gui():
        launch_gui()
    else:
        launch_cli()


if __name__ == "__main__":
    main()
