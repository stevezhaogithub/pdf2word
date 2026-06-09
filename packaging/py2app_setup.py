"""
py2app 打包配置脚本

用途：
    将当前项目打包为 macOS 可双击运行的 .app 应用，面向非技术用户分发。

使用方式（在项目根目录执行）：
    python3 packaging/py2app_setup.py py2app

说明：
    - 入口脚本使用 main.py（无参数默认启动 GUI）
    - 保留 config/ 与 tools/ 资源，确保 OCR helper 与配置文件可用
    - 该脚本只负责构建，不负责签名和公证（见 sign_notarize.sh）
"""
from __future__ import annotations

from pathlib import Path
from setuptools import setup

PROJECT_ROOT = Path(__file__).resolve().parent.parent

APP = [str(PROJECT_ROOT / "main.py")]

# 打包时复制到 App bundle 内的资源文件
DATA_FILES = [
    ("config", [
        str(PROJECT_ROOT / "config" / "default.yaml"),
        str(PROJECT_ROOT / "config" / "font_fallback.yaml"),
    ]),
    ("tools", [
        str(PROJECT_ROOT / "tools" / "ocr_helper"),
        str(PROJECT_ROOT / "tools" / "ocr_helper.swift"),
    ]),
]

OPTIONS = {
    # GUI 应用不需要 argv 仿真，避免 Finder 打开文件时注入不必要参数
    "argv_emulation": False,
    # 保持解释性依赖，提升稳定性（体积略增）
    "strip": False,
    # 明确声明关键依赖，降低 py2app 漏打包风险
    "packages": [
        "PySide6",
        "fitz",
        "pptx",
        "PIL",
        "yaml",
        "lxml",
    ],
    "includes": [
        "ui.app",
        "ui.cli",
        "inputs.pdf_parser",
        "inputs.pptx_parser",
        "inputs.image_parser",
        "inputs.ocr_adapter",
        "generate.docx_builder",
        "generate.style_map",
        "analysis.layout",
        "analysis.color",
        "analysis.font",
        "core.config",
        "core.model",
    ],
    "resources": [
        str(PROJECT_ROOT / "config"),
        str(PROJECT_ROOT / "tools"),
    ],
    "plist": {
        "CFBundleName": "ResumeTemplateConverter",
        "CFBundleDisplayName": "简历模板格式转换器",
        "CFBundleIdentifier": "com.watersteve.resume-template-converter",
        "CFBundleVersion": "0.3.0",
        "CFBundleShortVersionString": "0.3.0",
        "NSHighResolutionCapable": True,
    },
}

setup(
    app=APP,
    data_files=DATA_FILES,
    options={"py2app": OPTIONS},
    setup_requires=["py2app"],
)

