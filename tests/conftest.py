"""
pytest 共享配置与固件（fixtures）

conftest.py 是 pytest 的特殊文件，它里面定义的 fixture 会被同目录和子目录的
所有测试文件自动发现，不需要手动导入。

这里集中定义：
    - 项目根路径、模板目录路径（避免各测试文件重复写路径）
    - 常用测试 fixture（解析器实例、配置对象等）
    - 跳过条件（例如没有样本文件时跳过依赖该文件的测试）
"""
from __future__ import annotations

from pathlib import Path
import sys
import pytest

# 把项目根目录加入 Python 路径，让测试文件能直接 import 项目模块
# 为什么需要这步：pytest 默认不会自动加根目录到 sys.path，
# 而我们的模块结构是 pdf2word/core/model.py，需要从根目录开始找
PROJECT_ROOT = Path(__file__).parent.parent  # tests/ 的父目录，即项目根
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

# ---- 项目路径常量（fixture 用这些，测试文件通过 fixture 取值）----

TEMPLATE_DIR = PROJECT_ROOT / "template"


def _template(filename: str) -> Path:
    """辅助函数：返回 template/ 目录下指定文件的 Path 对象"""
    return TEMPLATE_DIR / filename


# ---- 样本文件路径 fixture ----
# 每个 fixture 返回对应样本文件的路径字符串；
# 如果文件不存在（例如在 CI 没有样本文件的环境），自动跳过依赖该 fixture 的测试

@pytest.fixture
def pdf_zh1() -> str:
    """中文简历 PDF 样本 1：赵晓虎简历.pdf"""
    p = _template("赵晓虎简历.pdf")
    if not p.exists():
        pytest.skip(f"样本文件不存在：{p}")
    return str(p)


@pytest.fixture
def pdf_zh2() -> str:
    """中文简历 PDF 样本 2：赵晓虎-西电简历.pdf"""
    p = _template("赵晓虎-西电简历.pdf")
    if not p.exists():
        pytest.skip(f"样本文件不存在：{p}")
    return str(p)


@pytest.fixture
def pdf_zh3() -> str:
    """中文简历 PDF 样本 3：赵晓虎（中南）.pdf"""
    p = _template("赵晓虎（中南）.pdf")
    if not p.exists():
        pytest.skip(f"样本文件不存在：{p}")
    return str(p)


@pytest.fixture
def pptx_cv1() -> str:
    """双栏 PPTX 简历样本：Job-Winning-CV-11844.pptx"""
    p = _template("Job-Winning-CV-11844.pptx")
    if not p.exists():
        pytest.skip(f"样本文件不存在：{p}")
    return str(p)


@pytest.fixture
def pptx_cv2() -> str:
    """双栏 PPTX 简历样本 2：Professional-Curriculum-Vitae-13148.pptx"""
    p = _template("Professional-Curriculum-Vitae-13148.pptx")
    if not p.exists():
        pytest.skip(f"样本文件不存在：{p}")
    return str(p)


@pytest.fixture
def image_jpg() -> str:
    """JPG 图片简历样本：Senior-Software-Developer-CV-Sample.jpg"""
    p = _template("Senior-Software-Developer-CV-Sample.jpg")
    if not p.exists():
        pytest.skip(f"样本文件不存在：{p}")
    return str(p)


@pytest.fixture
def image_png_slate() -> str:
    """双栏 PNG 图片简历：module-lead-resume-example-slate.png"""
    p = _template("module-lead-resume-example-slate.png")
    if not p.exists():
        pytest.skip(f"样本文件不存在：{p}")
    return str(p)


@pytest.fixture
def output_dir(tmp_path) -> Path:
    """
    返回一个临时输出目录（pytest 的 tmp_path 在每个测试完成后自动清理）。
    使用 tmp_path 避免测试产生的 .docx 文件污染项目目录。
    """
    d = tmp_path / "output"
    d.mkdir()
    return d
