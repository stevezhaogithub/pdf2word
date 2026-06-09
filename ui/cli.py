"""
命令行界面（CLI）

职责：
    提供一个简单的命令行入口，让用户可以从终端运行转换：
        python ui/cli.py input.pdf -o output.docx

    也是自动化测试和批量处理的入口点。

使用示例：
    # 基本用法：自动生成输出文件名
    python ui/cli.py template/赵晓虎简历.pdf

    # 指定输出路径
    python ui/cli.py template/赵晓虎简历.pdf -o output/my_resume.docx

    # 同时保存 IR JSON（用于调试和人工校对）
    python ui/cli.py template/赵晓虎简历.pdf --save-ir

    # 不吸附字号（保留原始浮点字号）
    python ui/cli.py template/赵晓虎简历.pdf --no-snap

两步式管道说明：
    本程序实现了"两步走"架构：
        第一步：解析 → 生成 IR JSON（可落盘可人工校对）
        第二步：IR JSON → 生成 Word 文档
    使用 --save-ir 参数可以在两步之间保存 IR JSON 文件，
    方便调试时查看提取结果是否正确。
"""
from __future__ import annotations

import argparse
import sys
import time
from pathlib import Path

# 导入解析器模块，触发自动注册
# 注意：必须在 get_parser() 调用之前导入，否则注册表里没有对应的解析器
import inputs.pdf_parser   # noqa: F401  ← 导入即注册 PDF 解析器
import inputs.pptx_parser  # noqa: F401  ← 导入即注册 PPTX 解析器
import inputs.image_parser  # noqa: F401  ← 导入即注册图片解析器（PNG/JPG等）

from inputs.base import get_parser, list_supported_formats
from generate.docx_builder import DocxBuilder
from core.config import get_config


def build_arg_parser() -> argparse.ArgumentParser:
    """
    创建命令行参数解析器。

    返回值：
        argparse.ArgumentParser 对象
    """
    parser = argparse.ArgumentParser(
        prog="pdf2word",
        description="简历模板格式转换器 —— 将 PDF/图片/PPTX 简历转换为可编辑 Word 文档",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
示例：
  python ui/cli.py template/赵晓虎简历.pdf
  python ui/cli.py template/赵晓虎简历.pdf -o output/resume.docx
  python ui/cli.py template/赵晓虎简历.pdf --save-ir
        """,
    )

    parser.add_argument(
        "input",
        help="输入文件路径（支持格式：" + ", ".join(list_supported_formats()) + "）",
    )

    parser.add_argument(
        "-o", "--output",
        default=None,
        help="输出 .docx 文件路径（默认：与输入文件同目录，后缀改为 .docx）",
    )

    parser.add_argument(
        "--save-ir",
        action="store_true",
        default=False,
        help="同时将中间表示（IR）保存为 JSON 文件，方便调试和人工校对（默认：不保存）",
    )

    parser.add_argument(
        "--no-snap",
        action="store_true",
        default=False,
        help="不对字号做吸附处理，保留 PDF 中的原始浮点字号（调试用）",
    )

    parser.add_argument(
        "--ir-path",
        default=None,
        help="IR JSON 文件的保存路径（仅在 --save-ir 时有效，默认：与输出文件同目录，后缀为 .ir.json）",
    )

    return parser


def resolve_output_path(input_path: str, output_arg: str | None) -> str:
    """
    推算输出文件路径。

    如果用户指定了 -o 参数，直接用指定的路径；
    否则自动生成：将输入文件名的后缀改为 .docx，放在 output/ 目录下。

    例如：
        输入: template/赵晓虎简历.pdf
        输出: output/赵晓虎简历.docx

    参数：
        input_path: 输入文件路径
        output_arg: -o 参数的值（可能为 None）

    返回值：
        输出文件路径字符串
    """
    if output_arg:
        return output_arg

    input_p = Path(input_path)
    # 把后缀换成 .docx，放到 output/ 目录下
    output_dir = Path("output")
    return str(output_dir / (input_p.stem + ".docx"))


def main() -> int:
    """
    CLI 主函数。

    返回值：
        0 表示成功，1 表示失败（遵循 Unix 退出码约定）
    """
    arg_parser = build_arg_parser()
    args = arg_parser.parse_args()

    input_path = args.input
    output_path = resolve_output_path(input_path, args.output)

    # 加载全局配置
    config = get_config()

    # 如果用户指定了 --no-snap，临时关闭字号吸附
    if args.no_snap:
        config.docx.snap_font_sizes = False
        print("[提示] 已关闭字号吸附，将保留原始浮点字号")

    print(f"[1/4] 检查输入文件：{input_path}")

    # 根据文件扩展名获取对应的解析器
    parser = get_parser(input_path)
    if parser is None:
        print(
            f"[错误] 不支持的文件格式：{Path(input_path).suffix}\n"
            f"       当前支持的格式：{', '.join(list_supported_formats())}"
        )
        return 1

    print(f"[2/4] 解析文件（解析器：{parser.__class__.__name__}）")
    t0 = time.time()

    try:
        ir_doc = parser.parse(input_path)
    except FileNotFoundError as e:
        print(f"[错误] 文件不存在：{e}")
        return 1
    except ValueError as e:
        print(f"[错误] 文件解析失败：{e}")
        return 1
    except Exception as e:
        print(f"[错误] 解析过程中发生意外错误：{e}")
        # 开发阶段打印完整堆栈，方便调试
        import traceback
        traceback.print_exc()
        return 1

    t1 = time.time()
    print(f"       ✓ 解析完成（耗时 {t1 - t0:.2f}s）")
    print(f"         - 页面数：{ir_doc.meta.page_count}")
    print(f"         - Section 数：{len(ir_doc.sections)}")

    # 如果用户指定了 --save-ir，保存 IR JSON 文件
    if args.save_ir:
        ir_path = args.ir_path
        if ir_path is None:
            # 默认放在与输出文件相同目录，后缀为 .ir.json
            ir_path = str(Path(output_path).with_suffix(".ir.json"))

        print(f"[2.5] 保存 IR JSON：{ir_path}")
        try:
            ir_doc.save_json(ir_path)
            print(f"       ✓ IR JSON 已保存，可用文本编辑器打开校对")
        except Exception as e:
            print(f"[警告] 保存 IR JSON 失败（不影响 docx 生成）：{e}")

    print(f"[3/4] 生成 Word 文档：{output_path}")
    t2 = time.time()

    try:
        builder = DocxBuilder(config=config)
        saved_path = builder.build(ir_doc, output_path)
    except Exception as e:
        print(f"[错误] 生成 Word 文档失败：{e}")
        import traceback
        traceback.print_exc()
        return 1

    t3 = time.time()
    print(f"       ✓ Word 文档已生成（耗时 {t3 - t2:.2f}s）")

    print(f"[4/4] 完成！")
    print(f"       输出文件：{saved_path}")
    print(f"       总耗时：{t3 - t0:.2f}s")
    print(f"       提示：用 Microsoft Word 或 LibreOffice 打开验证效果")

    return 0


if __name__ == "__main__":
    sys.exit(main())
