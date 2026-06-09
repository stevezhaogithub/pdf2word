"""
命令行界面（CLI）

职责：
    提供一个简单的命令行入口，让用户可以从终端运行转换：
        python ui/cli.py input.pdf -o output.docx
        python main.py template/ --batch       # 批量转换整个目录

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

    # 批量处理目录（转换 template/ 内所有支持格式的文件）
    python ui/cli.py template/ --batch

    # 批量处理 + 质量报告
    python ui/cli.py template/ --batch --report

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
from typing import List, Optional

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
  python ui/cli.py template/ --batch
  python ui/cli.py template/ --batch --report
        """,
    )

    parser.add_argument(
        "input",
        help="输入文件路径，或批量模式下的目录路径（支持格式：" + ", ".join(list_supported_formats()) + "）",
    )

    parser.add_argument(
        "-o", "--output",
        default=None,
        help="输出 .docx 文件路径（默认：output/ 目录下，后缀改为 .docx）；批量模式下为输出目录",
    )

    parser.add_argument(
        "--batch",
        action="store_true",
        default=False,
        help="批量模式：将 input 路径（目录）下所有支持格式的文件全部转换",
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

    parser.add_argument(
        "--report",
        action="store_true",
        default=False,
        help="输出转换质量报告（包含字体、颜色、区块统计，以及警告信息）",
    )

    return parser


def resolve_output_path(input_path: str, output_arg: Optional[str], output_dir: Optional[str] = None) -> str:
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
        output_dir: 批量模式下的输出目录（优先于 output_arg）

    返回值：
        输出文件路径字符串
    """
    if output_arg:
        return output_arg

    input_p = Path(input_path)
    # 把后缀换成 .docx，放到 output_dir 或默认 output/ 目录下
    base_dir = Path(output_dir) if output_dir else Path("output")
    return str(base_dir / (input_p.stem + ".docx"))


def collect_batch_inputs(input_path: str) -> List[str]:
    """
    收集批量模式下要转换的文件列表。

    支持三种输入：
        1. 目录路径：找出目录下所有支持格式的文件（不递归子目录）
        2. 已支持格式的单文件：等同于单文件模式
        3. 目录路径但非支持格式的文件：返回空列表并提示

    参数：
        input_path: 用户传入的路径（目录或文件）

    返回值：
        文件路径字符串列表，按文件名排序
    """
    p = Path(input_path)
    supported = list_supported_formats()  # 例如 ['.pdf', '.pptx', '.png', ...]

    if p.is_dir():
        # 找出目录下所有支持格式的文件，按名称排序，使输出顺序稳定
        files = sorted(
            f for f in p.iterdir()
            if f.is_file() and f.suffix.lower() in supported
        )
        return [str(f) for f in files]
    elif p.is_file():
        # 单文件也可以用 --batch 模式运行，兼容脚本调用
        return [str(p)]
    else:
        print(f"[错误] 路径不存在：{input_path}")
        return []


def print_quality_report(ir_doc, elapsed: float) -> None:
    """
    打印转换质量报告。

    报告包含：
        - 文档结构统计（Section/Block/Run 数量）
        - 发现的字体和颜色列表
        - 列布局信息
        - 耗时

    设计说明：
        质量报告帮助用户快速判断转换效果，
        若某些统计值为 0 或异常（如字体列表为空），说明解析可能有问题。

    参数：
        ir_doc: IRDocument 对象
        elapsed: 转换耗时（秒）
    """
    # 收集统计信息
    total_blocks = 0
    total_runs = 0
    fonts: set = set()
    colors: set = set()
    max_columns = 0

    for section in ir_doc.sections:
        col_count = len(section.columns)
        if col_count > max_columns:
            max_columns = col_count
        for col in section.columns:
            for block in col.blocks:
                total_blocks += 1
                for line in block.lines:
                    for run in line.runs:
                        total_runs += 1
                        if run.style:
                            if run.style.font:
                                fonts.add(run.style.font)
                            if run.style.color and run.style.color != "#000000":
                                colors.add(run.style.color)

    # 输出报告
    print()
    print("  ┌─────────────────── 转换质量报告 ───────────────────┐")
    print(f"  │ 来源类型  : {ir_doc.meta.source_type:<38}│")
    print(f"  │ 页面数量  : {ir_doc.meta.page_count:<38}│")
    print(f"  │ Section 数: {len(ir_doc.sections):<38}│")
    print(f"  │ 文本块数  : {total_blocks:<38}│")
    print(f"  │ Run 总数  : {total_runs:<38}│")
    print(f"  │ 最大列数  : {max_columns:<38}│")
    print(f"  │ 装饰元素  : {len(ir_doc.decorations):<38}│")
    # 字体列表：每行最多显示 35 字符
    font_str = ", ".join(sorted(fonts)) if fonts else "（未检测到）"
    print(f"  │ 字体      : {font_str[:38]:<38}│")
    if len(font_str) > 38:
        print(f"  │             {font_str[38:76]:<38}│")
    # 颜色列表
    color_str = " ".join(sorted(colors)) if colors else "（仅黑色）"
    print(f"  │ 非黑颜色  : {color_str[:38]:<38}│")
    print(f"  │ 耗时      : {elapsed:.2f}s{'':<35}│")
    print("  └────────────────────────────────────────────────────┘")
    print()


def convert_single(
    input_path: str,
    output_path: str,
    args,
    config,
    file_index: int = 1,
    file_total: int = 1,
) -> bool:
    """
    执行单个文件的转换，返回是否成功。

    将核心转换逻辑从 main() 中抽出，方便批量模式复用，
    也便于单独测试转换流程。

    参数：
        input_path: 输入文件路径
        output_path: 输出 .docx 文件路径
        args: 命令行参数对象（argparse.Namespace）
        config: AppConfig 全局配置对象
        file_index: 当前文件序号（用于批量模式的进度显示）
        file_total: 总文件数

    返回值：
        True 表示成功，False 表示失败
    """
    prefix = f"[{file_index}/{file_total}]" if file_total > 1 else ""

    print(f"{prefix} 正在转换：{Path(input_path).name}")
    print(f"  输入：{input_path}")
    print(f"  输出：{output_path}")

    # 获取对应的解析器（根据文件扩展名自动选择）
    parser = get_parser(input_path)
    if parser is None:
        from inputs.base import list_supported_formats
        print(
            f"  [错误] 不支持的格式：{Path(input_path).suffix}"
            f"（支持：{', '.join(list_supported_formats())}）"
        )
        return False

    t0 = time.time()

    # 第一步：解析 → IR
    try:
        ir_doc = parser.parse(input_path)
    except FileNotFoundError as e:
        print(f"  [错误] 文件不存在：{e}")
        return False
    except ValueError as e:
        print(f"  [错误] 解析失败：{e}")
        return False
    except Exception as e:
        print(f"  [错误] 解析意外出错：{e}")
        import traceback
        traceback.print_exc()
        return False

    # （可选）保存 IR JSON
    if args.save_ir:
        ir_path = args.ir_path
        if ir_path is None:
            ir_path = str(Path(output_path).with_suffix(".ir.json"))
        try:
            ir_doc.save_json(ir_path)
            print(f"  ✓ IR JSON 已保存：{ir_path}")
        except Exception as e:
            print(f"  [警告] 保存 IR JSON 失败（不影响 docx 生成）：{e}")

    # 第二步：IR → .docx
    try:
        builder = DocxBuilder(config=config)
        saved_path = builder.build(ir_doc, output_path)
    except Exception as e:
        print(f"  [错误] 生成 Word 文档失败：{e}")
        import traceback
        traceback.print_exc()
        return False

    elapsed = time.time() - t0
    print(f"  ✓ 完成（耗时 {elapsed:.2f}s）→ {saved_path}")

    # （可选）打印质量报告
    if args.report:
        print_quality_report(ir_doc, elapsed)

    return True


def main() -> int:
    """
    CLI 主函数。

    返回值：
        0 表示全部成功，1 表示有失败（遵循 Unix 退出码约定）
    """
    arg_parser = build_arg_parser()
    args = arg_parser.parse_args()

    # 加载全局配置（单例，后续所有操作共享同一配置）
    config = get_config()

    # 如果用户指定了 --no-snap，临时关闭字号吸附
    if args.no_snap:
        config.docx.snap_font_sizes = False
        print("[提示] 已关闭字号吸附，将保留原始浮点字号")

    # 判断批量模式还是单文件模式
    input_p = Path(args.input)
    is_batch = args.batch or input_p.is_dir()

    if is_batch:
        # ---- 批量模式 ----
        file_list = collect_batch_inputs(args.input)
        if not file_list:
            print(f"[警告] 在 '{args.input}' 中未找到支持格式的文件")
            return 1

        output_dir = args.output or "output"
        print(f"[批量模式] 找到 {len(file_list)} 个文件，输出目录：{output_dir}")
        print("-" * 60)

        success_count = 0
        fail_list: List[str] = []

        for i, fp in enumerate(file_list, 1):
            out_path = resolve_output_path(fp, None, output_dir)
            ok = convert_single(fp, out_path, args, config, i, len(file_list))
            if ok:
                success_count += 1
            else:
                fail_list.append(Path(fp).name)
            print()

        # 批量结束汇总
        print("=" * 60)
        print(f"批量转换完成：{success_count} 成功 / {len(file_list)} 总计")
        if fail_list:
            print(f"失败文件：{', '.join(fail_list)}")
        return 0 if not fail_list else 1

    else:
        # ---- 单文件模式 ----
        output_path = resolve_output_path(args.input, args.output)
        ok = convert_single(args.input, output_path, args, config)
        return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
