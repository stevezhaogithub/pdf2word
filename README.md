# 简历模板格式转换器 (PDF/图片/PPTX → Word)

将 PDF、图片或 PPTX 格式的简历模板**高保真**转换为可编辑的 Microsoft Word (.docx) 文件。

## 功能特性

- ✅ 数字 PDF → 精确还原字体、字号、颜色、背景色块
- ✅ PPTX → 结构化抽取，还原双栏布局（Phase 2）
- ✅ 图片/扫描 PDF → Apple Vision OCR + 颜色采样（Phase 2）
- ✅ 双栏布局用无边框表格模拟（稳定，跨 Word 版本一致）
- ✅ 两步式转换：先生成中间 JSON（可人工校对），再生成 Word

## 快速开始

```bash
# 安装依赖
pip install -r requirements.txt

# 转换单个 PDF
python -m ui.cli template/赵晓虎简历.pdf

# 指定输出路径
python -m ui.cli template/赵晓虎简历.pdf -o output/result.docx

# 同时保存中间 IR JSON（方便调试）
python -m ui.cli template/赵晓虎简历.pdf --save-ir
```

## 项目结构

```
pdf2word/
├── config/                  # 配置文件（可调参数，不需要改代码）
│   ├── default.yaml         # 字号表、颜色阈值、版面参数等
│   └── font_fallback.yaml   # 字体回退映射表
├── core/                    # 核心模块
│   ├── config.py            # 配置加载
│   └── model.py             # 中间表示（IR）数据结构
├── inputs/                  # 输入解析器（可插拔，OCP 扩展点）
│   ├── base.py              # 解析器接口 + 注册表
│   └── pdf_parser.py        # 数字 PDF 解析器
├── analysis/                # 分析工具
│   ├── layout.py            # 版面分析（列检测、区块聚类）
│   ├── color.py             # 颜色处理
│   └── font.py              # 字体归一化
├── generate/                # Word 生成
│   ├── docx_builder.py      # Word 文档构建（OpenXML-first）
│   └── style_map.py         # IR 样式 → docx 样式映射
├── ui/
│   └── cli.py               # 命令行入口
├── template/                # 测试样例
└── output/                  # 转换结果
```

## 设计原则

1. **精准优先于速度**：数字 PDF 使用 PyMuPDF 精确提取，不走 OCR
2. **两步式管道**：解析 → IR JSON（可校对）→ 生成 Word
3. **双栏用无边框表格**：比文本框更稳定，跨 Word 版本一致
4. **全配置化**：字号表、字体映射、颜色阈值全部在配置文件，不写死
5. **开闭原则**：新增输入格式只需实现接口并注册，不改已有代码
6. **全本地处理**：简历含个人信息，不上传任何云端 API
