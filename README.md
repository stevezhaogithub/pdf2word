# 简历模板格式转换器（PDF/图片/PPTX → Word）

将 PDF、图片或 PPTX 格式的简历模板**高保真**转换为可编辑的 Microsoft Word（`.docx`）文件。

## 功能特性

- ✅ 数字 PDF：精确抽取字体、字号、颜色、背景色块、分割线
- ✅ 扫描 PDF：自动切换 OCR 分支（先渲染图片，再走 Vision OCR）
- ✅ PPTX：结构化抽取 + 双栏布局还原（无边框表格）
- ✅ 图片：Apple Vision OCR + 颜色采样 + 双栏检测
- ✅ 批量转换：目录级批处理（`--batch`）
- ✅ 质量报告：统计字体/颜色/区块/装饰元素（`--report`）
- ✅ GUI + CLI 双入口：`main.py` 无参数启动 GUI，有参数走 CLI
- ✅ 两步式管道：解析 → IR JSON（可人工校对）→ 生成 Word

## 快速开始

```bash
# 安装依赖
pip install -r requirements.txt

# 方式1：启动 GUI（推荐给非技术用户）
python main.py

# 方式2：CLI 单文件转换
PYTHONPATH=. python3 main.py template/赵晓虎简历.pdf

# 指定输出路径
PYTHONPATH=. python3 main.py template/赵晓虎简历.pdf -o output/result.docx

# 保存中间 IR JSON（调试/校对）
PYTHONPATH=. python3 main.py template/赵晓虎简历.pdf --save-ir

# 批量转换目录
PYTHONPATH=. python3 main.py template/ --batch

# 批量转换 + 质量报告
PYTHONPATH=. python3 main.py template/ --batch --report
```

## 测试

```bash
PYTHONPATH=. python3 -m pytest tests/ -v
```

当前回归集：**46 个测试**（解析器、生成器、端到端流程）。

## macOS 打包与分发

```bash
# 1) 构建 .app
chmod +x packaging/build_app.sh
./packaging/build_app.sh

# 2) 签名 + 公证（需要 Apple Developer 账号和证书）
export DEVELOPER_ID_APP="Developer ID Application: Your Name (TEAMID)"
export APPLE_ID="your-apple-id@example.com"
export TEAM_ID="YOURTEAMID"
export APP_SPECIFIC_PASSWORD="xxxx-xxxx-xxxx-xxxx"
chmod +x packaging/sign_notarize.sh
./packaging/sign_notarize.sh "dist/main.app"
```

> 打包配置文件：`packaging/py2app_setup.py`  
> 签名权限文件：`packaging/entitlements.plist`

## 项目结构

```
pdf2word/
├── analysis/                # 版面/颜色/字体分析
├── config/                  # 可配置参数（阈值、字体回退等）
├── core/                    # IR 模型与配置加载
├── generate/                # Word 生成（OpenXML + python-docx）
├── inputs/                  # PDF/PPTX/图片解析器 + OCR 适配
├── packaging/               # .app 构建、签名、公证脚本
├── tests/                   # 单元与集成回归测试
├── tools/                   # Swift OCR helper
├── ui/                      # GUI / CLI 入口
├── main.py                  # 根入口（GUI/CLI 自动分发）
└── requirements.txt
```

## 设计原则

1. **精准优先于速度**：数字 PDF 能直接提取就不做 OCR
2. **双栏用无边框表格**：比文本框更稳定，跨 Word 版本一致
3. **两步式管道**：先产出 IR，再生成文档，便于校对与回归
4. **全配置化**：阈值、映射、策略都放配置文件，不写死
5. **开闭原则**：新增输入格式只需实现解析器并注册
6. **全本地处理**：简历不上传云端，保护隐私
