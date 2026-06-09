#!/usr/bin/env bash
# ============================================================================
# macOS .app 构建脚本（py2app）
# ============================================================================
# 功能：
#   1) 校验并准备 OCR helper（二进制不存在时自动编译）
#   2) 使用 py2app 构建可分发的 .app
#   3) 输出构建产物路径
#
# 使用：
#   chmod +x packaging/build_app.sh
#   ./packaging/build_app.sh
#
# 说明：
#   该脚本不执行签名和公证，签名/公证请用 packaging/sign_notarize.sh
# ============================================================================

set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
PROJECT_ROOT="$(cd "$SCRIPT_DIR/.." && pwd)"

cd "$PROJECT_ROOT"

echo "[1/4] 准备 OCR helper..."
# 复用现有 OCRAdapter 的编译逻辑，避免重复维护 swiftc 参数
PYTHONPATH=. python3 - <<'PY'
from inputs.ocr_adapter import get_ocr_adapter
ok = get_ocr_adapter().is_available()
if not ok:
    raise SystemExit("OCR helper 不可用：请先安装 Xcode Command Line Tools")
print("OCR helper 就绪")
PY

echo "[2/4] 安装/更新打包依赖（py2app）..."
python3 -m pip install --quiet --upgrade py2app

echo "[3/4] 清理旧构建目录..."
rm -rf build dist

echo "[4/4] 开始构建 .app ..."
python3 packaging/py2app_setup.py py2app

APP_PATH="$(find dist -maxdepth 1 -name '*.app' | head -n 1 || true)"
if [[ -z "$APP_PATH" ]]; then
  echo "构建失败：dist 目录未找到 .app 产物"
  exit 1
fi

echo "构建完成：$APP_PATH"

