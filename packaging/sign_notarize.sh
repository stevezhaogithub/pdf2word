#!/usr/bin/env bash
# ============================================================================
# macOS 应用签名 + 公证脚本
# ============================================================================
# 使用前准备（环境变量）：
#   export DEVELOPER_ID_APP="Developer ID Application: Your Name (TEAMID)"
#   export APPLE_ID="your-apple-id@example.com"
#   export TEAM_ID="YOURTEAMID"
#   export APP_SPECIFIC_PASSWORD="xxxx-xxxx-xxxx-xxxx"
#
# 使用方式：
#   chmod +x packaging/sign_notarize.sh
#   ./packaging/sign_notarize.sh "dist/简历模板格式转换器.app"
#
# 说明：
#   - 该脚本默认对 .app 进行签名、公证、staple
#   - 如需先打包，请先运行 ./packaging/build_app.sh
# ============================================================================

set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
PROJECT_ROOT="$(cd "$SCRIPT_DIR/.." && pwd)"
ENTITLEMENTS="$PROJECT_ROOT/packaging/entitlements.plist"

APP_PATH="${1:-}"
if [[ -z "$APP_PATH" ]]; then
  echo "用法：$0 <path-to-app>"
  exit 1
fi

if [[ ! -d "$APP_PATH" ]]; then
  echo "错误：未找到 .app 目录：$APP_PATH"
  exit 1
fi

: "${DEVELOPER_ID_APP:?请先设置 DEVELOPER_ID_APP}"
: "${APPLE_ID:?请先设置 APPLE_ID}"
: "${TEAM_ID:?请先设置 TEAM_ID}"
: "${APP_SPECIFIC_PASSWORD:?请先设置 APP_SPECIFIC_PASSWORD}"

echo "[1/4] 清理旧签名（如果存在）..."
codesign --remove-signature "$APP_PATH" 2>/dev/null || true

echo "[2/4] 重新签名 .app ..."
codesign --deep --force --verify --verbose \
  --sign "$DEVELOPER_ID_APP" \
  --options runtime \
  --entitlements "$ENTITLEMENTS" \
  "$APP_PATH"

echo "[3/4] 提交 Apple 公证..."
ZIP_PATH="${APP_PATH%.app}.zip"
ditto -c -k --sequesterRsrc --keepParent "$APP_PATH" "$ZIP_PATH"

xcrun notarytool submit "$ZIP_PATH" \
  --apple-id "$APPLE_ID" \
  --team-id "$TEAM_ID" \
  --password "$APP_SPECIFIC_PASSWORD" \
  --wait

echo "[4/4] Staple 公证票据..."
xcrun stapler staple "$APP_PATH"

echo "签名与公证完成：$APP_PATH"

