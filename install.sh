#!/usr/bin/env bash
# 即开即用安装脚本：已满足依赖则零安装直接通过；可选 --venv 创建独立虚拟环境
set -euo pipefail
ROOT="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
PY="${PYTHON:-python3}"

if [[ "${1:-}" == "--venv" ]]; then
  VENV_DIR="${2:-$ROOT/.venv}"
  "$PY" -m venv "$VENV_DIR"
  PY="$VENV_DIR/bin/python"
  "$PY" -m pip install -U pip
  "$PY" -m pip install -r "$ROOT/requirements.txt"
  "$PY" -m pip install -e "$ROOT"
fi

# 仅在缺依赖时提示/安装（默认不静默改动全局环境）
if ! "$PY" -c "import lxml, PIL, pdfminer, matplotlib, numpy" 2>/dev/null; then
  echo "缺少 Python 依赖，正在安装 requirements.txt ..."
  "$PY" -m pip install -r "$ROOT/requirements.txt"
fi

echo "Python: $($PY -c 'import sys; print(sys.executable)')"
if command -v soffice >/dev/null 2>&1 || [[ -x /Applications/LibreOffice.app/Contents/MacOS/soffice ]]; then
  echo "LibreOffice: OK (无头 PDF 渲染可用)"
else
  echo "提示: 未找到 LibreOffice/soffice。公式闭环 PDF 实测需要安装 LibreOffice。"
fi
if command -v pdftoppm >/dev/null 2>&1; then
  echo "pdftoppm: OK (视觉抽查页渲染可用)"
else
  echo "提示: 未找到 pdftoppm (poppler)。视觉抽查渲染将自动跳过，其余功能不受影响。"
fi

cd "$ROOT"
"$PY" ./adk --version
"$PY" -m unittest tests.test_tables tests.test_text_style -q
echo "安装/自检完成。免安装直接使用: $ROOT/adk <命令> -h"
