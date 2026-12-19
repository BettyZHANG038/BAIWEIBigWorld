#!/bin/sh
# BAIWEIBigWorld 一条命令配置本机环境（macOS / Linux）
set -eu
cd "$(dirname "$0")"

for py in python3 python; do
  if command -v "$py" >/dev/null 2>&1 && "$py" -c 'import sys' >/dev/null 2>&1; then
    exec "$py" tools/setup.py "$@"
  fi
done

# macOS 装有 DeepSeek Harness 桌面版时，可用其内置 Python
if [ -x "$HOME/.dsh/dsh-runtimes/dsh-primary-runtime/dependencies/python/bin/python3" ]; then
  exec "$HOME/.dsh/dsh-runtimes/dsh-primary-runtime/dependencies/python/bin/python3" tools/setup.py "$@"
fi

echo "未找到可用的 Python 3。请先安装 Python 3.9+，再运行本脚本。" >&2
exit 1
