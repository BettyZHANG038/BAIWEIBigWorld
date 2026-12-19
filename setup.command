#!/bin/sh
# macOS：在 Finder 里双击本文件即可配置环境
cd "$(dirname "$0")" || exit 1
./setup.sh "$@"
status=$?
echo
if [ "$status" -eq 0 ]; then
  echo "配置完成，可以关闭这个窗口。"
else
  echo "配置没有完全成功：请把上面的提示截图发给 AI 助手，让 AI 处理。"
fi
if [ -t 0 ]; then
  printf "按回车键关闭…"
  read -r _
fi
exit "$status"
