#!/bin/bash
# 本地隐私版标书 · Web 工作台启动器
# 用法： bash ~/.workbuddy/skills/local-privacy-bid/webui/start_webui.sh
PY="$(command -v python3 || command -v python)"
DIR="$(cd "$(dirname "$0")" && pwd)"
nohup "$PY" "$DIR/server.py" > "$DIR/webui.log" 2>&1 &
sleep 2
echo "已在本机后台启动： http://127.0.0.1:8777 （请在浏览器地址栏手动打开）"
echo "停止服务： 在终端运行  pkill -f 'webui/server.py'"
