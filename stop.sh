#!/bin/bash
# 后端停止脚本

if [ -f app.pid ]; then
    PID=$(cat app.pid)
    if ps -p $PID > /dev/null; then
        kill $PID
        echo "应用已停止 (PID: $PID)"
    else
        echo "进程不存在 (PID: $PID)"
    fi
    rm app.pid
else
    echo "应用未运行（未找到app.pid文件）"
fi

