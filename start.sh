#!/bin/bash
# 后端启动脚本

# 设置Java环境（根据实际路径修改）
export JAVA_HOME=/usr/lib/jvm/java-17-openjdk
export PATH=$JAVA_HOME/bin:$PATH

# 创建日志目录
mkdir -p logs

# 启动应用
cd "$(dirname "$0")"
nohup java -Xms512m -Xmx2048m -XX:+UseG1GC -jar -Dspring.profiles.active=prod target/excel-tools-1.0.0.jar > logs/app.log 2>&1 &

echo $! > app.pid
echo "应用已启动，PID: $(cat app.pid)"
echo "日志文件: logs/app.log"

