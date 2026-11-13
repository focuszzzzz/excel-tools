@echo off
REM 设置 Java 17 环境变量
REM 请根据你的 Java 17 安装路径修改下面的路径

REM 查找 Java 17 安装路径
for /d %%i in ("C:\Program Files\Java\jdk-17*") do set JAVA_HOME=%%i
for /d %%i in ("C:\Program Files\Java\jdk17*") do set JAVA_HOME=%%i

REM 如果上面的路径找不到，请手动设置下面的路径
REM set JAVA_HOME=C:\Program Files\Java\jdk-17.0.17

if "%JAVA_HOME%"=="" (
    echo 错误: 未找到 Java 17 安装路径
    echo 请手动设置 JAVA_HOME 环境变量指向 Java 17 安装目录
    echo 例如: set JAVA_HOME=C:\Program Files\Java\jdk-17.0.17
    pause
    exit /b 1
)

echo 使用 Java: %JAVA_HOME%
set PATH=%JAVA_HOME%\bin;%PATH%

REM 执行 Maven 命令
call mvn %*

