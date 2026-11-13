@echo off
chcp 65001 >nul
echo ========================================
echo 开始构建部署包...
echo ========================================

REM 检查Java版本
echo.
echo 检查Java版本...
java -version >nul 2>&1
if %errorlevel% neq 0 (
    echo ✗ Java 未安装或不在PATH中
    exit /b 1
)
echo ✓ Java 已安装

REM 检查Maven
echo.
echo 检查Maven...
mvn -version >nul 2>&1
if %errorlevel% neq 0 (
    echo ✗ Maven 未安装或不在PATH中
    exit /b 1
)
echo ✓ Maven 已安装

REM 检查Node.js
echo.
echo 检查Node.js...
node -version >nul 2>&1
if %errorlevel% neq 0 (
    echo ✗ Node.js 未安装或不在PATH中
    exit /b 1
)
echo ✓ Node.js 已安装

REM 强制设置Java 17
echo.
echo 检查并设置Java 17...
setlocal enabledelayedexpansion

REM 从java命令路径推断JAVA_HOME
where java >nul 2>&1
if %errorlevel% equ 0 (
    for /f "tokens=*" %%i in ('where java') do (
        set JAVA_CMD=%%i
        goto :found_java
    )
)
:found_java
if defined JAVA_CMD (
    REM 验证是否为Java 17
    java -version 2>&1 | findstr /C:"17" >nul
    if !errorlevel! equ 0 (
        REM 从java.exe路径推断JAVA_HOME
        for %%p in ("!JAVA_CMD!") do (
            set "JAVA_DIR=%%~dp"
            set "JAVA_DIR=!JAVA_DIR:~0,-4!"
            if exist "!JAVA_DIR!\bin\java.exe" (
                set "JAVA_HOME=!JAVA_DIR!"
                echo ✓ 从java命令推断JAVA_HOME: !JAVA_HOME!
                goto :java_set
            )
        )
    )
)

REM 如果推断失败，尝试常见路径
if not defined JAVA_HOME (
    if exist "C:\Program Files\Java\jdk-17" (
        set "JAVA_HOME=C:\Program Files\Java\jdk-17"
        echo ✓ 找到Java 17: !JAVA_HOME!
        goto :java_set
    )
    if exist "C:\Program Files\Java\jdk17" (
        set "JAVA_HOME=C:\Program Files\Java\jdk17"
        echo ✓ 找到Java 17: !JAVA_HOME!
        goto :java_set
    )
)

:java_set
if not defined JAVA_HOME (
    echo ✗ 错误: 无法找到Java 17
    echo 请手动设置JAVA_HOME环境变量指向Java 17安装目录
    echo 例如: set JAVA_HOME=C:\Program Files\Java\jdk-17
    exit /b 1
)

REM 设置PATH，确保Maven使用Java 17
set "PATH=!JAVA_HOME!\bin;!PATH!"

REM 验证Maven使用的Java版本
echo 验证Maven使用的Java版本...
mvn -version | findstr /C:"Java version"

REM 构建后端
echo.
echo ========================================
echo 步骤 1/2: 构建后端JAR包...
echo ========================================
echo 执行: mvn clean package -DskipTests -Dspring.profiles.active=prod
call mvn clean package -DskipTests -Dspring.profiles.active=prod
if %errorlevel% neq 0 (
    echo ✗ 后端构建失败
    exit /b 1
)
echo ✓ 后端JAR包已生成

REM 构建前端
echo.
echo ========================================
echo 步骤 2/2: 构建前端dist目录...
echo ========================================
cd frontend

REM 检查是否已安装依赖
if not exist "node_modules" (
    echo 安装前端依赖...
    call npm install
    if %errorlevel% neq 0 (
        echo ✗ 依赖安装失败
        cd ..
        exit /b 1
    )
)

REM 构建生产版本
echo 执行: npm run build
call npm run build
if %errorlevel% neq 0 (
    echo ✗ 前端构建失败
    cd ..
    exit /b 1
)

cd ..

if exist "frontend\dist" (
    echo ✓ 前端dist目录已生成
) else (
    echo ✗ 未找到生成的dist目录
    exit /b 1
)

REM 构建完成
echo.
echo ========================================
echo ✓ 构建完成！
echo ========================================
echo.
echo 生成的文件：
echo   后端JAR: target\*.jar
echo   前端dist: frontend\dist\
echo.
echo 下一步：
echo   1. 将JAR包上传到服务器
echo   2. 将dist目录上传到服务器
echo   3. 参考 DEPLOY.md 进行部署配置
echo.
pause

