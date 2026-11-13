# 本地构建脚本 - 用于部署到服务器
# 功能：构建后端jar包和前端dist目录

Write-Host "========================================" -ForegroundColor Cyan
Write-Host "开始构建部署包..." -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan

# 检查Java版本
Write-Host "`n检查Java版本..." -ForegroundColor Yellow
$javaVersion = java -version 2>&1 | Select-String "version"
if ($javaVersion -match "17") {
    Write-Host "✓ Java 17 已安装" -ForegroundColor Green
} else {
    Write-Host "⚠ 警告: 未检测到Java 17，请确保JAVA_HOME指向Java 17" -ForegroundColor Yellow
}

# 检查Maven
Write-Host "`n检查Maven..." -ForegroundColor Yellow
try {
    $mvnVersion = mvn -version 2>&1 | Select-String "Apache Maven"
    Write-Host "✓ Maven 已安装" -ForegroundColor Green
} catch {
    Write-Host "✗ Maven 未安装或不在PATH中" -ForegroundColor Red
    exit 1
}

# 检查Node.js
Write-Host "`n检查Node.js..." -ForegroundColor Yellow
try {
    $nodeVersion = node -version
    Write-Host "✓ Node.js 已安装: $nodeVersion" -ForegroundColor Green
} catch {
    Write-Host "✗ Node.js 未安装或不在PATH中" -ForegroundColor Red
    exit 1
}

# 构建后端
Write-Host "`n========================================" -ForegroundColor Cyan
Write-Host "步骤 1/2: 构建后端JAR包..." -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan

# 强制设置Java 17
Write-Host "`n检查并设置Java 17..." -ForegroundColor Yellow

# 方法1: 从java命令路径推断JAVA_HOME
$javaCmd = (Get-Command java -ErrorAction SilentlyContinue).Source
if ($javaCmd) {
    $javaDir = Split-Path (Split-Path $javaCmd -Parent) -Parent
    $javaVersionOutput = java -version 2>&1 | Select-String "version"
    if ($javaVersionOutput -match '"17"') {
        $env:JAVA_HOME = $javaDir
        Write-Host "✓ 从java命令推断JAVA_HOME: $env:JAVA_HOME" -ForegroundColor Green
    }
}

# 方法2: 如果方法1失败，尝试常见路径
if (-not $env:JAVA_HOME -or (Test-Path "$env:JAVA_HOME\bin\java.exe") -eq $false) {
    $java17Paths = @(
        "C:\Program Files\Java\jdk-17*",
        "C:\Program Files\Java\jdk17*",
        "C:\Program Files\Eclipse Adoptium\jdk-17*",
        "C:\Program Files\Eclipse Adoptium\jdk-17.0*",
        "$env:ProgramFiles\Java\jdk-17*",
        "$env:ProgramFiles\Eclipse Adoptium\jdk-17*"
    )
    
    foreach ($pathPattern in $java17Paths) {
        $found = Get-ChildItem -Path $pathPattern -Directory -ErrorAction SilentlyContinue | 
                 Where-Object { Test-Path "$($_.FullName)\bin\java.exe" } | 
                 Select-Object -First 1
        if ($found) {
            # 验证是否为Java 17
            $testJava = "$($found.FullName)\bin\java.exe"
            $versionCheck = & $testJava -version 2>&1 | Select-String "version"
            if ($versionCheck -match '"17"') {
                $env:JAVA_HOME = $found.FullName
                Write-Host "✓ 找到Java 17: $env:JAVA_HOME" -ForegroundColor Green
                break
            }
        }
    }
}

# 验证JAVA_HOME
if (-not $env:JAVA_HOME -or (Test-Path "$env:JAVA_HOME\bin\java.exe") -eq $false) {
    Write-Host "✗ 错误: 无法找到Java 17" -ForegroundColor Red
    Write-Host "请手动设置JAVA_HOME环境变量指向Java 17安装目录" -ForegroundColor Yellow
    Write-Host "例如: `$env:JAVA_HOME = 'C:\Program Files\Java\jdk-17'" -ForegroundColor Yellow
    exit 1
}

# 设置PATH，确保Maven使用Java 17
$env:PATH = "$env:JAVA_HOME\bin;$env:PATH"

# 验证Maven使用的Java版本
Write-Host "验证Maven使用的Java版本..." -ForegroundColor Yellow
$mvnJavaVersion = mvn -version 2>&1 | Select-String "Java version"
Write-Host "Maven Java版本: $mvnJavaVersion" -ForegroundColor Gray
if ($mvnJavaVersion -notmatch "1\.17|17\.0") {
    Write-Host "⚠ 警告: Maven可能未使用Java 17" -ForegroundColor Yellow
    Write-Host "当前JAVA_HOME: $env:JAVA_HOME" -ForegroundColor Yellow
}

# 清理并构建（使用生产环境配置）
Write-Host "执行: mvn clean package -DskipTests -Dspring.profiles.active=prod" -ForegroundColor Yellow
mvn clean package -DskipTests -Dspring.profiles.active=prod

if ($LASTEXITCODE -ne 0) {
    Write-Host "✗ 后端构建失败" -ForegroundColor Red
    exit 1
}

# 查找生成的jar包
$jarFile = Get-ChildItem -Path "target" -Filter "*.jar" -Exclude "*sources.jar","*javadoc.jar" | Select-Object -First 1
if ($jarFile) {
    Write-Host "✓ 后端JAR包已生成: $($jarFile.FullName)" -ForegroundColor Green
    Write-Host "  文件大小: $([math]::Round($jarFile.Length / 1MB, 2)) MB" -ForegroundColor Gray
} else {
    Write-Host "✗ 未找到生成的JAR包" -ForegroundColor Red
    exit 1
}

# 构建前端
Write-Host "`n========================================" -ForegroundColor Cyan
Write-Host "步骤 2/2: 构建前端dist目录..." -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan

Set-Location frontend

# 检查是否已安装依赖
if (-not (Test-Path "node_modules")) {
    Write-Host "安装前端依赖..." -ForegroundColor Yellow
    npm install
    if ($LASTEXITCODE -ne 0) {
        Write-Host "✗ 依赖安装失败" -ForegroundColor Red
        Set-Location ..
        exit 1
    }
}

# 构建生产版本
Write-Host "执行: npm run build" -ForegroundColor Yellow
npm run build

if ($LASTEXITCODE -ne 0) {
    Write-Host "✗ 前端构建失败" -ForegroundColor Red
    Set-Location ..
    exit 1
}

Set-Location ..

if (Test-Path "frontend/dist") {
    $distSize = (Get-ChildItem -Path "frontend/dist" -Recurse | Measure-Object -Property Length -Sum).Sum
    Write-Host "✓ 前端dist目录已生成: frontend/dist" -ForegroundColor Green
    Write-Host "  目录大小: $([math]::Round($distSize / 1MB, 2)) MB" -ForegroundColor Gray
} else {
    Write-Host "✗ 未找到生成的dist目录" -ForegroundColor Red
    exit 1
}

# 构建完成
Write-Host "`n========================================" -ForegroundColor Green
Write-Host "✓ 构建完成！" -ForegroundColor Green
Write-Host "========================================" -ForegroundColor Green
Write-Host "`n生成的文件：" -ForegroundColor Cyan
Write-Host "  后端JAR: $($jarFile.FullName)" -ForegroundColor White
Write-Host "  前端dist: frontend/dist/" -ForegroundColor White
Write-Host "`n下一步：" -ForegroundColor Cyan
Write-Host "  1. 将JAR包上传到服务器: $($jarFile.Name)" -ForegroundColor Yellow
Write-Host "  2. 将dist目录上传到服务器: frontend/dist/" -ForegroundColor Yellow
Write-Host "  3. 参考 DEPLOY.md 进行部署配置" -ForegroundColor Yellow
Write-Host ""

