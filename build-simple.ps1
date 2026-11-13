# 简化版构建脚本
# 使用方法: powershell -ExecutionPolicy Bypass -File .\build-simple.ps1

Write-Host "开始构建..." -ForegroundColor Cyan

# 设置Java 17（请根据实际情况修改路径）
$java17Path = "C:\Program Files\Java\jdk-17"
if (Test-Path $java17Path) {
    $env:JAVA_HOME = $java17Path
    $env:PATH = "$env:JAVA_HOME\bin;$env:PATH"
    Write-Host "已设置JAVA_HOME: $env:JAVA_HOME" -ForegroundColor Green
} else {
    Write-Host "警告: 未找到Java 17，请手动设置JAVA_HOME" -ForegroundColor Yellow
    Write-Host "例如: `$env:JAVA_HOME = 'C:\Program Files\Java\jdk-17'" -ForegroundColor Yellow
}

# 验证Java版本
Write-Host "`n验证Java版本..." -ForegroundColor Yellow
java -version
mvn -version | Select-String "Java version"

# 构建后端
Write-Host "`n构建后端JAR包..." -ForegroundColor Cyan
mvn clean package -DskipTests -Dspring.profiles.active=prod

if ($LASTEXITCODE -ne 0) {
    Write-Host "后端构建失败" -ForegroundColor Red
    exit 1
}

# 构建前端
Write-Host "`n构建前端..." -ForegroundColor Cyan
Set-Location frontend
if (-not (Test-Path "node_modules")) {
    npm install
}
npm run build
Set-Location ..

Write-Host "`n构建完成！" -ForegroundColor Green


