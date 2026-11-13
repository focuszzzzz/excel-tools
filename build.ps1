# PowerShell 脚本：使用 Java 17 构建项目

# 查找 Java 17 安装路径
$java17Paths = @(
    "C:\Program Files\Java\jdk-17*",
    "C:\Program Files\Java\jdk17*",
    "$env:ProgramFiles\Java\jdk-17*",
    "$env:ProgramFiles\Java\jdk17*"
)

$javaHome = $null
foreach ($path in $java17Paths) {
    $dirs = Get-ChildItem -Path $path -Directory -ErrorAction SilentlyContinue
    if ($dirs) {
        $javaHome = $dirs[0].FullName
        break
    }
}

# 如果找不到，尝试从环境变量获取
if (-not $javaHome) {
    $javaHome = $env:JAVA_HOME
}

# 如果还是找不到，提示用户
if (-not $javaHome -or -not (Test-Path "$javaHome\bin\javac.exe")) {
    Write-Host "错误: 未找到 Java 17 安装路径" -ForegroundColor Red
    Write-Host "请执行以下命令设置 JAVA_HOME:" -ForegroundColor Yellow
    Write-Host '  $env:JAVA_HOME = "C:\Program Files\Java\jdk-17.0.17"' -ForegroundColor Yellow
    Write-Host "或者修改此脚本中的路径" -ForegroundColor Yellow
    exit 1
}

Write-Host "使用 Java: $javaHome" -ForegroundColor Green

# 设置环境变量
$env:JAVA_HOME = $javaHome
$env:PATH = "$javaHome\bin;$env:PATH"

# 执行 Maven 命令
& mvn $args

