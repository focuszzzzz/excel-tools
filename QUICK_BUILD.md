# 快速构建指南

如果PowerShell脚本无法运行，可以使用以下方法：

## 方法1：直接运行命令（推荐）

### 步骤1：设置Java 17

在PowerShell中运行：

```powershell
# 设置Java 17路径（请根据实际情况修改）
$env:JAVA_HOME = "C:\Program Files\Java\jdk-17"
$env:PATH = "$env:JAVA_HOME\bin;$env:PATH"

# 验证
java -version
mvn -version
```

### 步骤2：构建后端

```powershell
mvn clean package -DskipTests -Dspring.profiles.active=prod
```

### 步骤3：构建前端

```powershell
cd frontend
npm install  # 如果还没安装依赖
npm run build
cd ..
```

## 方法2：使用简化脚本

运行简化版脚本：

```powershell
powershell -ExecutionPolicy Bypass -File .\build-simple.ps1
```

**注意**：使用前需要编辑 `build-simple.ps1`，修改Java 17的路径。

## 方法3：使用BAT文件

直接双击运行 `build-for-deploy.bat`，或在CMD中运行：

```cmd
build-for-deploy.bat
```

## 方法4：临时修改执行策略

如果需要运行原始脚本，可以临时修改执行策略：

```powershell
# 以管理员身份运行PowerShell，然后执行：
Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope CurrentUser
```

然后就可以运行：
```powershell
.\build-for-deploy.ps1
```

## 查找Java 17路径

如果不确定Java 17的安装路径，可以运行：

```powershell
# 查找所有Java安装
Get-ChildItem "C:\Program Files\Java\" -Directory
Get-ChildItem "C:\Program Files\Eclipse Adoptium\" -Directory -ErrorAction SilentlyContinue

# 或者检查当前java命令的路径
(Get-Command java).Source
```

## 本次后端打包问题记录（2026-04-27）

### 现象

执行后端打包命令时报错：

```text
Fatal error compiling: 无效的标记: --release
```

### 根因

- 项目 Maven 编译插件使用了 `--release 17`
- 但 Maven 实际运行时绑定的是 JDK8（`mvn -version` 显示 `Java version: 1.8.0_291`）
- JDK8 不支持 `--release` 参数，因此编译失败

### 如何快速确认

在 PowerShell 中执行：

```powershell
java -version
mvn -version
```

如果出现类似结果，说明环境不一致：

- `java -version` 是 JDK17
- `mvn -version` 却显示 Java 1.8

### 临时解决（当前终端生效）

```powershell
$env:JAVA_HOME='C:\Program Files\Java\jdk-17'
$env:Path="$env:JAVA_HOME\bin;$env:Path"
mvn -DskipTests package
```

### 长期建议

- 统一系统的 `JAVA_HOME` 为 JDK17
- 确保 Maven 启动时读取到同一套 JDK17 环境


