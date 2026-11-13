# 本地构建并上传部署指南

## 📦 快速开始

如果您想在本地构建好JAR包和dist目录，然后直接上传到服务器，请按照以下步骤操作。

---

## 步骤一：本地构建

### Windows PowerShell

```powershell
# 在项目根目录执行
.\build-for-deploy.ps1
```

### Windows CMD

```cmd
# 在项目根目录执行
build-for-deploy.bat
```

### 手动构建

如果脚本无法运行，可以手动执行：

**1. 构建后端JAR包**：
```powershell
# 确保JAVA_HOME指向Java 17
mvn clean package -Pprod -DskipTests
```

**2. 构建前端dist目录**：
```powershell
cd frontend
npm install
npm run build
cd ..
```

---

## 步骤二：准备上传文件

构建完成后，您需要上传以下文件：

1. **后端JAR包**：`target/excel-tools-*.jar`（通常文件名类似 `excel-tools-1.0.0.jar`）
2. **前端dist目录**：`frontend/dist/`（整个目录）

---

## 步骤三：上传到服务器

### 方式一：使用SCP分别上传

**在本地PowerShell或Git Bash中执行**：

```bash
# 1. 上传JAR包
scp target/excel-tools-*.jar root@www.shacklesss.cn:/opt/excel-tools/

# 2. 上传前端dist目录
scp -r frontend/dist root@www.shacklesss.cn:/opt/excel-tools/frontend/
```

### 方式二：打包后上传（推荐）

**在本地PowerShell中执行**：

```powershell
# 1. 创建临时目录
mkdir deploy-temp

# 2. 复制JAR包
Copy-Item target\excel-tools-*.jar deploy-temp\excel-tools.jar

# 3. 复制dist目录
Copy-Item -Recurse frontend\dist deploy-temp\dist

# 4. 打包为ZIP
Compress-Archive -Path deploy-temp\* -DestinationPath deploy-package.zip

# 5. 上传ZIP包
scp deploy-package.zip root@www.shacklesss.cn:/opt/
```

**在服务器上解压**：

```bash
# SSH登录服务器
ssh root@www.shacklesss.cn

# 创建部署目录
mkdir -p /opt/excel-tools
cd /opt

# 解压
unzip deploy-package.zip -d excel-tools

# 移动文件到正确位置
cd excel-tools
mv excel-tools.jar /opt/excel-tools/
mv dist /opt/excel-tools/frontend/

# 清理
cd /opt
rm -rf excel-tools deploy-package.zip
```

### 方式三：使用FTP工具

如果您使用WinSCP、FileZilla等FTP工具：

1. **连接服务器**：`www.shacklesss.cn`
2. **上传JAR包**：`target/excel-tools-*.jar` → `/opt/excel-tools/`
3. **上传dist目录**：`frontend/dist/` → `/opt/excel-tools/frontend/`

---

## 步骤四：服务器端配置

### 1. 创建必要的目录结构

```bash
ssh root@www.shacklesss.cn

# 创建目录
mkdir -p /opt/excel-tools/frontend
mkdir -p /opt/excel-tools/logs

# 验证文件
ls -lh /opt/excel-tools/*.jar
ls -lh /opt/excel-tools/frontend/dist/
```

### 2. 配置启动脚本

```bash
cd /opt/excel-tools

# 创建启动脚本（如果还没有）
cat > start.sh << 'EOF'
#!/bin/bash
export JAVA_HOME=/usr/lib/jvm/java-17-openjdk
export PATH=$JAVA_HOME/bin:$PATH

cd /opt/excel-tools
nohup java -jar excel-tools-*.jar --spring.profiles.active=prod > logs/startup.log 2>&1 &
echo $! > excel-tools.pid
echo "服务已启动，PID: $(cat excel-tools.pid)"
EOF

chmod +x start.sh
```

**⚠️ 重要**：修改 `start.sh` 中的 `JAVA_HOME` 为实际的Java 17路径。

### 3. 配置Nginx

```bash
# 复制Nginx配置
sudo cp nginx.conf.example /etc/nginx/conf.d/excel-tools.conf

# 编辑配置
sudo vim /etc/nginx/conf.d/excel-tools.conf

# 测试配置
sudo nginx -t

# 如果测试通过，重启Nginx
sudo systemctl restart nginx
```

`alias` 路径、HTTP/HTTPS 切换和证书路径的完整说明见 `DEPLOY.md` 的「四、前端部署 → 部署方式」；
证书问题看 `NGINX_SSL_SETUP.md`，访问被默认站点拦截看 `nginx-troubleshooting.md`。

> 唯一必须记住的一点：`location /zpfexcel/` 和 `alias .../dist/` 结尾的斜杠不能省。

### 4. 启动后端服务

```bash
cd /opt/excel-tools
./start.sh

# 检查服务状态
ps aux | grep java
tail -f logs/excel-tools.log
```

### 5. 验证部署

```bash
# 检查后端健康状态
curl http://localhost:8080/zpfexcel/api/excel/health

# 检查Nginx
curl https://www.shacklesss.cn/zpfexcel/api/excel/health
```

**浏览器访问**：`https://www.shacklesss.cn/zpfexcel`

---

## 📋 文件清单

上传后，服务器上的文件结构应该是：

```
/opt/excel-tools/
├── excel-tools-*.jar          # 后端JAR包
├── start.sh                  # 启动脚本
├── stop.sh                    # 停止脚本（可选）
├── excel-tools.pid            # 进程ID文件（运行后生成）
├── logs/                      # 日志目录
│   └── excel-tools.log
└── frontend/
    └── dist/                  # 前端构建文件
        ├── index.html
        ├── assets/
        └── ...
```

---

## ⚠️ 常见问题

### 1. JAR包找不到

```bash
# 检查JAR包是否存在
ls -lh /opt/excel-tools/*.jar

# 如果文件名不同，修改start.sh中的jar文件名
```

### 2. dist目录404

```bash
# 检查dist目录
ls -lh /opt/excel-tools/frontend/dist/

# 检查Nginx配置中的alias路径
sudo nginx -t
```

### 3. API请求失败

```bash
# 检查后端服务是否启动
ps aux | grep java

# 检查端口是否监听
netstat -tlnp | grep 8080

# 检查日志
tail -f /opt/excel-tools/logs/excel-tools.log
```

---

## 🔄 更新部署

当需要更新应用时：

1. **本地重新构建**：执行 `build-for-deploy.ps1`
2. **停止旧服务**：
   ```bash
   cd /opt/excel-tools
   ./stop.sh            # 读的是 start.sh 写下的 app.pid
   # 线上用 systemd 时改用：sudo systemctl restart excel-tools
   ```
3. **备份并上传新文件**：按照步骤三上传新的JAR包和dist目录，旧版本先移到 `backups/<时间戳>`
4. **启动新服务**：执行 `./start.sh`

> 线上实际的发布/备份目录与校验方式见 `RELEASE_20261103.md`（`releases/<时间戳>` 暂存、`backups/<时间戳>` 回滚副本、JAR 与 index.html 的 SHA-256 比对）。

---

## 📚 相关文档

- `DEPLOY.md` - 完整部署指南
- `NGINX_SSL_SETUP.md` - Nginx 与 SSL 证书配置
- `nginx-troubleshooting.md` - Nginx 访问异常排查
- `RELEASE_20261103.md` - 线上实际配置与发布记录

