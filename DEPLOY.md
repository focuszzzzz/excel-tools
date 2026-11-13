# 腾讯云服务器部署指南

## 📋 部署前必读

**重要**：部署前请先查看 `CONFIG_CHECKLIST.md`，确保所有配置已正确修改！

### 需要修改的配置文件清单

**部署信息**：
- 域名：`https://www.shacklesss.cn`
- 访问路径：`https://www.shacklesss.cn/zpfexcel`
- 后端API路径：`https://www.shacklesss.cn/zpfexcel/api`

1. ✅ **后端配置**：`src/main/resources/application-prod.yml`
   - ✅ context-path 已配置为 `/zpfexcel/api`
   - ✅ 端口号（默认8080）
   - 文件上传大小限制（默认50MB）

2. ✅ **前端配置**：`frontend/.env.production`（已创建）
   - ✅ API地址已配置为 `/zpfexcel/api`

3. ✅ **Nginx配置**：`nginx.conf.example`（如果使用Nginx）
   - ✅ 域名已配置为 `www.shacklesss.cn`
   - ⚠️ 文件路径需要修改为实际部署路径

4. ✅ **启动脚本**：`start.sh`
   - ⚠️ Java路径需要根据实际安装路径修改

---

## 一、服务器环境准备

### 1. 安装必要软件

```bash
# 更新系统
sudo yum update -y  # CentOS
# 或
sudo apt update && sudo apt upgrade -y  # Ubuntu

# 安装 Java 17
sudo yum install java-17-openjdk java-17-openjdk-devel  # CentOS
# 或
sudo apt install openjdk-17-jdk  # Ubuntu

# 验证安装
java -version
# 应该显示 java version "17.x.x"

# 安装 Maven
sudo yum install maven  # CentOS
# 或
sudo apt install maven  # Ubuntu

# 安装 Node.js 和 npm
curl -fsSL https://rpm.nodesource.com/setup_18.x | sudo bash -
sudo yum install -y nodejs  # CentOS
# 或
curl -fsSL https://deb.nodesource.com/setup_18.x | sudo -E bash -
sudo apt install -y nodejs  # Ubuntu

# 验证安装
node -v
npm -v

# 安装 Nginx（推荐，用于反向代理）
sudo yum install nginx  # CentOS
# 或
sudo apt install nginx  # Ubuntu
```

### 2. 配置防火墙

```bash
# CentOS 7+ (firewalld)
sudo firewall-cmd --permanent --add-port=8080/tcp  # 后端端口
sudo firewall-cmd --permanent --add-port=80/tcp    # HTTP端口
sudo firewall-cmd --permanent --add-port=443/tcp   # HTTPS端口
sudo firewall-cmd --reload

# Ubuntu/Debian (ufw)
sudo ufw allow 8080/tcp
sudo ufw allow 80/tcp
sudo ufw allow 443/tcp
sudo ufw reload

# 或者使用iptables
sudo iptables -A INPUT -p tcp --dport 8080 -j ACCEPT
sudo iptables -A INPUT -p tcp --dport 80 -j ACCEPT
sudo iptables -A INPUT -p tcp --dport 443 -j ACCEPT
sudo iptables-save
```

## 二、上传项目文件

### 方式一：使用SCP上传

```bash
# 在本地执行
scp -r E:\DaPengExcelTools root@www.shacklesss.cn:/opt/

# 或者打包后上传
cd E:\DaPengExcelTools
tar -czf excel-tools.tar.gz --exclude=node_modules --exclude=target .
scp excel-tools.tar.gz root@www.shacklesss.cn:/opt/
```

### 方式二：使用Git（推荐）

```bash
# 在服务器上
cd /opt
git clone your-repo-url excel-tools
cd excel-tools
```

## 三、后端部署

### 1. 修改配置

```bash
cd /opt/excel-tools

# 编辑生产环境配置（如果需要修改端口等）
vim src/main/resources/application-prod.yml
```

### 2. 编译打包

```bash
# 设置Java环境
export JAVA_HOME=/usr/lib/jvm/java-17-openjdk
export PATH=$JAVA_HOME/bin:$PATH

# 编译打包
mvn clean package -DskipTests

# 打包后的jar文件在 target/excel-tools-1.0.0.jar
```

### 3. 创建启动脚本

```bash
# 编辑启动脚本
vim start.sh

# 修改JAVA_HOME路径（根据实际路径）
# export JAVA_HOME=/usr/lib/jvm/java-17-openjdk

# 设置执行权限
chmod +x start.sh stop.sh
```

### 4. 启动服务

```bash
# 方式一：使用启动脚本
./start.sh

# 方式二：使用systemd服务（推荐）
sudo cp excel-tools.service /etc/systemd/system/
sudo systemctl daemon-reload
sudo systemctl enable excel-tools
sudo systemctl start excel-tools
sudo systemctl status excel-tools
```

### 5. 验证后端

```bash
# 检查服务是否启动
curl http://localhost:8080/zpfexcel/api/excel/health
# 应该返回：OK

# 查看日志
tail -f logs/excel-tools.log
```

## 四、前端部署

### 1. 创建环境变量文件

```bash
cd /opt/excel-tools/frontend

# 创建生产环境配置文件
cp .env.example .env.production

# 编辑配置文件
vim .env.production
```

**配置选项**：

**选项A：使用Nginx反向代理（推荐）**
```env
# 使用相对路径，前后端同域名
VITE_API_BASE_URL=/api
```

**选项B：直接指定服务器地址**
```env
# 已自动配置为使用相对路径（适用于Nginx反向代理）
# VITE_API_BASE_URL=/zpfexcel/api

# 如果直接访问后端（不使用Nginx），可以使用：
# VITE_API_BASE_URL=https://www.shacklesss.cn:8080
```

### 2. 构建前端

```bash
cd /opt/excel-tools/frontend

# 安装依赖（首次）
npm install

# 构建生产版本
npm run build

# 构建后的文件在 dist/ 目录
```

### 3. 部署方式

#### 方式一：使用Nginx（推荐）

**配置Nginx**：

```bash
# 复制配置文件
sudo cp nginx.conf.example /etc/nginx/conf.d/excel-tools.conf

# 编辑配置
sudo vim /etc/nginx/conf.d/excel-tools.conf
```

**配置说明**：

1. **HTTP版本（默认，未配置SSL时使用）**：
   - 配置文件默认启用HTTP版本
   - 只需修改 `alias` 路径为实际的前端文件路径
   - 例如：`alias /opt/excel-tools/frontend/dist;`

2. **HTTPS版本（已配置SSL证书后使用）**：
   - 注释掉HTTP配置（第一个server块）
   - 取消注释HTTPS配置（第二个server块）
   - 修改SSL证书路径：
     ```nginx
     ssl_certificate /etc/nginx/ssl/www.shacklesss.cn.crt;
     ssl_certificate_key /etc/nginx/ssl/www.shacklesss.cn.key;
     ```

**测试配置**：

```bash
# 测试配置
sudo nginx -t

# 如果测试通过，重启Nginx
sudo systemctl restart nginx
```

**启动Nginx**：

```bash
# 测试配置
sudo nginx -t

# 启动Nginx
sudo systemctl start nginx
sudo systemctl enable nginx

# 重启Nginx（修改配置后）
sudo systemctl reload nginx
```

**访问**：`https://www.shacklesss.cn/zpfexcel`

#### 方式二：直接访问（不推荐生产环境）

```bash
# 修改 vite.config.js，设置正确的API地址
# 然后运行
npm run preview
```

## 五、配置SSL证书（可选，推荐）

### 使用Let's Encrypt免费证书

```bash
# 安装Certbot
sudo yum install certbot python3-certbot-nginx  # CentOS
# 或
sudo apt install certbot python3-certbot-nginx  # Ubuntu

# 获取证书
sudo certbot --nginx -d www.shacklesss.cn

# 自动续期
sudo certbot renew --dry-run
```

### 手动配置SSL

编辑Nginx配置，添加SSL部分：

```nginx
server {
    listen 443 ssl http2;
    server_name www.shacklesss.cn;

    ssl_certificate /path/to/certificate.crt;
    ssl_certificate_key /path/to/private.key;

    # ... 其他配置
}

# HTTP重定向到HTTPS
server {
    listen 80;
    server_name www.shacklesss.cn;
    return 301 https://$server_name$request_uri;
}
```

## 六、性能优化

### JVM参数优化

编辑 `start.sh`：

```bash
java -Xms512m -Xmx2048m \
     -XX:+UseG1GC \
     -XX:MaxGCPauseMillis=200 \
     -jar -Dspring.profiles.active=prod \
     target/excel-tools-1.0.0.jar
```

### Nginx优化

在Nginx配置中添加：

```nginx
# 增加上传大小限制
client_max_body_size 50M;

# 增加超时时间
proxy_read_timeout 300s;
proxy_connect_timeout 300s;
proxy_send_timeout 300s;

# 启用gzip压缩
gzip on;
gzip_types text/plain text/css application/json application/javascript;
```

## 七、监控和维护

### 检查服务状态

```bash
# 检查后端服务
sudo systemctl status excel-tools
# 或
ps aux | grep java

# 检查Nginx
sudo systemctl status nginx

# 检查端口占用
sudo netstat -tlnp | grep 8080
sudo netstat -tlnp | grep 80
```

### 查看日志

```bash
# 后端日志
tail -f /opt/excel-tools/logs/excel-tools.log

# 系统服务日志
sudo journalctl -u excel-tools -f

# Nginx日志
sudo tail -f /var/log/nginx/access.log
sudo tail -f /var/log/nginx/error.log
```

### 重启服务

```bash
# 重启后端
sudo systemctl restart excel-tools
# 或
./stop.sh && ./start.sh

# 重启Nginx
sudo systemctl restart nginx
```

## 八、更新部署

当需要更新代码时：

```bash
cd /opt/excel-tools

# 1. 停止服务
sudo systemctl stop excel-tools

# 2. 备份旧版本
cp target/excel-tools-1.0.0.jar target/excel-tools-1.0.0.jar.bak.$(date +%Y%m%d)

# 3. 更新代码
git pull  # 如果使用Git
# 或重新上传文件

# 4. 重新编译
mvn clean package -DskipTests

# 5. 重新构建前端（如果有更新）
cd frontend
npm run build
cd ..

# 6. 启动服务
sudo systemctl start excel-tools

# 7. 检查日志
sudo journalctl -u excel-tools -f
```

## 九、常见问题

### 1. 端口被占用

```bash
# 查找占用端口的进程
sudo lsof -i :8080
# 或
sudo netstat -tlnp | grep 8080

# 修改 application-prod.yml 中的端口
```

### 2. 文件上传失败

- 检查 `max-file-size` 和 `max-request-size` 配置
- 检查Nginx的 `client_max_body_size` 配置

### 3. 跨域问题

- 确保Controller中有 `@CrossOrigin(origins = "*")` 注解
- 检查Nginx配置中的代理设置

### 4. 前端无法连接后端

- 检查 `.env.production` 中的API地址是否正确
- 检查防火墙是否开放端口
- 检查后端服务是否启动

### 5. Nginx 502错误

- 检查后端服务是否启动：`sudo systemctl status excel-tools`
- 检查后端端口是否正确：`curl http://localhost:8080/api/excel/health`
- 检查Nginx配置中的 `proxy_pass` 地址

## 十、快速部署检查清单

- [ ] Java 17 已安装并配置
- [ ] Maven 已安装
- [ ] Node.js 和 npm 已安装
- [ ] 防火墙端口已开放（8080, 80, 443）
- [ ] 后端配置文件已修改（`application-prod.yml`）
- [ ] 前端环境变量已配置（`.env.production`）
- [ ] 后端已编译打包
- [ ] 后端服务已启动并运行
- [ ] 前端已构建（`npm run build`）
- [ ] Nginx已配置并启动（如果使用）
- [ ] 域名解析已配置（如果使用域名）
- [ ] SSL证书已配置（如果使用HTTPS）
- [ ] 服务已测试并正常工作

## 十一、一键部署脚本

使用快速部署脚本：

```bash
# 运行部署脚本
chmod +x deploy-quick-start.sh
./deploy-quick-start.sh
```

脚本会自动：
1. 检查环境
2. 编译后端
3. 构建前端
4. 提示下一步操作

---

**详细配置说明请查看 `CONFIG_CHECKLIST.md`**
