# Nginx SSL配置指南

## ⚠️ 常见错误

### 错误：`nginx: [emerg] no "ssl_certificate" is defined for the "listen ... ssl" directive`

**原因**：配置文件中启用了SSL（`listen 443 ssl`），但没有配置SSL证书路径。

**解决方案**：

#### 方案一：使用HTTP版本（推荐，如果还没有SSL证书）

1. **编辑Nginx配置文件**：
   ```bash
   sudo vim /etc/nginx/conf.d/excel-tools.conf
   ```

2. **确保使用HTTP配置**（默认已启用）：
   ```nginx
   server {
       listen 80;  # 只监听80端口，不使用SSL
       server_name www.shacklesss.cn;
       # ... 其他配置
   }
   ```

3. **注释掉或删除HTTPS配置**（如果有）：
   ```nginx
   # server {
   #     listen 443 ssl http2;  # 这行需要SSL证书
   #     ...
   # }
   ```

4. **测试配置**：
   ```bash
   sudo nginx -t
   ```

5. **重启Nginx**：
   ```bash
   sudo systemctl restart nginx
   ```

#### 方案二：配置SSL证书（如果已有证书）

1. **上传SSL证书到服务器**：
   ```bash
   # 创建SSL证书目录
   sudo mkdir -p /etc/nginx/ssl
   
   # 上传证书文件（使用SCP或其他方式）
   # - 证书文件：www.shacklesss.cn.crt
   # - 私钥文件：www.shacklesss.cn.key
   ```

2. **编辑Nginx配置文件**：
   ```bash
   sudo vim /etc/nginx/conf.d/excel-tools.conf
   ```

3. **使用HTTPS配置**：
   - 注释掉HTTP配置（第一个server块）
   - 取消注释HTTPS配置（第二个server块）
   - 修改SSL证书路径：
     ```nginx
     ssl_certificate /etc/nginx/ssl/www.shacklesss.cn.crt;
     ssl_certificate_key /etc/nginx/ssl/www.shacklesss.cn.key;
     ```

4. **测试配置**：
   ```bash
   sudo nginx -t
   ```

5. **重启Nginx**：
   ```bash
   sudo systemctl restart nginx
   ```

---

## 🔒 使用Let's Encrypt免费SSL证书

### 步骤1：安装Certbot

```bash
# CentOS/RHEL
sudo yum install certbot python3-certbot-nginx -y

# Ubuntu/Debian
sudo apt-get install certbot python3-certbot-nginx -y
```

### 步骤2：获取证书

```bash
# 自动配置Nginx（推荐）
sudo certbot --nginx -d www.shacklesss.cn

# 或者只获取证书，手动配置
sudo certbot certonly --nginx -d www.shacklesss.cn
```

### 步骤3：验证自动续期

```bash
# 测试续期
sudo certbot renew --dry-run
```

### 步骤4：配置自动续期

Certbot会自动创建定时任务，证书会在到期前自动续期。

---

## 📝 配置文件示例

完整的 server 块以仓库根目录的 **`nginx.conf.example`** 为准，其中已同时给出 HTTP 与 HTTPS 两个版本，
且是按线上验证过的写法整理的：

```nginx
location /zpfexcel/ {              # 必须带结尾斜杠
    alias /opt/excel-tools/frontend/dist/;   # 必须带结尾斜杠
    ...
}
location = /zpfexcel { return 301 /zpfexcel/; }
location /zpfexcel/api/ {
    proxy_pass http://localhost:8080/zpfexcel/api/;
    ...
}
```

> 去掉任一处结尾斜杠，`/zpfexcel` 就会被默认站点拦截并跳到 Nginx 欢迎页，
> 现象与排查步骤见 `nginx-troubleshooting.md`。本文件不再重复贴整段配置，只讲证书。

### 切换到 HTTPS 时需要额外添加的指令

在 `server { listen 443 ssl http2; ... }` 里补上：

```nginx
ssl_certificate     /etc/nginx/ssl/www.shacklesss.cn.crt;   # certbot 签发时改为 /etc/letsencrypt/live/...
ssl_certificate_key /etc/nginx/ssl/www.shacklesss.cn.key;
ssl_protocols TLSv1.2 TLSv1.3;
ssl_ciphers HIGH:!aNULL:!MD5;
ssl_prefer_server_ciphers on;
```

并保留一个只做跳转的 80 端口 server：

```nginx
server {
    listen 80;
    server_name www.shacklesss.cn;
    return 301 https://$server_name$request_uri;
}
```

---

## ✅ 验证配置

### 1. 测试Nginx配置

```bash
sudo nginx -t
```

**成功输出示例**：
```
nginx: the configuration file /etc/nginx/nginx.conf syntax is ok
nginx: configuration file /etc/nginx/nginx.conf test is successful
```

### 2. 检查Nginx状态

```bash
sudo systemctl status nginx
```

### 3. 测试访问

```bash
# HTTP访问
curl http://www.shacklesss.cn/zpfexcel/api/excel/health

# HTTPS访问（如果已配置）
curl https://www.shacklesss.cn/zpfexcel/api/excel/health
```

---

## 🔧 常见问题

### Q1: 如何从HTTP切换到HTTPS？

1. 先配置好SSL证书
2. 编辑Nginx配置，使用HTTPS版本
3. 测试配置：`sudo nginx -t`
4. 重启Nginx：`sudo systemctl restart nginx`

### Q2: 如何从HTTPS切换回HTTP？

1. 编辑Nginx配置，注释掉HTTPS配置
2. 使用HTTP配置
3. 测试并重启Nginx

### Q3: SSL证书过期怎么办？

如果使用Let's Encrypt，证书会自动续期。手动续期：

```bash
sudo certbot renew
sudo systemctl reload nginx
```

### Q4: 如何查看SSL证书信息？

```bash
# 查看证书有效期
openssl x509 -in /etc/nginx/ssl/www.shacklesss.cn.crt -noout -dates
```

---

## 📚 相关文档

- `nginx.conf.example` - Nginx配置模板
- `DEPLOY.md` - 完整部署指南
- `UPLOAD_GUIDE.md` - 上传部署指南

