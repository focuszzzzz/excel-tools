# Nginx配置问题排查指南

## 问题：访问 www.shacklesss.cn/zpfexcel 跳转到默认页面

### 可能原因

1. **Nginx默认站点配置优先级更高**
2. **location /zpfexcel 配置不正确**
3. **前端文件路径不对**
4. **try_files 配置有问题**

---

## 解决方案

### 步骤1：检查Nginx配置优先级

Nginx会按照以下顺序匹配server块：
1. 精确匹配的server_name
2. 通配符匹配
3. 默认server（第一个匹配的listen端口）

**检查是否有其他server配置**：

```bash
# 查看所有Nginx配置文件
sudo ls -la /etc/nginx/conf.d/
sudo ls -la /etc/nginx/sites-enabled/

# 检查主配置文件
sudo cat /etc/nginx/nginx.conf | grep -A 5 "include"
```

**如果有其他server配置也在监听80端口，需要调整优先级**。

### 步骤2：确保excel-tools配置正确

编辑配置文件：

```bash
sudo vim /etc/nginx/conf.d/excel-tools.conf
```

**确保配置如下**：

```nginx
server {
    listen 80;
    server_name www.shacklesss.cn;

    # 前端静态文件 - location 与 alias 都要以 / 结尾，缺少斜杠就会被默认站点拦截
    location /zpfexcel/ {
        alias /opt/excel-tools/frontend/dist/;
        index index.html;
        try_files $uri $uri/ /zpfexcel/index.html;
    }

    # 直接访问 /zpfexcel（不带斜杠）时补一个跳转
    location = /zpfexcel {
        return 301 /zpfexcel/;
    }

    # 后端API代理
    location /zpfexcel/api/ {
        proxy_pass http://localhost:8080/zpfexcel/api/;
        proxy_set_header Host $host;
        proxy_set_header X-Real-IP $remote_addr;
        proxy_set_header X-Forwarded-For $proxy_add_x_forwarded_for;
        proxy_set_header X-Forwarded-Proto $scheme;
        client_max_body_size 50M;
    }
}
```

### 步骤3：检查前端文件是否存在

```bash
# 检查dist目录
ls -la /opt/excel-tools/frontend/dist/

# 检查index.html是否存在
ls -la /opt/excel-tools/frontend/dist/index.html

# 检查文件权限
sudo chown -R nginx:nginx /opt/excel-tools/frontend/dist
# 或
sudo chown -R www-data:www-data /opt/excel-tools/frontend/dist
```

### 步骤4：测试Nginx配置

```bash
# 测试配置
sudo nginx -t

# 查看Nginx错误日志
sudo tail -f /var/log/nginx/error.log

# 查看访问日志
sudo tail -f /var/log/nginx/access.log
```

### 步骤5：重启Nginx

```bash
sudo systemctl restart nginx
```

---

## 常见问题修复

### 问题1：默认站点拦截请求

**解决方案**：禁用或修改默认站点配置

```bash
# 查找默认站点配置
sudo find /etc/nginx -name "default" -o -name "*.conf" | xargs grep -l "server_name.*_"

# 禁用默认站点（如果存在）
sudo mv /etc/nginx/conf.d/default.conf /etc/nginx/conf.d/default.conf.bak
# 或
sudo mv /etc/nginx/sites-enabled/default /etc/nginx/sites-enabled/default.bak

# 重启Nginx
sudo systemctl restart nginx
```

### 问题2：location优先级问题

如果根路径 `/` 有配置，需要确保 `/zpfexcel` 的优先级更高。

**解决方案**：调整配置顺序，或使用更精确的匹配

```nginx
# 确保 /zpfexcel 在根路径之前
server {
    listen 80;
    server_name www.shacklesss.cn;

    # 先配置 /zpfexcel（更具体的路径），结尾斜杠不能省
    location /zpfexcel/ {
        alias /opt/excel-tools/frontend/dist/;
        index index.html;
        try_files $uri $uri/ /zpfexcel/index.html;
    }

    location /zpfexcel/api/ {
        proxy_pass http://localhost:8080/zpfexcel/api/;
        # ...
    }

    # 如果有根路径配置，放在后面
    # location / {
    #     # 其他配置
    # }
}
```

### 问题3：路径别名问题

如果使用 `alias`，路径必须以 `/` 结尾，且 `location` 路径必须完全匹配。

**解决方案**：

```nginx
location /zpfexcel/ {
    alias /opt/excel-tools/frontend/dist/;
    index index.html;
    try_files $uri $uri/ /zpfexcel/index.html;
}

# 或者使用 root
location /zpfexcel {
    root /opt/excel-tools/frontend;
    index index.html;
    try_files $uri $uri/ /zpfexcel/index.html;
}
```

---

## 完整测试步骤

### 1. 测试后端API

```bash
# 测试本地后端
curl http://localhost:8080/zpfexcel/api/excel/health

# 测试通过Nginx的后端
curl http://www.shacklesss.cn/zpfexcel/api/excel/health
```

### 2. 测试前端文件

```bash
# 直接访问index.html
curl http://www.shacklesss.cn/zpfexcel/index.html

# 应该返回HTML内容，而不是404或跳转
```

### 3. 测试静态资源

```bash
# 检查是否有静态资源加载问题
curl -I http://www.shacklesss.cn/zpfexcel/assets/index.js
```

### 4. 浏览器测试

1. 打开浏览器开发者工具（F12）
2. 访问 `http://www.shacklesss.cn/zpfexcel`
3. 查看Network标签，检查哪些请求失败
4. 查看Console标签，检查是否有JavaScript错误

---

## HTTPS证书过期问题

如果使用HTTPS但证书过期，可以：

### 临时方案：使用HTTP

```bash
# 编辑配置，只使用HTTP
sudo vim /etc/nginx/conf.d/excel-tools.conf

# 确保只有 listen 80; 没有 listen 443 ssl;
```

### 长期方案：更新SSL证书

```bash
# 使用Let's Encrypt续期
sudo certbot renew

# 或重新获取证书
sudo certbot --nginx -d www.shacklesss.cn --force-renewal
```

---

## 调试命令汇总

```bash
# 1. 检查Nginx配置
sudo nginx -t

# 2. 查看所有server配置
sudo nginx -T | grep -A 10 "server {"

# 3. 检查端口监听
sudo netstat -tlnp | grep nginx
sudo ss -tlnp | grep nginx

# 4. 查看Nginx进程
ps aux | grep nginx

# 5. 查看错误日志
sudo tail -50 /var/log/nginx/error.log

# 6. 查看访问日志
sudo tail -50 /var/log/nginx/access.log

# 7. 测试配置重载
sudo nginx -s reload

# 8. 重启Nginx
sudo systemctl restart nginx

# 9. 检查Nginx状态
sudo systemctl status nginx
```

---

## 推荐配置（已验证）

```nginx
server {
    listen 80;
    server_name www.shacklesss.cn;

    # 前端静态文件
    location /zpfexcel/ {
        alias /opt/excel-tools/frontend/dist/;
        index index.html;
        try_files $uri $uri/ /zpfexcel/index.html;
        
        # 静态资源缓存
        location ~* \.(js|css|png|jpg|jpeg|gif|ico|svg|woff|woff2|ttf|eot)$ {
            expires 1y;
            add_header Cache-Control "public, immutable";
        }
    }

    # 后端API代理
    location /zpfexcel/api/ {
        proxy_pass http://localhost:8080/zpfexcel/api/;
        proxy_set_header Host $host;
        proxy_set_header X-Real-IP $remote_addr;
        proxy_set_header X-Forwarded-For $proxy_add_x_forwarded_for;
        proxy_set_header X-Forwarded-Proto $scheme;
        client_max_body_size 50M;
        proxy_read_timeout 300s;
    }

    # 健康检查
    location /zpfexcel/api/excel/health {
        proxy_pass http://localhost:8080/zpfexcel/api/excel/health;
        access_log off;
    }
}
```

**注意**：
- 使用 `location /zpfexcel/`（带斜杠）和 `alias .../dist/`（带斜杠）
- `proxy_pass` 后面也要带路径，确保正确转发


