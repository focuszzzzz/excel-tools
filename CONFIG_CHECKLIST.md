# 部署配置检查清单

## 🔧 需要修改的配置文件

### 1. 后端配置

#### `src/main/resources/application-prod.yml`
```yaml
server:
  port: 8080  # 根据需要修改端口
  servlet:
    context-path: /zpfexcel/api  # API路径前缀（已配置为 /zpfexcel/api）

spring:
  servlet:
    multipart:
      max-file-size: 50MB      # 文件大小限制
      max-request-size: 50MB    # 请求大小限制

logging:
  level:
    com.dapeng: INFO  # 生产环境建议使用INFO
```

**修改项**：
- [x] 端口号（已配置为8080）
- [x] context-path（已配置为 /zpfexcel/api）
- [ ] 文件上传大小限制（根据需求调整，默认50MB）

### 2. 前端配置

#### `frontend/.env.production`（已创建）
```env
# 已配置为使用相对路径（适用于Nginx反向代理）
VITE_API_BASE_URL=/zpfexcel/api
```

**修改项**：
- [x] 已创建 `.env.production` 文件
- [x] API地址已配置为 `/zpfexcel/api`

### 3. Nginx配置（如果使用Nginx）

#### `nginx.conf.example` → `/etc/nginx/conf.d/excel-tools.conf`
```nginx
server {
    listen 80;
    listen 443 ssl http2;
    server_name www.shacklesss.cn;  # ✅ 已配置
    
    location /zpfexcel {
        alias /opt/excel-tools/frontend/dist;  # ⚠️ 修改为实际路径
        # ...
    }
    
    location /zpfexcel/api {
        proxy_pass http://localhost:8080;  # ✅ 已配置
        # ...
    }
}
```

**修改项**：
- [x] 域名已配置为 www.shacklesss.cn
- [ ] 前端文件路径（修改为实际部署路径，alias路径）
- [x] 后端代理端口（已配置为8080）
- [ ] 选择HTTP或HTTPS版本（默认HTTP，如需HTTPS需配置SSL证书）

### 4. 启动脚本

#### `start.sh`
```bash
export JAVA_HOME=/usr/lib/jvm/java-17-openjdk  # ⚠️ 修改为实际Java路径
```

**修改项**：
- [ ] Java路径（根据实际安装路径修改）

## 📝 快速配置步骤

### 步骤1：修改后端配置（可选）
```bash
# 编辑生产环境配置
vim src/main/resources/application-prod.yml
```

### 步骤2：创建前端环境变量
```bash
cd frontend
cp .env.example .env.production
vim .env.production  # 修改API地址
```

### 步骤3：修改启动脚本
```bash
# 查找Java路径
which java
readlink -f $(which java)

# 编辑启动脚本
vim start.sh  # 修改JAVA_HOME路径
```

### 步骤4：配置Nginx（如果使用）
```bash
# 复制配置文件
sudo cp nginx.conf.example /etc/nginx/conf.d/excel-tools.conf

# 编辑配置
sudo vim /etc/nginx/conf.d/excel-tools.conf

# 测试配置
sudo nginx -t

# 重启Nginx
sudo systemctl restart nginx
```

## 🔍 配置验证

### 检查后端配置
```bash
# 检查端口是否被占用
sudo netstat -tlnp | grep 8080

# 检查Java版本
java -version

# 检查Maven
mvn -version
```

### 检查前端配置
```bash
# 检查环境变量
cat frontend/.env.production

# 检查构建结果
ls -la frontend/dist/
```

### 检查Nginx配置
```bash
# 测试配置
sudo nginx -t

# 检查Nginx状态
sudo systemctl status nginx

# 查看Nginx日志
sudo tail -f /var/log/nginx/error.log
```

## 🚀 部署后测试

1. **后端健康检查**：
   ```bash
   curl http://your-server-ip:8080/api/excel/health
   ```
   应该返回：`OK`

2. **前端访问**：
   - 如果使用Nginx：`http://your-domain.com` 或 `http://your-server-ip`
   - 如果直接访问：`http://your-server-ip:3000`

3. **功能测试**：
   - 上传测试文件
   - 检查处理结果
   - 验证下载功能

## ⚠️ 常见配置问题

1. **端口冲突**：修改 `application-prod.yml` 中的端口
2. **跨域问题**：确保Controller有 `@CrossOrigin` 注解
3. **文件上传失败**：检查 `max-file-size` 配置
4. **前端无法连接后端**：检查 `.env.production` 中的API地址
5. **Nginx 502错误**：检查后端服务是否启动，端口是否正确

## 📞 配置完成后

完成所有配置后，按照 `DEPLOY.md` 中的步骤进行部署。

