# 部署配置总结

## ✅ 已完成的配置修改

根据您的需求，所有配置文件已按照以下要求完成修改：

- **域名**：`https://www.shacklesss.cn`
- **访问路径**：`https://www.shacklesss.cn/zpfexcel`
- **后端API路径**：`https://www.shacklesss.cn/zpfexcel/api`

---

## 📝 已修改的配置文件清单

### 1. 后端配置

#### ✅ `src/main/resources/application-prod.yml`
```yaml
server:
  port: 8080
  servlet:
    context-path: /zpfexcel/api  # ✅ 已修改
```

**状态**：✅ 已完成

---

### 2. 前端配置

#### ✅ `frontend/vite.config.js`
```javascript
export default defineConfig({
  base: '/zpfexcel/',  // ✅ 已添加
  // ...
})
```

**状态**：✅ 已完成

#### ✅ `frontend/src/config/api.js`
```javascript
const API_BASE_URL = import.meta.env.VITE_API_BASE_URL || '/zpfexcel/api'  // ✅ 已修改
```

**状态**：✅ 已完成

#### ✅ `frontend/.env.production`（新建）
```env
VITE_API_BASE_URL=/zpfexcel/api
```

**状态**：✅ 已创建

---

### 3. Nginx配置

#### ✅ `nginx.conf.example`
```nginx
server {
    listen 80;
    listen 443 ssl http2;
    server_name www.shacklesss.cn;  # ✅ 已配置

    location /zpfexcel {  # ✅ 已配置
        alias /opt/excel-tools/frontend/dist;
        # ...
    }

    location /zpfexcel/api {  # ✅ 已配置
        proxy_pass http://localhost:8080;
        # ...
    }
}
```

**状态**：✅ 已完成

**⚠️ 部署时需要修改**：
- `alias` 路径：修改为实际的前端文件部署路径
- SSL证书路径：如果使用HTTPS，需要配置证书路径

---

## 🚀 部署后的访问地址

- **前端访问**：`https://www.shacklesss.cn/zpfexcel`
- **后端API**：`https://www.shacklesss.cn/zpfexcel/api`
- **健康检查**：`https://www.shacklesss.cn/zpfexcel/api/excel/health`

---

## 📋 部署前检查清单

### 必须修改的配置（部署时）

1. **Nginx配置文件** (`/etc/nginx/conf.d/excel-tools.conf`)
   - [ ] 修改 `alias` 路径为实际的前端文件路径
   - [ ] 如果使用HTTPS，配置SSL证书路径

2. **启动脚本** (`start.sh`)
   - [ ] 修改 `JAVA_HOME` 为实际的Java 17安装路径

### 可选修改的配置

1. **后端配置** (`application-prod.yml`)
   - [ ] 如果8080端口被占用，修改端口号
   - [ ] 根据需求调整文件上传大小限制（默认50MB）

---

## 🔧 快速部署步骤

### 方式一：本地构建后上传（推荐）

1. **本地构建**
   ```powershell
   # Windows PowerShell
   .\build-for-deploy.ps1
   ```

2. **上传到服务器**
   ```bash
   # 上传JAR包
   scp target/excel-tools-*.jar root@www.shacklesss.cn:/opt/excel-tools/
   
   # 上传前端dist目录
   scp -r frontend/dist root@www.shacklesss.cn:/opt/excel-tools/frontend/
   ```

3. **服务器端配置**
   ```bash
   # SSH登录服务器
   ssh root@www.shacklesss.cn
   
   # 修改启动脚本
   cd /opt/excel-tools
   vim start.sh  # 修改JAVA_HOME路径
   
   # 配置Nginx
   sudo cp nginx.conf.example /etc/nginx/conf.d/excel-tools.conf
   sudo vim /etc/nginx/conf.d/excel-tools.conf  # 修改文件路径
   sudo nginx -t
   sudo systemctl restart nginx
   
   # 启动后端服务
   ./start.sh
   ```

4. **验证部署**
   - 访问：`https://www.shacklesss.cn/zpfexcel`
   - 检查健康检查：`https://www.shacklesss.cn/zpfexcel/api/excel/health`

### 方式二：在服务器上构建

1. **上传代码到服务器**
   ```bash
   scp -r E:\DaPengExcelTools root@www.shacklesss.cn:/opt/
   ```

2. **在服务器上构建**
   ```bash
   cd /opt/DaPengExcelTools
   mvn clean package -Pprod
   cd frontend
   npm install
   npm run build
   ```

3. **配置和启动**（同方式一的步骤3-4）

**详细说明请参考 `UPLOAD_GUIDE.md`**

---

## 📚 详细部署文档

更多详细信息请参考：
- `DEPLOY.md` - 完整的部署指南
- `CONFIG_CHECKLIST.md` - 配置检查清单

---

## ⚠️ 注意事项

1. **路径一致性**：确保所有配置中的路径 `/zpfexcel` 保持一致
2. **SSL证书**：如果使用HTTPS，确保SSL证书已正确配置
3. **防火墙**：确保服务器防火墙已开放80和443端口
4. **Java版本**：确保服务器上安装的是Java 17

---

**配置完成时间**：2026-01-30
**配置状态**：✅ 所有配置文件已按域名和路径要求完成修改

