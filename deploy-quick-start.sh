#!/bin/bash
# 快速部署脚本

echo "=========================================="
echo "  鹏飞哥Excel专用工具 - 快速部署脚本"
echo "=========================================="

# 检查Java版本
echo "检查Java环境..."
if ! command -v java &> /dev/null; then
    echo "错误: 未找到Java，请先安装Java 17"
    exit 1
fi

JAVA_VERSION=$(java -version 2>&1 | head -n 1 | cut -d'"' -f2 | sed '/^1\./s///' | cut -d'.' -f1)
if [ "$JAVA_VERSION" -lt 17 ]; then
    echo "错误: Java版本过低，需要Java 17或更高版本"
    exit 1
fi
echo "✓ Java版本: $(java -version 2>&1 | head -n 1)"

# 检查Maven
echo "检查Maven..."
if ! command -v mvn &> /dev/null; then
    echo "错误: 未找到Maven，请先安装Maven"
    exit 1
fi
echo "✓ Maven版本: $(mvn -version | head -n 1)"

# 编译后端
echo ""
echo "开始编译后端..."
mvn clean package -DskipTests
if [ $? -ne 0 ]; then
    echo "错误: 后端编译失败"
    exit 1
fi
echo "✓ 后端编译成功"

# 构建前端
echo ""
echo "开始构建前端..."
cd frontend
if [ ! -d "node_modules" ]; then
    echo "安装前端依赖..."
    npm install
fi

# 检查是否有生产环境配置文件
if [ ! -f ".env.production" ]; then
    echo "警告: 未找到 .env.production 文件"
    echo "将使用默认配置（相对路径 /api）"
    echo "如需自定义API地址，请创建 .env.production 文件"
fi

npm run build
if [ $? -ne 0 ]; then
    echo "错误: 前端构建失败"
    exit 1
fi
echo "✓ 前端构建成功"

cd ..

echo ""
echo "=========================================="
echo "  部署完成！"
echo "=========================================="
echo ""
echo "下一步："
echo "1. 修改 application-prod.yml 中的配置（如需要）"
echo "2. 运行 ./start.sh 启动后端服务"
echo "3. 配置Nginx（参考 nginx.conf.example）"
echo "4. 将 frontend/dist 目录部署到Nginx"
echo ""
echo "详细部署说明请查看 DEPLOY.md"

