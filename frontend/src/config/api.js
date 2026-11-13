// API配置
// 优先使用环境变量，如果没有则使用相对路径（适用于Nginx反向代理）
const API_BASE_URL = import.meta.env.VITE_API_BASE_URL || '/zpfexcel/api'

export default {
  baseURL: API_BASE_URL,
  timeout: 60000 // 60秒超时，处理大文件
}

