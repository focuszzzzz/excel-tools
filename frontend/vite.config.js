import { defineConfig } from 'vite'
import vue from '@vitejs/plugin-vue'

export default defineConfig({
  plugins: [vue()],
  assetsInclude: ['**/*.glb'],
  base: '/zpfexcel/',
  server: {
    port: 3000,
    fs: {
      allow: ['..'],
    },
    proxy: {
      // 本地 Spring 使用 application.yml 的 context-path: /api（与生产 /zpfexcel/api 不同）
      '/zpfexcel/api': {
        target: 'http://localhost:8080',
        changeOrigin: true,
        rewrite: (path) => path.replace(/^\/zpfexcel\/api/, '/api'),
      },
    },
  },
  build: {
    outDir: 'dist',
    assetsDir: 'assets',
    sourcemap: false
  }
})
