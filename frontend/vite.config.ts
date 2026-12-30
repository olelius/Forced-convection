import { defineConfig } from 'vite'
import vue from '@vitejs/plugin-vue'
import tailwindcss from '@tailwindcss/vite'
import { viteSingleFile } from 'vite-plugin-singlefile'

// 打包为单页，交给 WebView2 直接加载，无需 HTTP 服务和外部 CDN。
export default defineConfig({
  plugins: [vue(), tailwindcss(), viteSingleFile()],
  base: './',
  build: { target: 'es2021', modulePreload: false, chunkSizeWarningLimit: 950 },
})
