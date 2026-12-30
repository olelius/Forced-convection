import { createApp } from 'vue'
import App from './App.vue'
import './style.css'
import './dialog.css'
import './compact.css'

// 桌面窗口只显示内联实验界面，拖入文档或链接时不替换本地页面。
for (const event of ['dragover', 'drop']) {
  window.addEventListener(event, e => e.preventDefault())
}
createApp(App).mount('#app')
