import { createApp } from 'vue'
import { createPinia } from 'pinia'
import App from './App.vue'
import router from './router'
import './assets/main.css'

// 前端应用入口：挂载 Vue、Pinia 状态管理和页面路由。
const app = createApp(App)
app.use(createPinia())
app.use(router)
app.mount('#app')
