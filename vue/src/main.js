import { createApp } from 'vue'
import {
  ArrowDown, ChatDotRound, Close, Delete, DocumentCopy, Download,
  EditPen, FolderOpened, List, Money, Promotion, Refresh,
  UploadFilled, User
} from '@element-plus/icons-vue'
import axios from 'axios'
import App from './App.vue'
import router from './router'
import { getDeviceId } from './utils/deviceId'

// 全局请求拦截器：附加设备号（任务中心多浏览器隔离；后端兼容缺失头）
axios.interceptors.request.use(config => {
  config.headers['X-Device-Id'] = getDeviceId()
  return config
})

const app = createApp(App)
app.use(router)
// 按需注册实际用到的图标
const icons = {
  ArrowDown, ChatDotRound, Close, Delete, DocumentCopy, Download,
  EditPen, FolderOpened, List, Money, Promotion, Refresh,
  UploadFilled, User
}
for (const [key, component] of Object.entries(icons)) {
  app.component(key, component)
}
app.mount('#app')
