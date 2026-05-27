import { createRouter, createWebHistory } from 'vue-router'
import HomeView from '@/views/HomeView.vue'
import DocumentsView from '@/views/DocumentsView.vue'
import AnalyzeView from '@/views/AnalyzeView.vue'
import EditorView from '@/views/EditorView.vue'
import ExportView from '@/views/ExportView.vue'
import TemplatesView from '@/views/TemplatesView.vue'

const routes = [
  // 答辩演示按“上传-分析-复核-导出”的业务链路组织页面。
  { path: '/', name: 'home', component: HomeView },
  { path: '/documents', name: 'documents', component: DocumentsView },
  { path: '/templates', name: 'templates', component: TemplatesView },
  { path: '/analyze/:id', name: 'analyze', component: AnalyzeView },
  { path: '/editor/:id', name: 'editor', component: EditorView },
  { path: '/export/:id', name: 'export', component: ExportView },
]

export default createRouter({
  history: createWebHistory(),
  routes,
})
