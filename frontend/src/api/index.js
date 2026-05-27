import axios from 'axios'

const api = axios.create({
  baseURL: '/api',
  timeout: 60000,
})

// 前端接口模块。
// 统一封装所有后端请求，让页面层只表达“上传、分析、修正、导出、管理模板”等业务动作。
// 这样后端路径或传参格式变化时，只需要调整这里，不必逐个修改 Vue 页面。
export const documentApi = {
  // 文档管理：上传原稿 Word，并在后端建立 documents 记录。
  upload(file) {
    const form = new FormData()
    form.append('file', file)
    return api.post('/documents/upload', form, {
      headers: { 'Content-Type': 'multipart/form-data' },
    })
  },

  list(skip = 0, limit = 20) {
    return api.get('/documents/', { params: { skip, limit } })
  },

  // 文档详情：返回文档基本信息和 doc_elements 结构识别结果。
  get(id) {
    return api.get(`/documents/${id}`)
  },

  delete(id) {
    return api.delete(`/documents/${id}`)
  },

  analyze(id) {
    return api.post(`/documents/${id}/analyze`)
  },

  // 人工复核：保存用户在编辑器中修正后的元素类型或内容。
  updateElement(docId, elemId, data) {
    return api.patch(`/documents/${docId}/elements/${elemId}`, data)
  },

  // 自动排版：使用内置模板生成 Word，返回 blob 文件流。
  format(docId, template, customRules = null) {
    return api.post(
      `/documents/${docId}/format`,
      { doc_id: docId, template, custom_rules: customRules },
      { responseType: 'blob' }
    )
  },

  // 自动排版：使用自定义模板生成 Word。
  formatWithCustomTemplate(docId, customTemplateId) {
    return api.post(
      `/documents/${docId}/format`,
      { doc_id: docId, template: 'academic', custom_template_id: customTemplateId },
      { responseType: 'blob' }
    )
  },

  templates() {
    return api.get('/documents/templates/list')
  },

  // 模板管理：上传 Word 样例模板，由后端抽取样式规则。
  uploadTemplate(file, name = '') {
    const form = new FormData()
    form.append('file', file)
    if (name) form.append('name', name)
    return api.post('/templates/upload', form, {
      headers: { 'Content-Type': 'multipart/form-data' },
    })
  },

  // 模板管理：把文字版排版要求解析成可复用模板。
  createTextTemplate(name, content) {
    return api.post('/templates/text', { name, content })
  },

  listTemplates() {
    return api.get('/templates/')
  },

  getTemplate(id) {
    return api.get(`/templates/${id}`)
  },

  deleteTemplate(id) {
    return api.delete(`/templates/${id}`)
  },
}

export default api
