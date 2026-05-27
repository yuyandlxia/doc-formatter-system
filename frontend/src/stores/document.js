import { defineStore } from 'pinia'
import { ref } from 'vue'
import { documentApi } from '@/api'

// 文档状态管理模块。
// 集中维护文档列表、当前文档详情、上传/分析 loading 状态和错误信息。
// 多个页面共享这份状态，避免“列表显示已完成，但详情页仍是分析中”这类状态不同步问题。
export const useDocumentStore = defineStore('document', () => {
  const documents = ref([])
  const currentDoc = ref(null)
  const loading = ref(false)
  const analyzing = ref(false)
  const error = ref(null)
  const activePolls = new Map()

  // 将详情轮询结果同步回列表和当前详情，避免页面间状态不一致。
  function syncDocument(doc) {
    const idx = documents.value.findIndex(d => d.id === doc.id)
    if (idx >= 0) documents.value[idx] = doc
    if (currentDoc.value?.id === doc.id) currentDoc.value = doc
  }

  function isFinished(status) {
    return status === 'analyzed' || status === 'done' || status === 'error'
  }

  async function fetchDocuments() {
    loading.value = true
    error.value = null
    try {
      const res = await documentApi.list()
      documents.value = res.data
    } catch (e) {
      error.value = e.message
    } finally {
      loading.value = false
    }
  }

  async function fetchDocument(id) {
    loading.value = true
    error.value = null
    try {
      const res = await documentApi.get(id)
      currentDoc.value = res.data
      return res.data
    } catch (e) {
      error.value = e.message
      return null
    } finally {
      loading.value = false
    }
  }

  async function uploadDocument(file) {
    loading.value = true
    error.value = null
    try {
      const res = await documentApi.upload(file)
      documents.value.unshift(res.data)
      return res.data
    } catch (e) {
      error.value = e.response?.data?.detail || e.message
      return null
    } finally {
      loading.value = false
    }
  }

  async function deleteDocument(id) {
    try {
      await documentApi.delete(id)
      documents.value = documents.value.filter(d => d.id !== id)
      if (currentDoc.value?.id === id) currentDoc.value = null
    } catch (e) {
      error.value = e.message
    }
  }

  async function analyzeDocument(id) {
    analyzing.value = true
    error.value = null
    try {
      // 后端分析是异步任务，提交成功后马上进入轮询，直到 analyzed/done/error。
      const res = await documentApi.analyze(id)
      if (res.data?.status) syncDocument(res.data)
      return await pollStatus(id)
    } catch (e) {
      error.value = e.response?.data?.detail || e.message
      return null
    } finally {
      analyzing.value = false
    }
  }

  // 分析任务在后端异步执行，前端通过轮询保持进度和结果同步。
  async function pollStatus(id, options = {}) {
    const { interval = 2000, immediate = false } = options
    if (activePolls.has(id)) return activePolls.get(id)

    const polling = (async () => {
      let firstRun = true
      while (true) {
        if (!firstRun || !immediate) await new Promise(r => setTimeout(r, interval))
        firstRun = false

        if (document.hidden) {
          await new Promise(r => setTimeout(r, interval))
          continue
        }

        try {
          const res = await documentApi.get(id)
          const doc = res.data
          syncDocument(doc)
          if (doc.status === 'error') error.value = '分析失败，请重试'
          if (isFinished(doc.status)) return doc
        } catch (e) {
          error.value = e.response?.data?.detail || e.message || '状态同步失败，正在重试'
        }
      }
    })()

    activePolls.set(id, polling)
    try {
      return await polling
    } finally {
      activePolls.delete(id)
    }
  }

  function watchAnalyzingDocuments() {
    for (const doc of documents.value) {
      if (doc.status === 'analyzing') pollStatus(doc.id, { immediate: true })
    }
  }

  async function refreshAnalyzingDocuments() {
    await fetchDocuments()
    watchAnalyzingDocuments()
  }

  async function updateElement(docId, elemId, data) {
    try {
      await documentApi.updateElement(docId, elemId, data)
      if (currentDoc.value?.id === docId) {
        // 后端保存成功后同步更新本地元素，编辑器无需整页重新加载。
        const elem = currentDoc.value.elements.find(e => e.id === elemId)
        if (elem) {
          elem.element_type = data.element_type
          if (data.content !== undefined) elem.content = data.content
          elem.is_manual = true
        }
      }
    } catch (e) {
      error.value = e.response?.data?.detail || e.message
    }
  }

  return {
    documents,
    currentDoc,
    loading,
    analyzing,
    error,
    fetchDocuments,
    fetchDocument,
    uploadDocument,
    deleteDocument,
    analyzeDocument,
    pollStatus,
    watchAnalyzingDocuments,
    refreshAnalyzingDocuments,
    updateElement,
  }
})
