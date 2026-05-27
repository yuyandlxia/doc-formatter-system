<template>
  <div class="container documents-page">
    <div class="page-header split">
      <div><span class="eyebrow">FILES</span><h1>原稿列表</h1><p class="sub">这里放待处理的 .docx 原稿。上传后进入结构分析，分析完成后再校对和导出。</p></div>
      <button class="btn btn-secondary btn-sm" @click="store.fetchDocuments()">刷新列表</button>
    </div>
    <div class="upload-zone glass" :class="{ dragover: isDragging }" @dragover.prevent="isDragging = true" @dragleave="isDragging = false" @drop.prevent="onDrop" @click="$refs.fileInput.click()">
      <input ref="fileInput" type="file" accept=".docx" hidden @change="onFileChange" />
      <img src="@/assets/icons/pixel-newspaper.png" alt="" class="upload-mark" />
      <div><h2>导入一份 Word 原稿</h2><p>仅支持 .docx 格式。旧版 .doc 文件请先另存为 .docx。</p></div>
      <div v-if="store.loading" class="upload-loading"><div class="spinner"></div><span>上传中...</span></div>
    </div>
    <div v-if="store.error" class="error-bar">{{ store.error }}</div>
    <section class="docs-panel glass" v-if="store.documents.length">
      <div class="docs-list-header"><strong>共 {{ store.documents.length }} 个文档</strong><span>选择文档继续处理</span></div>
      <transition-group name="slide-up" tag="div" class="doc-cards">
        <article class="doc-card" v-for="doc in store.documents" :key="doc.id">
          <div class="doc-main"><img src="@/assets/icons/pixel-notepad.png" alt="" class="doc-icon" /><div class="doc-info"><div class="doc-name">{{ doc.original_name }}</div><div class="doc-meta"><span class="tag" :class="'badge-' + doc.status">{{ statusLabel(doc.status) }}</span><span>{{ doc.word_count ? doc.word_count.toLocaleString() : 0 }} 字</span><span>{{ formatDate(doc.created_at) }}</span></div></div></div>
          <div class="doc-actions"><button v-if="doc.status === 'uploaded' || doc.status === 'error'" class="btn btn-primary btn-sm" @click="handleAnalyze(doc.id)">开始分析</button><router-link v-if="doc.status === 'analyzed' || doc.status === 'done'" :to="'/editor/' + doc.id" class="btn btn-primary btn-sm">校对结构</router-link><router-link v-if="doc.status === 'analyzed' || doc.status === 'done'" :to="'/export/' + doc.id" class="btn btn-secondary btn-sm">生成文档</router-link><button class="btn btn-danger btn-sm" @click="handleDelete(doc.id)">删除</button></div>
        </article>
      </transition-group>
    </section>
    <div v-else-if="!store.loading" class="empty-state glass"><div class="empty-icon">DOCX</div><p>暂无文档。上传一个 .docx 文件开始完整流程。</p></div>
  </div>
</template>
<script setup>
// 文档管理页：负责上传 .docx、展示文档状态，并把用户引导到分析流程。
import { ref, onMounted, onUnmounted } from 'vue'
import { useRouter } from 'vue-router'
import { useDocumentStore } from '@/stores/document'
const store = useDocumentStore(); const router = useRouter(); const isDragging = ref(false); let listTimer = null
onMounted(async () => { await store.refreshAnalyzingDocuments(); listTimer = setInterval(store.refreshAnalyzingDocuments, 5000) })
onUnmounted(() => { if (listTimer) clearInterval(listTimer) })
async function onFileChange(e) { const file = e.target.files[0]; if (file) await handleUpload(file); e.target.value = '' }
async function onDrop(e) { isDragging.value = false; const file = e.dataTransfer.files[0]; if (file) await handleUpload(file) }
// 上传成功后立即进入结构分析页，保证演示链路连贯。
async function handleUpload(file) { const doc = await store.uploadDocument(file); if (doc) router.push('/analyze/' + doc.id) }
function handleAnalyze(id) { router.push('/analyze/' + id) }
async function handleDelete(id) { if (confirm('确认删除此文档？')) await store.deleteDocument(id) }
function statusLabel(status) { return { uploaded: '待分析', analyzing: '分析中', analyzed: '已分析', done: '已完成', error: '出错' }[status] || status }
function formatDate(value) { return new Date(value).toLocaleString('zh-CN', { month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit' }) }
</script>
<style scoped>
.documents-page { display: grid; gap: 24px; }.split { display: flex; align-items: flex-end; justify-content: space-between; gap: 20px; }.eyebrow { color: var(--accent); font-family: var(--font-mono); font-size: 0.76rem; font-weight: 900; }.upload-zone { position: relative; display: grid; grid-template-columns: auto 1fr auto; align-items: center; gap: 22px; min-height: 190px; padding: 32px; cursor: pointer; overflow: hidden; transition: border-color 0.2s ease, transform 0.2s ease, background 0.2s ease; }.upload-zone::before { content: ""; position: absolute; inset: 12px; border: 1px dashed rgba(43,62,72,0.18); border-radius: 10px; pointer-events: none; }.upload-zone:hover,.upload-zone.dragover { transform: translateY(-2px); border-color: rgba(36,92,115,0.30); background: linear-gradient(145deg, rgba(36,92,115,0.10), rgba(255,252,246,0.54)); }.upload-mark { width: 64px; height: 64px; image-rendering: pixelated; }.upload-zone h2 { font-size: clamp(1.3rem, 2vw, 1.8rem); }.upload-zone p { color: var(--text2); margin-top: 4px; }.upload-loading { display: flex; align-items: center; gap: 8px; color: var(--text2); }.error-bar { padding: 12px 16px; border: 1px solid rgba(251,113,133,0.38); border-radius: 8px; background: rgba(251,113,133,0.12); color: #9f1239; }.docs-panel { padding: 18px; }.docs-list-header { display: flex; align-items: baseline; justify-content: space-between; gap: 16px; margin-bottom: 14px; color: var(--text2); }.docs-list-header strong { color: var(--text); }.doc-cards { display: grid; grid-template-columns: repeat(auto-fit, minmax(330px, 1fr)); gap: 12px; }.doc-card { display: grid; gap: 16px; padding: 18px; border: 1px solid var(--border); border-radius: 12px; background: rgba(255,252,246,0.58); transition: transform 0.18s ease, border-color 0.18s ease; }.doc-card:hover { transform: translateY(-2px); border-color: rgba(36,92,115,0.26); }.doc-main { display: flex; gap: 14px; min-width: 0; }.doc-icon { width: 42px; height: 42px; image-rendering: pixelated; flex-shrink: 0; }.doc-info { min-width: 0; }.doc-name { font-weight: 800; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }.doc-meta { display: flex; flex-wrap: wrap; gap: 8px; margin-top: 8px; color: var(--text2); font-size: 0.82rem; }.doc-actions { display: flex; gap: 8px; flex-wrap: wrap; }.empty-state { min-height: 260px; display: grid; place-items: center; align-content: center; gap: 12px; color: var(--text2); }.empty-icon { display: inline-flex; align-items: center; justify-content: center; width: 82px; height: 48px; border-radius: 8px; color: var(--accent); background: rgba(36,92,115,0.08); border: 1px solid rgba(36,92,115,0.18); font-family: var(--font-mono); font-weight: 900; }@media (max-width: 720px) { .split { align-items: flex-start; flex-direction: column; } .upload-zone { grid-template-columns: 1fr; } .doc-cards { grid-template-columns: 1fr; } }
</style>
