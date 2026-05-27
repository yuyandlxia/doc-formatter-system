<template>
  <div class="container editor-page">
    <div class="page-header">
      <router-link :to="'/analyze/' + route.params.id" class="back-link">返回分析</router-link>
      <div class="header-row">
        <div>
          <h1>结构校对</h1>
          <p class="sub">逐段确认标签。只改有问题的段落，避免把排版错误带到导出文件里。</p>
        </div>
        <div class="header-actions">
          <span class="edit-count" v-if="editCount">已修改 {{ editCount }} 处</span>
          <router-link :to="'/export/' + route.params.id" class="btn btn-primary btn-sm">生成文档</router-link>
        </div>
      </div>
    </div>

    <div v-if="store.loading" class="loading-box glass">
      <div class="spinner"></div>
      <span>加载中...</span>
    </div>

    <div v-else-if="!elements.length" class="empty-state glass">
      <p>暂无识别结果，请先进行结构分析。</p>
      <router-link :to="'/analyze/' + route.params.id" class="btn btn-primary">去分析</router-link>
    </div>

    <div v-else class="editor-layout">
      <aside class="filter-panel glass">
        <button
          v-for="ft in filterOptions"
          :key="ft.value"
          class="filter-btn"
          :class="{ active: activeFilter === ft.value }"
          @click="activeFilter = ft.value"
        >
          {{ ft.label }}
        </button>
      </aside>

      <section class="elem-list glass">
        <div
          v-for="elem in filteredElements"
          :key="elem.id"
          class="elem-row"
          :class="{ 'is-manual': elem.is_manual, 'low-conf': isLowConfidence(elem) }"
        >
          <div class="elem-index">{{ elem.element_index }}</div>
          <div class="elem-content" :title="displayContent(elem)">{{ displayContent(elem) }}</div>
          <div class="elem-controls">
            <span class="conf-pill" :title="'当前标签置信度 ' + confidenceLabel(elem)">
              <span class="conf-dot" :style="{ background: confColor(elem.confidence) }"></span>
              <span class="conf-text">{{ confidenceLabel(elem) }}</span>
            </span>

            <details class="candidate-menu" v-if="candidateScores(elem).length">
              <summary>候选</summary>
              <div class="candidate-popover">
                <div v-for="item in candidateScores(elem)" :key="item.type" class="candidate-row">
                  <span class="candidate-type">{{ typeLabel(item.type) }}</span>
                  <span class="candidate-bar"><span :style="{ width: item.percent + '%' }"></span></span>
                  <span class="candidate-percent">{{ item.percent }}%</span>
                </div>
              </div>
            </details>

            <select class="type-select" :value="elem.element_type" @change="onTypeChange(elem, $event.target.value)">
              <option v-for="t in typeOptions" :key="t.value" :value="t.value">{{ t.label }}</option>
            </select>
            <span v-if="elem.is_manual" class="manual-badge">已修正</span>
          </div>
        </div>
      </section>
    </div>
  </div>
</template>

<script setup>
// 结构校对页：展示识别后的每个元素，支持按类型过滤并人工修正标签。
import { ref, computed, onMounted } from 'vue'
import { useRoute } from 'vue-router'
import { useDocumentStore } from '@/stores/document'

const route = useRoute()
const store = useDocumentStore()
const activeFilter = ref('all')
const editCount = ref(0)

onMounted(() => store.fetchDocument(route.params.id))

const elements = computed(() => store.currentDoc?.elements || [])
const filteredElements = computed(() => {
  if (activeFilter.value === 'all') return elements.value
  if (activeFilter.value === 'manual') return elements.value.filter(e => e.is_manual)
  if (activeFilter.value === 'lowconf') return elements.value.filter(isLowConfidence)
  return elements.value.filter(e => e.element_type === activeFilter.value)
})

// 左侧筛选项帮助答辩时快速定位低置信度段落和关键结构类型。
const filterOptions = [
  { value: 'all', label: '全部' },
  { value: 'manual', label: '已修正' },
  { value: 'lowconf', label: '低置信度' },
  { value: 'heading1', label: '一级标题' },
  { value: 'heading2', label: '二级标题' },
  { value: 'paragraph', label: '正文' },
  { value: 'table', label: '表格' },
  { value: 'figure', label: '图片' },
  { value: 'reference', label: '参考文献' },
]

// 下拉框中的类型必须与后端 ElementType 枚举保持一致。
const typeOptions = [
  { value: 'title', label: '主标题' },
  { value: 'english_title', label: '英文标题' },
  { value: 'author', label: '作者' },
  { value: 'affiliation', label: '单位' },
  { value: 'date', label: '日期' },
  { value: 'abstract', label: '摘要' },
  { value: 'keywords', label: '关键词' },
  { value: 'heading1', label: '一级标题' },
  { value: 'heading2', label: '二级标题' },
  { value: 'heading3', label: '三级标题' },
  { value: 'heading4', label: '四级标题' },
  { value: 'paragraph', label: '正文段落' },
  { value: 'list_item', label: '列表项' },
  { value: 'formula', label: '公式' },
  { value: 'table', label: '表格' },
  { value: 'figure', label: '图片' },
  { value: 'table_caption', label: '表格标题' },
  { value: 'figure_caption', label: '图片标题' },
  { value: 'reference', label: '参考文献' },
  { value: 'unknown', label: '未知' },
]

const typeLabels = Object.fromEntries(typeOptions.map(item => [item.value, item.label]))

async function onTypeChange(elem, newType) {
  // 人工修正会写回数据库，导出时以后端保存的标签为准。
  await store.updateElement(store.currentDoc.id, elem.id, { element_type: newType })
  editCount.value += 1
}

function confidenceValue(confidence) {
  const value = Number(confidence)
  return Number.isFinite(value) ? Math.min(1, Math.max(0, value)) : null
}

function confidencePercent(elem) {
  const value = confidenceValue(elem?.confidence)
  return value === null ? null : Math.round(value * 100)
}

function confidenceLabel(elem) {
  const percent = confidencePercent(elem)
  return percent === null ? '暂无' : `${percent}%`
}

function isLowConfidence(elem) {
  const value = confidenceValue(elem?.confidence)
  return value !== null && value < 0.7
}

function confColor(confidence) {
  const value = confidenceValue(confidence)
  if (value === null) return 'var(--text3)'
  if (value >= 0.85) return 'var(--success)'
  if (value >= 0.65) return 'var(--warning)'
  return 'var(--danger)'
}

function candidateScores(elem) {
  // 后端会保存候选标签概率；前端只取前几名用于解释模型判断。
  const scores = elem?.confidence_scores || {}
  const entries = Object.entries(scores)
    .map(([type, value]) => ({ type, value: confidenceValue(value) }))
    .filter(item => item.value !== null)

  if (!entries.some(item => item.type === elem?.element_type)) {
    const current = confidenceValue(elem?.confidence)
    if (current !== null) entries.push({ type: elem.element_type, value: current })
  }

  return entries
    .sort((a, b) => b.value - a.value)
    .slice(0, 6)
    .map(item => ({ ...item, percent: Math.round(item.value * 100) }))
}

function typeLabel(type) {
  return typeLabels[type] || type
}

function displayContent(elem) {
  if (elem.element_type === 'table') {
    try {
      const t = JSON.parse(elem.content)
      return `表格 ${t.rows || 0}x${t.cols || 0}`
    } catch (_) {
      return '表格'
    }
  }
  if (elem.element_type === 'figure') {
    try {
      const f = JSON.parse(elem.content)
      return `图片 ${f.filename || ''}`
    } catch (_) {
      return '图片'
    }
  }
  return elem.content
}
</script>

<style scoped>
.editor-page{display:grid;gap:22px}.header-row{display:flex;align-items:flex-end;justify-content:space-between;gap:18px}.header-actions{display:flex;align-items:center;gap:12px;flex-wrap:wrap}.edit-count{color:var(--accent);font-family:var(--font-mono);font-size:.82rem}.loading-box,.empty-state{padding:34px}.loading-box{display:flex;align-items:center;gap:12px;color:var(--text2)}.empty-state{display:grid;place-items:center;gap:14px;color:var(--text2)}.editor-layout{display:grid;grid-template-columns:180px minmax(0,1fr);gap:16px;align-items:start}.filter-panel{position:sticky;top:86px;display:grid;gap:8px;padding:12px}.filter-btn{min-height:36px;padding:7px 12px;border:1px solid transparent;border-radius:8px;background:transparent;color:var(--text2);cursor:pointer;text-align:left}.filter-btn:hover,.filter-btn.active{background:rgba(36,92,115,.10);border-color:rgba(36,92,115,.18);color:var(--text)}.elem-list{display:grid;gap:8px;padding:12px;max-height:calc(100vh - 130px);overflow:auto}.elem-row{display:grid;grid-template-columns:52px minmax(0,1fr) auto;gap:12px;align-items:center;padding:12px 14px;border:1px solid var(--border);border-radius:10px;background:rgba(255,252,246,.58)}.elem-row:hover{border-color:rgba(36,92,115,.24);background:rgba(255,252,246,.72)}.elem-row.is-manual{border-left:3px solid var(--accent)}.elem-row.low-conf{border-left:3px solid var(--warning)}.elem-index{color:var(--text3);font-family:var(--font-mono);font-size:.78rem;text-align:right}.elem-content{overflow:hidden;text-overflow:ellipsis;white-space:nowrap;font-size:.92rem}.elem-controls{display:flex;align-items:center;gap:8px;flex-wrap:wrap;justify-content:flex-end}.conf-pill{display:inline-flex;align-items:center;gap:6px;min-width:58px;color:var(--text2);font-family:var(--font-mono);font-size:.76rem}.conf-dot{width:9px;height:9px;border-radius:999px;flex-shrink:0}.candidate-menu{position:relative}.candidate-menu summary{list-style:none;min-height:32px;display:flex;align-items:center;padding:3px 10px;border:1px solid var(--border);border-radius:8px;background:rgba(255,252,246,.92);color:var(--text2);font-size:.78rem;cursor:pointer}.candidate-menu summary::-webkit-details-marker{display:none}.candidate-popover{position:absolute;right:0;top:38px;z-index:8;display:grid;gap:8px;width:250px;padding:12px;border:1px solid var(--border);border-radius:8px;background:rgba(255,252,246,.98);box-shadow:0 18px 38px rgba(56,46,35,.16)}.candidate-row{display:grid;grid-template-columns:72px minmax(0,1fr) 38px;align-items:center;gap:8px;color:var(--text2);font-size:.76rem}.candidate-type{overflow:hidden;text-overflow:ellipsis;white-space:nowrap}.candidate-bar{height:6px;border-radius:999px;background:rgba(36,92,115,.12);overflow:hidden}.candidate-bar span{display:block;height:100%;border-radius:inherit;background:var(--accent)}.candidate-percent{font-family:var(--font-mono);text-align:right;color:var(--text)}.type-select{min-height:32px;border:1px solid var(--border);border-radius:8px;padding:3px 10px;background:rgba(255,252,246,.92);color:var(--text);cursor:pointer}.type-select:focus{outline:1px solid var(--accent)}.manual-badge{padding:2px 8px;border-radius:999px;background:rgba(36,92,115,.10);color:var(--accent);font-size:.72rem}@media(max-width:820px){.header-row{align-items:flex-start;flex-direction:column}.editor-layout{grid-template-columns:1fr}.filter-panel{position:static;display:flex;flex-wrap:wrap}.filter-btn{text-align:center}.elem-list{max-height:none}.elem-row{grid-template-columns:40px minmax(0,1fr)}.elem-controls{grid-column:2;justify-content:flex-start}.candidate-popover{left:0;right:auto}}
</style>
