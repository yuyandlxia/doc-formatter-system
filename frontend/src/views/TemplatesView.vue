<template>
  <div class="container templates-page">
    <div class="page-header">
      <span class="eyebrow">TEMPLATES</span>
      <h1>排版模板</h1>
      <p class="sub">维护导出时使用的格式规则。支持上传 .docx 样例模板，也支持粘贴学校文字版排版要求。</p>
    </div>

    <div class="create-grid">
      <div
        class="upload-zone glass"
        :class="{ dragover: isDragging }"
        @dragover.prevent="isDragging = true"
        @dragleave="isDragging = false"
        @drop.prevent="onDrop"
        @click="$refs.fileInput.click()"
      >
        <input ref="fileInput" type="file" accept=".docx" hidden @change="onFileChange" />
        <img src="@/assets/icons/pixel-draw-content.png" alt="" class="upload-icon" />
        <div>
          <h2>上传样例模板</h2>
          <p>读取已配置好的标题、正文、图表注和参考文献样式。</p>
        </div>
        <div v-if="uploading" class="upload-loading"><div class="spinner"></div><span>解析中...</span></div>
      </div>

      <div class="text-rule-panel glass">
        <div class="text-rule-head">
          <div>
            <h2>粘贴文字规则</h2>
            <p>适合“页边距、正文宋体小四、1.5 倍行距”等学校格式说明。</p>
          </div>
          <button class="btn btn-secondary btn-sm" @click="fillExample">示例</button>
        </div>
        <input v-model="textTemplateName" class="name-input" placeholder="模板名称，如：学校论文格式" />
        <textarea v-model="textRules" class="rules-textarea" placeholder="粘贴页面设置、标题样式、正文格式、图表编号、参考文献和页码要求..."></textarea>
        <button class="btn btn-primary text-submit" :disabled="parsingTextRules || textRules.trim().length < 10" @click="createTextTemplate">
          <template v-if="parsingTextRules"><div class="spinner mini"></div> 解析中...</template>
          <template v-else>保存为模板</template>
        </button>
      </div>
    </div>

    <div v-if="error" class="error-bar">{{ error }}</div>
    <div v-if="successMsg" class="success-bar">{{ successMsg }}</div>

    <section class="section">
      <div class="section-head"><h2>内置模板</h2><span>开箱即用的三类排版规范</span></div>
      <div class="tpl-grid">
        <article class="tpl-card glass" v-for="tpl in builtinList" :key="tpl.id">
          <div class="tpl-icon">{{ tplIcon(tpl.id) }}</div>
          <div><div class="tpl-name">{{ tpl.name }}</div><span class="badge-builtin">内置</span></div>
        </article>
      </div>
    </section>

    <section class="section">
      <div class="section-head"><h2>自定义模板</h2><span>{{ customList.length }} 个模板</span></div>
      <div v-if="!customList.length" class="empty-state glass">暂无自定义模板。上传 .docx 或粘贴文字规则后，可在导出时选择使用。</div>
      <div class="tpl-grid" v-else>
        <article class="tpl-card glass custom" v-for="tpl in customList" :key="tpl.id">
          <div class="tpl-icon">{{ tpl.original_name === '文字排版要求' ? '规则' : '自定' }}</div>
          <div class="tpl-info">
            <div class="tpl-name">{{ tpl.name }}</div>
            <div class="tpl-meta"><span>{{ tpl.style_count }} 个样式</span><span>{{ tpl.original_name }}</span></div>
            <div class="tpl-page">页边距：上 {{ tpl.page.top }}cm 下 {{ tpl.page.bottom }}cm 左 {{ tpl.page.left }}cm 右 {{ tpl.page.right }}cm</div>
            <div class="tpl-actions">
              <button class="btn btn-secondary btn-sm" @click.stop="previewTemplate(tpl)">预览样式</button>
              <button class="btn btn-danger btn-sm" @click.stop="deleteTemplate(tpl.id)">删除</button>
            </div>
          </div>
        </article>
      </div>
    </section>

    <div class="modal-overlay" v-if="previewTpl" @click.self="previewTpl = null">
      <div class="modal glass">
        <div class="modal-header"><h3>{{ previewTpl.name }} 样式规则</h3><button class="btn btn-secondary btn-sm" @click="previewTpl = null">关闭</button></div>
        <div class="modal-body">
          <div class="style-row" v-for="(cfg, etype) in previewTpl.styles" :key="etype">
            <span class="style-type">{{ etype }}</span>
            <span class="style-font">{{ cfg.font }} / {{ cfg.font_en }}</span>
            <span class="style-size">{{ cfg.size }}pt</span>
            <span class="style-bold" v-if="cfg.bold">粗体</span>
            <span class="style-align">{{ cfg.align }}</span>
          </div>
        </div>
      </div>
    </div>
  </div>
</template>

<script setup>
// 模板管理页：创建和维护导出时使用的自定义排版规则。
import { ref, onMounted } from 'vue'
import { documentApi } from '@/api'

const isDragging = ref(false)
const uploading = ref(false)
const parsingTextRules = ref(false)
const error = ref('')
const successMsg = ref('')
const previewTpl = ref(null)
const textTemplateName = ref('')
const textRules = ref('')
const builtinList = ref([
  { id: 'academic', name: '学术论文模板' },
  { id: 'official', name: '政府公文模板' },
  { id: 'report', name: '企业报告模板' },
])
const customList = ref([])

onMounted(fetchCustomTemplates)

async function fetchCustomTemplates() {
  try {
    const res = await documentApi.listTemplates()
    customList.value = res.data
  } catch (e) {
    error.value = e.response?.data?.detail || e.message
  }
}

async function onFileChange(e) {
  const file = e.target.files[0]
  if (file) await uploadTemplate(file)
  e.target.value = ''
}

async function onDrop(e) {
  isDragging.value = false
  const file = e.dataTransfer.files[0]
  if (file) await uploadTemplate(file)
}

async function uploadTemplate(file) {
  // 后端会解析 Word 样式，并把抽取出的规则保存到数据库。
  uploading.value = true
  error.value = ''
  successMsg.value = ''
  try {
    const res = await documentApi.uploadTemplate(file)
    customList.value.unshift(res.data)
    successMsg.value = `模板 "${res.data.name}" 上传成功，已提取 ${res.data.style_count} 个样式规则。`
  } catch (e) {
    error.value = e.response?.data?.detail || '模板上传失败'
  } finally {
    uploading.value = false
  }
}

async function createTextTemplate() {
  // 文字规则适合答辩现场临时输入学校格式要求，快速生成模板。
  parsingTextRules.value = true
  error.value = ''
  successMsg.value = ''
  try {
    const res = await documentApi.createTextTemplate(textTemplateName.value, textRules.value)
    customList.value.unshift(res.data)
    successMsg.value = `文字规则模板 "${res.data.name}" 已创建，解析出 ${res.data.style_count} 个样式规则。`
    textTemplateName.value = ''
    textRules.value = ''
  } catch (e) {
    error.value = e.response?.data?.detail || '文字规则解析失败'
  } finally {
    parsingTextRules.value = false
  }
}

async function deleteTemplate(id) {
  if (!confirm('确认删除此模板？')) return
  try {
    await documentApi.deleteTemplate(id)
    customList.value = customList.value.filter(t => t.id !== id)
    successMsg.value = '模板已删除'
  } catch (e) {
    error.value = e.response?.data?.detail || e.message
  }
}

async function previewTemplate(tpl) {
  try {
    const res = await documentApi.getTemplate(tpl.id)
    previewTpl.value = res.data
  } catch (e) {
    error.value = '加载模板详情失败'
  }
}

function fillExample() {
  textTemplateName.value = textTemplateName.value || '学校论文格式'
  textRules.value = `页面设置：A4，页边距上 2.5cm，下 2.5cm，左 3cm，右 2cm。
正文格式：宋体，小四，段前段后 0 行，行距 1.5 倍。
标题格式：标题1 设置为宋体，小三，加粗；标题2 和标题3 按标题样式修改。
自动生成目录，目录层级到三级。
图表编号：题注标签使用“图”和“表”，包含章节号。
公式编号：1 行 3 列无边框表格，公式居中，编号右对齐。
参考文献：悬挂缩进 2 字符。
页码：封面无页码；摘要和目录使用罗马数字；正文使用阿拉伯数字，从 1 开始。`
}

function tplIcon(id) {
  return { academic: '论文', official: '公文', report: '报告' }[id] || '模板'
}
</script>

<style scoped>
.templates-page{display:grid;gap:28px}.eyebrow{color:var(--accent);font-family:var(--font-mono);font-size:.76rem;font-weight:900}.create-grid{display:grid;grid-template-columns:minmax(300px,.9fr) minmax(340px,1.1fr);gap:16px;align-items:stretch}.upload-zone{display:grid;grid-template-columns:auto 1fr auto;align-items:center;gap:20px;padding:30px;cursor:pointer;transition:transform .18s ease,border-color .18s ease}.upload-zone:hover,.upload-zone.dragover{transform:translateY(-2px);border-color:rgba(36,92,115,.30)}.upload-icon{width:64px;height:64px;image-rendering:pixelated}.upload-zone h2,.text-rule-panel h2{font-size:1.35rem}.upload-zone p,.text-rule-panel p{color:var(--text2)}.upload-loading{display:flex;align-items:center;gap:8px;color:var(--text2)}.text-rule-panel{display:grid;gap:12px;padding:22px}.text-rule-head{display:flex;align-items:flex-start;justify-content:space-between;gap:14px}.name-input,.rules-textarea{width:100%;border:1px solid var(--border);border-radius:8px;background:rgba(255,252,246,.72);color:var(--text);font:inherit;outline:none}.name-input{height:40px;padding:0 12px}.rules-textarea{min-height:164px;resize:vertical;padding:12px;line-height:1.55}.name-input:focus,.rules-textarea:focus{border-color:rgba(36,92,115,.42)}.text-submit{justify-self:end;min-width:136px}.mini{width:14px;height:14px}.tpl-icon{display:inline-flex;align-items:center;justify-content:center;border-radius:8px;background:rgba(36,92,115,.10);border:1px solid rgba(36,92,115,.20);color:var(--accent);font-family:var(--font-mono);font-weight:900;width:46px;height:46px;flex-shrink:0;font-size:.82rem}.error-bar,.success-bar{padding:12px 16px;border-radius:8px}.error-bar{border:1px solid rgba(251,113,133,.38);background:rgba(251,113,133,.12);color:#9f1239}.success-bar{border:1px solid rgba(77,128,97,.34);background:rgba(77,128,97,.12);color:#276749}.section{display:grid;gap:14px}.section-head{display:flex;align-items:baseline;justify-content:space-between;gap:12px}.section-head h2{font-size:1.12rem}.section-head span{color:var(--text2);font-size:.86rem}.tpl-grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(280px,1fr));gap:14px}.tpl-card{display:flex;gap:14px;min-height:128px;padding:18px;transition:transform .18s ease,border-color .18s ease}.tpl-card:hover{transform:translateY(-2px);border-color:rgba(36,92,115,.24)}.tpl-card.custom{border-left-color:rgba(36,92,115,.38)}.tpl-info{min-width:0}.tpl-name{font-weight:800;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}.tpl-meta{display:flex;gap:8px;margin-top:4px;color:var(--text2);font-size:.78rem}.tpl-meta span:last-child{white-space:nowrap;overflow:hidden;text-overflow:ellipsis}.tpl-page{margin:8px 0 12px;color:var(--text3);font-size:.75rem}.tpl-actions{display:flex;gap:8px;flex-wrap:wrap}.badge-builtin{display:inline-flex;margin-top:6px;padding:2px 8px;border-radius:999px;background:rgba(255,252,246,.62);color:var(--text2);font-size:.72rem}.empty-state{padding:36px;color:var(--text2)}.modal-overlay{position:fixed;inset:0;z-index:200;display:grid;place-items:center;padding:20px;background:rgba(29,37,44,.35);backdrop-filter:blur(10px)}.modal{width:min(720px,100%);max-height:82vh;display:flex;flex-direction:column}.modal-header{padding:18px 20px;border-bottom:1px solid var(--border);display:flex;justify-content:space-between;gap:14px;align-items:center}.modal-body{padding:16px 20px;overflow:auto;display:grid;gap:6px}.style-row{display:grid;grid-template-columns:110px 1fr auto auto auto;gap:10px;padding:8px 10px;border-radius:8px;background:rgba(255,252,246,.50);font-size:.82rem}.style-type{color:var(--accent);font-family:var(--font-mono)}.style-font{color:var(--text2);overflow:hidden;text-overflow:ellipsis;white-space:nowrap}.style-size{color:var(--text2);font-family:var(--font-mono)}.style-bold{color:var(--accent2)}.style-align{color:var(--text3)}@media(max-width:900px){.create-grid{grid-template-columns:1fr}}@media(max-width:720px){.upload-zone{grid-template-columns:1fr}.section-head,.text-rule-head{align-items:flex-start;flex-direction:column}.style-row{grid-template-columns:1fr}.text-submit{justify-self:stretch}}
</style>
