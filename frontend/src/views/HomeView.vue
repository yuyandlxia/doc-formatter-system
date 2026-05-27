<template>
  <div class="home">
    <section class="hero snap-section">
      <div class="container hero-grid">
        <div class="hero-copy">
          <span class="eyebrow">DOCX PIPELINE</span>
          <h1>把散乱 Word 整理成可交付文档</h1>
          <p>上传原稿，校对结构标签，选择排版模板，然后导出新的 .docx。界面围绕毕业设计演示链路设计，重点是清楚、可控、可复现。</p>
          <div class="hero-actions">
            <router-link to="/documents" class="btn btn-primary">开始处理文档</router-link>
            <router-link to="/templates" class="btn btn-secondary">配置排版模板</router-link>
          </div>
        </div>

        <div class="workspace-card glass">
          <div class="card-top"><span></span><span></span><span></span><strong>今日处理台</strong></div>
          <div class="desk-preview">
            <img src="@/assets/icons/pixel-folder-open.png" alt="" />
            <div><span>当前任务</span><strong>示例文档.docx</strong></div>
          </div>
          <div class="pipeline">
            <div v-for="item in pipeline" :key="item.title" class="pipeline-step">
              <span>{{ item.index }}</span>
              <div><strong>{{ item.title }}</strong><p>{{ item.desc }}</p></div>
            </div>
          </div>
        </div>
      </div>
    </section>

    <section class="container bento-grid snap-section">
      <article class="bento-card large glass">
        <img src="@/assets/icons/pixel-book-library.png" alt="" class="bento-hero-icon" />
        <span class="kicker">WORKFLOW</span>
        <h2>每一步都能被检查</h2>
        <p>系统不会把结果藏在黑盒里。段落标签、置信度、模板选择和导出结果都放在明确的工作流中。</p>
        <div class="mini-tags"><span v-for="tag in tags" :key="tag">{{ tag }}</span></div>
      </article>
      <article class="bento-card glass" v-for="feature in features" :key="feature.title">
        <div class="feature-icon">{{ feature.icon }}</div>
        <h3>{{ feature.title }}</h3>
        <p>{{ feature.desc }}</p>
      </article>
    </section>
  </div>
</template>

<script setup>
// 首页只负责展示系统定位和演示流程，不直接触发后端请求。
const tags = ['FastAPI', 'Vue 3', 'python-docx', 'LLM', '模板规则']
const pipeline = [
  { index: '01', title: '导入原稿', desc: '读取段落、表格和基础样式' },
  { index: '02', title: '标记结构', desc: '区分标题、摘要、正文和文献' },
  { index: '03', title: '人工复核', desc: '集中处理低置信度段落' },
  { index: '04', title: '套用模板', desc: '按目标规范生成 Word 文档' },
]
const features = [
  { icon: 'DOCX', title: '原稿导入', desc: '面向 .docx 文件处理，保留毕业设计演示所需的完整链路。' },
  { icon: 'TAG', title: '标签复核', desc: '每个段落都有类型和置信度，错误位置能直接修。' },
  { icon: 'TPL', title: '模板管理', desc: '内置论文、公文、报告模板，也支持上传自定义 Word 模板。' },
  { icon: 'OUT', title: '结果导出', desc: '按结构标签重新生成规范排版后的 Word 文件。' },
]
</script>

<style scoped>
.home { margin-top: -34px; }
.snap-section { scroll-snap-align: start; }
.hero { min-height: calc(100vh - 66px); display: flex; align-items: center; padding: 76px 0 54px; }
.hero-grid { display: grid; grid-template-columns: minmax(0, 1.08fr) minmax(360px, 0.92fr); gap: clamp(28px, 5vw, 72px); align-items: center; }
.eyebrow,.kicker { display: inline-flex; margin-bottom: 18px; color: var(--accent); font-family: var(--font-mono); font-size: 0.78rem; font-weight: 800; }
.hero h1 { max-width: 820px; font-size: clamp(2.3rem, 6vw, 4.9rem); line-height: 1.04; letter-spacing: 0; }
.hero-copy p { max-width: 660px; margin-top: 24px; color: var(--text2); font-size: 1.08rem; }
.hero-actions { display: flex; gap: 12px; margin-top: 34px; flex-wrap: wrap; }
.workspace-card { padding: 18px; min-height: 500px; }
.card-top { display: flex; align-items: center; gap: 8px; color: var(--text2); font-size: 0.82rem; margin-bottom: 18px; }
.card-top strong { margin-left: auto; color: var(--text); }
.card-top span { width: 10px; height: 10px; border-radius: 999px; background: rgba(43,62,72,0.18); }
.card-top span:first-child { background: #c96f5a; }
.card-top span:nth-child(2) { background: #b58a30; }
.card-top span:nth-child(3) { background: #4d8061; }
.desk-preview { display: flex; align-items: center; gap: 14px; padding: 18px; margin-bottom: 12px; border: 1px solid rgba(181,138,48,0.20); border-radius: 10px; background: rgba(181,138,48,0.08); }
.desk-preview img { width: 52px; height: 52px; image-rendering: pixelated; }
.desk-preview span { display: block; color: var(--text3); font-size: 0.78rem; }
.pipeline { display: grid; gap: 12px; }
.pipeline-step { display: grid; grid-template-columns: 52px 1fr; gap: 14px; padding: 18px; border: 1px solid var(--border); border-radius: 8px; background: rgba(255,252,246,0.58); }
.pipeline-step span { color: var(--accent); font-family: var(--font-mono); font-weight: 900; }
.pipeline-step p { color: var(--text2); font-size: 0.88rem; }
.bento-grid { display: grid; grid-template-columns: repeat(4, minmax(0, 1fr)); gap: 16px; padding: 70px 0 100px; }
.bento-card { min-height: 230px; padding: 24px; border-radius: 14px; }
.bento-card.large { grid-column: span 2; grid-row: span 2; min-height: 476px; display: flex; flex-direction: column; justify-content: flex-end; background: linear-gradient(145deg, rgba(181,138,48,0.12), rgba(36,92,115,0.08)), rgba(255,252,246,0.70); }
.bento-hero-icon { width: 88px; height: 88px; margin-bottom: auto; image-rendering: pixelated; }
.bento-card h2 { font-size: clamp(1.8rem, 3vw, 3rem); line-height: 1.08; }
.bento-card h3 { font-size: 1.12rem; margin: 14px 0 8px; }
.bento-card p { color: var(--text2); }
.feature-icon { display: inline-flex; min-width: 48px; height: 30px; padding: 0 10px; align-items: center; justify-content: center; border-radius: 8px; background: rgba(36,92,115,0.10); border: 1px solid rgba(36,92,115,0.18); color: var(--accent); font-family: var(--font-mono); font-weight: 900; }
.mini-tags { display: flex; gap: 8px; flex-wrap: wrap; margin-top: 24px; }
.mini-tags span { padding: 5px 10px; border-radius: 999px; background: rgba(255,252,246,0.62); color: var(--text2); font-family: var(--font-mono); font-size: 0.76rem; }
@media (max-width: 980px) { .hero-grid { grid-template-columns: 1fr; } .workspace-card { min-height: auto; } .bento-grid { grid-template-columns: repeat(2, minmax(0, 1fr)); } }
@media (max-width: 640px) { .hero { min-height: auto; padding-top: 58px; } .hero-actions .btn { width: 100%; } .bento-grid { grid-template-columns: 1fr; padding-top: 36px; } .bento-card.large { grid-column: auto; min-height: 320px; } }
</style>
