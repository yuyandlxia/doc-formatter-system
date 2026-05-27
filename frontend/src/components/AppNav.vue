<template>
  <!-- 顶部导航：贯穿答辩演示的三个主要入口。 -->
  <nav class="nav">
    <div class="nav-inner">
      <router-link to="/" class="nav-brand">
        <img src="@/assets/icons/pixel-open-book.png" alt="" class="brand-icon" />
        <span class="brand-text">文档结构化排版台</span>
      </router-link>
      <div class="nav-links">
        <router-link to="/" class="nav-link">概览</router-link>
        <router-link to="/documents" class="nav-link">文档</router-link>
        <router-link to="/templates" class="nav-link">模板</router-link>
      </div>
    </div>
  </nav>
</template>

<style scoped>
.nav { position: sticky; top: 0; z-index: 100; background: rgba(255,252,246,0.72); border-bottom: 1px solid rgba(43,62,72,0.10); backdrop-filter: blur(24px) saturate(1.15); }
.nav-inner { width: min(1180px, calc(100% - 40px)); margin: 0 auto; min-height: 66px; display: flex; align-items: center; justify-content: space-between; gap: 18px; }
.nav-brand { display: flex; align-items: center; gap: 10px; color: var(--text); text-decoration: none; min-width: 0; }
.brand-icon { width: 34px; height: 34px; image-rendering: pixelated; }
.brand-text { font-size: 1.02rem; font-weight: 800; white-space: nowrap; }
.nav-links { display: flex; align-items: center; gap: 6px; padding: 4px; border: 1px solid rgba(43,62,72,0.10); border-radius: 999px; background: rgba(255,252,246,0.62); }
.nav-link { min-width: 68px; padding: 7px 14px; border-radius: 999px; color: var(--text2); font-size: 0.88rem; font-weight: 700; text-align: center; text-decoration: none; }
.nav-link:hover, .nav-link.router-link-active { color: var(--text); background: rgba(36,92,115,0.10); }
@media (max-width: 640px) { .nav-inner { width: min(100% - 24px, 1180px); min-height: 60px; } .brand-text { display: none; } .nav-links { flex: 1; justify-content: flex-end; background: transparent; border: 0; } .nav-link { min-width: auto; padding: 6px 10px; } }
</style>
