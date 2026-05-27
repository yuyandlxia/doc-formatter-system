<template>
  <div id="app-root">
    <AppNav />
    <main class="main-content">
      <router-view v-slot="{ Component }">
        <transition name="fade" mode="out-in">
          <component :is="Component" />
        </transition>
      </router-view>
    </main>
    <footer class="app-footer">
      Pixel icons by Streamline, CC BY 4.0
    </footer>
  </div>
</template>

<script setup>
// 应用外壳：统一放置导航、页面切换动画和页脚署名。
import AppNav from '@/components/AppNav.vue'
</script>

<style>
#app-root {
  position: relative;
  display: flex;
  flex-direction: column;
  min-height: 100vh;
}
.main-content {
  flex: 1;
  padding: 34px 0 72px;
}
.app-footer {
  width: min(1180px, calc(100% - 40px));
  margin: 0 auto;
  padding: 0 0 24px;
  color: var(--text3);
  font-size: 0.72rem;
}
</style>
