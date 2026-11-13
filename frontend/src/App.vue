<template>
  <div class="shell">
    <header class="header">
      <router-link class="brand" to="/" aria-label="阿飞 Excel 专用工具首页">
        <img class="brand-avatar" :src="avatar" alt="阿飞" />
        <div class="brand-name">阿飞<span>Excel 专用工具</span></div>
      </router-link>
      <router-link class="nav-pill" to="/">Excel 工具</router-link>
    </header>
    <main class="main">
      <router-view />
    </main>
    <footer class="footer"><span>阿飞 Excel 专用工具 / 表格整理工作台</span></footer>
  </div>
</template>

<script setup>
import avatar from '../../design/img/afei-avatar.png'
</script>
