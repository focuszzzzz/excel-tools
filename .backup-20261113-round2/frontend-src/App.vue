<template>
  <div class="app-container">
    <header class="app-header">
      <div class="header-content">
        <router-link class="brand" to="/" aria-label="阿飞 Excel 专用工具首页">
          <span class="brand-mark" aria-hidden="true">A<span>1</span></span>
          <span>阿飞<span class="brand-product">Excel专用工具</span></span>
        </router-link>
        <nav class="main-nav" aria-label="主导航">
          <router-link class="nav-link" to="/">Excel工具</router-link>
        </nav>
      </div>
    </header>
    <main class="app-main">
      <router-view />
    </main>
    <footer class="app-footer">阿飞 Excel 专用工具<span aria-hidden="true"> / </span>表格整理工作台</footer>
  </div>
</template>


