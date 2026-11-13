<template>
  <section class="tool-guide" aria-label="文件格式与处理规则">
    <div class="guide-meta">
      <div><span class="guide-label">读取</span><span>{{ input }}</span></div>
      <div><span class="guide-label">输出</span><span>{{ output }}</span></div>
    </div>
    <div class="column-map" aria-label="Excel 列定义">
      <div v-for="column in columns" :key="column[0]" class="column-cell">
        <code>{{ column[0] }}</code>
        <span>{{ column[1] }}</span>
      </div>
    </div>
    <details class="guide-details">
      <summary>查看完整处理规则</summary>
      <p>{{ description }}</p>
    </details>
  </section>
</template>

<script setup>
defineProps({
  columns: { type: Array, required: true },
  input: { type: String, required: true },
  output: { type: String, required: true },
  description: { type: String, required: true }
})
</script>
