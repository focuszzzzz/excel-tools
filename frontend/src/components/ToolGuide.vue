<template>
    <div class="guide-meta">
      <div><b>读取</b>{{ input }}</div>
      <div><b>输出</b>{{ output }}</div>
    </div>
    <div class="cols" :class="layout">
      <div v-for="column in columns" :key="column[0]" class="col">
        <code>{{ column[0] }}</code>
        <span>{{ column[1] }}</span>
      </div>
    </div>
    <div class="steps">
      <span v-for="(step, index) in steps" :key="`${index}-${step}`" class="step"><i>{{ index + 1 }}</i>{{ step }}</span>
    </div>
    <div class="rules">
      <div class="rules-head">
        <span class="rules-label">
          <svg viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
            <rect x="3.2" y="2.8" width="9.6" height="10.4" rx="1.6" />
            <path d="M6 6.2h4M6 8.5h4M6 10.8h2.4" />
          </svg>
          处理规则
        </span>
        <button type="button" class="rules-more" :aria-expanded="open" @click="open = !open">查看完整规则</button>
      </div>
      <ul>
        <li v-for="rule in rules" :key="rule">{{ rule }}</li>
      </ul>
      <p v-if="open" class="rules-full">{{ description }}</p>
    </div>
</template>

<script setup>
import { ref } from 'vue'

defineProps({
  columns: { type: Array, required: true },
  input: { type: String, required: true },
  output: { type: String, required: true },
  description: { type: String, required: true },
  steps: { type: Array, required: true },
  rules: { type: Array, required: true },
  layout: { type: String, default: '' },
})

const open = ref(false)
</script>
