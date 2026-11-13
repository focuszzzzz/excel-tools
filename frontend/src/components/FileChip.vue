<template>
  <div class="filechip">
    <i></i>
    <span :title="name">{{ name }}</span>
    <button type="button" class="filechip-x" :aria-label="`移除 ${name}`" :disabled="disabled" @click="$emit('remove')">
      <svg viewBox="0 0 12 12" aria-hidden="true"><path d="M2.2 2.2l7.6 7.6M9.8 2.2L2.2 9.8" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" /></svg>
    </button>
  </div>
</template>

<script setup>
defineProps({
  name: { type: String, required: true },
  disabled: { type: Boolean, default: false },
})
defineEmits(['remove'])
</script>
