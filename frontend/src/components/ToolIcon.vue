<template>
  <svg v-if="name === 'pdd'" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" aria-hidden="true">
    <path d="M8 4h7l5 5v11H8z" />
    <path d="M15 4v5h5" />
    <path d="M9 14h6M9 18h4" />
  </svg>
  <svg v-else-if="name === 'merge'" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" aria-hidden="true">
    <rect x="3" y="7" width="10" height="12" rx="2" />
    <rect x="11" y="4" width="10" height="12" rx="2" />
  </svg>
  <svg v-else-if="name === 'tracking'" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" aria-hidden="true">
    <path d="M4 12h10" />
    <path d="M10 6l6 6-6 6" />
    <rect x="16" y="6" width="4" height="12" rx="1" />
  </svg>
  <svg v-else viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" aria-hidden="true">
    <path d="M4 7h16M4 17h16" />
    <path d="M8 7c2 2.5 2 7.5 0 10M16 7c-2 2.5-2 7.5 0 10" />
  </svg>
</template>

<script setup>
defineProps({
  name: { type: String, required: true },
})
</script>
