<template>
  <div
    class="drop"
    :class="{ 'is-dragover': dragover, 'is-disabled': disabled }"
    role="button"
    :tabindex="disabled ? -1 : 0"
    :aria-disabled="disabled ? 'true' : 'false'"
    :aria-label="`${lead}，或选择文件。${hint}`"
    @click="open"
    @keydown.enter.prevent="open"
    @keydown.space.prevent="open"
    @dragenter.prevent="setDrag(true)"
    @dragover.prevent="setDrag(true)"
    @dragleave="onDragLeave"
    @drop.prevent="onDrop"
  >
    <input
      ref="inputRef"
      class="visually-hidden"
      type="file"
      accept=".xlsx,.xls"
      :multiple="multiple"
      :disabled="disabled"
      tabindex="-1"
      @change="onChange"
    />
    <span v-if="tagIndex" class="drop-tag"><i>{{ tagIndex }}</i>{{ tagLabel }}</span>
    <svg class="drop-ico" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
      <path d="M12 15V5m0 0L8.5 8.5M12 5l3.5 3.5" />
      <path d="M6 17.5V19a2 2 0 0 0 2 2h8a2 2 0 0 0 2-2v-1.5" />
    </svg>
    <p>{{ lead }}，或 <em>选择文件</em></p>
    <small>{{ hint }}</small>
  </div>
</template>

<script setup>
import { ref } from 'vue'

const props = defineProps({
  lead: { type: String, required: true },
  hint: { type: String, required: true },
  multiple: { type: Boolean, default: false },
  disabled: { type: Boolean, default: false },
  tagIndex: { type: [String, Number], default: '' },
  tagLabel: { type: String, default: '' },
})

const emit = defineEmits(['files'])
const inputRef = ref(null)
const dragover = ref(false)

const setDrag = (active) => {
  if (!props.disabled) dragover.value = active
}

const open = (event) => {
  if (props.disabled || event?.target === inputRef.value) return
  inputRef.value?.click()
}

const onChange = (event) => {
  emit('files', event.target.files)
  event.target.value = ''
}

const onDragLeave = (event) => {
  if (event.currentTarget.contains(event.relatedTarget)) return
  dragover.value = false
}

const onDrop = (event) => {
  dragover.value = false
  if (props.disabled) return
  emit('files', event.dataTransfer?.files)
}
</script>
