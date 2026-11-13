<template>
  <div class="buddy" :class="{ 'buddy-sm': small, 'is-hot': hovering }">
    <div
      class="bubble"
      :class="{ 'is-on': showBubble }"
      role="status"
      @click="onClick"
      @mouseenter="onEnter"
      @mouseleave="onLeave"
    >{{ lineText }}</div>
    <button
      type="button"
      class="buddy-figure"
      :class="{ 'is-out': fading }"
      :aria-label="ariaLabel"
      @click="onClick"
      @mouseenter="onEnter"
      @mouseleave="onLeave"
    >
      <img :src="pose.src" alt="" draggable="false" />
    </button>
  </div>
</template>

<script setup>
import { computed, onMounted, onUnmounted, ref, watch } from 'vue'
import wave from '../../../design/img/afei-v5-wave.png'
import sleep from '../asset/afei/afei-sleep.jpg'
import doze from '../asset/afei/afei-doze.jpg'
import pack from '../asset/afei/afei-pack.jpg'
import thumbsup from '../asset/afei/afei-thumbsup.jpg'
import think from '../asset/afei/afei-think.jpg'
import betel from '../asset/afei/afei-betel.jpg'
import smoke from '../asset/afei/afei-smoke.jpg'
import lol from '../asset/afei/afei-lol.jpg'

const props = defineProps({
  mode: { type: String, required: true },
  small: { type: Boolean, default: false },
  processing: { type: Boolean, default: false },
  succeeded: { type: Boolean, default: false },
})

const POSES = {
  wave: { src: wave, name: '招手', line: '你好呀，表格交给我吧～' },
  think: { src: think, name: '思考', line: '让我看看怎么排…' },
  pack: { src: pack, name: '打包', line: '单子来了就装箱～' },
  thumbsup: { src: thumbsup, name: '点赞', line: '搞定！这份没问题' },
  lol: { src: lol, name: '打游戏', line: '你先传表，我先上把分' },
  doze: { src: doze, name: '打盹', line: '还在转的话，我先眯一下…' },
  sleep: { src: sleep, name: '睡觉', line: '你先忙，我睡一会儿' },
  betel: { src: betel, name: '吃槟榔', line: '先嚼一口，马上帮你处理' },
  smoke: { src: smoke, name: '抽烟', line: '你先传文件，我抽一口就来' },
}

const GREETINGS = {
  pdd: '把表格交给我吧～',
  'merge-product-details': '多张表也可以一起丢给我～',
  'merged-order-tracking': '导出表和原单都给我，我来对单号',
  'split-order-packs': '告诉我每包几份，我来帮你拆',
}

const CLICK_POSES = ['wave', 'think', 'pack', 'thumbsup', 'lol', 'doze', 'sleep']
const RARE_POSES = ['betel', 'smoke']

const poseId = ref(Math.random() < 0.7 ? 'wave' : 'think')
const lineText = ref(GREETINGS[props.mode] || POSES.wave.line)
const fading = ref(false)
const hovering = ref(false)
const bubbleOn = ref(true)

const pose = computed(() => POSES[poseId.value])
const showBubble = computed(() => bubbleOn.value || hovering.value)
const ariaLabel = computed(() => `阿飞，${pose.value.name}。${lineText.value}。点击换个动作`)

let hideTimer = 0
let longTimer = 0
let idleTimer = 0
let fadeTimer = 0

const waitReduce = () => window.matchMedia('(prefers-reduced-motion: reduce)').matches

const pick = (pool) => {
  const options = pool.filter(id => id !== poseId.value)
  const list = options.length ? options : pool
  return list[Math.floor(Math.random() * list.length)]
}

const scheduleBubbleHide = () => {
  window.clearTimeout(hideTimer)
  hideTimer = window.setTimeout(() => {
    bubbleOn.value = false
  }, 4500)
}

const applyPose = (id, line) => {
  window.clearTimeout(fadeTimer)
  const commit = () => {
    poseId.value = id
    lineText.value = line
    bubbleOn.value = true
    fading.value = false
    scheduleBubbleHide()
  }
  if (waitReduce() || id === poseId.value) {
    commit()
    return
  }
  fading.value = true
  fadeTimer = window.setTimeout(commit, 160)
}

const armIdle = () => {
  window.clearTimeout(idleTimer)
  const wait = 20000 + Math.random() * 10000
  idleTimer = window.setTimeout(() => {
    if (props.processing || !props.succeeded) return
    const id = pick(['doze', 'sleep'])
    applyPose(id, POSES[id].line)
  }, wait)
}

const enterWelcome = () => {
  window.clearTimeout(longTimer)
  window.clearTimeout(idleTimer)
  const id = Math.random() < 0.7 ? 'wave' : 'think'
  applyPose(id, GREETINGS[props.mode] || POSES.wave.line)
}

const enterProcessing = () => {
  window.clearTimeout(idleTimer)
  window.clearTimeout(longTimer)
  const id = pick(['think', 'pack', 'lol'])
  applyPose(id, POSES[id].line)
  longTimer = window.setTimeout(() => {
    if (!props.processing) return
    const next = pick(['lol', 'doze'])
    applyPose(next, POSES[next].line)
  }, 8000)
}

const enterSuccess = () => {
  window.clearTimeout(longTimer)
  applyPose('thumbsup', POSES.thumbsup.line)
  armIdle()
}

const onClick = () => {
  const rare = Math.random() < 0.2
  const id = rare ? pick(RARE_POSES) : pick(CLICK_POSES)
  const line = id === 'wave'
    ? (lineText.value === POSES.wave.line ? (GREETINGS[props.mode] || POSES.wave.line) : POSES.wave.line)
    : POSES[id].line
  applyPose(id, line)
  if (props.succeeded && !props.processing) armIdle()
}

const onEnter = () => {
  hovering.value = true
}

const onLeave = (event) => {
  const next = event.relatedTarget
  if (next instanceof Node && event.currentTarget.parentElement?.contains(next)) return
  hovering.value = false
}

const onPageActivity = (event) => {
  const buddy = document.querySelector('.buddy')
  if (buddy?.contains(event.target)) return
  if (props.processing || !props.succeeded) return
  if (poseId.value === 'doze' || poseId.value === 'sleep') {
    applyPose('thumbsup', POSES.thumbsup.line)
  }
  armIdle()
}

watch(() => props.processing, (processing, wasProcessing) => {
  if (processing && !wasProcessing) enterProcessing()
  else if (!processing && props.succeeded) enterSuccess()
  else if (!processing && wasProcessing) enterWelcome()
})

watch(() => props.mode, () => {
  enterWelcome()
})

Object.values(POSES).forEach((item) => {
  const image = new Image()
  image.src = item.src
})

onMounted(() => {
  scheduleBubbleHide()
  document.addEventListener('pointerdown', onPageActivity)
  document.addEventListener('keydown', onPageActivity)
})

onUnmounted(() => {
  window.clearTimeout(hideTimer)
  window.clearTimeout(longTimer)
  window.clearTimeout(idleTimer)
  window.clearTimeout(fadeTimer)
  document.removeEventListener('pointerdown', onPageActivity)
  document.removeEventListener('keydown', onPageActivity)
})
</script>
