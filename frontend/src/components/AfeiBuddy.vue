<template>
  <div
    class="buddy"
    :class="{ 'buddy-sm': small, 'is-hot': hovering, 'is-pop': popping }"
  >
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
      :style="{ aspectRatio: frontAspect }"
      :aria-label="ariaLabel"
      @click="onClick"
      @mouseenter="onEnter"
      @mouseleave="onLeave"
    >
      <img
        v-for="layer in layers"
        :key="layer.slot"
        class="buddy-layer"
        :class="{ 'is-front': layer.slot === frontSlot }"
        :src="layer.src"
        alt=""
        draggable="false"
      />
    </button>
  </div>
</template>

<script setup>
import { computed, onMounted, onUnmounted, ref, watch } from 'vue'
import wave from '../asset/afei/afei-wave.png'
import sleep from '../asset/afei/afei-sleep.png'
import doze from '../asset/afei/afei-doze.png'
import pack from '../asset/afei/afei-pack.png'
import thumbsup from '../asset/afei/afei-thumbsup.png'
import think from '../asset/afei/afei-think.png'
import betel from '../asset/afei/afei-betel.png'
import smoke from '../asset/afei/afei-smoke.png'
import lol from '../asset/afei/afei-lol.png'

const props = defineProps({
  mode: { type: String, required: true },
  small: { type: Boolean, default: false },
  processing: { type: Boolean, default: false },
  succeeded: { type: Boolean, default: false },
})

const POSES = {
  wave: { src: wave, aspect: '790 / 929', name: '招手', lines: ['你好呀，表格交给我吧～', '来，表给我就行'] },
  think: { src: think, aspect: '1 / 1', name: '思考', lines: ['让我看看怎么排…', '等我先对一下'] },
  pack: { src: pack, aspect: '1 / 1', name: '打包', lines: ['单子来了就装箱～', '我来装，你先放着'] },
  thumbsup: { src: thumbsup, aspect: '1 / 1', name: '点赞', lines: ['搞定！这份没问题', '可以，这单齐了'] },
  lol: { src: lol, aspect: '1 / 1', name: '打游戏', lines: ['你先传表，我先上把分', '再转一会儿，我先缩着打'] },
  doze: { src: doze, aspect: '1 / 1', name: '打盹', lines: ['还在转的话，我先眯一下…', '有点困了，表好了叫我'] },
  sleep: { src: sleep, aspect: '1 / 1', name: '睡觉', lines: ['你先忙，我睡一会儿', '我先躺一下，有单再叫我'] },
  betel: { src: betel, aspect: '1 / 1', name: '吃槟榔', lines: ['先嚼一口，马上帮你处理', '嚼完这一口就继续'] },
  smoke: { src: smoke, aspect: '1 / 1', name: '抽烟', lines: ['你先传文件，我抽一口就来', '抽完这口就帮你对'] },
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
const lineText = ref(GREETINGS[props.mode] || POSES.wave.lines[0])
const hovering = ref(false)
const bubbleOn = ref(true)
const popping = ref(false)
const frontSlot = ref('a')
const layers = ref([
  { slot: 'a', src: POSES[poseId.value].src, aspect: POSES[poseId.value].aspect },
  { slot: 'b', src: POSES[poseId.value].src, aspect: POSES[poseId.value].aspect },
])

const pose = computed(() => POSES[poseId.value])
const frontAspect = computed(() => layers.value.find((layer) => layer.slot === frontSlot.value).aspect)
const showBubble = computed(() => bubbleOn.value || hovering.value)
const ariaLabel = computed(() => `阿飞，${pose.value.name}。${lineText.value}。点击换个动作`)

let hideTimer = 0
let longTimer = 0
let idleTimer = 0
let fadeTimer = 0
let fadeGen = 0
let fading = false
let queuedSrc = ''
let queuedAspect = ''
let queuedPop = false

const waitReduce = () => window.matchMedia('(prefers-reduced-motion: reduce)').matches

const pick = (pool) => {
  const options = pool.filter((id) => id !== poseId.value)
  const list = options.length ? options : pool
  return list[Math.floor(Math.random() * list.length)]
}

const say = (id) => {
  if (id === 'wave') {
    const greeting = GREETINGS[props.mode] || POSES.wave.lines[0]
    const alt = POSES.wave.lines.find((text) => text !== greeting) || POSES.wave.lines[0]
    return lineText.value === greeting ? alt : greeting
  }
  const options = POSES[id].lines.filter((text) => text !== lineText.value)
  const list = options.length ? options : POSES[id].lines
  return list[Math.floor(Math.random() * list.length)]
}

const scheduleBubbleHide = () => {
  window.clearTimeout(hideTimer)
  hideTimer = window.setTimeout(() => {
    bubbleOn.value = false
  }, 4500)
}

const startFade = () => {
  if (!queuedSrc) {
    fading = false
    return
  }
  const nextSrc = queuedSrc
  const nextAspect = queuedAspect
  const nextPop = queuedPop
  queuedSrc = ''
  queuedAspect = ''
  queuedPop = false
  const front = layers.value.find((layer) => layer.slot === frontSlot.value)
  if (front.src === nextSrc) {
    fading = false
    if (queuedSrc) startFade()
    return
  }
  const back = layers.value.find((layer) => layer.slot !== frontSlot.value)
  back.src = nextSrc
  back.aspect = nextAspect
  fading = true
  popping.value = false
  const gen = ++fadeGen
  requestAnimationFrame(() => {
    requestAnimationFrame(() => {
      if (gen !== fadeGen) return
      frontSlot.value = back.slot
      popping.value = nextPop
      window.clearTimeout(fadeTimer)
      fadeTimer = window.setTimeout(() => {
        if (gen !== fadeGen) return
        fading = false
        popping.value = false
        if (queuedSrc) startFade()
      }, 280)
    })
  })
}

const applyPose = (id, line, pop = false) => {
  const samePose = id === poseId.value
  poseId.value = id
  lineText.value = line
  bubbleOn.value = true
  scheduleBubbleHide()
  if (samePose) return
  const next = POSES[id]
  if (waitReduce()) {
    window.clearTimeout(fadeTimer)
    fadeGen += 1
    fading = false
    queuedSrc = ''
    queuedPop = false
    popping.value = false
    const front = layers.value.find((layer) => layer.slot === frontSlot.value)
    front.src = next.src
    front.aspect = next.aspect
    return
  }
  queuedSrc = next.src
  queuedAspect = next.aspect
  queuedPop = queuedPop || pop
  if (!fading) startFade()
}

const armIdle = () => {
  window.clearTimeout(idleTimer)
  const wait = 20000 + Math.random() * 10000
  idleTimer = window.setTimeout(() => {
    if (props.processing || !props.succeeded) return
    const id = pick(['doze', 'sleep'])
    applyPose(id, say(id))
  }, wait)
}

const enterWelcome = () => {
  window.clearTimeout(longTimer)
  window.clearTimeout(idleTimer)
  const id = Math.random() < 0.7 ? 'wave' : 'think'
  applyPose(id, GREETINGS[props.mode] || POSES.wave.lines[0])
}

const enterProcessing = () => {
  window.clearTimeout(idleTimer)
  window.clearTimeout(longTimer)
  const id = pick(['think', 'pack', 'lol'])
  applyPose(id, say(id))
  longTimer = window.setTimeout(() => {
    if (!props.processing) return
    const next = pick(['lol', 'doze'])
    applyPose(next, say(next))
  }, 8000)
}

const enterSuccess = () => {
  window.clearTimeout(longTimer)
  applyPose('thumbsup', say('thumbsup'))
  armIdle()
}

const onClick = () => {
  const rare = Math.random() < 0.08
  const id = rare ? pick(RARE_POSES) : pick(CLICK_POSES)
  applyPose(id, say(id), true)
  if (props.succeeded && !props.processing) armIdle()
}

const onEnter = () => {
  hovering.value = true
}

const onLeave = (event) => {
  const next = event.relatedTarget
  const buddy = event.currentTarget.closest('.buddy')
  if (next instanceof Node && buddy?.contains(next)) return
  hovering.value = false
}

const onPageActivity = (event) => {
  const buddy = document.querySelector('.buddy')
  if (buddy?.contains(event.target)) return
  if (props.processing || !props.succeeded) return
  if (poseId.value === 'doze' || poseId.value === 'sleep') {
    applyPose('thumbsup', say('thumbsup'))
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
  fadeGen += 1
  document.removeEventListener('pointerdown', onPageActivity)
  document.removeEventListener('keydown', onPageActivity)
})
</script>
