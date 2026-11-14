<template>
  <div class="buddies">
    <div
      class="buddy-flat"
      :class="{ 'is-hot': flatHot, 'is-pop': popping }"
    >
      <div
        class="bubble"
        :class="{ 'is-on': showBubble }"
        role="status"
        @click="onClick"
        @mouseenter="onFlatEnter"
        @mouseleave="onFlatLeave"
      >{{ lineText }}</div>
      <button
        type="button"
        class="buddy-figure"
        :style="{ aspectRatio: frontAspect }"
        :aria-label="flatLabel"
        @click="onClick"
        @mouseenter="onFlatEnter"
        @mouseleave="onFlatLeave"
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

    <div
      v-if="show3d"
      class="buddy-dock"
      :class="{ 'buddy-sm': small, 'is-hot': stageHot }"
    >
      <div class="buddy-moves">
        <button
          type="button"
          class="buddy-move"
          :class="{ 'is-on': moveName === 'Walking' }"
          :aria-pressed="moveName === 'Walking'"
          @click="playMove('Walking')"
          @mouseleave="onDockLeave"
        >走路</button>
        <button
          type="button"
          class="buddy-move"
          :class="{ 'is-on': moveName === 'Running' }"
          :aria-pressed="moveName === 'Running'"
          @click="playMove('Running')"
          @mouseleave="onDockLeave"
        >跑步</button>
      </div>
      <button
        type="button"
        class="buddy-figure buddy-stage"
        aria-label="阿飞。拖动旋转，点击走两步"
        @click="onStageClick"
        @pointerdown="onPointerDown"
        @pointermove="onPointerMove"
        @pointerup="onPointerUp"
        @pointercancel="onPointerCancel"
        @mouseenter="onDockEnter"
        @mouseleave="onDockLeave"
      >
        <AfeiModel ref="stage" :reduced="reduced" @fail="onModelFail" @ready="onModelReady" @done="onMoveDone" />
      </button>
    </div>
  </div>
</template>

<script setup>
// 左下角 2D 负责表情、气泡和页面状态；右下角 3D 只展示模型。
// 3D 进页面循环跳舞，指针放上站立，移开继续跳。走路和跑步由按钮触发，
// 点模型只原地走两步，不改气泡，也不用跑步或跳舞去假装 2D 的表情。
import { computed, defineAsyncComponent, onMounted, onUnmounted, ref, watch } from 'vue'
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

const detectWebGL = () => {
  if (typeof document === 'undefined') return false
  try {
    const canvas = document.createElement('canvas')
    const gl = canvas.getContext('webgl2') || canvas.getContext('webgl')
    if (!gl) return false
    gl.getExtension('WEBGL_lose_context')?.loseContext()
    return true
  } catch {
    return false
  }
}

const show3d = ref(detectWebGL())
const reduced = ref(typeof window !== 'undefined' && window.matchMedia('(prefers-reduced-motion: reduce)').matches)
const stage = ref(null)
const AfeiModel = defineAsyncComponent({
  loader: () => import('./AfeiModel.vue'),
  onError(error, _retry, fail) {
    show3d.value = false
    console.warn('阿飞模型加载失败，已退回图片', error)
    fail()
  },
})

let pointer = null
let suppressClick = false
let suppressTimer = 0
let motionMedia

const poseId = ref(Math.random() < 0.7 ? 'wave' : 'think')
const lineText = ref(GREETINGS[props.mode] || POSES.wave.lines[0])
const flatHot = ref(false)
const stageHot = ref(false)
const moveName = ref('')
const bubbleOn = ref(true)
const popping = ref(false)
const frontSlot = ref('a')
const layers = ref([
  { slot: 'a', src: POSES[poseId.value].src, aspect: POSES[poseId.value].aspect },
  { slot: 'b', src: POSES[poseId.value].src, aspect: POSES[poseId.value].aspect },
])

const pose = computed(() => POSES[poseId.value])
const frontAspect = computed(() => layers.value.find((layer) => layer.slot === frontSlot.value).aspect)
const showBubble = computed(() => bubbleOn.value || flatHot.value)
const flatLabel = computed(() => `阿飞，${pose.value.name}。${lineText.value}。点击换个动作`)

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

// 新图先画在背后再交到前面，旧图淡出期间一直留着，人物不会闪没。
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
      }, 260)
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

const settle = () => {
  if (!show3d.value) return
  if (reduced.value || stageHot.value) stage.value?.stand()
  else stage.value?.dance()
}

const onMoveDone = () => {
  moveName.value = ''
  settle()
}

const playMove = (name) => {
  if (!show3d.value) return
  moveName.value = name
  stage.value?.play(name)
}

const onClick = () => {
  const rare = Math.random() < 0.08
  const id = rare ? pick(RARE_POSES) : pick(CLICK_POSES)
  applyPose(id, say(id), true)
  if (props.succeeded && !props.processing) armIdle()
}

const armSuppress = () => {
  suppressClick = true
  window.clearTimeout(suppressTimer)
  suppressTimer = window.setTimeout(() => {
    suppressClick = false
  }, 350)
}

const onPointerDown = (event) => {
  if (event.pointerType === 'mouse' && event.button !== 0) return
  pointer = { x: event.clientX, y: event.clientY, moved: false }
}

const onPointerMove = (event) => {
  if (!pointer) return
  const dx = event.clientX - pointer.x
  const dy = event.clientY - pointer.y
  if (dx * dx + dy * dy > 25) pointer.moved = true
}

const onPointerUp = () => {
  if (!pointer) return
  const moved = pointer.moved
  pointer = null
  if (moved) {
    armSuppress()
    return
  }
  armSuppress()
  playMove('Walking')
}

const onPointerCancel = () => {
  pointer = null
}

const onStageClick = () => {
  if (suppressClick) return
  playMove('Walking')
}

const onModelFail = () => {
  show3d.value = false
  moveName.value = ''
}

const onModelReady = () => {
  settle()
}

const onFlatEnter = () => {
  flatHot.value = true
}

const onFlatLeave = (event) => {
  const next = event.relatedTarget
  const flat = event.currentTarget.closest('.buddy-flat')
  if (next instanceof Node && flat?.contains(next)) return
  flatHot.value = false
}

const onDockEnter = () => {
  stageHot.value = true
  if (!show3d.value || reduced.value) return
  moveName.value = ''
  stage.value?.stand()
}

const onDockLeave = (event) => {
  const next = event.relatedTarget
  const dock = event.currentTarget.closest('.buddy-dock')
  if (next instanceof Node && dock?.contains(next)) return
  stageHot.value = false
  if (!show3d.value || reduced.value || moveName.value) return
  stage.value?.dance()
}

const onPageActivity = (event) => {
  if (event.target instanceof Element && event.target.closest('.buddy-flat, .buddy-dock')) return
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
  motionMedia = window.matchMedia('(prefers-reduced-motion: reduce)')
  reduced.value = motionMedia.matches
  motionMedia.addEventListener('change', onMotionChange)
  document.addEventListener('pointerdown', onPageActivity)
  document.addEventListener('keydown', onPageActivity)
})

const onMotionChange = () => {
  reduced.value = motionMedia.matches
  moveName.value = ''
  settle()
}

onUnmounted(() => {
  window.clearTimeout(hideTimer)
  window.clearTimeout(longTimer)
  window.clearTimeout(idleTimer)
  window.clearTimeout(fadeTimer)
  window.clearTimeout(suppressTimer)
  fadeGen += 1
  motionMedia?.removeEventListener('change', onMotionChange)
  document.removeEventListener('pointerdown', onPageActivity)
  document.removeEventListener('keydown', onPageActivity)
})
</script>
