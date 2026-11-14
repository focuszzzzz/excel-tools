<template>
  <canvas
    ref="canvasRef"
    class="buddy-canvas"
    :class="{ 'is-in': shown }"
    aria-hidden="true"
  />
</template>

<script setup>
import { onMounted, onUnmounted, ref, watch } from 'vue'
import {
  AnimationMixer,
  Box3,
  Clock,
  DirectionalLight,
  HemisphereLight,
  LoopRepeat,
  MathUtils,
  NoToneMapping,
  TOUCH,
  PerspectiveCamera,
  Scene,
  SRGBColorSpace,
  Vector3,
  WebGLRenderer,
} from 'three'
import { OrbitControls } from 'three/addons/controls/OrbitControls.js'
import { GLTFLoader } from 'three/addons/loaders/GLTFLoader.js'
import { MeshoptDecoder } from 'three/addons/libs/meshopt_decoder.module.js'
import { clone as cloneSkeleton } from 'three/addons/utils/SkeletonUtils.js'
// 页面只加载压过的 afei-web.glb。髋骨水平位移锁在静止值，走路、跑步和跳舞都原地播放。
import modelUrl from '../asset/afei/afei-web.glb?url'

const props = defineProps({
  reduced: { type: Boolean, default: false },
})

const emit = defineEmits(['fail', 'ready', 'done'])

const canvasRef = ref(null)
const shown = ref(false)

const CLIP_SECONDS = {
  Walking: 2,
  Running: 2,
}

let alive = true
let renderer
let scene
let camera
let controls
let mixer
let model
let hips
let hipRest
let bones = []
let restPose = new Map()
let clips = []
let active = null
let activeName = ''
let fading = null
let queued = ''
let queuedLoop = false
let framed = false
let fittedBox = null
let frame = 0
let stopTimer = 0
let failTimer = 0
let observer
const clock = new Clock()
const target = new Vector3()
const boxSize = new Vector3()

let loadPromise = null

const loadModel = () => {
  if (!loadPromise) {
    const loader = new GLTFLoader()
    loader.setMeshoptDecoder(MeshoptDecoder)
    loadPromise = loader.loadAsync(modelUrl).catch((error) => {
      loadPromise = null
      throw error
    })
  }
  return loadPromise
}

const rememberRest = () => {
  bones = []
  restPose = new Map()
  model.traverse((node) => {
    if (!node.isBone) return
    bones.push(node)
    restPose.set(node, {
      p: node.position.clone(),
      q: node.quaternion.clone(),
      s: node.scale.clone(),
    })
  })
  hips = model.getObjectByName('mixamorig:Hips') || null
  hipRest = hips ? hips.position.clone() : null
}

const snapRest = () => {
  for (const bone of bones) {
    const pose = restPose.get(bone)
    if (!pose) continue
    bone.position.copy(pose.p)
    bone.quaternion.copy(pose.q)
    bone.scale.copy(pose.s)
  }
}

// 只钉住水平根位移，保留上下起伏。
const pinHips = () => {
  if (!hips || !hipRest) return
  hips.position.x = hipRest.x
  hips.position.z = hipRest.z
}

const plant = (root) => {
  root.updateMatrixWorld(true)
  const measured = new Box3().setFromObject(root)
  const size = measured.getSize(new Vector3())
  if (!Number.isFinite(size.y) || size.y < 1e-5) {
    throw new Error('模型包围盒无效')
  }
  root.scale.multiplyScalar(1.7 / size.y)
  root.rotation.y = 0
  root.updateMatrixWorld(true)
  const scaled = new Box3().setFromObject(root)
  const center = scaled.getCenter(new Vector3())
  root.position.x -= center.x
  root.position.z -= center.z
  root.position.y -= scaled.min.y
  root.updateMatrixWorld(true)
  return new Box3().setFromObject(root)
}

const frameCamera = () => {
  if (!fittedBox || !camera || !controls) return
  const size = fittedBox.getSize(boxSize)
  const center = fittedBox.getCenter(target)
  target.set(center.x, fittedBox.min.y + size.y * 0.42, center.z)
  const aspect = camera.aspect > 0.2 ? camera.aspect : 5 / 6
  const halfFov = MathUtils.degToRad(camera.fov) / 2
  const padding = 1.24
  const halfHeight = (size.y * padding) / 2
  const halfWidth = (Math.hypot(size.x, size.z) * padding) / 2
  const distance = Math.max(
    halfHeight / Math.tan(halfFov),
    halfWidth / (Math.tan(halfFov) * aspect),
  )
  const polar = MathUtils.degToRad(74)
  const azimuth = MathUtils.degToRad(34)
  camera.position.set(
    target.x + distance * Math.sin(polar) * Math.sin(azimuth),
    target.y + distance * Math.cos(polar),
    target.z + distance * Math.sin(polar) * Math.cos(azimuth),
  )
  camera.near = Math.max(distance / 100, 0.01)
  camera.far = distance * 24
  camera.updateProjectionMatrix()
  controls.target.copy(target)
  controls.minDistance = distance * 0.92
  controls.maxDistance = distance * 1.06
  controls.update()
  framed = true
}

const resize = () => {
  const canvas = canvasRef.value
  if (!canvas || !renderer || !camera) return
  const width = canvas.clientWidth
  const height = canvas.clientHeight
  if (width < 2 || height < 2) return
  renderer.setPixelRatio(Math.min(window.devicePixelRatio || 1, 2))
  renderer.setSize(width, height, false)
  camera.aspect = width / height
  camera.updateProjectionMatrix()
  if (!framed) frameCamera()
}

const matte = (root) => {
  root.traverse((node) => {
    if (!node.isMesh) return
    node.frustumCulled = false
    node.castShadow = false
    node.receiveShadow = false
    const materials = Array.isArray(node.material) ? node.material : [node.material]
    materials.forEach((material) => {
      if (!material) return
      material.metalness = 0
      material.roughness = Math.max(material.roughness ?? 1, 0.9)
      material.envMap = null
      material.envMapIntensity = 0
      if ('clearcoat' in material) material.clearcoat = 0
      if ('sheen' in material) material.sheen = 0
      if ('iridescence' in material) material.iridescence = 0
      if ('transmission' in material) material.transmission = 0
      material.needsUpdate = true
    })
  })
}

// seconds 为 0 时一直循环，否则播完再交回站立或跳舞。
const startClip = (name, seconds) => {
  if (!mixer) return
  const clip = clips.find((item) => item.name === name)
  if (!clip) return
  window.clearTimeout(stopTimer)
  fading = null
  mixer.stopAllAction()
  snapRest()
  const action = mixer.clipAction(clip)
  action.reset()
  action.setLoop(LoopRepeat, Infinity)
  action.fadeIn(0.16)
  action.play()
  active = action
  activeName = name
  if (!seconds) {
    stopTimer = 0
    return
  }
  stopTimer = window.setTimeout(() => finishClip(), seconds * 1000)
}

const beginBlend = (notify) => {
  if (!mixer || !active) {
    snapRest()
    if (notify) emit('done')
    return
  }
  const samples = bones.map((bone) => ({
    bone,
    fromP: bone.position.clone(),
    fromQ: bone.quaternion.clone(),
    fromS: bone.scale.clone(),
    to: restPose.get(bone),
  }))
  mixer.stopAllAction()
  active = null
  activeName = ''
  samples.forEach((sample) => {
    sample.bone.position.copy(sample.fromP)
    sample.bone.quaternion.copy(sample.fromQ)
    sample.bone.scale.copy(sample.fromS)
  })
  fading = { left: 0.28, duration: 0.28, samples, notify }
}

const finishClip = () => {
  beginBlend(true)
}

const rest = () => {
  queued = ''
  queuedLoop = false
  window.clearTimeout(stopTimer)
  fading = null
  active = null
  activeName = ''
  mixer?.stopAllAction()
  if (bones.length) snapRest()
}

const stand = () => {
  queued = ''
  queuedLoop = false
  window.clearTimeout(stopTimer)
  if (!mixer || !bones.length) return
  if (fading) fading.notify = false
  if (active) beginBlend(false)
  else snapRest()
}

// 减少动态时不自动跳。已经在跳就不要重头再播。
const dance = () => {
  if (props.reduced) {
    stand()
    return
  }
  if (activeName === 'All_Night_Dance' && active && !stopTimer) return
  if (!mixer) {
    queued = 'All_Night_Dance'
    queuedLoop = true
    return
  }
  startClip('All_Night_Dance', 0)
}

const play = (name) => {
  if (!mixer) {
    queued = name
    queuedLoop = false
    return
  }
  startClip(name, CLIP_SECONDS[name] ?? 2)
}

const giveUp = (error) => {
  if (!alive) return
  console.warn('阿飞模型加载失败，已退回图片', error)
  emit('fail')
}

const tick = () => {
  if (!alive) return
  frame = window.requestAnimationFrame(tick)
  if (!renderer || document.hidden) return
  const delta = Math.min(clock.getDelta(), 0.05)
  if (active) {
    mixer.update(delta)
    pinHips()
  } else if (fading) {
    fading.left -= delta
    const alpha = 1 - Math.max(fading.left, 0) / fading.duration
    fading.samples.forEach((sample) => {
      if (!sample.to) return
      sample.bone.position.lerpVectors(sample.fromP, sample.to.p, alpha)
      sample.bone.quaternion.slerpQuaternions(sample.fromQ, sample.to.q, alpha)
      sample.bone.scale.lerpVectors(sample.fromS, sample.to.s, alpha)
    })
    if (fading.left <= 0) {
      const notify = fading.notify
      snapRest()
      fading = null
      if (notify) emit('done')
    }
  }
  controls?.update()
  renderer.render(scene, camera)
}

const dispose = () => {
  window.cancelAnimationFrame(frame)
  window.clearTimeout(stopTimer)
  window.clearTimeout(failTimer)
  observer?.disconnect()
  controls?.dispose()
  mixer?.stopAllAction()
  if (renderer) {
    renderer.dispose()
    renderer.forceContextLoss()
  }
  renderer = null
  controls = null
  mixer = null
  scene = null
}

const setup = async () => {
  const canvas = canvasRef.value
  if (!canvas) return

  renderer = new WebGLRenderer({
    canvas,
    alpha: true,
    antialias: true,
    premultipliedAlpha: true,
    powerPreference: 'low-power',
  })
  if (!renderer.getContext()) throw new Error('WebGL 不可用')
  renderer.setClearColor(0x000000, 0)
  renderer.outputColorSpace = SRGBColorSpace
  renderer.toneMapping = NoToneMapping
  renderer.toneMappingExposure = 1
  renderer.setPixelRatio(Math.min(window.devicePixelRatio || 1, 2))

  scene = new Scene()
  scene.background = null
  scene.add(new HemisphereLight(0xfff3e7, 0xf1c7ae, 2.5))
  const key = new DirectionalLight(0xfff7f1, 3.05)
  key.position.set(1.45, 2.7, 2.55)
  const fill = new DirectionalLight(0xffd4be, 1.65)
  fill.position.set(-2.4, 1.55, 1.7)
  const rim = new DirectionalLight(0xffe3ce, 1.15)
  rim.position.set(-0.35, 2.3, -2.7)
  const bounce = new DirectionalLight(0xffcbb4, 0.5)
  bounce.position.set(0.15, -1.3, 1.9)
  scene.add(key, fill, rim, bounce)

  camera = new PerspectiveCamera(32, 5 / 6, 0.05, 40)
  scene.add(camera)

  const gltf = await loadModel()
  if (!alive) return
  model = cloneSkeleton(gltf.scene)
  matte(model)
  fittedBox = plant(model)
  scene.add(model)
  rememberRest()
  clips = gltf.animations
  mixer = new AnimationMixer(model)

  controls = new OrbitControls(camera, canvas)
  controls.enableDamping = true
  controls.dampingFactor = 0.12
  controls.enablePan = false
  controls.enableZoom = false
  controls.autoRotate = false
  controls.rotateSpeed = 0.55
  controls.minPolarAngle = MathUtils.degToRad(58)
  controls.maxPolarAngle = MathUtils.degToRad(100)
  controls.touches.ONE = TOUCH.ROTATE
  controls.touches.TWO = TOUCH.ROTATE

  canvas.addEventListener('webglcontextlost', onContextLost)
  observer = new ResizeObserver(() => resize())
  observer.observe(canvas.parentElement || canvas)
  resize()
  clock.getDelta()
  renderer.render(scene, camera)
  shown.value = true
  window.clearTimeout(failTimer)
  if (queuedLoop && !props.reduced) startClip(queued, 0)
  else if (queued && !queuedLoop) startClip(queued, CLIP_SECONDS[queued] ?? 2)
  queued = ''
  queuedLoop = false
  emit('ready')
  tick()
}

const onContextLost = (event) => {
  event.preventDefault()
  giveUp(new Error('WebGL 上下文丢失'))
}

watch(() => props.reduced, (value) => {
  if (value) rest()
})

defineExpose({ play, rest, stand, dance })

onMounted(() => {
  failTimer = window.setTimeout(() => {
    if (!shown.value) giveUp(new Error('模型加载超时'))
  }, 20000)
  setup().catch((error) => giveUp(error))
})

onUnmounted(() => {
  alive = false
  canvasRef.value?.removeEventListener('webglcontextlost', onContextLost)
  dispose()
})
</script>
