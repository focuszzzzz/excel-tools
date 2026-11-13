<template>
  <div class="workbench">
    <div class="page-top">
      <div>
        <div class="eyebrow">Excel 工具 / 表格处理</div>
        <h1 class="card-title">{{ activeTool.title }}</h1>
        <p class="page-sub">{{ activeTool.summary }}</p>
      </div>
      <div class="file-meta">.xlsx  /  .xls</div>
    </div>

    <section class="card">
      <aside class="side" aria-label="处理工具">
        <p class="nav-heading">处理工具 · {{ toolModes.length }} 项</p>
        <div class="tools">
          <button
            v-for="tool in toolModes"
            :key="tool.mode"
            type="button"
            class="tool"
            :class="{ active: selectedMode === tool.mode }"
            :aria-pressed="selectedMode === tool.mode"
            :disabled="processing"
            @click="selectMode(tool.mode)"
          >
            <span class="ico" :style="{ background: tool.iconBg, color: tool.iconColor }">
              <ToolIcon :name="tool.icon" />
            </span>
            {{ tool.title }}
          </button>
        </div>
        <p class="side-note">先选一个工具，再把表格交给阿飞就好啦</p>
      </aside>

      <div class="content" :class="{ 'content-tight': selectedMode === 'merged-order-tracking' }">
        <ToolGuide
          :key="selectedMode"
          :columns="activeTool.columns"
          :input="activeTool.input"
          :output="activeTool.output"
          :description="activeTool.description"
          :steps="activeTool.steps"
          :rules="activeTool.rules"
          :layout="activeTool.layout"
        />

        <template v-if="selectedMode === 'pdd'">
          <DropZone
            :disabled="processing"
            lead="把 Excel 拖到这里"
            hint="支持 .xlsx、.xls · 阿飞会自动认出表头"
            @files="addPddFiles"
          />
          <div v-if="pddFile" class="filechips">
            <FileChip :name="pddFile.name" :disabled="processing" @remove="handlePDDFileRemove" />
          </div>
          <div class="actions">
            <button type="button" class="cta" :disabled="!canProcessPDD" @click="handlePDDConvert">
              <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M12 4v10" /><path d="M8 10l4 4 4-4" /><path d="M5 18h14" /></svg>
              {{ processing ? '处理中...' : '开始转换并下载' }}
            </button>
          </div>
        </template>

        <template v-else-if="selectedMode === 'merge-product-details'">
          <DropZone
            multiple
            :disabled="processing"
            lead="把多个订单文件拖到这里"
            hint=".xlsx、.xls · 最多 20 个文件"
            @files="addProductMergeFiles"
          />
          <div v-if="productMergeFiles.length" class="filechips">
            <FileChip
              v-for="file in productMergeFiles"
              :key="file.uid"
              :name="file.name"
              :disabled="processing"
              @remove="removeProductMergeFile(file.uid)"
            />
          </div>
          <div class="actions">
            <button type="button" class="cta" :disabled="!canProcessProductMerge" @click="handleProductMerge">
              <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M12 4v10" /><path d="M8 10l4 4 4-4" /><path d="M5 18h14" /></svg>
              {{ processing ? '正在合并…' : '合并商品明细并下载' }}
            </button>
          </div>
        </template>

        <template v-else-if="selectedMode === 'merged-order-tracking'">
          <div class="drops-pair">
            <div class="drop-unit">
              <DropZone
                :disabled="processing"
                tag-index="1"
                tag-label="订单导出表"
                lead="拖入订单导出表"
                hint="1 个 Excel 文件 · T 列为快递单号"
                @files="addPrintedFiles"
              />
              <div class="filechips">
                <FileChip
                  v-for="file in printedOrderFiles"
                  :key="file.uid"
                  :name="file.name"
                  :disabled="processing"
                  @remove="removePrintedFile(file.uid)"
                />
              </div>
            </div>
            <div class="drop-unit">
              <DropZone
                multiple
                :disabled="processing"
                tag-index="2"
                tag-label="原始订单"
                lead="拖入合并前的原始订单"
                hint="最多 20 个文件 · S 列为回填位置"
                @files="addOriginalFiles"
              />
              <div class="filechips">
                <FileChip
                  v-for="file in originalOrderFiles"
                  :key="file.uid"
                  :name="file.name"
                  :disabled="processing"
                  @remove="removeOriginalFile(file.uid)"
                />
              </div>
            </div>
          </div>
          <div class="actions">
            <button type="button" class="cta" :disabled="!canFillMergedOrderTracking" @click="handleFillMergedOrderTracking">
              <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M12 4v10" /><path d="M8 10l4 4 4-4" /><path d="M5 18h14" /></svg>
              {{ processing ? '正在回填…' : '回填单号并下载 ZIP' }}
            </button>
          </div>
        </template>

        <template v-else-if="selectedMode === 'split-order-packs'">
          <DropZone
            :disabled="processing"
            lead="拖入原始订单表"
            hint="1 个 Excel 文件 · 自动识别前 20 行表头"
            @files="addPackFiles"
          />
          <div v-if="packOrderFiles.length" class="filechips">
            <FileChip
              v-for="file in packOrderFiles"
              :key="file.uid"
              :name="file.name"
              :disabled="processing"
              @remove="removePackFile(file.uid)"
            />
          </div>
          <div class="stepper-row">
            <span class="stepper-label" id="max-pack-quantity-label">每包最多份数</span>
            <div class="stepper" role="group" aria-labelledby="max-pack-quantity-label">
              <button type="button" class="stepper-btn" aria-label="减少" :disabled="processing || maxPackQuantity <= 1" @click="changePackQuantity(-1)">
                <svg viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" aria-hidden="true"><path d="M3.5 8h9" /></svg>
              </button>
              <span id="max-pack-quantity" class="stepper-val">{{ maxPackQuantity }}</span>
              <button type="button" class="stepper-btn plus" aria-label="增加" :disabled="processing || maxPackQuantity >= packQuantityMax" @click="changePackQuantity(1)">
                <svg viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" aria-hidden="true"><path d="M3.5 8h9M8 3.5v9" /></svg>
              </button>
            </div>
          </div>
          <div class="actions">
            <button type="button" class="cta" :disabled="!canSplitOrderPacks" @click="handleSplitOrderPacks">
              <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M12 4v10" /><path d="M8 10l4 4 4-4" /><path d="M5 18h14" /></svg>
              {{ processing ? '正在处理…' : '拆单并下载 ZIP' }}
            </button>
          </div>
        </template>

        <p v-if="processTime" class="process-info">处理完成 · 耗时：{{ processTime }}ms</p>
      </div>
    </section>

    <AfeiBuddy
      :key="selectedMode"
      :mode="selectedMode"
      :small="selectedMode === 'merged-order-tracking'"
      :processing="processing"
      :succeeded="processTime != null && !processing"
    />
  </div>
</template>

<script setup>
import { ref, computed, watch } from 'vue'
import { ElMessage } from 'element-plus'
import axios from 'axios'
import apiConfig from '../config/api'
import ToolGuide from './ToolGuide.vue'
import ToolIcon from './ToolIcon.vue'
import DropZone from './DropZone.vue'
import FileChip from './FileChip.vue'
import AfeiBuddy from './AfeiBuddy.vue'

const axiosInstance = axios.create({
  baseURL: apiConfig.baseURL,
  timeout: apiConfig.timeout
})

const selectedMode = ref('pdd')
const packQuantityMax = 2147483647

// 保持现有功能顺序；列字母直接对应实际文件中的位置。
const toolModes = [
  {
    mode: 'pdd',
    icon: 'pdd',
    iconBg: '#FFE0D0',
    iconColor: '#C45A32',
    title: 'PDD 导入模板转换',
    summary: '提取订单里的收件和商品信息，转换成 PDD 导入格式',
    input: '第一个 Sheet，自动识别前 20 行表头',
    output: 'Excel · PDD 导入模板',
    layout: '',
    columns: [['D', '商品信息'], ['J', '联系人'], ['K', '电话'], ['L', '收货地址'], ['R', '商品数量']],
    steps: ['自动识别表头', '按列映射转换', '导出 Excel'],
    rules: [
      '读第一个 Sheet，前 20 行自动找表头，从下一行开始转，不用先删顶部说明',
      'D / J / K / L / R 分别对应商品、联系人、电话、地址、数量',
      '缺失或异常会提示行号；合并结果也可直接转换，导出 .xlsx',
    ],
    description: '读取第一个 Sheet，自动在前20行识别表头，从下一行开始转换，无需手动删除顶部标题或说明。D、J、K、L、R 列分别为商品、联系人、电话、地址、数量，缺失或异常时会提示原表行号。合并结果可直接转换，输出为 .xlsx。',
  },
  {
    mode: 'merge-product-details',
    icon: 'merge',
    iconBg: '#E7F3E8',
    iconColor: '#3A8F5C',
    title: '多文件合并（商品明细）',
    summary: '按收件人汇总多张订单，保留各项商品与数量',
    input: '各文件第一个 Sheet，自动识别表头',
    output: 'Excel · 合并结果及待复核记录（如有）',
    layout: 'cols-4',
    columns: [['D', '商品明细（输出）'], ['J / K / L', '联系人 / 电话 / 地址'], ['N', '商品规格（输出）'], ['R', '总数量（输出）']],
    steps: ['识别多表表头', '按收件人合并', '导出结果与待复核'],
    rules: [
      '每个文件读第一个 Sheet，前 20 行自动找表头；最多 20 个文件',
      '按联系人、电话、清洗后的地址（含地址数字分段）识别同一收件人，分段不同不会混在一起',
      '相同商品累加数量；D、N 输出更完整明细，R 输出总量；缺收件信息的记录进待复核 Sheet',
    ],
    description: '各文件读取第一个 Sheet，自动识别前20行表头。按联系人、电话、清洗后的地址及地址数字分段识别收件人；数字分段不同不会混合。商品名取 D 列，仅去首尾空格，相同商品累加；D、N 输出商品*数量明细，R 输出总量。其他字段取首条记录，公式按结果导出。缺失收件信息的记录列入待复核 Sheet；数量无效时提示行号，停止处理。',
  },
  {
    mode: 'merged-order-tracking',
    icon: 'tracking',
    iconBg: '#E7F0FB',
    iconColor: '#3D6EC9',
    title: '合并订单单号回填',
    summary: '将订单导出表的整单单号写回合并前的原始订单',
    input: '订单导出表与原始订单均自动识别表头',
    output: 'ZIP · 回填订单、处理报告及待复核清单（如有）',
    layout: 'cols-4',
    columns: [['F ~ J', '收件人 / 联系人'], ['G ~ K', '联系方式'], ['H / I ~ L', '省市区 / 详细地址'], ['T ~ S', '整单快递单号']],
    steps: ['对齐两份表头', '按收件信息匹配', '回填单号并打包 ZIP'],
    rules: [
      '按姓名、电话和地址匹配，兼容拼多多备注和省市区差异；地址数字分段不同则不匹配',
      '用规格、数量核对原订单汇总；T 列整单单号写回原订单 S 列，已有不同单号或公式不覆盖',
      'ZIP 含处理报告，异常行另附待复核清单',
    ],
    description: '各文件自动识别前20行表头。按姓名、电话及地址匹配，兼容拼多多的标点、配送备注和省市区变化，地址数字分段不同则复核。用 O 列规格、P 列数量核对原订单汇总；只上传部分原订单会标记校验不足。T 列整串单号写回原订单 S 列，已有不同单号或公式不覆盖。ZIP 包含处理报告，异常行另附待复核清单。',
  },
  {
    mode: 'split-order-packs',
    icon: 'split',
    iconBg: '#FFF0D6',
    iconColor: '#C47A16',
    title: '拆单、生成 PDD 导入模板',
    summary: '按每包份数上限拆单，再用拆分结果生成 PDD 导入模板',
    input: '1 个订单文件，第一个 Sheet',
    output: 'ZIP · 拆分后的订单表及 PDD 导入模板',
    layout: 'cols-3',
    columns: [['D', '商品名称'], ['J / K / L', '联系人 / 电话 / 地址'], ['R', '实际发货数量']],
    steps: ['识别表头', '按每包份数拆单', '生成模板并打包 ZIP'],
    rules: [
      '逐行按 R 列数量拆单：满包在前，余数在后；保留原表顶部内容',
      '拆分后数量守恒，PDD 模板与拆分行逐条对应',
      '请使用单品订单；暂不自动拆分含多商品的组合单',
    ],
    description: '自动识别前20行表头，逐行按 R 列数量拆单，满包在前，余数在后。保留顶部内容，末尾追加拆分前的总数量和是否拆分。PDD 模板与拆分行逐条对应，核对数量守恒。请使用单品订单，暂不自动拆分包含多商品的组合明细。',
  },
]
const activeTool = computed(() => toolModes.find(tool => tool.mode === selectedMode.value))

watch(activeTool, (tool) => {
  if (tool?.title) document.title = tool.title
}, { immediate: true })

const processing = ref(false)
const processTime = ref(null)

const pddFile = ref(null)
const productMergeFiles = ref([])
const printedOrderFiles = ref([])
const originalOrderFiles = ref([])
const packOrderFiles = ref([])
const maxPackQuantity = ref(5)

const canProcessPDD = computed(() => {
  return pddFile.value && !processing.value
})

const canProcessProductMerge = computed(() => {
  return productMergeFiles.value.length > 0 && !processing.value
})

const canFillMergedOrderTracking = computed(() => {
  return printedOrderFiles.value.length === 1 && originalOrderFiles.value.length > 0 && !processing.value
})

const canSplitOrderPacks = computed(() => {
  return !!packOrderFiles.value[0]?.raw && Number.isInteger(maxPackQuantity.value)
    && maxPackQuantity.value > 0 && !processing.value
})

const selectMode = (mode) => {
  if (processing.value || selectedMode.value === mode) return
  selectedMode.value = mode
  handleModeChange()
}

const handleModeChange = () => {
  pddFile.value = null
  productMergeFiles.value = []
  printedOrderFiles.value = []
  originalOrderFiles.value = []
  packOrderFiles.value = []
  processTime.value = null
}

const toUploadFile = (file) => ({
  name: file.name,
  raw: file,
  uid: `${Date.now()}-${file.size}-${file.name}-${Math.random().toString(36).slice(2, 8)}`,
})

const pickFiles = (fileList, { limit, currentLength, onExceed }) => {
  const incoming = [...(fileList || [])]
  const accepted = incoming.filter(file => /\.xlsx?$/i.test(file.name))
  if (!accepted.length) {
    if (incoming.length) ElMessage.warning('请选择 .xlsx 或 .xls 文件')
    return []
  }
  const room = limit - currentLength
  if (accepted.length > room) onExceed?.()
  if (room <= 0) return []
  return accepted.slice(0, room).map(toUploadFile)
}

const addPddFiles = (fileList) => {
  const next = pickFiles(fileList, { limit: 1, currentLength: pddFile.value ? 1 : 0 })
  if (!next.length) return
  pddFile.value = next[0].raw
}

const handlePDDFileRemove = () => {
  pddFile.value = null
}

const addProductMergeFiles = (fileList) => {
  const next = pickFiles(fileList, {
    limit: 20,
    currentLength: productMergeFiles.value.length,
    onExceed: handleProductMergeFilesExceed,
  })
  if (!next.length) return
  productMergeFiles.value = productMergeFiles.value.concat(next)
  processTime.value = null
}

const removeProductMergeFile = (uid) => {
  productMergeFiles.value = productMergeFiles.value.filter(file => file.uid !== uid)
  processTime.value = null
}

const handleProductMergeFilesExceed = () => {
  ElMessage.warning('最多选择 20 个 Excel 文件，请分批处理')
}

const addPrintedFiles = (fileList) => {
  const next = pickFiles(fileList, { limit: 1, currentLength: printedOrderFiles.value.length })
  if (!next.length) return
  printedOrderFiles.value = printedOrderFiles.value.concat(next)
}

const removePrintedFile = (uid) => {
  printedOrderFiles.value = printedOrderFiles.value.filter(file => file.uid !== uid)
}

const addOriginalFiles = (fileList) => {
  const next = pickFiles(fileList, { limit: 20, currentLength: originalOrderFiles.value.length })
  if (!next.length) return
  originalOrderFiles.value = originalOrderFiles.value.concat(next)
}

const removeOriginalFile = (uid) => {
  originalOrderFiles.value = originalOrderFiles.value.filter(file => file.uid !== uid)
}

const addPackFiles = (fileList) => {
  const next = pickFiles(fileList, { limit: 1, currentLength: packOrderFiles.value.length })
  if (!next.length) return
  packOrderFiles.value = packOrderFiles.value.concat(next)
}

const removePackFile = (uid) => {
  packOrderFiles.value = packOrderFiles.value.filter(file => file.uid !== uid)
}

const changePackQuantity = (delta) => {
  if (processing.value) return
  const next = maxPackQuantity.value + delta
  if (!Number.isInteger(next) || next < 1 || next > packQuantityMax) return
  maxPackQuantity.value = next
}

const orderErrorMessage = async (error, fallback) => {
  const response = error.response
  if (response?.status === 400 && response.data instanceof Blob
    && response.data.type.startsWith('text/plain')) {
    return (await response.data.text()) || fallback
  }
  return fallback
}

const getFileNameFromContentDisposition = (contentDisposition, defaultFileName) => {
  if (!contentDisposition) {
    return defaultFileName
  }

  const filenameStarMatch = contentDisposition.match(/filename\*=UTF-8''([^;\n]+)/i)
  if (filenameStarMatch?.[1]) {
    try {
      return decodeURIComponent(filenameStarMatch[1])
    } catch (e) {
      console.warn('解析 filename* 失败:', e)
    }
  }

  const fileNameMatch = contentDisposition.match(/filename[^;=\n]*=((['"]).*?\2|[^;\n]*)/)
  if (fileNameMatch?.[1]) {
    const raw = fileNameMatch[1].replace(/['"]/g, '')
    try {
      return decodeURIComponent(raw)
    } catch (e) {
      return raw
    }
  }

  return defaultFileName
}

const handlePDDConvert = async () => {
  if (!canProcessPDD.value) {
    ElMessage.warning('请先上传Excel文件')
    return
  }

  processing.value = true
  processTime.value = null

  const formData = new FormData()
  formData.append('file', pddFile.value)

  const startTime = Date.now()

  try {
    const response = await axiosInstance.post('/excel/convert-pdd', formData, {
      headers: {
        'Content-Type': 'multipart/form-data'
      },
      responseType: 'blob'
    })

    const endTime = Date.now()
    processTime.value = endTime - startTime

    const contentDisposition = response.headers['content-disposition']
    const fileName = getFileNameFromContentDisposition(
      contentDisposition,
      `PDD模板导入_${new Date().toISOString().replace(/[:.]/g, '-')}.xlsx`
    )

    const blob = new Blob([response.data], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    })
    const url = window.URL.createObjectURL(blob)
    const link = document.createElement('a')
    link.href = url
    link.download = fileName
    document.body.appendChild(link)
    link.click()
    document.body.removeChild(link)
    window.URL.revokeObjectURL(url)

    ElMessage.success('处理完成，文件已开始下载')
  } catch (error) {
    console.error('处理失败:', error)
    ElMessage.error(await orderErrorMessage(error, '处理失败，请检查文件格式是否正确'))
  } finally {
    processing.value = false
  }
}

const handleFillMergedOrderTracking = async () => {
  if (!canFillMergedOrderTracking.value) {
    return
  }
  processing.value = true
  processTime.value = null
  const formData = new FormData()
  formData.append('sourceFile', printedOrderFiles.value[0].raw)
  originalOrderFiles.value.forEach(file => formData.append('targetFiles', file.raw))
  const startTime = Date.now()
  try {
    const response = await axiosInstance.post('/excel/fill-merged-order-tracking', formData, {
      responseType: 'blob'
    })
    const fileName = getFileNameFromContentDisposition(
      response.headers['content-disposition'],
      '合并订单单号回填.zip'
    )
    const url = window.URL.createObjectURL(response.data)
    const link = document.createElement('a')
    link.href = url
    link.download = fileName
    document.body.appendChild(link)
    link.click()
    link.remove()
    window.URL.revokeObjectURL(url)
    processTime.value = Date.now() - startTime
    ElMessage.success('处理完成，请查看 ZIP 中的回填处理报告，确认回填数量与待复核记录')
  } catch (error) {
    const response = error.response
    const detail = response?.status === 400 && response.data instanceof Blob
      && response.data.type.startsWith('text/plain') ? await response.data.text() : ''
    ElMessage.error(detail || '回填失败，请检查文件格式和表头位置')
  } finally {
    processing.value = false
  }
}

const handleSplitOrderPacks = async () => {
  if (!canSplitOrderPacks.value) {
    return
  }
  processing.value = true
  processTime.value = null
  const formData = new FormData()
  formData.append('file', packOrderFiles.value[0].raw)
  formData.append('maxPackQuantity', String(maxPackQuantity.value))
  const startTime = Date.now()
  try {
    const response = await axiosInstance.post('/excel/split-order-packs', formData, {
      responseType: 'blob'
    })
    const fileName = getFileNameFromContentDisposition(
      response.headers['content-disposition'],
      '拆单结果.zip'
    )
    const url = window.URL.createObjectURL(response.data)
    const link = document.createElement('a')
    link.href = url
    link.download = fileName
    document.body.appendChild(link)
    link.click()
    link.remove()
    window.URL.revokeObjectURL(url)
    processTime.value = Date.now() - startTime
    ElMessage.success('拆单完成，结果已开始下载')
  } catch (error) {
    const response = error.response
    const detail = response?.status === 400 && response.data instanceof Blob
      && response.data.type.startsWith('text/plain') ? await response.data.text() : ''
    ElMessage.error(detail || '拆单失败，请检查订单表格式和每包份数')
  } finally {
    processing.value = false
  }
}

const handleProductMerge = async () => {
  if (!canProcessProductMerge.value) {
    ElMessage.warning('请先选择订单文件')
    return
  }
  processing.value = true
  processTime.value = null
  const formData = new FormData()
  productMergeFiles.value.forEach(file => formData.append('files', file.raw))
  const startTime = Date.now()
  try {
    const response = await axiosInstance.post('/excel/merge-product-details', formData, {
      responseType: 'blob'
    })
    const fileName = getFileNameFromContentDisposition(
      response.headers['content-disposition'],
      `商品明细合并结果_${new Date().toISOString().replace(/[:.]/g, '-')}.xlsx`
    )
    const url = window.URL.createObjectURL(response.data)
    const link = document.createElement('a')
    link.href = url
    link.download = fileName
    document.body.appendChild(link)
    link.click()
    document.body.removeChild(link)
    window.URL.revokeObjectURL(url)
    processTime.value = Date.now() - startTime
    ElMessage.success('商品明细合并完成，文件已开始下载')
  } catch (error) {
    console.error('商品明细合并失败:', error)
    ElMessage.error(await orderErrorMessage(error, '合并失败，请确认文件包含有效表头和订单数据'))
  } finally {
    processing.value = false
  }
}
</script>
