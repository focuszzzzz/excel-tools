<template>
  <div class="excel-processor">
    <el-card class="main-card" shadow="never">
      <template #header>
        <div class="card-header">
          <div>
            <p class="page-eyebrow">Excel工具 / 表格处理</p>
            <h1 class="card-title">{{ activeTool.title }}</h1>
            <p class="page-subtitle">{{ activeTool.summary }}</p>
          </div>
          <span class="header-meta">.xlsx / .xls</span>
        </div>
      </template>

      <!-- 功能选择 -->
      <aside class="mode-selection" aria-label="处理工具">
        <p class="nav-heading">处理工具 · {{ toolModes.length }} 项</p>
        <el-radio-group v-model="selectedMode" :disabled="processing" aria-label="选择处理功能" @change="handleModeChange">
          <el-radio-button v-for="tool in toolModes" :key="tool.mode" :label="tool.mode">{{ tool.title }}</el-radio-button>
        </el-radio-group>
        <p class="nav-note">先选择处理工具，再按列定义准备文件</p>
      </aside>

      <!-- PDD导入模板转换模式 -->
      <div v-if="selectedMode === 'pdd'" class="upload-section">
        <div class="mode-description">
          <ToolGuide
            :columns="activeTool.columns"
            :input="activeTool.input"
            :output="activeTool.output"
            description="读取第一个 Sheet，自动在前20行识别表头，从下一行开始转换，无需手动删除顶部标题或说明。D、J、K、L、R 列分别为商品、联系人、电话、地址、数量，缺失或异常时会提示原表行号。合并结果可直接转换，输出为 .xlsx。"
          />
        </div>

        <div class="upload-item">
          <el-upload
            ref="uploadPDDFile"
            :auto-upload="false"
            :on-change="handlePDDFileChange"
            :on-remove="handlePDDFileRemove"
            :limit="1"
            accept=".xlsx,.xls"
            drag
          >
            <el-icon class="el-icon--upload"><Upload /></el-icon>
            <div class="el-upload__text">
              拖入 Excel 文件，或<em>选择文件</em>
            </div>
            <template #tip>
              <div class="el-upload__tip">
                支持 .xlsx、.xls · 第一个 Sheet，自动识别前20行表头
              </div>
            </template>
          </el-upload>
        </div>

        <div class="action-section">
          <el-button
            type="primary"
            size="large"
            :loading="processing"
            :disabled="!canProcessPDD"
            @click="handlePDDConvert"
            class="process-button"
          >
            <el-icon v-if="!processing"><download /></el-icon>
            {{ processing ? '处理中...' : '开始转换并下载' }}
          </el-button>
        </div>
      </div>

      <!-- 多文件合并并保留商品明细 -->
      <div v-if="selectedMode === 'merge-product-details'" class="upload-section">
        <div class="mode-description">
          <ToolGuide
            :columns="activeTool.columns"
            :input="activeTool.input"
            :output="activeTool.output"
            description="各文件读取第一个 Sheet，自动识别前20行表头。按联系人、电话、清洗后的地址及地址数字分段识别收件人；数字分段不同不会混合。商品名取 D 列，仅去首尾空格，相同商品累加；D、N 输出商品*数量明细，R 输出总量。其他字段取首条记录，公式按结果导出。缺失收件信息的记录列入待复核 Sheet；数量无效时提示行号，停止处理。"
          />
        </div>

        <div class="upload-item">
          <el-upload
            :auto-upload="false"
            :on-change="handleProductMergeFilesChange"
            :on-remove="handleProductMergeFilesChange"
            :on-exceed="handleProductMergeFilesExceed"
            :file-list="productMergeFiles"
            :disabled="processing"
            :limit="20"
            accept=".xlsx,.xls"
            drag
            multiple
          >
            <el-icon class="el-icon--upload"><Upload /></el-icon>
            <div class="el-upload__text">拖入多个订单文件，或<em>选择文件</em></div>
            <template #tip>
              <div class="el-upload__tip">.xlsx / .xls · 最多 20 个文件，自动识别前20行表头</div>
            </template>
          </el-upload>
        </div>
        <p v-if="productMergeFiles.length" class="files-count">已选择 {{ productMergeFiles.length }} 个文件</p>

        <div class="action-section">
          <el-button
            type="primary"
            size="large"
            :loading="processing"
            :disabled="!canProcessProductMerge"
            @click="handleProductMerge"
            class="process-button"
          >
            <el-icon v-if="!processing"><download /></el-icon>
            {{ processing ? '正在合并…' : '合并商品明细并下载' }}
          </el-button>
        </div>
      </div>

      <div v-if="selectedMode === 'merged-order-tracking'" class="upload-section">
        <div class="mode-description">
          <ToolGuide
            :columns="activeTool.columns"
            :input="activeTool.input"
            :output="activeTool.output"
            description="各文件自动识别前20行表头。按姓名、电话及地址匹配，兼容拼多多的标点、配送备注和省市区变化，地址数字分段不同则复核。用 O 列规格、P 列数量核对原订单汇总；只上传部分原订单会标记校验不足。T 列整串单号写回原订单 S 列，已有不同单号或公式不覆盖。ZIP 包含处理报告，异常行另附待复核清单。"
          />
        </div>
        <div class="upload-item">
          <el-upload
            v-model:file-list="printedOrderFiles"
            :auto-upload="false"
            :disabled="processing"
            :limit="1"
            accept=".xlsx,.xls"
            drag
          >
            <el-icon class="el-icon--upload"><Upload /></el-icon>
            <div class="el-upload__text">拖入打单导出表，或<em>选择文件</em></div>
            <template #tip>
              <div class="el-upload__tip">1 个 Excel 文件，自动识别表头，T 列为快递单号</div>
            </template>
          </el-upload>
        </div>
        <div class="upload-item">
          <el-upload
            v-model:file-list="originalOrderFiles"
            :auto-upload="false"
            :disabled="processing"
            :limit="20"
            accept=".xlsx,.xls"
            drag
            multiple
          >
            <el-icon class="el-icon--upload"><Upload /></el-icon>
            <div class="el-upload__text">拖入合并前的原始订单，或<em>选择文件</em></div>
            <template #tip>
              <div class="el-upload__tip">最多 20 个 Excel 文件，自动识别表头，S 列为回填位置</div>
            </template>
          </el-upload>
        </div>
        <div class="action-section">
          <el-button
            type="primary"
            size="large"
            :loading="processing"
            :disabled="!canFillMergedOrderTracking"
            @click="handleFillMergedOrderTracking"
            class="process-button"
          >
            <el-icon v-if="!processing"><download /></el-icon>
            {{ processing ? '正在回填…' : '回填单号并下载 ZIP' }}
          </el-button>
        </div>
      </div>

      <div v-if="selectedMode === 'split-order-packs'" class="upload-section">
        <ToolGuide
          :columns="activeTool.columns"
          :input="activeTool.input"
          :output="activeTool.output"
          description="自动识别前20行表头，逐行按 R 列数量拆单，满包在前，余数在后。保留顶部内容，末尾追加拆分前的总数量和是否拆分。PDD 模板与拆分行逐条对应，核对数量守恒。请使用单品订单，暂不自动拆分包含多商品的组合明细。"
        />
        <div class="upload-item">
          <el-upload
            v-model:file-list="packOrderFiles"
            :auto-upload="false"
            :disabled="processing"
            :limit="1"
            accept=".xlsx,.xls"
            drag
          >
            <el-icon class="el-icon--upload"><Upload /></el-icon>
            <div class="el-upload__text">拖入原始订单表，或<em>选择文件</em></div>
            <template #tip>
              <div class="el-upload__tip">1 个 Excel 文件，自动识别前20行表头</div>
            </template>
          </el-upload>
        </div>
        <el-form-item label="每包最多份数" for="max-pack-quantity">
          <el-input-number
            id="max-pack-quantity"
            v-model="maxPackQuantity"
            :min="1"
            :max="2147483647"
            :precision="0"
            :disabled="processing"
          />
        </el-form-item>
        <div class="action-section">
          <el-button
            type="primary"
            size="large"
            :loading="processing"
            :disabled="!canSplitOrderPacks"
            @click="handleSplitOrderPacks"
            class="process-button"
          >
            <el-icon v-if="!processing"><download /></el-icon>
            {{ processing ? '正在处理…' : '拆单并下载 ZIP' }}
          </el-button>
        </div>
      </div>

      <div v-if="processTime" class="process-info">
        <el-alert
          :title="`处理完成 · 耗时：${processTime}ms`"
          type="success"
          :closable="false"
          show-icon
        />
      </div>
    </el-card>
  </div>
</template>

<script setup>
import { ref, computed } from 'vue'
import { ElMessage } from 'element-plus'
import { Upload, Document, Download } from '@element-plus/icons-vue'
import axios from 'axios'
import apiConfig from '../config/api'
import ToolGuide from './ToolGuide.vue'

// 配置axios
const axiosInstance = axios.create({
  baseURL: apiConfig.baseURL,
  timeout: apiConfig.timeout
})

const selectedMode = ref('pdd')

// 保持现有功能顺序；列字母直接对应实际文件中的位置。
const toolModes = [
  {
    mode: 'pdd', title: 'PDD导入模板转换',
    summary: '提取订单中的收件与商品信息，转换为 PDD 导入格式',
    input: '第一个 Sheet，自动识别前20行表头', output: 'Excel · PDD 导入模板',
    columns: [['D', '商品信息'], ['J', '联系人'], ['K', '电话'], ['L', '收货地址'], ['R', '商品数量']]
  },
  {
    mode: 'merge-product-details', title: '多文件合并（商品明细）',
    summary: '按收件人汇总多张订单，保留各项商品与数量',
    input: '各文件第一个 Sheet，自动识别表头', output: 'Excel · 合并结果及待复核记录（如有）',
    columns: [['D', '商品明细（输出）'], ['J / K / L', '联系人 / 电话 / 地址'], ['N', '商品规格（输出）'], ['R', '总数量（输出）']]
  },
  {
    mode: 'merged-order-tracking', title: '合并订单单号回填',
    summary: '将打单导出表的整串单号写回合并前的原始订单',
    input: '打单导出表与原始订单均自动识别表头',
    output: 'ZIP · 回填订单、处理报告及待复核清单（如有）',
    columns: [['F → J', '收件人 / 联系人'], ['G → K', '联系方式'], ['H / I → L', '省市区 / 详细地址'], ['T → S', '整串快递单号']]
  },
  {
    mode: 'split-order-packs', title: '拆单、生成PDD导入模板',
    summary: '按每包份数上限拆单，再用拆分结果生成 PDD 导入模板',
    input: '1 个订单文件，第一个 Sheet', output: 'ZIP · 拆分后的订单表及 PDD 导入模板',
    columns: [['D', '商品名称'], ['J / K / L', '联系人 / 电话 / 地址'], ['R', '实际发货数量']]
  },
]
const activeTool = computed(() => toolModes.find(tool => tool.mode === selectedMode.value))

const processing = ref(false)
const processTime = ref(null)

// PDD导入模板转换模式的文件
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

const handleModeChange = () => {
  // 切换模式时清空文件
  pddFile.value = null
  productMergeFiles.value = []
  printedOrderFiles.value = []
  originalOrderFiles.value = []
  packOrderFiles.value = []
  processTime.value = null
}

// PDD导入模板转换模式的文件处理
const handlePDDFileChange = (file) => {
  pddFile.value = file.raw
}

const handlePDDFileRemove = () => {
  pddFile.value = null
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

// PDD导入模板转换处理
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

    // 从响应头获取文件名，如果没有则使用默认名称
    const contentDisposition = response.headers['content-disposition']
    const fileName = getFileNameFromContentDisposition(
      contentDisposition,
      `PDD模板导入_${new Date().toISOString().replace(/[:.]/g, '-')}.xlsx`
    )

    // 创建下载链接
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

const handleProductMergeFilesChange = (_file, files) => {
  productMergeFiles.value = files
  processTime.value = null
}

const handleProductMergeFilesExceed = () => {
  ElMessage.warning('最多选择 20 个 Excel 文件，请分批处理')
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
