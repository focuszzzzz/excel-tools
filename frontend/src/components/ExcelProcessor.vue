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
            description="上传一个Excel文件，系统会读取第一个Sheet的数据。注意：第三行是表头，数据从第四行开始。系统会从J列(联系人)、K列(电话)、L列(收货地址)、D列(商品信息)、R列(商品数量)提取数据，转换为PDD导入模板格式：A:收件人, B:手机号, C:收货地址, D:商品信息, E:商品数量。导出文件会自动在原文件名后添加'-PDD模板导入'后缀。"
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
                支持 .xlsx, .xls 格式文件，第一个Sheet，第三行是表头，数据从第四行开始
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
            description="只读取各文件第一个 Sheet，第 1 行为表头，第 2 行起为数据。清洗 J、K、L 列识别同一收件人，文件内和文件之间都合并。商品名取 D 列，仅去首尾空格，相同商品累加数量；不同商品按首次出现顺序用 + 拼接，商品名和数量之间使用一个 *。D 列商品信息与 N 列商品规格统一写入明细，例如：9.20 吊杏干1斤*7+9.20 鹰嘴豆1斤*6，R 列合计为 13。未重复的记录也统一生成明细。保留首个文件的全部表头，其他字段取收件人首条记录的值，公式按计算结果导出；空或无法解析的数量按 0 处理。"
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
              <div class="el-upload__tip">.xlsx / .xls · 最多 20 个文件，第 1 行表头、第 2 行起数据</div>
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
            description="读取各文件第一个 Sheet。先用完整姓名、联系方式和地址匹配；地址只差省市区前缀时，候选唯一才回填。同一收件人的原始行都写入 T 列整串单号，保留字母和分隔符。未匹配、结果冲突或 S 列已有不同值的行列入待复核清单。"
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
              <div class="el-upload__tip">1 个 Excel 文件，第 1 行表头，T 列为快递单号</div>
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
              <div class="el-upload__tip">最多 20 个 Excel 文件，第 2 行表头，第 3 行起数据</div>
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
          description="逐行按 R 列实际发货数量拆单，满包在前，余数在后。拆分后的订单表末尾追加拆分前的总数量和是否拆分，绿色表示已拆分，红色表示未拆分。PDD 导入模板从拆分后的订单行生成。"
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
              <div class="el-upload__tip">1 个 Excel 文件，自动识别第 1 行或第 2 行表头</div>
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
    input: '第一个 Sheet，第 3 行表头', output: 'Excel · PDD 导入模板',
    columns: [['D', '商品信息'], ['J', '联系人'], ['K', '电话'], ['L', '收货地址'], ['R', '商品数量']]
  },
  {
    mode: 'merge-product-details', title: '多文件合并（商品明细）',
    summary: '按收件人汇总多张订单，保留各项商品与数量',
    input: '各文件第一个 Sheet，第 1 行表头', output: 'Excel · 保留原表全部列',
    columns: [['D', '商品明细（输出）'], ['J / K / L', '联系人 / 电话 / 地址'], ['N', '商品规格（输出）'], ['R', '总数量（输出）']]
  },
  {
    mode: 'merged-order-tracking', title: '合并订单单号回填',
    summary: '将打单导出表的整串单号写回合并前的原始订单',
    input: '打单导出表第 1 行表头，原始订单第 2 行表头',
    output: 'ZIP · 回填后的原始订单及待复核清单（如有）',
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
    ElMessage.error(error.response?.data?.message || '处理失败，请检查文件格式是否正确')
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
    ElMessage.success('回填完成，结果已开始下载')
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
    ElMessage.error('合并失败，请确认上传有效的 Excel 文件，第 1 行为表头，并包含 D、J、K、L、N、R 列')
  } finally {
    processing.value = false
  }
}

</script>
