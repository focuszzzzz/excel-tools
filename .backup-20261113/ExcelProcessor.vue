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

      <!-- 多文件合并模式 -->
      <div v-if="selectedMode === 'merge'" class="upload-section">
        <div class="mode-description">
          <ToolGuide
            :columns="activeTool.columns"
            :input="activeTool.input"
            :output="activeTool.output"
            description="支持上传多个Excel文件，每个文件仅处理Sheet1。列结构：A:联系人, B:联系电话, C:收货地址, D:发货数量。系统会自动将A、B、C三列拼接后清洗（只保留汉字、字母和数字），生成E列唯一识别码，然后以E列为基准进行合并，相同识别码的行会合并，D列发货数量会自动累加。"
          />
        </div>

        <div class="upload-item">
          <el-upload
            ref="uploadMergeFiles"
            :auto-upload="false"
            :on-change="handleMergeFilesChange"
            :on-remove="handleMergeFilesRemove"
            :file-list="mergeFiles"
            :limit="20"
            accept=".xlsx,.xls"
            drag
            multiple
          >
            <el-icon class="el-icon--upload"><Upload /></el-icon>
            <div class="el-upload__text">
              拖入 Excel 文件，或<em>选择文件</em>
            </div>
            <template #tip>
              <div class="el-upload__tip">
                支持 .xlsx, .xls 格式文件，数据在Sheet1，可上传多个文件
              </div>
            </template>
          </el-upload>
        </div>

        <p v-if="mergeFiles.length > 0" class="files-count">已选择 {{ mergeFiles.length }} 个文件</p>

        <div class="action-section">
          <el-button
            type="primary"
            size="large"
            :loading="processing"
            :disabled="!canProcessMerge"
            @click="handleMerge"
            class="process-button"
          >
            <el-icon v-if="!processing"><download /></el-icon>
            {{ processing ? '处理中...' : '开始合并并下载' }}
          </el-button>
        </div>
      </div>

      <!-- 老杜专用计算任务耗时模式 -->
      <div v-if="selectedMode === 'task-duration'" class="upload-section">
        <div class="mode-description">
          <ToolGuide
            :columns="activeTool.columns"
            :input="activeTool.input"
            :output="activeTool.output"
            description="上传 1 个 Excel 文件，读取第一个 Sheet，从第二行开始处理。P列为任务下达时间，R列为任务完成时间（示例：2026/04/27 14:26:58）。当 P、R 两列都存在有效时间时，在 Y 列写入任务耗时，格式统一为“X天 HH:mm:ss”；如果完成时间早于下达时间，则写入“完成时间早于下达时间”。另外，如果 Y 列表头为空，会自动补上“任务耗时”。"
          />
        </div>

        <div class="upload-item">
          <el-upload
            ref="uploadTaskDurationFile"
            :auto-upload="false"
            :on-change="handleTaskDurationFileChange"
            :on-remove="handleTaskDurationFileRemove"
            :limit="1"
            accept=".xlsx,.xls"
            drag
          >
            <el-icon class="el-icon--upload"><Upload /></el-icon>
            <div class="el-upload__text">
              将 Excel 文件拖到此处，或<em>选择文件</em>
            </div>
            <template #tip>
              <div class="el-upload__tip">
                支持 .xlsx, .xls 格式文件，只处理第一个 Sheet，数据从第二行开始
              </div>
            </template>
          </el-upload>
        </div>

        <div class="action-section">
          <el-button
            type="primary"
            size="large"
            :loading="processing"
            :disabled="!canProcessTaskDuration"
            @click="handleTaskDuration"
            class="process-button"
          >
            <el-icon v-if="!processing"><download /></el-icon>
            {{ processing ? '处理中...' : '开始处理并下载' }}
          </el-button>
        </div>
      </div>

      <!-- 复核运费模式 -->
      <div v-if="selectedMode === 'review-shipping'" class="upload-section">
        <div class="mode-description">
          <ToolGuide
            :columns="activeTool.columns"
            :input="activeTool.input"
            :output="activeTool.output"
            description="上传订单文件（使用“订单”Sheet）和价格文件（包含通达系快递、邮政快递、韵达快运Sheet）。系统会按规则计算复核运费并写入订单Sheet的AP列（表头：复核运费），再与AG列做比对；若有差异，该行AP单元格会标红。"
          />
        </div>

        <div class="upload-item">
          <el-upload
            ref="uploadReviewOrderFile"
            :auto-upload="false"
            :on-change="handleReviewOrderFileChange"
            :on-remove="handleReviewOrderFileRemove"
            :limit="1"
            accept=".xlsx,.xls"
            drag
          >
            <el-icon class="el-icon--upload"><Upload /></el-icon>
            <div class="el-upload__text">
              将订单Excel拖到此处，或<em>选择文件</em>
            </div>
            <template #tip>
              <div class="el-upload__tip">
                支持 .xlsx, .xls，优先读取“订单”Sheet
              </div>
            </template>
          </el-upload>
        </div>

        <div class="upload-item">
          <el-upload
            ref="uploadReviewPriceFile"
            :auto-upload="false"
            :on-change="handleReviewPriceFileChange"
            :on-remove="handleReviewPriceFileRemove"
            :limit="1"
            accept=".xlsx,.xls"
            drag
          >
            <el-icon class="el-icon--upload"><Upload /></el-icon>
            <div class="el-upload__text">
              将价格Excel拖到此处，或<em>选择文件</em>
            </div>
            <template #tip>
              <div class="el-upload__tip">
                支持 .xlsx, .xls，需包含通达系快递/邮政快递/韵达快运Sheet
              </div>
            </template>
          </el-upload>
        </div>

        <div class="action-section">
          <el-button
            type="primary"
            size="large"
            :loading="processing"
            :disabled="!canProcessReviewShipping"
            @click="handleReviewShipping"
            class="process-button"
          >
            <el-icon v-if="!processing"><download /></el-icon>
            {{ processing ? '处理中...' : '开始复核并下载' }}
          </el-button>
        </div>
      </div>

      <!-- 快递单号回填模式 -->
      <div v-if="selectedMode === 'tracking'" class="upload-section">
        <div class="mode-description">
          <ToolGuide
            :columns="activeTool.columns"
            :input="activeTool.input"
            :output="activeTool.output"
            description="源文件（1个）包含：A:联系人, B:电话, C:收货地址(短), D:快递单号。待回填文件（多个）包含：A:联系人, B:电话, C:收货地址(全), D:快递单号列(待回填)。系统会自动清洗数据（只保留汉字、字母和数字），然后进行地址比对和身份校验，匹配成功后回填快递单号，最后打包成ZIP文件下载。"
          />
        </div>

        <div class="upload-item">
          <el-upload
            ref="uploadSourceFile"
            :auto-upload="false"
            :on-change="handleSourceFileChange"
            :on-remove="handleSourceFileRemove"
            :limit="1"
            accept=".xlsx,.xls"
            drag
          >
            <el-icon class="el-icon--upload"><Upload /></el-icon>
            <div class="el-upload__text">
              将源文件Excel拖到此处，或<em>选择文件</em>
            </div>
            <template #tip>
              <div class="el-upload__tip">
                支持 .xlsx, .xls 格式文件，Sheet1：A:联系人, B:电话, C:收货地址(短), D:快递单号
              </div>
            </template>
          </el-upload>
        </div>

        <div class="upload-item">
          <el-upload
            ref="uploadTargetFiles"
            :auto-upload="false"
            :on-change="handleTargetFilesChange"
            :on-remove="handleTargetFilesRemove"
            :file-list="targetFiles"
            :limit="20"
            accept=".xlsx,.xls"
            drag
            multiple
          >
            <el-icon class="el-icon--upload"><Upload /></el-icon>
            <div class="el-upload__text">
              将待回填Excel文件拖到此处，或<em>选择文件</em>
            </div>
            <template #tip>
              <div class="el-upload__tip">
                支持 .xlsx, .xls 格式文件，Sheet1：A:联系人, B:电话, C:收货地址(全), D:快递单号列(待回填)，可上传多个文件
              </div>
            </template>
          </el-upload>
        </div>

        <p v-if="targetFiles.length > 0" class="files-count">已选择 {{ targetFiles.length }} 个文件</p>

        <div class="action-section">
          <el-button
            type="primary"
            size="large"
            :loading="processing"
            :disabled="!canProcessTracking"
            @click="handleFillTracking"
            class="process-button"
          >
            <el-icon v-if="!processing"><download /></el-icon>
            {{ processing ? '处理中...' : '开始回填并下载ZIP' }}
          </el-button>
        </div>
      </div>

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

      <!-- 多文件合并与同类项汇总（升级版）模式 -->
      <div v-if="selectedMode === 'merge-v2'" class="upload-section">
        <div class="mode-description">
          <ToolGuide
            :columns="activeTool.columns"
            :input="activeTool.input"
            :output="activeTool.output"
            description="支持上传多个Excel文件，每个文件仅处理Sheet1。注意：第三行是表头，数据从第四行开始（第一行和第二行忽略）。列结构：J列(联系人)、K列(电话)、L列(收货地址)、D列(商品信息)、R列(商品数量)。系统会自动将J、K、L三列拼接后清洗（只保留汉字、字母和数字），生成唯一识别码，然后以唯一识别码为基准进行合并，相同识别码的行会合并，R列商品数量会自动累加。导出结果包含：联系人、电话、收货地址、商品信息、商品数量、唯一识别码（带表头）。"
          />
        </div>

        <div class="upload-item">
          <el-upload
            ref="uploadMergeV2Files"
            :auto-upload="false"
            :on-change="handleMergeV2FilesChange"
            :on-remove="handleMergeV2FilesRemove"
            :file-list="mergeV2Files"
            :limit="20"
            accept=".xlsx,.xls"
            drag
            multiple
          >
            <el-icon class="el-icon--upload"><Upload /></el-icon>
            <div class="el-upload__text">
              拖入 Excel 文件，或<em>选择文件</em>
            </div>
            <template #tip>
              <div class="el-upload__tip">
                支持 .xlsx, .xls 格式文件，数据在Sheet1，第三行是表头，数据从第四行开始（第一行和第二行忽略），可上传多个文件
              </div>
            </template>
          </el-upload>
        </div>

        <p v-if="mergeV2Files.length > 0" class="files-count">已选择 {{ mergeV2Files.length }} 个文件</p>

        <div class="action-section">
          <el-button
            type="primary"
            size="large"
            :loading="processing"
            :disabled="!canProcessMergeV2"
            @click="handleMergeV2"
            class="process-button"
          >
            <el-icon v-if="!processing"><download /></el-icon>
            {{ processing ? '处理中...' : '开始合并并下载' }}
          </el-button>
        </div>
      </div>

      <!-- 单文件同类项合并模式 -->
      <div v-if="selectedMode === 'merge-single'" class="upload-section">
        <div class="mode-description">
          <ToolGuide
            :columns="activeTool.columns"
            :input="activeTool.input"
            :output="activeTool.output"
            description="上传 1 个 Excel 文件，只处理第一个 Sheet，第 1 行是表头，第 2 行开始是数据。列结构：D列商品信息、J列联系人、K列电话、L列收货地址、R列商品数量。系统将联系人、电话、地址拼接并清洗，只保留汉字、字母和数字；识别码相同的行合并，商品数量累加。商品信息保留第一条，导出联系人、电话、收货地址、商品信息、商品数量、唯一识别码六列。"
          />
        </div>

        <div class="upload-item">
          <el-upload
            :auto-upload="false"
            :on-change="handleSingleMergeFileChange"
            :on-remove="handleSingleMergeFileRemove"
            :on-exceed="handleSingleMergeFileExceed"
            :limit="1"
            :disabled="processing"
            accept=".xlsx,.xls"
            drag
          >
            <el-icon class="el-icon--upload"><Upload /></el-icon>
            <div class="el-upload__text">
              将一个 Excel 文件拖到此处，或<em>选择文件</em>
            </div>
            <template #tip>
              <div class="el-upload__tip">
                支持 .xlsx, .xls 格式，第 1 行表头、第 2 行起数据；更换文件请先移除已选文件
              </div>
            </template>
          </el-upload>
        </div>

        <div class="action-section">
          <el-button
            type="primary"
            size="large"
            :loading="processing"
            :disabled="!canProcessSingleMerge"
            @click="handleSingleMerge"
            class="process-button"
          >
            <el-icon v-if="!processing"><download /></el-icon>
            {{ processing ? '处理中...' : '开始合并并下载' }}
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

      <!-- 快递单号模糊回填（升级版）模式 -->
      <div v-if="selectedMode === 'tracking-v2'" class="upload-section">
        <div class="mode-description">
          <ToolGuide
            :columns="activeTool.columns"
            :input="activeTool.input"
            :output="activeTool.output"
            description="源文件（1个）包含：F:收件人, G:电话号码, I:地址(短), T:快递单号，第一行是表头，第二行开始是数据。待回填文件（多个）包含：J:联系人, K:电话号, L:详细地址(长), S:待回填快递单号列，第一行忽略，第二行是表头，第三行开始是数据。系统会自动清洗数据（只保留汉字、字母和数字），然后进行地址比对和身份校验，匹配成功后回填快递单号到S列，最后打包成ZIP文件下载。"
          />
        </div>

        <div class="upload-item">
          <el-upload
            ref="uploadSourceFileV2"
            :auto-upload="false"
            :on-change="handleSourceFileV2Change"
            :on-remove="handleSourceFileV2Remove"
            :limit="1"
            accept=".xlsx,.xls"
            drag
          >
            <el-icon class="el-icon--upload"><Upload /></el-icon>
            <div class="el-upload__text">
              将源文件Excel拖到此处，或<em>选择文件</em>
            </div>
            <template #tip>
              <div class="el-upload__tip">
                支持 .xlsx, .xls 格式文件，Sheet1：F:收件人, G:电话号码, I:地址(短), T:快递单号，第一行是表头，第二行开始是数据
              </div>
            </template>
          </el-upload>
        </div>

        <div class="upload-item">
          <el-upload
            ref="uploadTargetFilesV2"
            :auto-upload="false"
            :on-change="handleTargetFilesV2Change"
            :on-remove="handleTargetFilesV2Remove"
            :file-list="targetFilesV2"
            :limit="20"
            accept=".xlsx,.xls"
            drag
            multiple
          >
            <el-icon class="el-icon--upload"><Upload /></el-icon>
            <div class="el-upload__text">
              将待回填Excel文件拖到此处，或<em>选择文件</em>
            </div>
            <template #tip>
              <div class="el-upload__tip">
                支持 .xlsx, .xls 格式文件，Sheet1：J:联系人, K:电话号, L:详细地址(长), S:待回填快递单号列，第一行忽略，第二行是表头，第三行开始是数据，可上传多个文件
              </div>
            </template>
          </el-upload>
        </div>

        <p v-if="targetFilesV2.length > 0" class="files-count">已选择 {{ targetFilesV2.length }} 个文件</p>

        <div class="action-section">
          <el-button
            type="primary"
            size="large"
            :loading="processing"
            :disabled="!canProcessTrackingV2"
            @click="handleFillTrackingV2"
            class="process-button"
          >
            <el-icon v-if="!processing"><download /></el-icon>
            {{ processing ? '处理中...' : '开始回填并下载ZIP' }}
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

      <!-- 双Sheet成绩求平均输出到Sheet3模式 -->
      <div v-if="selectedMode === 'average-score'" class="upload-section">
        <div class="mode-description">
          <ToolGuide
            :columns="activeTool.columns"
            :input="activeTool.input"
            :output="activeTool.output"
            description="上传 1 个包含 Sheet1、Sheet2、Sheet3 的 Excel 文件。三个 Sheet 都有表头，数据从第二行开始。Sheet1 和 Sheet2 的 A、B、C 列分别为学号、姓名、成绩。系统会先对 A 列学号去除各种符号后进行匹配；如果两个 Sheet 中学号相同，则将两边 C 列成绩相加后求平均值，并写入 Sheet3 的 C 列，同时把对应的 A、B 列原样写入 Sheet3 的 A、B 列。"
          />
        </div>

        <div class="upload-item">
          <el-upload
            ref="uploadAverageScoreFile"
            :auto-upload="false"
            :on-change="handleAverageScoreFileChange"
            :on-remove="handleAverageScoreFileRemove"
            :limit="1"
            accept=".xlsx,.xls"
            drag
          >
            <el-icon class="el-icon--upload"><Upload /></el-icon>
            <div class="el-upload__text">
              将 Excel 文件拖到此处，或<em>选择文件</em>
            </div>
            <template #tip>
              <div class="el-upload__tip">
                支持 .xlsx, .xls 格式文件，需要包含 Sheet1、Sheet2、Sheet3
              </div>
            </template>
          </el-upload>
        </div>

        <div class="action-section">
          <el-button
            type="primary"
            size="large"
            :loading="processing"
            :disabled="!canProcessAverageScore"
            @click="handleAverageScore"
            class="process-button"
          >
            <el-icon v-if="!processing"><download /></el-icon>
            {{ processing ? '处理中...' : '开始处理并下载' }}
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

const selectedMode = ref('merge')

// 保持现有功能顺序；列字母直接对应实际文件中的位置。
const toolModes = [
  {
    mode: 'merge', title: '多文件合并与同类项汇总',
    summary: '将分散的发货表按收件信息合并，汇总发货数量',
    input: '第一个 Sheet，可选多个文件', output: 'Excel · 5 列',
    columns: [['A', '联系人'], ['B', '联系电话'], ['C', '收货地址'], ['D', '发货数量']]
  },
  {
    mode: 'tracking', title: '快递单号模糊回填',
    summary: '从单号源表匹配收件信息，批量回填待处理文件',
    input: '1 个源文件 + 多个待回填文件', output: 'ZIP · 回填后的 Excel',
    columns: [['A', '联系人'], ['B', '电话'], ['C', '收货地址'], ['D', '快递单号']]
  },
  {
    mode: 'pdd', title: 'PDD导入模板转换',
    summary: '提取订单中的收件与商品信息，转换为 PDD 导入格式',
    input: '第一个 Sheet，第 3 行表头', output: 'Excel · PDD 导入模板',
    columns: [['D', '商品信息'], ['J', '联系人'], ['K', '电话'], ['L', '收货地址'], ['R', '商品数量']]
  },
  {
    mode: 'merge-v2', title: '多文件合并与同类项汇总（升级版）',
    summary: '按联系人、电话和地址识别同一收件人，累加商品数量',
    input: '第一个 Sheet，第 3 行表头', output: 'Excel · 6 列',
    columns: [['D', '商品信息'], ['J', '联系人'], ['K', '电话'], ['L', '收货地址'], ['R', '商品数量']]
  },
  {
    mode: 'merge-single', title: '单文件同类项合并',
    summary: '在一张订单表内合并同一收件人的多行记录',
    input: '第一个 Sheet，第 1 行表头', output: 'Excel · 6 列',
    columns: [['D', '商品信息'], ['J', '联系人'], ['K', '电话'], ['L', '收货地址'], ['R', '商品数量']]
  },
  {
    mode: 'merge-product-details', title: '多文件合并（商品明细）',
    summary: '按收件人汇总多张订单，保留各项商品与数量',
    input: '各文件第一个 Sheet，第 1 行表头', output: 'Excel · 保留原表全部列',
    columns: [['D', '商品明细（输出）'], ['J / K / L', '联系人 / 电话 / 地址'], ['N', '商品规格（输出）'], ['R', '总数量（输出）']]
  },
  {
    mode: 'tracking-v2', title: '快递单号模糊回填（升级版）',
    summary: '匹配源表与订单表中的收件信息，将快递单号回填到 S 列',
    input: '源表第 1 行表头，待回填表第 2 行表头', output: 'ZIP · 回填后的 Excel',
    columns: [['F → J', '收件人 / 联系人'], ['G → K', '电话'], ['I → L', '短地址 / 详细地址'], ['T → S', '快递单号']]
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
  {
    mode: 'average-score', title: '双Sheet成绩求平均输出到Sheet3',
    summary: '按学号匹配两张成绩表，将平均成绩写入第三张表',
    input: '包含 Sheet1、Sheet2、Sheet3，第 1 行表头', output: 'Excel · 成绩写入 Sheet3',
    columns: [['A', '学号'], ['B', '姓名'], ['C', '成绩']]
  },
  {
    mode: 'task-duration', title: '老杜专用计算任务耗时',
    summary: '根据任务下达与完成时间，逐行计算耗时',
    input: '第一个 Sheet，第 1 行表头', output: 'Excel · 耗时写入 Y 列',
    columns: [['P', '任务下达时间'], ['R', '任务完成时间'], ['Y', '任务耗时（输出）']]
  },
  {
    mode: 'review-shipping', title: '复核运费（订单+价格表）',
    summary: '根据价格表重新核算运费，标出与原运费不同的记录',
    input: '订单文件 + 价格文件', output: 'Excel · 差异单元格标红',
    columns: [['AG', '原运费'], ['AP', '复核运费（输出）']]
  }
]
const activeTool = computed(() => toolModes.find(tool => tool.mode === selectedMode.value))

const processing = ref(false)
const processTime = ref(null)

// 多文件合并模式的文件列表
const mergeFiles = ref([])

// 快递单号回填模式的文件
const sourceFile = ref(null)
const targetFiles = ref([])

// PDD导入模板转换模式的文件
const pddFile = ref(null)

// 多文件合并与同类项汇总（升级版）模式的文件列表
const mergeV2Files = ref([])
const singleMergeFile = ref(null)
const productMergeFiles = ref([])

// 快递单号模糊回填（升级版）模式的文件
const sourceFileV2 = ref(null)
const targetFilesV2 = ref([])
const printedOrderFiles = ref([])
const originalOrderFiles = ref([])
const packOrderFiles = ref([])
const maxPackQuantity = ref(5)

// 双Sheet成绩求平均输出到Sheet3模式的文件
const averageScoreFile = ref(null)
// 老杜专用计算任务耗时模式的文件
const taskDurationFile = ref(null)
// 复核运费模式的文件
const reviewOrderFile = ref(null)
const reviewPriceFile = ref(null)

const canProcessMerge = computed(() => {
  return mergeFiles.value.length > 0 && !processing.value
})

const canProcessTracking = computed(() => {
  return sourceFile.value && targetFiles.value.length > 0 && !processing.value
})

const canProcessPDD = computed(() => {
  return pddFile.value && !processing.value
})

const canProcessMergeV2 = computed(() => {
  return mergeV2Files.value.length > 0 && !processing.value
})

const canProcessSingleMerge = computed(() => {
  return !!singleMergeFile.value && !processing.value
})

const canProcessProductMerge = computed(() => {
  return productMergeFiles.value.length > 0 && !processing.value
})

const canProcessTrackingV2 = computed(() => {
  return sourceFileV2.value && targetFilesV2.value.length > 0 && !processing.value
})

const canFillMergedOrderTracking = computed(() => {
  return printedOrderFiles.value.length === 1 && originalOrderFiles.value.length > 0 && !processing.value
})

const canSplitOrderPacks = computed(() => {
  return !!packOrderFiles.value[0]?.raw && Number.isInteger(maxPackQuantity.value)
    && maxPackQuantity.value > 0 && !processing.value
})

const canProcessAverageScore = computed(() => {
  return averageScoreFile.value && !processing.value
})

const canProcessTaskDuration = computed(() => {
  return taskDurationFile.value && !processing.value
})

const canProcessReviewShipping = computed(() => {
  return reviewOrderFile.value && reviewPriceFile.value && !processing.value
})

const handleModeChange = () => {
  // 切换模式时清空文件
  mergeFiles.value = []
  sourceFile.value = null
  targetFiles.value = []
  pddFile.value = null
  mergeV2Files.value = []
  singleMergeFile.value = null
  productMergeFiles.value = []
  sourceFileV2.value = null
  targetFilesV2.value = []
  printedOrderFiles.value = []
  originalOrderFiles.value = []
  packOrderFiles.value = []
  averageScoreFile.value = null
  taskDurationFile.value = null
  reviewOrderFile.value = null
  reviewPriceFile.value = null
  processTime.value = null
}

// 多文件合并模式的文件处理
const handleMergeFilesChange = (file, fileList) => {
  mergeFiles.value = fileList.map(item => ({
    name: item.name,
    raw: item.raw
  }))
}

const handleMergeFilesRemove = (file, fileList) => {
  mergeFiles.value = fileList.map(item => ({
    name: item.name,
    raw: item.raw
  }))
}

// 快递单号回填模式的文件处理
const handleSourceFileChange = (file) => {
  sourceFile.value = file.raw
}

const handleSourceFileRemove = () => {
  sourceFile.value = null
}

const handleTargetFilesChange = (file, fileList) => {
  targetFiles.value = fileList.map(item => ({
    name: item.name,
    raw: item.raw
  }))
}

const handleTargetFilesRemove = (file, fileList) => {
  targetFiles.value = fileList.map(item => ({
    name: item.name,
    raw: item.raw
  }))
}

// PDD导入模板转换模式的文件处理
const handlePDDFileChange = (file) => {
  pddFile.value = file.raw
}

const handlePDDFileRemove = () => {
  pddFile.value = null
}

// 快递单号模糊回填（升级版）模式的文件处理
const handleSourceFileV2Change = (file) => {
  sourceFileV2.value = file.raw
}

const handleSourceFileV2Remove = () => {
  sourceFileV2.value = null
}

const handleTargetFilesV2Change = (file, fileList) => {
  targetFilesV2.value = fileList.map(item => ({
    name: item.name,
    raw: item.raw
  }))
}

const handleTargetFilesV2Remove = (file, fileList) => {
  targetFilesV2.value = fileList.map(item => ({
    name: item.name,
    raw: item.raw
  }))
}

// 多文件合并与同类项汇总（升级版）模式的文件处理
const handleMergeV2FilesChange = (file, fileList) => {
  mergeV2Files.value = fileList.map(item => ({
    name: item.name,
    raw: item.raw
  }))
}

const handleMergeV2FilesRemove = (file, fileList) => {
  mergeV2Files.value = fileList.map(item => ({
    name: item.name,
    raw: item.raw
  }))
}

// 双Sheet成绩求平均输出到Sheet3模式的文件处理
const handleAverageScoreFileChange = (file) => {
  averageScoreFile.value = file.raw
}

const handleAverageScoreFileRemove = () => {
  averageScoreFile.value = null
}

// 老杜专用计算任务耗时模式的文件处理
const handleTaskDurationFileChange = (file) => {
  taskDurationFile.value = file.raw
}

const handleTaskDurationFileRemove = () => {
  taskDurationFile.value = null
}

// 复核运费模式的文件处理
const handleReviewOrderFileChange = (file) => {
  reviewOrderFile.value = file.raw
}

const handleReviewOrderFileRemove = () => {
  reviewOrderFile.value = null
}

const handleReviewPriceFileChange = (file) => {
  reviewPriceFile.value = file.raw
}

const handleReviewPriceFileRemove = () => {
  reviewPriceFile.value = null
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

// 多文件合并处理
const handleMerge = async () => {
  if (!canProcessMerge.value) {
    ElMessage.warning('请至少上传一个Excel文件')
    return
  }

  processing.value = true
  processTime.value = null

  const formData = new FormData()
  mergeFiles.value.forEach((file, index) => {
    formData.append('files', file.raw)
  })

  const startTime = Date.now()

  try {
    const response = await axiosInstance.post('/excel/merge', formData, {
      headers: {
        'Content-Type': 'multipart/form-data'
      },
      responseType: 'blob'
    })

    const endTime = Date.now()
    processTime.value = endTime - startTime

    // 创建下载链接
    const blob = new Blob([response.data], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    })
    const url = window.URL.createObjectURL(blob)
    const link = document.createElement('a')
    link.href = url
    link.download = `合并结果_${new Date().toISOString().replace(/[:.]/g, '-')}.xlsx`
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

// 快递单号回填处理
const handleFillTracking = async () => {
  if (!canProcessTracking.value) {
    ElMessage.warning('请先上传源文件和至少一个待回填文件')
    return
  }

  processing.value = true
  processTime.value = null

  const formData = new FormData()
  formData.append('sourceFile', sourceFile.value)
  targetFiles.value.forEach((file) => {
    formData.append('targetFiles', file.raw)
  })

  const startTime = Date.now()

  try {
    const response = await axiosInstance.post('/excel/fill-tracking', formData, {
      headers: {
        'Content-Type': 'multipart/form-data'
      },
      responseType: 'blob'
    })

    const endTime = Date.now()
    processTime.value = endTime - startTime

    // 创建下载链接（ZIP文件）
    const blob = new Blob([response.data], {
      type: 'application/zip'
    })
    const url = window.URL.createObjectURL(blob)
    const link = document.createElement('a')
    link.href = url
    link.download = `回填结果_${new Date().toISOString().replace(/[:.]/g, '-')}.zip`
    document.body.appendChild(link)
    link.click()
    document.body.removeChild(link)
    window.URL.revokeObjectURL(url)

    ElMessage.success('处理完成，ZIP文件已开始下载')
  } catch (error) {
    console.error('处理失败:', error)
    ElMessage.error(error.response?.data?.message || '处理失败，请检查文件格式是否正确')
  } finally {
    processing.value = false
  }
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

// 多文件合并与同类项汇总（升级版）处理
const handleMergeV2 = async () => {
  if (!canProcessMergeV2.value) {
    ElMessage.warning('请至少上传一个Excel文件')
    return
  }

  processing.value = true
  processTime.value = null

  const formData = new FormData()
  mergeV2Files.value.forEach((file, index) => {
    formData.append('files', file.raw)
  })

  const startTime = Date.now()

  try {
    const response = await axiosInstance.post('/excel/merge-v2', formData, {
      headers: {
        'Content-Type': 'multipart/form-data'
      },
      responseType: 'blob'
    })

    const endTime = Date.now()
    processTime.value = endTime - startTime

    // 创建下载链接
    const blob = new Blob([response.data], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    })
    const url = window.URL.createObjectURL(blob)
    const link = document.createElement('a')
    link.href = url
    link.download = `合并结果_升级版_${new Date().toISOString().replace(/[:.]/g, '-')}.xlsx`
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

// 快递单号模糊回填（升级版）处理
const handleFillTrackingV2 = async () => {
  if (!canProcessTrackingV2.value) {
    ElMessage.warning('请先上传源文件和至少一个待回填文件')
    return
  }

  processing.value = true
  processTime.value = null

  const formData = new FormData()
  formData.append('sourceFile', sourceFileV2.value)
  targetFilesV2.value.forEach((file) => {
    formData.append('targetFiles', file.raw)
  })

  const startTime = Date.now()

  try {
    const response = await axiosInstance.post('/excel/fill-tracking-v2', formData, {
      headers: {
        'Content-Type': 'multipart/form-data'
      },
      responseType: 'blob'
    })

    const endTime = Date.now()
    processTime.value = endTime - startTime

    // 创建下载链接（ZIP文件）
    const blob = new Blob([response.data], {
      type: 'application/zip'
    })
    const url = window.URL.createObjectURL(blob)
    const link = document.createElement('a')
    link.href = url
    link.download = `回填结果_升级版_${new Date().toISOString().replace(/[:.]/g, '-')}.zip`
    document.body.appendChild(link)
    link.click()
    document.body.removeChild(link)
    window.URL.revokeObjectURL(url)

    ElMessage.success('处理完成，ZIP文件已开始下载')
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

const handleSingleMergeFileChange = (file) => {
  singleMergeFile.value = file.raw
  processTime.value = null
}

const handleSingleMergeFileRemove = () => {
  singleMergeFile.value = null
  processTime.value = null
}

const handleSingleMergeFileExceed = () => {
  ElMessage.warning('只能上传一个 Excel 文件，更换文件请先移除已选文件')
}

const handleSingleMerge = async () => {
  if (!canProcessSingleMerge.value) {
    ElMessage.warning('请先上传一个 Excel 文件')
    return
  }

  processing.value = true
  processTime.value = null
  const file = singleMergeFile.value
  const formData = new FormData()
  formData.append('file', file)
  const startTime = Date.now()

  try {
    const response = await axiosInstance.post('/excel/merge-single', formData, {
      responseType: 'blob'
    })
    const baseName = file.name.replace(/\.[^.]+$/, '')
    const fileName = getFileNameFromContentDisposition(
      response.headers['content-disposition'],
      `${baseName}-单表合并结果.xlsx`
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
    ElMessage.success('单文件合并完成，文件已开始下载')
  } catch (error) {
    console.error('单文件合并失败:', error)
    ElMessage.error('单文件合并失败，请检查文件格式及 D、J、K、L、R 列数据是否正确')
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

// 双Sheet成绩求平均输出到Sheet3处理
const handleAverageScore = async () => {
  if (!canProcessAverageScore.value) {
    ElMessage.warning('请先上传一个包含三个 Sheet 的 Excel 文件')
    return
  }

  processing.value = true
  processTime.value = null

  const formData = new FormData()
  formData.append('file', averageScoreFile.value)

  const startTime = Date.now()

  try {
    const response = await axiosInstance.post('/excel/average-score-sheet', formData, {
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
      `成绩平均结果_${new Date().toISOString().replace(/[:.]/g, '-')}.xlsx`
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
    ElMessage.error(error.response?.data?.message || '处理失败，请检查文件格式、Sheet 数量和列结构是否正确')
  } finally {
    processing.value = false
  }
}

// 老杜专用计算任务耗时处理
const handleTaskDuration = async () => {
  if (!canProcessTaskDuration.value) {
    ElMessage.warning('请先上传一个 Excel 文件')
    return
  }

  processing.value = true
  processTime.value = null

  const formData = new FormData()
  formData.append('file', taskDurationFile.value)

  const startTime = Date.now()

  try {
    const response = await axiosInstance.post('/excel/task-duration', formData, {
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
      `任务耗时结果_${new Date().toISOString().replace(/[:.]/g, '-')}.xlsx`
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
    ElMessage.error(error.response?.data?.message || '处理失败，请检查文件格式和时间列数据是否正确')
  } finally {
    processing.value = false
  }
}

// 复核运费处理
const handleReviewShipping = async () => {
  if (!canProcessReviewShipping.value) {
    ElMessage.warning('请先上传订单文件和价格文件')
    return
  }

  processing.value = true
  processTime.value = null

  const formData = new FormData()
  formData.append('orderFile', reviewOrderFile.value)
  formData.append('priceFile', reviewPriceFile.value)

  const startTime = Date.now()

  try {
    const response = await axiosInstance.post('/excel/review-shipping', formData, {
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
      `复核运费结果_${new Date().toISOString().replace(/[:.]/g, '-')}.xlsx`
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

    ElMessage.success('复核运费完成，文件已开始下载')
  } catch (error) {
    console.error('复核运费失败:', error)
    ElMessage.error(error.response?.data?.message || '处理失败，请检查订单和价格文件格式是否正确')
  } finally {
    processing.value = false
  }
}
</script>
