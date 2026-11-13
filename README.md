# Excel自动化处理工具

基于 Spring Boot 3 + Vue 3 的 Excel 自动化处理工具，支持订单表合并、快递单号回填、PDD 导入模板转换和按每包份数拆单。

## 技术栈

### 后端
- Spring Boot 3.2.0
- Java 17
- EasyExcel 3.3.2
- Apache POI 5.2.5

### 前端
- Vue 3.3.4
- Vite 5.0.8
- Element Plus 2.4.4
- Axios 1.6.2

## 功能特性

页面上的处理工具共 4 项。

### 多文件合并（商品明细）

- 上传一个或多个 `.xlsx` / `.xls` 文件，各文件只读第一个 Sheet，第 1 行表头、第 2 行起数据。
- J 联系人、K 电话、L 收货地址拼接后清洗，只保留汉字、英文字母和数字，以此识别同一收件人。
- 商品名取 D 列，仅去首尾空格，完全相同的商品数量累加；不同商品按首次出现顺序用 `+` 拼接。
- D 商品信息与 N 商品规格统一写入 `商品名*数量` 明细，R 写总数量。所有记录统一生成，包括未重复的收件人。
- 示例：`9.20 吊杏干1斤*7+9.20 鹰嘴豆1斤*6`，总数量为 `13`，使用单个星号。
- 输出保留首个文件全部表头和列位置，其他字段取该收件人的首条记录；公式输出计算结果，保留数字格式。只输出一个“合并结果”Sheet，下载格式为 `.xlsx`。
- 数量为空或无法解析时沿用按 0 处理的规则；能解析的小数使用十进制准确累加，明细数量去除多余尾零。
- 接口：`POST /api/excel/merge-product-details`，`multipart/form-data` 的文件数组参数为 `files`；生产环境前缀为 `/zpfexcel/api`。

### PDD导入模板转换

- 上传一个 `.xlsx` / `.xls` 文件，只读第一个 Sheet，第 1、2 行忽略，第 3 行起为数据。
- 列定义：D 商品信息、J 联系人、K 电话、L 收货地址、R 商品数量。
- 提取收件与商品信息，转换为拼多多导入模板并下载。
- 接口：`POST /api/excel/convert-pdd`，文件参数名为 `file`。

### 合并订单单号回填

- 上传 1 张打单导出表和 1 张或多张合并前的原始订单表。
- 打单导出表第 1 行表头，原始订单表第 2 行表头。
- 按收件人 + 联系方式匹配，再用整串地址优先、短地址与省市区前缀归一化回退，命中的单号写回原始订单的 S 列；存在歧义的行不回填。
- 输出 ZIP：回填后的原始订单，以及存在无法判定行时的待复核清单。
- 接口：`POST /api/excel/fill-merged-order-tracking`，参数为 `sourceFile`（打单导出表）和 `targetFiles`（原始订单，数组）。

### 拆单、生成PDD导入模板

- 上传 1 个订单文件，填写每包最多份数。
- 逐行按 R 列实际发货数量拆单，满包在前、余数在后；拆分结果表末尾追加“拆分前的总数量”和“是否拆分”。
- PDD 导入模板由拆分后的订单行生成，结果打包为 ZIP 下载。
- 接口：`POST /api/excel/split-order-packs`，参数为 `file` 和 `maxPackQuantity`。

## 项目结构

```
DaPengExcelTools/
├── src/
│   └── main/
│       ├── java/com/dapeng/exceltools/
│       │   ├── ExcelToolsApplication.java    # 主启动类
│       │   ├── controller/
│       │   │   └── ExcelController.java      # 控制器
│       │   ├── service/
│       │   │   └── ExcelService.java         # 业务逻辑
│       │   ├── dto/
│       │   │   ├── PDDSourceRow.java          # PDD 源数据行
│       │   │   ├── PDDTemplateDTO.java        # PDD 导入模板行
│       │   │   └── AlarmSplitExportResult.java # 故障拆分导出结果
│       │   └── util/
│       │       └── StringCleaner.java         # 识别码清洗工具
│       └── resources/
│           └── application.yml                # 配置文件
├── frontend/
│   ├── src/
│   │   ├── components/
│   │   │   ├── ExcelProcessor.vue             # 主组件
│   │   │   └── ToolGuide.vue                  # 列定义与规则说明
│   │   ├── App.vue                            # 根组件
│   │   └── main.js                            # 入口文件
│   ├── index.html
│   ├── package.json
│   └── vite.config.js
├── pom.xml
└── README.md
```

## 快速开始

### 本地构建部署包

如果您想在本地构建好JAR包和dist目录，然后上传到服务器：

**Windows PowerShell**：
```powershell
.\build-for-deploy.ps1
```

**Windows CMD**：
```cmd
build-for-deploy.bat
```

构建完成后，您会得到：
- 后端JAR包：`target/excel-tools-*.jar`
- 前端dist目录：`frontend/dist/`

详细上传步骤请参考 `UPLOAD_GUIDE.md`

---

### 后端启动（开发环境）

1. 确保已安装 Java 17 和 Maven
2. 在项目根目录执行：

**方式一：使用构建脚本（推荐）**
```bash
# PowerShell
powershell -ExecutionPolicy Bypass -File build.ps1 clean install
powershell -ExecutionPolicy Bypass -File build.ps1 spring-boot:run

# 或者直接运行脚本
.\build.ps1 clean install
.\build.ps1 spring-boot:run
```

**方式二：手动设置 JAVA_HOME**
```bash
# PowerShell
$env:JAVA_HOME = "C:\Program Files\Java\jdk-17"
$env:PATH = "$env:JAVA_HOME\bin;$env:PATH"
mvn clean install
mvn spring-boot:run
```

**方式三：使用批处理文件（Windows）**
```bash
build.bat clean install
build.bat spring-boot:run
```

3. 后端服务将在 `http://localhost:8080` 启动（开发环境）

**生产环境部署**：
- 访问地址：`https://www.shacklesss.cn/zpfexcel`
- 详细部署说明请查看 `DEPLOY.md`

> **注意**：如果系统默认的 JAVA_HOME 指向 Java 8 或其他版本，请使用方式一或方式二来确保使用 Java 17。

### 前端启动

1. 进入前端目录：
```bash
cd frontend
```

2. 安装依赖：
```bash
npm install
```

3. 启动开发服务器：
```bash
npm run dev
```

4. 前端应用将在 `http://localhost:3000` 启动

## API 接口

页面共 4 个处理接口，另有 1 个无页面入口的后端接口。

| 接口 | 参数 | 响应 |
|---|---|---|
| `POST /api/excel/merge-product-details` | `files`（数组） | .xlsx |
| `POST /api/excel/convert-pdd` | `file` | .xlsx |
| `POST /api/excel/fill-merged-order-tracking` | `sourceFile` + `targetFiles`（数组） | .zip |
| `POST /api/excel/split-order-packs` | `file` + `maxPackQuantity` | .zip |
| `POST /api/excel/split-alarm-by-day` | `file` | .xlsx（后端独有，无页面入口） |

## 数据结构

### 订单表（合并商品明细 / PDD 模板 / 拆单）
- D列: 商品信息
- J列: 联系人
- K列: 电话
- L列: 收货地址
- R列: 商品数量（拆单时为实际发货数量）
- 其他列: 按原表结构保留

### 打单导出表（合并订单单号回填的源表）
- F列: 收件人
- G列: 联系方式
- H列: 省市区
- I列: 详细地址
- T列: 整串快递单号

### 原始订单表（合并订单单号回填的待回填表）
- J列: 联系人
- K列: 联系方式
- L列: 收货地址
- S列: 快递单号（回填位置）
- 其他列: 根据实际Excel文件结构

## 性能优化

- 使用 EasyExcel 流式读取，避免内存溢出
- 使用 POI 直改原表单元格，保留原文件的列结构与公式
- 使用 Map 进行高效的数据合并
- 地址匹配使用预编译正则，性能优化

## 注意事项

1. 确保上传的Excel文件格式正确
2. **所有Excel文件的数据都在第一个工作表**
3. 文件大小限制：50MB
4. 建议使用 .xlsx 格式以获得最佳兼容性
5. 合并与回填都以 J、K、L 三列拼接后清洗（只保留汉字、字母和数字）生成的唯一识别码识别同一收件人
6. 合并订单单号回填先用整串地址匹配，再回退到短地址和省市区前缀归一化；仍有歧义的行不回填，会列入待复核清单

## 许可证

MIT License

