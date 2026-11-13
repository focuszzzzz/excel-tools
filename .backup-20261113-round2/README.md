# Excel自动化处理工具

基于 Spring Boot 3 + Vue 3 的 Excel 自动化处理工具，支持多表合并、同类项汇总和快递单号模糊回填。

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

### 功能一：多文件合并与同类项汇总
- 支持上传多个Excel文件（至少1个），每个文件仅处理Sheet1
- 列结构：A:联系人, B:联系电话, C:收货地址, D:发货数量
- 处理流程：
  1. **数据标准化**：将A、B、C三列拼接后清洗，只保留汉字、字母和数字，剔除所有标点符号、特殊字符、空格及换行符，生成E列唯一识别码
  2. **多表数据汇聚**：汇总所有上传文件的数据
  3. **去重与累加**：以E列（唯一识别码）为基准进行合并，相同识别码的行合并为一行，D列（发货数量）自动累加
  4. **结果导出**：输出包含A、B、C、D、E五列的Excel文件

### 功能二：快递单号模糊回填
- 上传主表和单号表两个Excel文件，数据都在各自的Sheet1
- 根据单号表自动回填快递单号到主表
- 匹配三要素：
  1. 姓名完全一致
  2. 电话完全一致（或后8位一致）
  3. 地址包含关系：主表的收货地址(L列)必须包含单号表的详细地址(C列)
- 智能地址清洗：自动去除空格、中英文逗号、中英文感叹号、中英文括号、中英文冒号、中英文引号、斜杠、点、句号、分号、尖括号等干扰符号

### 单文件同类项合并

- 主页面选择“单文件同类项合并”，上传一个 `.xlsx` 或 `.xls` 文件。
- 只读取第一个工作表，第 1 行为表头，第 2 行开始为数据。
- 列定义：D 商品信息、J 联系人、K 电话、L 收货地址、R 商品数量。
- 沿用升级版规则：联系人、电话、地址拼接并清洗后作为识别码，相同识别码的数量累加，其余信息保留首次出现的值，商品信息不参与分组。
- 导出六列：联系人、电话、收货地址、商品信息、商品数量、唯一识别码。文件名为“原文件名-单表合并结果.xlsx”。
- 接口：`POST /api/excel/merge-single`，使用 `multipart/form-data` 上传，文件参数名为 `file`。
- 数量沿用现有整数规则：空值或不能解析的数量按 0 处理，解析失败会记录后端警告日志。

### 多文件合并（商品明细）

- 上传一个或多个 `.xlsx` / `.xls` 文件，各文件只读第一个 Sheet，第 1 行表头、第 2 行起数据。
- J 联系人、K 电话、L 收货地址拼接后清洗，只保留汉字、英文字母和数字，以此识别同一收件人。
- 商品名取 D 列，仅去首尾空格，完全相同的商品数量累加；不同商品按首次出现顺序用 `+` 拼接。
- D 商品信息与 N 商品规格统一写入 `商品名*数量` 明细，R 写总数量。所有记录统一生成，包括未重复的收件人。
- 示例：`9.20 吊杏干1斤*7+9.20 鹰嘴豆1斤*6`，总数量为 `13`，使用单个星号。
- 输出保留首个文件全部表头和列位置，其他字段取该收件人的首条记录；公式输出计算结果，保留数字格式。只输出一个“合并结果”Sheet，下载格式为 `.xlsx`。
- 数量为空或无法解析时沿用按 0 处理的规则；能解析的小数使用十进制准确累加，明细数量去除多余尾零。
- 接口：`POST /api/excel/merge-product-details`，`multipart/form-data` 的文件数组参数为 `files`；生产环境前缀为 `/zpfexcel/api`。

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
│       │   │   ├── MainTableRow.java         # 主表DTO
│       │   │   └── TrackingTableRow.java     # 单号表DTO
│       │   └── util/
│       │       ├── AddressCleaner.java        # 地址清洗工具
│       │       └── PhoneMatcher.java          # 电话匹配工具
│       └── resources/
│           └── application.yml                # 配置文件
├── frontend/
│   ├── src/
│   │   ├── components/
│   │   │   └── ExcelProcessor.vue             # 主组件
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

### POST /api/excel/merge

多文件合并与同类项汇总。

**请求参数：**
- `files` (MultipartFile[]): 多个Excel文件数组（Sheet1），至少1个文件

**响应：**
- 返回合并后的Excel文件（.xlsx格式），包含A、B、C、D、E五列

### POST /api/excel/fill-tracking

快递单号模糊回填。

**请求参数：**
- `mainFile` (MultipartFile): 主表Excel文件（Sheet1）
- `trackingFile` (MultipartFile): 单号表Excel文件（Sheet1）

**响应：**
- 返回回填后的Excel文件（.xlsx格式）

## 数据结构

### 合并表（多文件合并模式）
- A列: 联系人
- B列: 联系电话
- C列: 收货地址
- D列: 发货数量
- E列: 唯一识别码（系统自动生成，由A+B+C清洗后拼接）

### 主表（快递单号回填模式）
- J列: 联系人
- K列: 联系方式
- L列: 收货地址
- S列: 快递单号（回填位置）
- 其他列: 根据实际Excel文件结构

### 单号表（快递单号回填模式）
- A列: 收件人
- B列: 联系电话
- C列: 详细地址
- D列: 快递单号

## 性能优化

- 使用 EasyExcel 流式读取，避免内存溢出
- 使用 Map 进行高效的数据合并
- 地址清洗使用正则表达式，性能优化
- 支持处理 3000+ 行数据，响应时间 < 5秒

## 注意事项

1. 确保上传的Excel文件格式正确
2. **所有Excel文件的数据都在Sheet1（第一个工作表）**
3. 文件大小限制：50MB
4. 建议使用 .xlsx 格式以获得最佳兼容性
5. 多文件合并功能会将A、B、C三列拼接后清洗（只保留汉字、字母和数字），生成E列唯一识别码用于去重
6. 快递单号回填功能使用主表的L列（收货地址）进行匹配

## 许可证

MIT License

