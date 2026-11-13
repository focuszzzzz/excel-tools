package com.dapeng.exceltools.controller;

import com.dapeng.exceltools.dto.AlarmSplitExportResult;
import com.dapeng.exceltools.service.ExcelService;
import lombok.extern.slf4j.Slf4j;
import org.springframework.beans.factory.annotation.Autowired;
import org.springframework.http.HttpHeaders;
import org.springframework.http.MediaType;
import org.springframework.http.ResponseEntity;
import org.springframework.web.bind.annotation.*;
import org.springframework.web.multipart.MultipartFile;

import java.io.IOException;
import java.nio.charset.StandardCharsets;
import java.time.LocalDateTime;
import java.time.format.DateTimeFormatter;
import java.net.URLEncoder;

/**
 * Excel处理控制器
 */
@Slf4j
@RestController
@RequestMapping("/excel")
@CrossOrigin(origins = "*", exposedHeaders = {"X-Split-Sheet-Count", "X-Split-Data-Rows"})
public class ExcelController {

    @Autowired
    private ExcelService excelService;

    private static HttpHeaders buildDownloadHeaders(String fileName) {
        HttpHeaders headers = new HttpHeaders();
        headers.setContentType(MediaType.APPLICATION_OCTET_STREAM);
        String encodedFileName = URLEncoder.encode(fileName, StandardCharsets.UTF_8).replace("+", "%20");
        String asciiFallback = buildAsciiFallbackFileName(fileName);
        headers.add(HttpHeaders.CONTENT_DISPOSITION,
                "attachment; filename=\"" + asciiFallback + "\"; filename*=UTF-8''" + encodedFileName);
        return headers;
    }

    private static String buildAsciiFallbackFileName(String fileName) {
        StringBuilder fallback = new StringBuilder();
        for (char c : fileName.toCharArray()) {
            fallback.append(c <= 0x7F ? c : '_');
        }
        String result = fallback.toString();
        return result.isEmpty() ? "download.xlsx" : result;
    }

    /**
     * 功能一：多文件合并与同类项汇总
     * 
     * @param files 多个Excel文件（Sheet1）
     * @return 处理后的Excel文件
     */
    @PostMapping("/merge")
    public ResponseEntity<byte[]> mergeTables(
            @RequestParam("files") MultipartFile[] files) {
        
        try {
            log.info("开始多文件合并处理，文件数量：{}", files.length);
            long startTime = System.currentTimeMillis();
            
            byte[] result = excelService.mergeAndAggregate(files);
            
            long endTime = System.currentTimeMillis();
            log.info("多文件合并完成，耗时：{}ms", endTime - startTime);
            
            String fileName = "合并结果_" + LocalDateTime.now().format(DateTimeFormatter.ofPattern("yyyyMMdd_HHmmss")) + ".xlsx";
            
            HttpHeaders headers = buildDownloadHeaders(fileName);
            
            return ResponseEntity.ok()
                    .headers(headers)
                    .body(result);
                    
        } catch (IOException e) {
            log.error("多文件合并失败", e);
            return ResponseEntity.internalServerError().build();
        } catch (IllegalArgumentException e) {
            log.error("多文件合并参数错误", e);
            return ResponseEntity.badRequest().build();
        } catch (Exception e) {
            log.error("多文件合并时发生未知错误", e);
            return ResponseEntity.internalServerError().build();
        }
    }

    /**
     * 功能二：快递单号模糊回填
     * 
     * @param sourceFile 源文件（1个），Sheet1：A:联系人, B:电话, C:收货地址(短), D:快递单号
     * @param targetFiles 待回填文件（多个），Sheet1：A:联系人, B:电话, C:收货地址(全), D:快递单号列(待回填)
     * @return ZIP文件，包含所有处理后的待回填文件
     */
    @PostMapping("/fill-tracking")
    public ResponseEntity<byte[]> fillTrackingNumbers(
            @RequestParam("sourceFile") MultipartFile sourceFile,
            @RequestParam("targetFiles") MultipartFile[] targetFiles) {
        
        try {
            log.info("开始快递单号回填处理，源文件1个，待回填文件{}个", targetFiles.length);
            long startTime = System.currentTimeMillis();
            
            byte[] result = excelService.fillTrackingNumbers(sourceFile, targetFiles);
            
            long endTime = System.currentTimeMillis();
            log.info("快递单号回填完成，耗时：{}ms", endTime - startTime);
            
            String fileName = "回填结果_" + LocalDateTime.now().format(DateTimeFormatter.ofPattern("yyyyMMdd_HHmmss")) + ".zip";
            
            HttpHeaders headers = buildDownloadHeaders(fileName);
            
            return ResponseEntity.ok()
                    .headers(headers)
                    .body(result);
                    
        } catch (IllegalArgumentException e) {
            log.error("快递单号回填参数错误", e);
            return ResponseEntity.badRequest().build();
        } catch (IOException e) {
            log.error("快递单号回填失败", e);
            return ResponseEntity.internalServerError().build();
        } catch (Exception e) {
            log.error("快递单号回填时发生未知错误", e);
            return ResponseEntity.internalServerError().build();
        }
    }

    /**
     * 功能四：多文件合并与同类项汇总（升级版）
     * 
     * @param files 多个Excel文件（Sheet1，第三行是表头，数据从第四行开始）
     * @return 处理后的Excel文件（带表头）
     */
    @PostMapping("/merge-v2")
    public ResponseEntity<byte[]> mergeTablesV2(
            @RequestParam("files") MultipartFile[] files) {
        
        try {
            log.info("开始多文件合并处理（升级版），文件数量：{}", files.length);
            long startTime = System.currentTimeMillis();
            
            byte[] result = excelService.mergeAndAggregateV2(files);
            
            long endTime = System.currentTimeMillis();
            log.info("多文件合并完成（升级版），耗时：{}ms", endTime - startTime);
            
            String fileName = "合并结果_升级版_" + LocalDateTime.now().format(DateTimeFormatter.ofPattern("yyyyMMdd_HHmmss")) + ".xlsx";
            
            HttpHeaders headers = buildDownloadHeaders(fileName);
            
            return ResponseEntity.ok()
                    .headers(headers)
                    .body(result);
                    
        } catch (IOException e) {
            log.error("多文件合并失败（升级版）", e);
            return ResponseEntity.internalServerError().build();
        } catch (IllegalArgumentException e) {
            log.error("多文件合并参数错误（升级版）", e);
            return ResponseEntity.badRequest().build();
        } catch (Exception e) {
            log.error("多文件合并时发生未知错误（升级版）", e);
            return ResponseEntity.internalServerError().build();
        }
    }

    /**
     * 单文件同类项合并：第一个 Sheet 第一行为表头，从第二行开始处理。
     */
    @PostMapping("/merge-single")
    public ResponseEntity<byte[]> mergeSingleTable(@RequestParam("file") MultipartFile file) {
        try {
            byte[] result = excelService.mergeSingleTable(file);
            String originalFileName = file.getOriginalFilename();
            String baseName = originalFileName == null || originalFileName.isBlank()
                    ? "合并结果" : originalFileName;
            int dotIndex = baseName.lastIndexOf('.');
            if (dotIndex > 0) {
                baseName = baseName.substring(0, dotIndex);
            }
            return ResponseEntity.ok()
                    .headers(buildDownloadHeaders(baseName + "-单表合并结果.xlsx"))
                    .body(result);
        } catch (IllegalArgumentException e) {
            log.error("单文件合并参数错误", e);
            return ResponseEntity.badRequest().build();
        } catch (Exception e) {
            log.error("单文件合并失败", e);
            return ResponseEntity.internalServerError().build();
        }
    }

    /** 多文件合并商品明细：第1行表头，第2行数据，保留原表列结构。 */
    @PostMapping("/merge-product-details")
    public ResponseEntity<byte[]> mergeProductDetails(@RequestParam("files") MultipartFile[] files) {
        try {
            byte[] result = excelService.mergeProductDetails(files);
            String fileName = "商品明细合并结果_"
                    + LocalDateTime.now().format(DateTimeFormatter.ofPattern("yyyyMMdd_HHmmss")) + ".xlsx";
            return ResponseEntity.ok().headers(buildDownloadHeaders(fileName)).body(result);
        } catch (IllegalArgumentException e) {
            log.error("商品明细合并参数错误", e);
            return ResponseEntity.badRequest().build();
        } catch (Exception e) {
            log.error("商品明细合并失败", e);
            return ResponseEntity.internalServerError().build();
        }
    }

    /**
     * 功能五：快递单号模糊回填（升级版）
     * 
     * @param sourceFile 源文件（1个），Sheet1：F:收件人, G:电话号码, I:地址(短), T:快递单号，第一行表头，第二行开始数据
     * @param targetFiles 待回填文件（多个），Sheet1：J:联系人, K:电话号, L:详细地址(长), S:待回填快递单号列，第二行表头，第三行开始数据
     * @return ZIP文件，包含所有处理后的待回填文件
     */
    @PostMapping("/fill-tracking-v2")
    public ResponseEntity<byte[]> fillTrackingNumbersV2(
            @RequestParam("sourceFile") MultipartFile sourceFile,
            @RequestParam("targetFiles") MultipartFile[] targetFiles) {
        
        try {
            log.info("开始快递单号回填处理（升级版），源文件1个，待回填文件{}个", targetFiles.length);
            long startTime = System.currentTimeMillis();
            
            byte[] result = excelService.fillTrackingNumbersV2(sourceFile, targetFiles);
            
            long endTime = System.currentTimeMillis();
            log.info("快递单号回填完成（升级版），耗时：{}ms", endTime - startTime);
            
            String fileName = "回填结果_升级版_" + LocalDateTime.now().format(DateTimeFormatter.ofPattern("yyyyMMdd_HHmmss")) + ".zip";
            
            HttpHeaders headers = buildDownloadHeaders(fileName);
            
            return ResponseEntity.ok()
                    .headers(headers)
                    .body(result);
                    
        } catch (IllegalArgumentException e) {
            log.error("快递单号回填参数错误（升级版）", e);
            return ResponseEntity.badRequest().build();
        } catch (IOException e) {
            log.error("快递单号回填失败（升级版）", e);
            return ResponseEntity.internalServerError().build();
        } catch (Exception e) {
            log.error("快递单号回填时发生未知错误（升级版）", e);
            return ResponseEntity.internalServerError().build();
        }
    }

    @PostMapping("/fill-merged-order-tracking")
    public ResponseEntity<byte[]> fillMergedOrderTracking(
            @RequestParam("sourceFile") MultipartFile sourceFile,
            @RequestParam("targetFiles") MultipartFile[] targetFiles) {
        try {
            byte[] result = excelService.fillMergedOrderTracking(sourceFile, targetFiles);
            String fileName = "合并订单单号回填_"
                    + LocalDateTime.now().format(DateTimeFormatter.ofPattern("yyyyMMdd_HHmmss")) + ".zip";
            return ResponseEntity.ok().headers(buildDownloadHeaders(fileName)).body(result);
        } catch (IllegalArgumentException e) {
            return ResponseEntity.badRequest()
                    .contentType(new MediaType("text", "plain", StandardCharsets.UTF_8))
                    .body(e.getMessage().getBytes(StandardCharsets.UTF_8));
        } catch (Exception e) {
            log.error("合并订单单号回填失败", e);
            return ResponseEntity.internalServerError().build();
        }
    }

    @PostMapping("/split-order-packs")
    public ResponseEntity<byte[]> splitOrderPacks(
            @RequestParam("file") MultipartFile file,
            @RequestParam("maxPackQuantity") int maxPackQuantity) {
        try {
            byte[] result = excelService.splitOrderPacks(file, maxPackQuantity);
            String fileName = "拆单结果_"
                    + LocalDateTime.now().format(DateTimeFormatter.ofPattern("yyyyMMdd_HHmmss")) + ".zip";
            return ResponseEntity.ok().headers(buildDownloadHeaders(fileName)).body(result);
        } catch (IllegalArgumentException e) {
            return ResponseEntity.badRequest()
                    .contentType(new MediaType("text", "plain", StandardCharsets.UTF_8))
                    .body(e.getMessage().getBytes(StandardCharsets.UTF_8));
        } catch (Exception e) {
            log.error("拆单或生成 PDD 导入模板失败，异常类型 {}", e.getClass().getSimpleName());
            return ResponseEntity.internalServerError().build();
        }
    }

    /**
     * 功能三：PDD导入模板转换
     * 
     * @param file Excel文件，第一个Sheet，第三行是表头
     * @return 转换后的Excel文件
     */
    @PostMapping("/convert-pdd")
    public ResponseEntity<byte[]> convertPDDTemplate(
            @RequestParam("file") MultipartFile file) {
        
        try {
            log.info("开始PDD模板转换处理，文件：{}", file.getOriginalFilename());
            long startTime = System.currentTimeMillis();
            
            byte[] result = excelService.convertPDDTemplate(file);
            
            long endTime = System.currentTimeMillis();
            log.info("PDD模板转换完成，耗时：{}ms", endTime - startTime);
            
            // 生成文件名：原文件名 + "-PDD模板导入" + 扩展名
            String originalFileName = file.getOriginalFilename();
            String fileName;
            if (originalFileName != null && originalFileName.contains(".")) {
                int lastDotIndex = originalFileName.lastIndexOf(".");
                String nameWithoutExt = originalFileName.substring(0, lastDotIndex);
                String ext = originalFileName.substring(lastDotIndex);
                fileName = nameWithoutExt + "-PDD模板导入" + ext;
            } else {
                fileName = "PDD模板导入_" + LocalDateTime.now().format(DateTimeFormatter.ofPattern("yyyyMMdd_HHmmss")) + ".xlsx";
            }
            
            HttpHeaders headers = buildDownloadHeaders(fileName);
            
            return ResponseEntity.ok()
                    .headers(headers)
                    .body(result);
                    
        } catch (IllegalArgumentException e) {
            log.error("PDD模板转换参数错误", e);
            return ResponseEntity.badRequest().build();
        } catch (IOException e) {
            log.error("PDD模板转换失败", e);
            return ResponseEntity.internalServerError().build();
        } catch (Exception e) {
            log.error("PDD模板转换时发生未知错误", e);
            return ResponseEntity.internalServerError().build();
        }
    }

    /**
     * 功能六：Sheet1 和 Sheet2 按学号匹配后输出平均成绩到 Sheet3
     *
     * @param file 一个 Excel 文件，包含 Sheet1、Sheet2、Sheet3，三个 Sheet 都从第二行开始是数据
     * @return 处理后的 Excel 文件
     */
    @PostMapping("/average-score-sheet")
    public ResponseEntity<byte[]> averageScoreSheet(
            @RequestParam("file") MultipartFile file) {

        try {
            log.info("开始成绩平均处理，文件：{}", file.getOriginalFilename());
            long startTime = System.currentTimeMillis();

            byte[] result = excelService.averageScoresToSheet3(file);

            long endTime = System.currentTimeMillis();
            log.info("成绩平均处理完成，耗时：{}ms", endTime - startTime);

            String originalFileName = file.getOriginalFilename();
            String fileName;
            if (originalFileName != null && originalFileName.contains(".")) {
                int lastDotIndex = originalFileName.lastIndexOf(".");
                String nameWithoutExt = originalFileName.substring(0, lastDotIndex);
                String ext = originalFileName.substring(lastDotIndex);
                fileName = nameWithoutExt + "-成绩平均结果" + ext;
            } else {
                fileName = "成绩平均结果_" + LocalDateTime.now().format(DateTimeFormatter.ofPattern("yyyyMMdd_HHmmss")) + ".xlsx";
            }

            HttpHeaders headers = buildDownloadHeaders(fileName);

            return ResponseEntity.ok()
                    .headers(headers)
                    .body(result);

        } catch (IllegalArgumentException e) {
            log.error("成绩平均处理参数错误", e);
            return ResponseEntity.badRequest().build();
        } catch (IOException e) {
            log.error("成绩平均处理失败", e);
            return ResponseEntity.internalServerError().build();
        } catch (Exception e) {
            log.error("成绩平均处理时发生未知错误", e);
            return ResponseEntity.internalServerError().build();
        }
    }

    /**
     * 功能七：老杜专用计算任务耗时
     *
     * @param file 一个 Excel 文件，第一个 Sheet 从第二行开始读取
     * @return 处理后的 Excel 文件
     */
    @PostMapping("/task-duration")
    public ResponseEntity<byte[]> calculateTaskDuration(
            @RequestParam("file") MultipartFile file) {

        try {
            log.info("开始任务耗时计算，文件：{}", file.getOriginalFilename());
            long startTime = System.currentTimeMillis();

            byte[] result = excelService.calculateTaskDuration(file);

            long endTime = System.currentTimeMillis();
            log.info("任务耗时计算完成，耗时：{}ms", endTime - startTime);

            String originalFileName = file.getOriginalFilename();
            String fileName;
            if (originalFileName != null && originalFileName.contains(".")) {
                int lastDotIndex = originalFileName.lastIndexOf(".");
                String nameWithoutExt = originalFileName.substring(0, lastDotIndex);
                String ext = originalFileName.substring(lastDotIndex);
                fileName = nameWithoutExt + "-任务耗时结果" + ext;
            } else {
                fileName = "任务耗时结果_" + LocalDateTime.now().format(DateTimeFormatter.ofPattern("yyyyMMdd_HHmmss")) + ".xlsx";
            }

            HttpHeaders headers = buildDownloadHeaders(fileName);

            return ResponseEntity.ok()
                    .headers(headers)
                    .body(result);

        } catch (IllegalArgumentException e) {
            log.error("任务耗时计算参数错误", e);
            return ResponseEntity.badRequest().build();
        } catch (IOException e) {
            log.error("任务耗时计算失败", e);
            return ResponseEntity.internalServerError().build();
        } catch (Exception e) {
            log.error("任务耗时计算时发生未知错误", e);
            return ResponseEntity.internalServerError().build();
        }
    }

    /**
     * 按 E 列（故障时间）自然日拆分多个 Sheet（表名 yyyy.M.d）
     */
    @PostMapping("/split-alarm-by-day")
    public ResponseEntity<byte[]> splitAlarmByDay(@RequestParam("file") MultipartFile file) {

        try {
            log.info("开始按故障日拆分 Sheet，文件：{}", file.getOriginalFilename());
            long startTime = System.currentTimeMillis();

            AlarmSplitExportResult result = excelService.splitRowsByAlarmDayIntoSheets(file);

            long endTime = System.currentTimeMillis();
            log.info("按故障日拆分完成，耗时：{}ms，Sheet数={}，数据行数={}",
                    endTime - startTime, result.sheetCount(), result.dataRowCount());

            String originalFileName = file.getOriginalFilename();
            String fileName;
            if (originalFileName != null && originalFileName.contains(".")) {
                int lastDotIndex = originalFileName.lastIndexOf(".");
                String nameWithoutExt = originalFileName.substring(0, lastDotIndex);
                fileName = nameWithoutExt + "-按故障日分Sheet.xlsx";
            } else {
                fileName = "按故障日分Sheet_" + LocalDateTime.now().format(DateTimeFormatter.ofPattern("yyyyMMdd_HHmmss")) + ".xlsx";
            }

            HttpHeaders headers = buildDownloadHeaders(fileName);
            headers.add("X-Split-Sheet-Count", Integer.toString(result.sheetCount()));
            headers.add("X-Split-Data-Rows", Integer.toString(result.dataRowCount()));

            return ResponseEntity.ok()
                    .headers(headers)
                    .body(result.fileBytes());

        } catch (IllegalArgumentException e) {
            log.error("按故障日拆分参数错误", e);
            return ResponseEntity.badRequest().build();
        } catch (IOException e) {
            log.error("按故障日拆分失败", e);
            return ResponseEntity.internalServerError().build();
        } catch (Exception e) {
            log.error("按故障日拆分时发生未知错误", e);
            return ResponseEntity.internalServerError().build();
        }
    }

    /**
     * 功能九：复核运费
     *
     * @param orderFile 订单文件（包含“订单”Sheet）
     * @param priceFile 价格文件（包含通达系快递/邮政快递/韵达快运Sheet）
     * @return 回写复核运费后的订单文件
     */
    @PostMapping("/review-shipping")
    public ResponseEntity<byte[]> reviewShippingCost(
            @RequestParam("orderFile") MultipartFile orderFile,
            @RequestParam("priceFile") MultipartFile priceFile) {

        try {
            log.info("开始复核运费处理，订单文件：{}，价格文件：{}", orderFile.getOriginalFilename(), priceFile.getOriginalFilename());
            long startTime = System.currentTimeMillis();

            byte[] result = excelService.reviewShippingCost(orderFile, priceFile);

            long endTime = System.currentTimeMillis();
            log.info("复核运费处理完成，耗时：{}ms", endTime - startTime);

            String originalFileName = orderFile.getOriginalFilename();
            String fileName;
            if (originalFileName != null && originalFileName.contains(".")) {
                int lastDotIndex = originalFileName.lastIndexOf(".");
                String nameWithoutExt = originalFileName.substring(0, lastDotIndex);
                String ext = originalFileName.substring(lastDotIndex);
                fileName = nameWithoutExt + "-复核运费" + ext;
            } else {
                fileName = "复核运费结果_" + LocalDateTime.now().format(DateTimeFormatter.ofPattern("yyyyMMdd_HHmmss")) + ".xlsx";
            }

            HttpHeaders headers = buildDownloadHeaders(fileName);

            return ResponseEntity.ok()
                    .headers(headers)
                    .body(result);

        } catch (IllegalArgumentException e) {
            log.error("复核运费参数错误", e);
            return ResponseEntity.badRequest().build();
        } catch (IOException e) {
            log.error("复核运费处理失败", e);
            return ResponseEntity.internalServerError().build();
        } catch (Exception e) {
            log.error("复核运费时发生未知错误", e);
            return ResponseEntity.internalServerError().build();
        }
    }

    /**
     * 健康检查
     */
    @GetMapping("/health")
    public ResponseEntity<String> health() {
        return ResponseEntity.ok("OK");
    }
}

