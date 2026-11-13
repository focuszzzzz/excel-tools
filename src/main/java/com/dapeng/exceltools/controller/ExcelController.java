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
@CrossOrigin(origins = "*", exposedHeaders = {"Content-Disposition", "X-Split-Sheet-Count", "X-Split-Data-Rows"})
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

    /** 多文件合并商品明细：自动识别表头，保留原表列结构。 */
    @PostMapping("/merge-product-details")
    public ResponseEntity<byte[]> mergeProductDetails(@RequestParam("files") MultipartFile[] files) {
        try {
            byte[] result = excelService.mergeProductDetails(files);
            String fileName = "商品明细合并结果_"
                    + LocalDateTime.now().format(DateTimeFormatter.ofPattern("yyyyMMdd_HHmmss")) + ".xlsx";
            return ResponseEntity.ok().headers(buildDownloadHeaders(fileName)).body(result);
        } catch (IllegalArgumentException e) {
            log.error("商品明细合并参数错误", e);
            return invalidOrder(e);
        } catch (Exception e) {
            log.error("商品明细合并失败", e);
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
     * @param file Excel文件，第一个Sheet，自动识别前20行表头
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
                fileName = nameWithoutExt + "-PDD模板导入.xlsx";
            } else {
                fileName = "PDD模板导入_" + LocalDateTime.now().format(DateTimeFormatter.ofPattern("yyyyMMdd_HHmmss")) + ".xlsx";
            }
            
            HttpHeaders headers = buildDownloadHeaders(fileName);
            
            return ResponseEntity.ok()
                    .headers(headers)
                    .body(result);
                    
        } catch (IllegalArgumentException e) {
            log.error("PDD模板转换参数错误", e);
            return invalidOrder(e);
        } catch (IOException e) {
            log.error("PDD模板转换失败", e);
            return ResponseEntity.internalServerError().build();
        } catch (Exception e) {
            log.error("PDD模板转换时发生未知错误", e);
            return ResponseEntity.internalServerError().build();
        }
    }

    private ResponseEntity<byte[]> invalidOrder(IllegalArgumentException error) {
        return ResponseEntity.badRequest()
                .contentType(new MediaType("text", "plain", StandardCharsets.UTF_8))
                .body(error.getMessage().getBytes(StandardCharsets.UTF_8));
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
     * 健康检查
     */
    @GetMapping("/health")
    public ResponseEntity<String> health() {
        return ResponseEntity.ok("OK");
    }
}

