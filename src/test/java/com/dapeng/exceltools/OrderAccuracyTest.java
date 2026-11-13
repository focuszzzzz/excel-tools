package com.dapeng.exceltools;

import com.dapeng.exceltools.service.ExcelService;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.ValueSource;
import org.springframework.mock.web.MockMultipartFile;
import org.springframework.web.multipart.MultipartFile;

import java.io.*;
import java.util.*;
import java.util.zip.*;

import static org.junit.jupiter.api.Assertions.*;

class OrderAccuracyTest {
    private final ExcelService service = new ExcelService();

    @ParameterizedTest
    @ValueSource(ints = {0, 1, 2, 6, 19})
    void detectsHeadersAndIncludesFirstOrderAcrossAllFourTools(int headerIndex) throws Exception {
        try (Workbook original = new XSSFWorkbook(); Workbook printed = new XSSFWorkbook()) {
            Sheet sheet = orderSheet(original, headerIndex);
            order(sheet, headerIndex + 1, "商品A", "示例路1/10号", 7);
            sheet.createRow(headerIndex + 3).createCell(4).setCellValue("总共：7单");
            MockMultipartFile input = upload("orders.xlsx", original);
            try (Workbook merged = read(service.mergeProductDetails(new MultipartFile[]{input}))) {
                assertEquals(1, merged.getSheetAt(0).getLastRowNum());
                assertEquals("商品A*7", text(merged.getSheetAt(0), 1, 3));
                // The one-header-row merge output can immediately be converted.
                try (Workbook pdd = read(service.convertPDDTemplate(upload("merged.xlsx", merged)))) {
                    assertEquals("商品A*7", text(pdd.getSheetAt(0), 1, 3));
                }
            }
            try (Workbook pdd = read(service.convertPDDTemplate(input))) {
                assertEquals(1, pdd.getSheetAt(0).getLastRowNum());
                assertEquals("7", text(pdd.getSheetAt(0), 1, 4));
            }
            Map<String, byte[]> split = unzip(service.splitOrderPacks(input, 5));
            try (Workbook result = read(split.get("拆分后的订单表.xlsx")); Workbook pdd = read(split.get("PDD导入模板.xlsx"))) {
                assertEquals("5", text(result.getSheetAt(0), headerIndex + 1, 17));
                assertEquals("2", text(result.getSheetAt(0), headerIndex + 2, 17));
                assertEquals(2, pdd.getSheetAt(0).getLastRowNum());
                if (headerIndex > 0) assertEquals("订单说明", text(result.getSheetAt(0), 0, 0));
            }
            Sheet source = printedSheet(printed, headerIndex);
            shipment(source, headerIndex + 1, "示例路1 10号", "SF1,SF2", "商品A*7", 7);
            Map<String, byte[]> zip = unzip(service.fillMergedOrderTracking(upload("printed.xlsx", printed), new MultipartFile[]{input}));
            try (Workbook result = read(zip.get("orders-已回填.xlsx")); Workbook report = read(zip.get("回填处理报告.xlsx"))) {
                assertEquals("SF1,SF2", text(result.getSheetAt(0), headerIndex + 1, 18));
                assertEquals("商品明细及数量一致", text(report.getSheet("处理明细"), 1, 6));
                assertEquals(1, metric(report, "新增回填"));
                if (headerIndex > 0) {
                    assertEquals("订单说明", text(result.getSheetAt(0), 0, 0));
                    assertEquals(1, result.getSheetAt(0).getNumMergedRegions());
                }
            }
        }
    }

    @Test
    void updatesSingleProductQuantityDetailsWhenSplittingMergedSingleProductRows() throws Exception {
        try (Workbook workbook = new XSSFWorkbook()) {
            Sheet sheet = orderSheet(workbook, 0);
            order(sheet, 1, "商品A*7", "示例路1号", 7).createCell(13).setCellValue("商品A*7");
            Map<String, byte[]> zip = unzip(service.splitOrderPacks(upload("orders.xlsx", workbook), 5));
            try (Workbook result = read(zip.get("拆分后的订单表.xlsx")); Workbook pdd = read(zip.get("PDD导入模板.xlsx"))) {
                assertEquals("商品A*5", text(result.getSheetAt(0), 1, 3));
                assertEquals("商品A*2", text(result.getSheetAt(0), 2, 13));
                assertEquals("商品A*2", text(pdd.getSheetAt(0), 2, 3));
            }
        }
    }

    @Test
    void rejectsAmbiguousMisplacedAndOutOfRangeHeaders() throws Exception {
        try (Workbook workbook = new XSSFWorkbook()) {
            Sheet sheet = orderSheet(workbook, 0);
            orderHeader(sheet.createRow(4));
            assertTrue(assertThrows(IllegalArgumentException.class,
                    () -> service.convertPDDTemplate(upload("bad.xlsx", workbook))).getMessage().contains("多个表头"));
            sheet.removeRow(sheet.getRow(4));
            sheet.getRow(0).getCell(10).setCellValue("其他字段");
            assertThrows(IllegalArgumentException.class, () -> service.mergeProductDetails(new MultipartFile[]{upload("bad.xlsx", workbook)}));
        }
        try (Workbook workbook = new XSSFWorkbook()) {
            orderSheet(workbook, 20);
            assertThrows(IllegalArgumentException.class, () -> service.splitOrderPacks(upload("bad.xlsx", workbook), 5));
        }
    }

    @Test
    void numericBoundariesPreventFalseMergeAndTrackingEvenWhenCleanedAddressesEqual() throws Exception {
        try (Workbook workbook = new XSSFWorkbook(); Workbook printed = new XSSFWorkbook()) {
            Sheet sheet = orderSheet(workbook, 0);
            order(sheet, 1, "商品A", "示例路1-101室", 1);
            order(sheet, 2, "商品B", "示例路11-01室", 1);
            try (Workbook result = read(service.mergeProductDetails(new MultipartFile[]{upload("orders.xlsx", workbook)}))) {
                assertEquals(2, result.getSheetAt(0).getLastRowNum());
                assertNotNull(result.getSheet("待复核"));
            }
            shipment(printedSheet(printed, 0), 1, "示例路1-101室", "SF1", "商品A*1", 1);
            Map<String, byte[]> zip = unzip(service.fillMergedOrderTracking(upload("printed.xlsx", printed),
                    new MultipartFile[]{upload("orders.xlsx", workbook)}));
            try (Workbook result = read(zip.get("orders-已回填.xlsx")); Workbook report = read(zip.get("回填处理报告.xlsx"))) {
                assertEquals("SF1", text(result.getSheetAt(0), 1, 18));
                assertEquals("", text(result.getSheetAt(0), 2, 18));
                assertEquals(1, metric(report, "待复核"));
                assertTrue(text(report.getSheet("处理明细"), 2, 2).contains("数字分段"));
            }
        }
    }

    @Test
    void checksProductTotalsAcrossFilesAndReportsPartialUploadsWithoutRejectingThem() throws Exception {
        try (Workbook a = new XSSFWorkbook(); Workbook b = new XSSFWorkbook(); Workbook printed = new XSSFWorkbook()) {
            order(orderSheet(a, 0), 1, "商品A", "示例路1号", 7);
            order(orderSheet(b, 2), 3, "商品B", "示例路1号", 4);
            shipment(printedSheet(printed, 0), 1, "示例路1号", "SF1,SF2", "商品B*4+商品A*7", 11);
            MockMultipartFile source = upload("printed.xlsx", printed);
            MultipartFile[] complete = {upload("a.xlsx", a), upload("b.xlsx", b)};
            try (Workbook report = read(unzip(service.fillMergedOrderTracking(source, complete)).get("回填处理报告.xlsx"))) {
                assertEquals(2, metric(report, "新增回填"));
                assertEquals(0, metric(report, "商品校验不足"));
            }
            try (Workbook report = read(unzip(service.fillMergedOrderTracking(source, new MultipartFile[]{complete[0]})).get("回填处理报告.xlsx"))) {
                assertEquals(1, metric(report, "新增回填"));
                assertEquals(1, metric(report, "商品校验不足"));
                assertTrue(text(report.getSheet("处理明细"), 1, 6).contains("部分"));
            }
            a.getSheetAt(0).getRow(1).getCell(17).setCellValue(8);
            try (Workbook report = read(unzip(service.fillMergedOrderTracking(source,
                    new MultipartFile[]{upload("a.xlsx", a)})).get("回填处理报告.xlsx"))) {
                assertEquals(0, metric(report, "新增回填"));
                assertEquals(1, metric(report, "待复核"));
            }
        }
    }

    @Test
    void preservesExistingNumbersAndFormulasAndReportsConflictingShipments() throws Exception {
        try (Workbook target = new XSSFWorkbook(); Workbook printed = new XSSFWorkbook()) {
            Sheet sheet = orderSheet(target, 0);
            order(sheet, 1, "商品A", "示例路1号", 1).createCell(18).setCellValue("SF1");
            order(sheet, 2, "商品A", "示例路1号", 1).createCell(18).setCellValue("OLD");
            order(sheet, 3, "商品A", "示例路1号", 1).createCell(18).setCellFormula("\"OLD\"");
            Sheet source = printedSheet(printed, 0);
            shipment(source, 1, "示例路1号", "SF1", "商品A*3", 3);
            Map<String, byte[]> zip = unzip(service.fillMergedOrderTracking(upload("printed.xlsx", printed), new MultipartFile[]{upload("orders.xlsx", target)}));
            try (Workbook result = read(zip.get("orders-已回填.xlsx")); Workbook report = read(zip.get("回填处理报告.xlsx"))) {
                assertEquals("OLD", text(result.getSheetAt(0), 2, 18));
                assertEquals(CellType.FORMULA, result.getSheetAt(0).getRow(3).getCell(18).getCellType());
                assertEquals(1, metric(report, "原值一致"));
                assertEquals(2, metric(report, "待复核"));
            }
            shipment(source, 2, "示例路1号", "SF2", "商品A*3", 3);
            try (Workbook report = read(unzip(service.fillMergedOrderTracking(upload("printed.xlsx", printed),
                    new MultipartFile[]{upload("orders.xlsx", target)})).get("回填处理报告.xlsx"))) {
                assertEquals(3, metric(report, "待复核"));
                assertTrue(text(report.getSheet("处理明细"), 1, 2).contains("不同单号"));
            }
        }
    }

    @Test
    void toleratesVerifiedPddFilteringAndKeepsSamePhoneDifferentAddressesSeparate() throws Exception {
        try (Workbook target = new XSSFWorkbook(); Workbook printed = new XSSFWorkbook()) {
            Sheet sheet = orderSheet(target, 0);
            order(sheet, 1, "商品A", "示例路1号，电话联系！", 1);
            order(sheet, 2, "商品A", "示例路2号", 1);
            Sheet source = printedSheet(printed, 0);
            shipment(source, 1, "示例路1号 联系 ", "SF1", "商品A*1", 1);
            shipment(source, 2, "示例路2号", "SF2", "商品A*1", 1);
            try (Workbook result = read(unzip(service.fillMergedOrderTracking(upload("printed.xlsx", printed),
                    new MultipartFile[]{upload("orders.xlsx", target)})).get("orders-已回填.xlsx"))) {
                assertEquals("SF1", text(result.getSheetAt(0), 1, 18));
                assertEquals("SF2", text(result.getSheetAt(0), 2, 18));
            }
        }
    }

    @Test
    void isolatesMissingIdentitiesAndRejectsInvalidPddDataOrMixedProductSplits() throws Exception {
        try (Workbook workbook = new XSSFWorkbook()) {
            Sheet sheet = orderSheet(workbook, 0);
            Row first = order(sheet, 1, "商品A", "示例路1号", 1);
            Row second = order(sheet, 2, "商品B", "示例路1号", 2);
            first.getCell(10).setBlank(); second.getCell(10).setBlank();
            try (Workbook merged = read(service.mergeProductDetails(new MultipartFile[]{upload("orders.xlsx", workbook)}))) {
                assertEquals(0, merged.getSheetAt(0).getLastRowNum());
                assertEquals(2, merged.getSheet("待复核").getLastRowNum());
            }
            assertThrows(IllegalArgumentException.class, () -> service.convertPDDTemplate(upload("orders.xlsx", workbook)));
            first.getCell(10).setCellValue("13000000000"); second.getCell(10).setCellValue("13000000000");
            first.getCell(3).setCellValue("商品A*1+商品B*2");
            assertTrue(assertThrows(IllegalArgumentException.class,
                    () -> service.splitOrderPacks(upload("orders.xlsx", workbook), 5)).getMessage().contains("多商品"));
            first.getCell(17).setCellValue("无效");
            assertThrows(IllegalArgumentException.class, () -> service.convertPDDTemplate(upload("orders.xlsx", workbook)));
        }
    }

    static Sheet orderSheet(Workbook workbook, int header) {
        Sheet sheet = workbook.createSheet("订单");
        if (header > 0) {
            sheet.createRow(0).createCell(0).setCellValue("订单说明");
            sheet.addMergedRegion(new CellRangeAddress(0, 0, 0, 19));
        }
        orderHeader(sheet.createRow(header));
        return sheet;
    }

    static void orderHeader(Row row) {
        row.createCell(3).setCellValue("商品名称");
        row.createCell(9).setCellValue(" 联系人\n");
        row.createCell(10).setCellValue("联系方式");
        row.createCell(11).setCellValue("收货地址");
        row.createCell(17).setCellValue("实际发货数量");
        row.createCell(18).setCellValue("快递单号");
    }

    static Row order(Sheet sheet, int index, String product, String address, int quantity) {
        Row row = sheet.createRow(index);
        row.createCell(3).setCellValue(product);
        row.createCell(9).setCellValue("测试收件人");
        row.createCell(10).setCellValue("13000000000");
        row.createCell(11).setCellValue("天津市河北区" + address);
        row.createCell(17).setCellValue(quantity);
        return row;
    }

    static Sheet printedSheet(Workbook workbook, int header) {
        Sheet sheet = workbook.createSheet("打单");
        Row row = sheet.createRow(header);
        row.createCell(5).setCellValue("收件人"); row.createCell(6).setCellValue("收件人联系方式");
        row.createCell(7).setCellValue("收件人省市区"); row.createCell(8).setCellValue("收件人详细地址");
        row.createCell(14).setCellValue("规格信息"); row.createCell(15).setCellValue("商品数量");
        row.createCell(19).setCellValue("快递单号");
        return sheet;
    }

    static void shipment(Sheet sheet, int index, String address, String tracking, String product, int quantity) {
        Row row = sheet.createRow(index);
        row.createCell(5).setCellValue("测试收件人"); row.createCell(6).setCellValue("13000000000");
        row.createCell(7).setCellValue("天津市/河北区"); row.createCell(8).setCellValue(address);
        row.createCell(14).setCellValue(product); row.createCell(15).setCellValue(quantity);
        row.createCell(19).setCellValue(tracking);
    }

    static MockMultipartFile upload(String name, Workbook workbook) throws IOException {
        try (ByteArrayOutputStream output = new ByteArrayOutputStream()) {
            workbook.write(output);
            return new MockMultipartFile("file", name, "application/octet-stream", output.toByteArray());
        }
    }
    static Workbook read(byte[] bytes) throws IOException { return WorkbookFactory.create(new ByteArrayInputStream(bytes)); }
    static String text(Sheet sheet, int row, int column) {
        return new DataFormatter().formatCellValue(sheet.getRow(row).getCell(column));
    }
    static Map<String, byte[]> unzip(byte[] bytes) throws IOException {
        Map<String, byte[]> files = new LinkedHashMap<>();
        try (ZipInputStream input = new ZipInputStream(new ByteArrayInputStream(bytes))) {
            for (ZipEntry entry; (entry = input.getNextEntry()) != null;) files.put(entry.getName(), input.readAllBytes());
        }
        return files;
    }
    static int metric(Workbook report, String key) {
        for (Row row : report.getSheet("汇总")) {
            if (key.equals(new DataFormatter().formatCellValue(row.getCell(0)))) return Integer.parseInt(row.getCell(1).getStringCellValue());
        }
        throw new AssertionError("Missing metric: " + key);
    }
}
