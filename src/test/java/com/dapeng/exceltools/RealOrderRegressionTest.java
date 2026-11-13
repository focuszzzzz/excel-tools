package com.dapeng.exceltools;

import com.dapeng.exceltools.service.ExcelService;
import com.dapeng.exceltools.util.OrderIdentity;
import org.apache.poi.ss.usermodel.*;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.condition.EnabledIfEnvironmentVariable;
import org.springframework.mock.web.MockMultipartFile;
import org.springframework.web.multipart.MultipartFile;

import java.nio.file.*;
import java.security.MessageDigest;
import java.util.*;

import static com.dapeng.exceltools.OrderAccuracyTest.*;
import static org.junit.jupiter.api.Assertions.*;

/** Optional local fixture test. Customer workbooks stay outside the repository and are never written. */
@EnabledIfEnvironmentVariable(named = "EXCEL_REAL_ORIGINAL_1", matches = ".+")
class RealOrderRegressionTest {
    private final ExcelService service = new ExcelService();
    private final DataFormatter formatter = new DataFormatter();

    private MockMultipartFile fixture(String variable) throws Exception {
        Path path = Path.of(Objects.requireNonNull(System.getenv(variable), variable));
        return new MockMultipartFile("file", path.getFileName().toString(), "application/octet-stream", Files.readAllBytes(path));
    }

    private String value(Row row, int column) { return formatter.formatCellValue(row.getCell(column)); }
    private OrderIdentity identity(Row row) { return OrderIdentity.of(value(row, 9), value(row, 10), value(row, 11)); }
    private List<String> signature(Row row, boolean printed) {
        return List.of(value(row, printed ? 5 : 9), value(row, printed ? 6 : 10), value(row, printed ? 14 : 3),
                new java.math.BigDecimal(value(row, printed ? 15 : 17)).stripTrailingZeros().toPlainString());
    }

    @Test
    void reconcilesAllOriginalMergedPddAndPrintedRowsWithoutWritingCustomerFiles() throws Exception {
        String[] variables = {"EXCEL_REAL_ORIGINAL_1", "EXCEL_REAL_ORIGINAL_2", "EXCEL_REAL_MERGED", "EXCEL_REAL_PRINTED"};
        Map<Path, byte[]> hashes = new HashMap<>();
        for (String variable : variables) {
            Path path = Path.of(System.getenv(variable));
            hashes.put(path, MessageDigest.getInstance("SHA-256").digest(Files.readAllBytes(path)));
        }
        MockMultipartFile first = fixture(variables[0]), second = fixture(variables[1]);
        MockMultipartFile printedFile = fixture(variables[3]);
        Map<OrderIdentity, String> expectedTracking = new HashMap<>();
        try (Workbook expectedMerge = read(fixture(variables[2]).getBytes());
             Workbook actualMerge = read(service.mergeProductDetails(new MultipartFile[]{first, second}));
             Workbook printed = read(printedFile.getBytes());
             Workbook pdd = read(service.convertPDDTemplate(upload("merged.xlsx", actualMerge)))) {
            assertEquals(1572, actualMerge.getSheetAt(0).getLastRowNum());
            assertEquals(1572, pdd.getSheetAt(0).getLastRowNum());
            Map<List<String>, String> shipments = new HashMap<>();
            int multiTracking = 0;
            for (Row row : printed.getSheetAt(0)) {
                if (row.getRowNum() == 0) continue;
                assertNull(shipments.put(signature(row, true), value(row, 19)), "Printed signature must be unique");
                if (value(row, 19).contains(",")) multiTracking++;
            }
            assertEquals(449, multiTracking);
            double total = 0;
            for (int i = 1; i <= 1572; i++) {
                Row actual = actualMerge.getSheetAt(0).getRow(i), expected = expectedMerge.getSheetAt(0).getRow(i);
                assertEquals(identity(expected), identity(actual), "Merged identity at row " + (i + 1));
                assertEquals(signature(expected, false), signature(actual, false), "Merged product at row " + (i + 1));
                total += actual.getCell(17).getNumericCellValue();
                assertEquals(value(actual, 3), text(pdd.getSheetAt(0), i, 3));
                assertEquals(value(actual, 17), text(pdd.getSheetAt(0), i, 4));
                String tracking = shipments.get(signature(actual, false));
                assertNotNull(tracking, "Missing shipment at merged row " + (i + 1));
                expectedTracking.put(identity(actual), tracking);
            }
            assertEquals(8510, total);
        }
        Map<String, byte[]> zip = unzip(service.fillMergedOrderTracking(printedFile, new MultipartFile[]{first, second}));
        assertFalse(zip.containsKey("待复核清单.xlsx"));
        int filled = 0;
        for (MockMultipartFile original : List.of(first, second)) {
            String resultName = original.getOriginalFilename().replace(".xlsx", "-已回填.xlsx");
            try (Workbook result = read(zip.get(resultName))) {
                Sheet sheet = result.getSheetAt(0);
                for (int index = 1; index < sheet.getLastRowNum(); index++) {
                    Row row = sheet.getRow(index);
                    assertEquals(expectedTracking.get(identity(row)), value(row, 18), "Tracking at row " + (index + 1));
                    filled++;
                }
                assertFalse(text(sheet, 1, 18).isBlank(), "First order must be filled");
            }
        }
        assertEquals(2612, filled);
        try (Workbook report = read(zip.get("回填处理报告.xlsx"))) {
            assertEquals(2612, metric(report, "处理总数"));
            assertEquals(2612, metric(report, "新增回填"));
            assertEquals(0, metric(report, "待复核"));
            assertEquals(0, metric(report, "未匹配"));
            assertEquals(0, metric(report, "商品校验不足"));
        }
        // A single product file is a valid partial upload, not a quantity conflict.
        try (Workbook report = read(unzip(service.fillMergedOrderTracking(printedFile,
                new MultipartFile[]{first})).get("回填处理报告.xlsx"))) {
            assertEquals(1476, metric(report, "新增回填"));
            assertEquals(1040, metric(report, "商品校验不足"));
            assertEquals(0, metric(report, "待复核"));
        }
        for (var entry : hashes.entrySet()) {
            assertArrayEquals(entry.getValue(), MessageDigest.getInstance("SHA-256").digest(Files.readAllBytes(entry.getKey())));
        }
    }

    @Test
    void conservesAllRealQuantitiesWhenSplittingOriginalOrders() throws Exception {
        int total = 0;
        for (String variable : List.of("EXCEL_REAL_ORIGINAL_1", "EXCEL_REAL_ORIGINAL_2")) {
            MockMultipartFile input = fixture(variable);
            Map<String, byte[]> zip = unzip(service.splitOrderPacks(input, 5));
            try (Workbook original = read(input.getBytes()); Workbook split = read(zip.get("拆分后的订单表.xlsx"));
                 Workbook pdd = read(zip.get("PDD导入模板.xlsx"))) {
                int expectedRows = 0, expectedQuantity = 0;
                Sheet sheet = original.getSheetAt(0);
                for (int i = 1; i < sheet.getLastRowNum(); i++) {
                    int quantity = Integer.parseInt(value(sheet.getRow(i), 17));
                    expectedRows += (quantity + 4) / 5; expectedQuantity += quantity;
                }
                assertEquals(expectedRows, pdd.getSheetAt(0).getLastRowNum());
                int actualQuantity = 0;
                for (int i = 1; i <= expectedRows; i++) {
                    int quantity = Integer.parseInt(text(pdd.getSheetAt(0), i, 4));
                    assertTrue(quantity > 0 && quantity <= 5);
                    assertEquals(quantity, split.getSheetAt(0).getRow(i).getCell(17).getNumericCellValue());
                    actualQuantity += quantity;
                }
                assertEquals(expectedQuantity, actualQuantity);
                total += actualQuantity;
            }
        }
        assertEquals(8510, total);
    }
}
