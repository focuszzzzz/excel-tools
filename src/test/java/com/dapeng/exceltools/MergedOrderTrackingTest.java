package com.dapeng.exceltools;

import com.dapeng.exceltools.service.ExcelService;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.ValueSource;
import org.springframework.mock.web.MockMultipartFile;
import org.springframework.web.multipart.MultipartFile;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.util.zip.ZipInputStream;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertNull;

class MergedOrderTrackingTest {
    @ParameterizedTest
    @ValueSource(strings = {"天津市/河北区", "天津市河北区"})
    void matchesRepeatedAdministrativeLevelsWithoutCrossingDistricts(String region) throws IOException {
        String phone = "13000000000";
        String detail = "示例街1号（送货上门）";
        String tracking = "SF0000000000001,SF0000000000002";
        try (Workbook source = new XSSFWorkbook(); Workbook original = new XSSFWorkbook()) {
            Sheet sourceSheet = source.createSheet();
            putRow(sourceSheet, 0, 5, "收件人", "联系方式", "省市区", "详细地址");
            sourceSheet.getRow(0).createCell(19).setCellValue("快递单号");
            putRow(sourceSheet, 1, 5, "示例收件人", phone, region, detail);
            sourceSheet.getRow(1).createCell(19).setCellValue(tracking);

            Sheet originalSheet = original.createSheet();
            putRow(originalSheet, 1, 9, "联系人", "联系方式", "收货地址");
            putRow(originalSheet, 2, 9, "示例收件人", phone, "天津市天津市河北区" + detail);
            putRow(originalSheet, 3, 9, "示例收件人", phone, "天津市河北区河北区" + detail);
            putRow(originalSheet, 4, 9, "示例收件人", phone, "天津市河北区天津市河北区" + detail);
            putRow(originalSheet, 5, 9, "示例收件人", phone, "天津市天津市河东区" + detail);

            byte[] zip = new ExcelService().fillMergedOrderTracking(upload("打单.xlsx", source),
                    new MultipartFile[]{upload("订单.xlsx", original)});
            try (ZipInputStream entries = new ZipInputStream(new ByteArrayInputStream(zip))) {
                assertEquals("订单-已回填.xlsx", entries.getNextEntry().getName());
                try (Workbook result = WorkbookFactory.create(new ByteArrayInputStream(entries.readAllBytes()))) {
                    Sheet filled = result.getSheetAt(0);
                    for (int row = 2; row <= 4; row++) {
                        assertEquals(tracking, filled.getRow(row).getCell(18).getStringCellValue());
                    }
                    assertNull(filled.getRow(5).getCell(18));
                }
                assertEquals("待复核清单.xlsx", entries.getNextEntry().getName());
            }
        }
    }

    private static void putRow(Sheet sheet, int index, int firstColumn, String... values) {
        Row row = sheet.createRow(index);
        for (int indexInRow = 0; indexInRow < values.length; indexInRow++) {
            row.createCell(firstColumn + indexInRow).setCellValue(values[indexInRow]);
        }
    }

    private static MockMultipartFile upload(String name, Workbook workbook) throws IOException {
        try (ByteArrayOutputStream bytes = new ByteArrayOutputStream()) {
            workbook.write(bytes);
            return new MockMultipartFile(name, name, "application/octet-stream", bytes.toByteArray());
        }
    }
}
