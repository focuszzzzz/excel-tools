package com.dapeng.exceltools;

import com.dapeng.exceltools.controller.ExcelController;
import com.dapeng.exceltools.service.ExcelService;
import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;
import org.springframework.mock.web.MockMultipartFile;
import org.springframework.test.util.ReflectionTestUtils;
import org.springframework.test.web.servlet.setup.MockMvcBuilders;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.util.LinkedHashMap;
import java.util.Map;
import java.util.zip.ZipEntry;
import java.util.zip.ZipInputStream;

import static org.junit.jupiter.api.Assertions.*;
import static org.springframework.test.web.servlet.request.MockMvcRequestBuilders.multipart;
import static org.springframework.test.web.servlet.result.MockMvcResultMatchers.status;

class OrderPackSplitTest {
    @ParameterizedTest
    @CsvSource({"xlsx, 0, 5", "xls, 1, 8"})
    void exportsOriginalColumnsSplitFlagsAndPddRows(String format, int headerIndex, int limit) throws Exception {
        int[] totals = {6, 12, 18, 22, limit, 2 * limit, 1};
        ExcelController controller = new ExcelController();
        ReflectionTestUtils.setField(controller, "excelService", new ExcelService());
        byte[] zip = MockMvcBuilders.standaloneSetup(controller).build()
                .perform(multipart("/excel/split-order-packs")
                        .file(orderFile(format, headerIndex, totals))
                        .param("maxPackQuantity", Integer.toString(limit)))
                .andExpect(status().isOk())
                .andReturn().getResponse().getContentAsByteArray();
        Map<String, byte[]> files = unzip(zip);
        assertEquals(2, files.size());

        try (Workbook orders = WorkbookFactory.create(new ByteArrayInputStream(files.get("拆分后的订单表." + format)));
             Workbook pdd = WorkbookFactory.create(new ByteArrayInputStream(files.get("PDD导入模板.xlsx")))) {
            Sheet splitSheet = orders.getSheetAt(0);
            Sheet pddSheet = pdd.getSheetAt(0);
            if (headerIndex == 1) {
                assertEquals("订单表", splitSheet.getRow(0).getCell(0).getStringCellValue());
            }
            assertEquals("拆分前的总数量", splitSheet.getRow(headerIndex).getCell(20).getStringCellValue());
            assertEquals("是否拆分", splitSheet.getRow(headerIndex).getCell(21).getStringCellValue());
            assertEquals("商品数量", pddSheet.getRow(0).getCell(4).getStringCellValue());

            int outputRow = headerIndex + 1;
            int pddRow = 1;
            for (int i = 0; i < totals.length; i++) {
                int total = totals[i];
                for (int remaining = total; remaining > 0; remaining -= limit) {
                    int quantity = Math.min(remaining, limit);
                    Row order = splitSheet.getRow(outputRow++);
                    assertEquals(i + 1, order.getCell(0).getNumericCellValue());
                    assertEquals(total + 20, order.getCell(4).getNumericCellValue());
                    assertEquals("快递" + i, order.getCell(18).getStringCellValue());
                    assertEquals("备注", order.getCell(19).getStringCellValue());
                    assertEquals(quantity, order.getCell(17).getNumericCellValue());
                    assertEquals(total, order.getCell(20).getNumericCellValue());
                    Cell split = order.getCell(21);
                    assertEquals(total > limit ? "是" : "否", split.getStringCellValue());
                    assertEquals(FillPatternType.SOLID_FOREGROUND, split.getCellStyle().getFillPattern());
                    assertEquals((total > limit ? IndexedColors.LIGHT_GREEN : IndexedColors.ROSE).getIndex(),
                            split.getCellStyle().getFillForegroundColor());

                    Row pddOrder = pddSheet.getRow(pddRow++);
                    assertEquals("测试收件人", pddOrder.getCell(0).getStringCellValue());
                    assertEquals("01234567890", pddOrder.getCell(1).getStringCellValue());
                    assertEquals("测试地址", pddOrder.getCell(2).getStringCellValue());
                    assertEquals("商品" + i, pddOrder.getCell(3).getStringCellValue());
                    assertEquals(Integer.toString(quantity), pddOrder.getCell(4).getStringCellValue());
                    assertEquals(5, pddOrder.getLastCellNum());
                }
            }
            assertEquals("总共：86单", splitSheet.getRow(outputRow).getCell(4).getStringCellValue());
            assertEquals(outputRow, splitSheet.getMergedRegion(splitSheet.getNumMergedRegions() - 1).getFirstRow());
            assertNull(splitSheet.getRow(outputRow).getCell(21));
            assertEquals(pddRow - 1, pddSheet.getLastRowNum());
        }
    }

    @Test
    void rejectsInvalidLimitAndQuantityWithRowNumber() throws Exception {
        ExcelService service = new ExcelService();
        MockMultipartFile file = orderFile("xlsx", 1, new int[]{4, 0});
        assertThrows(IllegalArgumentException.class, () -> service.splitOrderPacks(file, 0));
        IllegalArgumentException error = assertThrows(IllegalArgumentException.class,
                () -> service.splitOrderPacks(file, 5));
        assertTrue(error.getMessage().contains("第 4 行 R 列"));
    }

    private MockMultipartFile orderFile(String format, int headerIndex, int[] quantities) throws Exception {
        try (Workbook workbook = "xls".equals(format) ? new HSSFWorkbook() : new XSSFWorkbook();
             ByteArrayOutputStream output = new ByteArrayOutputStream()) {
            Sheet sheet = workbook.createSheet();
            if (headerIndex == 1) {
                sheet.createRow(0).createCell(0).setCellValue("订单表");
                sheet.addMergedRegion(new CellRangeAddress(0, 0, 0, 19));
            }
            Row header = sheet.createRow(headerIndex);
            header.createCell(3).setCellValue("商品名称");
            header.createCell(9).setCellValue("联系人");
            header.createCell(10).setCellValue("联系方式");
            header.createCell(11).setCellValue("收货地址");
            header.createCell(17).setCellValue("实际发货数量");
            header.createCell(19).setCellValue("最后一列");
            int index = headerIndex + 1;
            for (int i = 0; i < quantities.length; i++) {
                Row row = sheet.createRow(index++);
                row.createCell(0).setCellValue(i + 1);
                row.createCell(3).setCellValue("商品" + i);
                row.createCell(4).setCellFormula("R" + index + "+20");
                row.createCell(9).setCellValue("测试收件人");
                row.createCell(10).setCellValue("01234567890");
                row.createCell(11).setCellValue("测试地址");
                Cell quantity = row.createCell(17);
                if (i == 0) {
                    quantity.setCellFormula(Integer.toString(quantities[i]));
                } else {
                    quantity.setCellValue(quantities[i]);
                }
                row.createCell(18).setCellValue("快递" + i);
                row.createCell(19).setCellValue("备注");
            }
            sheet.createRow(index).createCell(4).setCellValue("总共：86单");
            sheet.addMergedRegion(new CellRangeAddress(index, index, 4, 7));
            workbook.write(output);
            return new MockMultipartFile("file", "test." + format, "application/octet-stream", output.toByteArray());
        }
    }

    private Map<String, byte[]> unzip(byte[] zip) throws Exception {
        Map<String, byte[]> files = new LinkedHashMap<>();
        try (ZipInputStream input = new ZipInputStream(new ByteArrayInputStream(zip))) {
            for (ZipEntry entry; (entry = input.getNextEntry()) != null; ) {
                files.put(entry.getName(), input.readAllBytes());
            }
        }
        return files;
    }
}
