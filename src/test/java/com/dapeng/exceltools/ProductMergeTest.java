package com.dapeng.exceltools;

import com.dapeng.exceltools.controller.ExcelController;
import com.dapeng.exceltools.service.ExcelService;
import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.BeforeEach;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.ValueSource;
import org.springframework.mock.web.MockMultipartFile;
import org.springframework.test.util.ReflectionTestUtils;
import org.springframework.test.web.servlet.MockMvc;
import org.springframework.test.web.servlet.setup.MockMvcBuilders;
import org.springframework.web.multipart.MultipartFile;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.time.LocalDateTime;
import java.util.function.Consumer;

import static org.junit.jupiter.api.Assertions.*;
import static org.springframework.test.web.servlet.request.MockMvcRequestBuilders.multipart;
import static org.springframework.test.web.servlet.result.MockMvcResultMatchers.status;

class ProductMergeTest {
    private final ExcelService service = new ExcelService();
    private MockMvc mvc;

    @BeforeEach
    void setUp() {
        ExcelController controller = new ExcelController();
        ReflectionTestUtils.setField(controller, "excelService", service);
        mvc = MockMvcBuilders.standaloneSetup(controller).build();
    }

    @ParameterizedTest
    @ValueSource(strings = {"xlsx", "xls"})
    void mergesDifferentProductsAcrossFilesUsingOneStarAndKeepsAllColumns(String firstFormat) throws Exception {
        String secondFormat = firstFormat.equals("xlsx") ? "xls" : "xlsx";
        MockMultipartFile first = file(firstFormat, workbook -> {
            Sheet sheet = createSheet(workbook);
            Row row = sourceRow(sheet, 1, "9.20 吊杏干1斤", " 张三 ", "138-0013-8000", "示例路，1号", 7);
            row.getCell(0).setCellValue("首条订单");
            row.createCell(1).setCellValue(true);
            row.createCell(2).setCellFormula("2+3");
            Cell serial = row.createCell(5);
            serial.setCellValue(9);
            CellStyle serialStyle = workbook.createCellStyle();
            serialStyle.setDataFormat(workbook.createDataFormat().getFormat("000000"));
            serial.setCellStyle(serialStyle);
            Cell date = row.createCell(6);
            date.setCellValue(LocalDateTime.of(2026, 9, 20, 0, 0));
            CellStyle dateStyle = workbook.createCellStyle();
            dateStyle.setDataFormat(workbook.createDataFormat().getFormat("yyyy-mm-dd"));
            date.setCellStyle(dateStyle);
        });
        MockMultipartFile second = file(secondFormat, workbook -> {
            Row row = sourceRow(createSheet(workbook), 1, "9.20 鹰嘴豆1斤", "张 三", "13800138000", "示例路 1号", 6);
            row.getCell(0).setCellValue("不能覆盖首条订单");
        });
        byte[] bytes = mvc.perform(multipart("/excel/merge-product-details").file(first).file(second))
                .andExpect(status().isOk()).andReturn().getResponse().getContentAsByteArray();
        try (Workbook output = read(bytes)) {
            assertInstanceOf(XSSFWorkbook.class, output);
            assertEquals(1, output.getNumberOfSheets());
            Sheet sheet = output.getSheet("合并结果");
            assertEquals(2, sheet.getPhysicalNumberOfRows());
            assertEquals(20, sheet.getRow(0).getLastCellNum());
            assertEquals("商品信息", text(sheet, 0, 3));
            assertEquals("商品规格", text(sheet, 0, 13));
            assertEquals("商品数量", text(sheet, 0, 17));
            assertDetails(sheet, 1, "9.20 吊杏干1斤*7+9.20 鹰嘴豆1斤*6", 13);
            assertEquals("首条订单", text(sheet, 1, 0));
            assertEquals(" 张三 ", text(sheet, 1, 9));
            assertEquals("保留列S", text(sheet, 1, 18));
            assertEquals("保留列T", text(sheet, 1, 19));
            assertTrue(sheet.getRow(1).getCell(1).getBooleanCellValue());
            assertEquals("5", text(sheet, 1, 2));
            assertNotEquals(CellType.FORMULA, sheet.getRow(1).getCell(2).getCellType());
            assertEquals("000009", text(sheet, 1, 5));
            assertEquals("2026-09-20", text(sheet, 1, 6));
        }
        // 留下合成样例，供浏览器上传与下载检查使用。
        Path fixtures = Path.of("target", "product-merge-fixtures");
        Files.createDirectories(fixtures);
        Files.write(fixtures.resolve("orders-1." + firstFormat), first.getBytes());
        Files.write(fixtures.resolve("orders-2." + secondFormat), second.getBytes());
        Files.write(fixtures.resolve("expected-result.xlsx"), bytes);
    }

    @Test
    void aggregatesIdenticalProductsWithinAndAcrossFilesInFirstAppearanceOrder() throws Exception {
        MockMultipartFile first = file("xlsx", workbook -> {
            Sheet sheet = createSheet(workbook);
            sourceRow(sheet, 1, " 吊杏干 ", "张三", "123", "地址1", 7);
            sourceRow(sheet, 2, "单品", "李四", "456", "地址2", 3);
            sourceRow(sheet, 3, "吊杏干", "张三", "123", "地址1", 2);
        });
        MockMultipartFile second = file("xlsx", workbook -> {
            Sheet sheet = createSheet(workbook);
            sourceRow(sheet, 1, "鹰嘴豆", "张三", "123", "地址1", 6);
            sourceRow(sheet, 2, "吊杏干", "张三", "123", "地址1", 4);
        });
        try (Workbook output = read(service.mergeProductDetails(new MultipartFile[]{first, second}))) {
            Sheet sheet = output.getSheetAt(0);
            assertEquals(3, sheet.getPhysicalNumberOfRows());
            assertEquals("张三", text(sheet, 1, 9));
            assertDetails(sheet, 1, "吊杏干*13+鹰嘴豆*6", 19);
            assertEquals("李四", text(sheet, 2, 9));
            assertDetails(sheet, 2, "单品*3", 3);
        }
    }

    @Test
    void keepsDistinctProductTextAndDoesNotCleanProductPunctuationOrInternalSpaces() throws Exception {
        MockMultipartFile source = file("xlsx", workbook -> {
            Sheet sheet = createSheet(workbook);
            sourceRow(sheet, 1, "9.20 吊杏干1斤", "张三", "123", "地址1", 1);
            sourceRow(sheet, 2, "9.20吊杏干1斤", "张三", "123", "地址1", 2);
            sourceRow(sheet, 3, "920 吊杏干1斤", "张三", "123", "地址1", 3);
        });
        try (Workbook output = read(service.mergeProductDetails(new MultipartFile[]{source}))) {
            assertDetails(output.getSheetAt(0), 1,
                    "9.20 吊杏干1斤*1+9.20吊杏干1斤*2+920 吊杏干1斤*3", 6);
        }
    }

    @Test
    void usesAllThreeIdentityColumnsAndReadsOnlyFirstSheet() throws Exception {
        MockMultipartFile source = file("xlsx", workbook -> {
            Sheet sheet = createSheet(workbook);
            sourceRow(sheet, 1, "商品A", "张三", "123", "地址1", 1);
            sourceRow(sheet, 2, "商品B", "张三", "456", "地址1", 2);
            sourceRow(sheet, 3, "商品C", "张三", "123", "地址2", 3);
            sourceRow(sheet, 4, "忽略", "", "", "", 99);
            sourceRow(sheet, 5, "忽略", "!!!", "---", "，", 99);
            sourceRow(workbook.createSheet("忽略此表"), 1, "忽略", "张三", "123", "地址1", 100);
        });
        try (Workbook output = read(service.mergeProductDetails(new MultipartFile[]{source}))) {
            Sheet sheet = output.getSheetAt(0);
            assertEquals(4, sheet.getPhysicalNumberOfRows());
            assertDetails(sheet, 1, "商品A*1", 1);
            assertDetails(sheet, 2, "商品B*2", 2);
            assertDetails(sheet, 3, "商品C*3", 3);
        }
    }

    @Test
    void formatsQuantitiesWithoutTrailingZerosAndSumsDecimalsExactly() throws Exception {
        MockMultipartFile source = file("xlsx", workbook -> {
            Sheet sheet = createSheet(workbook);
            sourceRow(sheet, 1, "商品A", "张三", "123", "地址1", 0.1);
            sourceRow(sheet, 2, "商品A", "张三", "123", "地址1", 0.2);
            Row integer = sourceRow(sheet, 3, "商品B", "李四", "456", "地址2", 7);
            integer.getCell(17).setCellValue("7.0");
            Row formula = sourceRow(sheet, 4, "商品B", "李四", "456", "地址2", 0);
            formula.getCell(17).setCellFormula("2+4");
        });
        try (Workbook output = read(service.mergeProductDetails(new MultipartFile[]{source}))) {
            assertDetails(output.getSheetAt(0), 1, "商品A*0.3", 0.3);
            assertDetails(output.getSheetAt(0), 2, "商品B*13", 13);
        }
    }

    @Test
    void rejectsInvalidQuantityAndProducesHeaderOnlyForNoData() throws Exception {
        MockMultipartFile headerOnly = file("xls", ProductMergeTest::createSheet);
        try (Workbook output = read(service.mergeProductDetails(new MultipartFile[]{headerOnly}))) {
            assertEquals(1, output.getSheetAt(0).getPhysicalNumberOfRows());
            assertEquals(20, output.getSheetAt(0).getRow(0).getLastCellNum());
        }
        MockMultipartFile source = file("xlsx", workbook -> {
            Sheet sheet = createSheet(workbook);
            Row invalid = sourceRow(sheet, 1, "商品", "张三", "123", "地址1", 0);
            invalid.getCell(17).setCellValue("无法解析");
            Row empty = sourceRow(sheet, 2, "商品", "张三", "123", "地址1", 0);
            empty.getCell(17).setBlank();
        });
        IllegalArgumentException error = assertThrows(IllegalArgumentException.class,
                () -> service.mergeProductDetails(new MultipartFile[]{headerOnly, source}));
        assertTrue(error.getMessage().contains("第 2 行 R 列"));
    }

    @Test
    void rejectsMissingEmptyAndInvalidFilesAndWrongHeaderLayout() throws Exception {
        mvc.perform(multipart("/excel/merge-product-details")).andExpect(status().isBadRequest());
        mvc.perform(multipart("/excel/merge-product-details")
                .file(new MockMultipartFile("files", new byte[0])))
                .andExpect(status().isBadRequest());
        mvc.perform(multipart("/excel/merge-product-details")
                .file(new MockMultipartFile("files", "bad.xlsx", "application/octet-stream",
                        "not an Excel workbook".getBytes(StandardCharsets.UTF_8))))
                .andExpect(status().isBadRequest());
        MockMultipartFile wrongHeader = file("xlsx", workbook -> workbook.createSheet().createRow(0).createCell(0).setCellValue("仅一列"));
        mvc.perform(multipart("/excel/merge-product-details").file(wrongHeader))
                .andExpect(status().isBadRequest());
        assertThrows(IllegalArgumentException.class, () -> service.mergeProductDetails(null));
        assertThrows(IllegalArgumentException.class, () -> service.mergeProductDetails(new MultipartFile[0]));
    }

    private static MockMultipartFile file(String extension, Consumer<Workbook> prepare) throws Exception {
        try (Workbook workbook = extension.equals("xls") ? new HSSFWorkbook() : new XSSFWorkbook();
             ByteArrayOutputStream buffer = new ByteArrayOutputStream()) {
            prepare.accept(workbook);
            workbook.write(buffer);
            return new MockMultipartFile("files", "orders." + extension, "application/octet-stream", buffer.toByteArray());
        }
    }

    private static Sheet createSheet(Workbook workbook) {
        Sheet sheet = workbook.createSheet("订单");
        Row header = sheet.createRow(0);
        for (int column = 0; column < 20; column++) {
            header.createCell(column).setCellValue("原列" + (column + 1));
        }
        header.getCell(3).setCellValue("商品信息");
        header.getCell(9).setCellValue("联系人");
        header.getCell(10).setCellValue("电话");
        header.getCell(11).setCellValue("收货地址");
        header.getCell(13).setCellValue("商品规格");
        header.getCell(17).setCellValue("商品数量");
        return sheet;
    }

    private static Row sourceRow(Sheet sheet, int index, String product, String contact,
                                  String phone, String address, double quantity) {
        Row row = sheet.createRow(index);
        row.createCell(0).setCellValue("首条数据");
        row.createCell(3).setCellValue(product);
        row.createCell(9).setCellValue(contact);
        row.createCell(10).setCellValue(phone);
        row.createCell(11).setCellValue(address);
        row.createCell(13).setCellValue("旧规格");
        row.createCell(17).setCellValue(quantity);
        row.createCell(18).setCellValue("保留列S");
        row.createCell(19).setCellValue("保留列T");
        return row;
    }

    private static Workbook read(byte[] bytes) throws Exception {
        return WorkbookFactory.create(new ByteArrayInputStream(bytes));
    }

    private static String text(Sheet sheet, int row, int column) {
        return new DataFormatter().formatCellValue(sheet.getRow(row).getCell(column));
    }

    private static void assertDetails(Sheet sheet, int row, String details, double quantity) {
        assertEquals(details, text(sheet, row, 3));
        assertEquals(details, text(sheet, row, 13));
        assertEquals(CellType.NUMERIC, sheet.getRow(row).getCell(17).getCellType());
        assertEquals(quantity, sheet.getRow(row).getCell(17).getNumericCellValue(), 0.0000001);
    }
}
