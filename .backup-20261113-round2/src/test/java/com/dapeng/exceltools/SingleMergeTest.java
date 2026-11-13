package com.dapeng.exceltools;

import com.dapeng.exceltools.controller.ExcelController;
import com.dapeng.exceltools.service.ExcelService;
import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.BeforeEach;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.ValueSource;
import org.springframework.mock.web.MockMultipartFile;
import org.springframework.test.util.ReflectionTestUtils;
import org.springframework.test.web.servlet.MockMvc;
import org.springframework.test.web.servlet.MvcResult;
import org.springframework.test.web.servlet.setup.MockMvcBuilders;
import org.springframework.web.multipart.MultipartFile;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.net.URLEncoder;
import java.nio.charset.StandardCharsets;

import static org.junit.jupiter.api.Assertions.*;
import static org.springframework.test.web.servlet.request.MockMvcRequestBuilders.multipart;
import static org.springframework.test.web.servlet.result.MockMvcResultMatchers.status;

class SingleMergeTest {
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
    void mergesCleanedRecipientsFromSecondRowAndDownloadsXlsx(String extension) throws Exception {
        byte[] source;
        try (Workbook workbook = extension.equals("xls") ? new HSSFWorkbook() : new XSSFWorkbook()) {
            Sheet sheet = workbook.createSheet("原始订单");
            writeSourceRow(sheet, 0, "商品信息", "联系人", "电话", "收货地址", "商品数量");
            writeSourceRow(sheet, 1, "商品甲", " 张三 ", "138-0013-8000", "北京市，海淀区 1号", "2");
            sheet.getRow(1).getCell(17).setCellValue(2);
            writeSourceRow(sheet, 2, "商品乙", "李四", "13900139000", "上海市2号", "4");
            writeSourceRow(sheet, 3, "不同商品", "张 三", "13800138000", "北京市海淀区1号", "3");
            // 同姓名、电话，地址不同，不应合并。
            writeSourceRow(sheet, 4, "商品丙", "张三", "13800138000", "北京市海淀区2号", "7");
            // 没有收件信息的行以及清洗后识别码为空的行均不输出。
            writeSourceRow(sheet, 5, "忽略", "", "", "", "100");
            writeSourceRow(sheet, 6, "忽略", "!!!", "---", "，", "100");
            writeSourceRow(workbook.createSheet("不应读取"), 0,
                    "忽略", "其他人", "123", "其他地址", "999");
            source = toBytes(workbook);
        }

        MockMultipartFile file = new MockMultipartFile("file", "订单." + extension,
                "application/octet-stream", source);
        MvcResult response = mvc.perform(multipart("/excel/merge-single").file(file))
                .andExpect(status().isOk()).andReturn();
        String encodedName = URLEncoder.encode("订单-单表合并结果.xlsx", StandardCharsets.UTF_8);
        assertTrue(response.getResponse().getHeader("Content-Disposition")
                .contains("filename*=UTF-8''" + encodedName));

        try (Workbook result = WorkbookFactory.create(new ByteArrayInputStream(
                response.getResponse().getContentAsByteArray()))) {
            assertInstanceOf(XSSFWorkbook.class, result);
            assertEquals(1, result.getNumberOfSheets());
            Sheet sheet = result.getSheet("合并结果");
            assertNotNull(sheet);
            assertEquals(4, sheet.getPhysicalNumberOfRows());
            String[] headers = {"联系人", "电话", "收货地址", "商品信息", "商品数量", "唯一识别码"};
            for (int i = 0; i < headers.length; i++) {
                assertEquals(headers[i], sheet.getRow(0).getCell(i).getStringCellValue());
            }
            Row first = sheet.getRow(1);
            assertEquals("张三", first.getCell(0).getStringCellValue());
            assertEquals("138-0013-8000", first.getCell(1).getStringCellValue());
            assertEquals("北京市，海淀区 1号", first.getCell(2).getStringCellValue());
            assertEquals("商品甲", first.getCell(3).getStringCellValue());
            assertEquals(5, first.getCell(4).getNumericCellValue());
            assertEquals("张三13800138000北京市海淀区1号", first.getCell(5).getStringCellValue());
            assertEquals("李四", sheet.getRow(2).getCell(0).getStringCellValue());
            assertEquals(4, sheet.getRow(2).getCell(4).getNumericCellValue());
            assertEquals(7, sheet.getRow(3).getCell(4).getNumericCellValue());
        }
    }

    @Test
    void retainsExistingIntegerQuantityRules() throws Exception {
        byte[] source;
        try (Workbook workbook = new XSSFWorkbook()) {
            Sheet sheet = workbook.createSheet();
            writeSourceRow(sheet, 0, "商品", "联系人", "电话", "地址", "数量");
            writeSourceRow(sheet, 1, "商品甲", "张三", "123", "地址1", "2件");
            writeSourceRow(sheet, 2, "商品乙", "张三", "123", "地址1", "3");
            writeSourceRow(sheet, 3, "商品丙", "张三", "123", "地址1", "2.0");
            writeSourceRow(sheet, 4, "商品丁", "李四", "456", "地址2", "");
            source = toBytes(workbook);
        }
        byte[] output = service.mergeSingleTable(new MockMultipartFile("file", source));
        try (Workbook result = WorkbookFactory.create(new ByteArrayInputStream(output))) {
            Sheet sheet = result.getSheetAt(0);
            assertEquals(3, sheet.getPhysicalNumberOfRows());
            assertEquals(3, sheet.getRow(1).getCell(4).getNumericCellValue());
            assertEquals(0, sheet.getRow(2).getCell(4).getNumericCellValue());
        }
    }

    @Test
    void headerOnlyFileProducesHeaderOnlyResult() throws Exception {
        byte[] source;
        try (Workbook workbook = new XSSFWorkbook()) {
            writeSourceRow(workbook.createSheet(), 0, "商品", "联系人", "电话", "地址", "数量");
            source = toBytes(workbook);
        }
        byte[] output = service.mergeSingleTable(new MockMultipartFile("file", source));
        try (Workbook result = WorkbookFactory.create(new ByteArrayInputStream(output))) {
            assertEquals(1, result.getSheetAt(0).getPhysicalNumberOfRows());
        }
    }

    @Test
    void rejectsMissingAndEmptyFiles() throws Exception {
        mvc.perform(multipart("/excel/merge-single")).andExpect(status().isBadRequest());
        mvc.perform(multipart("/excel/merge-single")
                .file(new MockMultipartFile("file", new byte[0])))
                .andExpect(status().isBadRequest());
        assertThrows(IllegalArgumentException.class, () -> service.mergeSingleTable(null));
    }

    @Test
    void invalidWorkbookReturnsFailureInsteadOfDownload() throws Exception {
        mvc.perform(multipart("/excel/merge-single")
                .file(new MockMultipartFile("file", "bad.xlsx", "application/octet-stream",
                        "invalid workbook".getBytes(StandardCharsets.UTF_8))))
                .andExpect(status().isBadRequest());
    }

    @Test
    void existingMultiFileMergeKeepsItsReadingAndAggregationBehavior() throws Exception {
        MultipartFile[] files = new MultipartFile[2];
        for (int i = 0; i < files.length; i++) {
            try (Workbook workbook = new XSSFWorkbook()) {
                Sheet sheet = workbook.createSheet();
                writeSourceRow(sheet, 0, "忽略", "忽略", "忽略", "忽略", "999");
                writeSourceRow(sheet, 1, "忽略", "忽略", "忽略", "忽略", "999");
                writeSourceRow(sheet, 2, "商品甲", "张三", "123", "地址1", String.valueOf(i + 1));
                files[i] = new MockMultipartFile("files", toBytes(workbook));
            }
        }
        byte[] output = service.mergeAndAggregateV2(files);
        try (Workbook result = WorkbookFactory.create(new ByteArrayInputStream(output))) {
            assertEquals(2, result.getSheetAt(0).getPhysicalNumberOfRows());
            assertEquals(3, result.getSheetAt(0).getRow(1).getCell(4).getNumericCellValue());
        }
    }

    private static void writeSourceRow(Sheet sheet, int index, String product, String contact,
                                       String phone, String address, String quantity) {
        Row row = sheet.createRow(index);
        row.createCell(3).setCellValue(product);
        row.createCell(9).setCellValue(contact);
        row.createCell(10).setCellValue(phone);
        row.createCell(11).setCellValue(address);
        row.createCell(17).setCellValue(quantity);
    }

    private static byte[] toBytes(Workbook workbook) throws Exception {
        try (ByteArrayOutputStream output = new ByteArrayOutputStream()) {
            workbook.write(output);
            return output.toByteArray();
        }
    }
}
