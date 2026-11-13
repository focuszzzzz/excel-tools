package com.dapeng.exceltools.service;

import com.alibaba.excel.EasyExcel;
import com.alibaba.excel.ExcelWriter;
import com.alibaba.excel.write.metadata.WriteSheet;
import com.dapeng.exceltools.dto.AlarmSplitExportResult;
import com.dapeng.exceltools.dto.PDDSourceRow;
import com.dapeng.exceltools.dto.PDDTemplateDTO;
import com.dapeng.exceltools.util.StringCleaner;
import lombok.extern.slf4j.Slf4j;
import org.springframework.stereotype.Service;
import org.springframework.web.multipart.MultipartFile;

import java.io.ByteArrayOutputStream;
import java.io.BufferedInputStream;
import java.io.IOException;
import java.io.InputStream;
import java.math.BigDecimal;
import java.time.LocalDate;
import java.time.LocalDateTime;
import java.time.ZoneId;
import java.time.format.DateTimeFormatter;
import java.time.format.DateTimeParseException;
import java.util.*;
import java.util.regex.Pattern;
import java.util.zip.ZipEntry;
import java.util.zip.ZipOutputStream;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.ss.util.CellRangeAddress;
import org.apache.poi.poifs.filesystem.FileMagic;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

/**
 * Excel处理服务
 */
@Slf4j
@Service
public class ExcelService {
    private static final Pattern REGION_LEVEL = Pattern.compile(".+?(?:特别行政区|自治区|自治州|地区|省|市|区|县|旗|盟)");

    public byte[] fillMergedOrderTracking(MultipartFile sourceFile, MultipartFile[] targetFiles) throws IOException {
        if (sourceFile == null || sourceFile.isEmpty() || targetFiles == null || targetFiles.length == 0) {
            throw new IllegalArgumentException("请选择打单导出表和至少一个原始订单文件");
        }

        DataFormatter formatter = new DataFormatter();
        Map<TrackingRecipient, List<PrintedShipment>> shipments = readPrintedShipments(sourceFile, formatter);
        List<ProcessedFile> results = new ArrayList<>();
        Set<String> entryNames = new HashSet<>();
        try (Workbook review = new XSSFWorkbook()) {
            Sheet issues = review.createSheet("待复核");
            Row header = issues.createRow(0);
            header.createCell(0).setCellValue("结果文件");
            header.createCell(1).setCellValue("原表行号");
            header.createCell(2).setCellValue("原因");
            for (MultipartFile target : targetFiles) {
                try (Workbook workbook = openOrderWorkbook(target);
                     ByteArrayOutputStream bytes = new ByteArrayOutputStream()) {
                    Sheet sheet = workbook.getSheetAt(0);
                    requireTrackingHeaders(sheet.getRow(1), formatter, "原始订单第2行需包含 J、K、L 列表头", 9, 10, 11);
                    String entryName = trackingResultName(target, workbook, entryNames);
                    Map<Integer, String> updates = new HashMap<>();
                    for (int index = 2; index <= sheet.getLastRowNum(); index++) {
                        Row row = sheet.getRow(index);
                        if (isRowEffectivelyEmpty(row, formatter)) {
                            continue;
                        }
                        String name = StringCleaner.cleanForUniqueCode(getCellStringValue(row.getCell(9), formatter));
                        String phone = StringCleaner.cleanForUniqueCode(trackingText(row.getCell(10), formatter));
                        String address = StringCleaner.cleanForUniqueCode(getCellStringValue(row.getCell(11), formatter));
                        if (index == sheet.getLastRowNum() && name.isEmpty() && phone.isEmpty() && address.isEmpty()
                                && getCellStringValue(row.getCell(4), formatter).matches("总共\\s*[:：]\\s*\\d+\\s*单")) {
                            continue;
                        }
                        TrackingMatch match = matchPrintedShipment(shipments.get(new TrackingRecipient(name, phone)),
                                name, phone, address);
                        if (match.issue() != null) {
                            addTrackingIssue(issues, entryName, index + 1, match.issue());
                            continue;
                        }
                        Cell existingCell = row.getCell(18);
                        String existing = trackingText(existingCell, formatter);
                        if (existingCell != null && existingCell.getCellType() == CellType.FORMULA) {
                            addTrackingIssue(issues, entryName, index + 1, "S列已有公式");
                        } else if (existing.isBlank()) {
                            updates.put(index, match.tracking());
                        } else if (!existing.equals(match.tracking())) {
                            addTrackingIssue(issues, entryName, index + 1, "S列已有不同单号");
                        }
                    }
                    writeTrackingRows(sheet, updates);
                    workbook.write(bytes);
                    results.add(new ProcessedFile(entryName, bytes.toByteArray()));
                }
            }
            if (issues.getLastRowNum() > 0) {
                try (ByteArrayOutputStream bytes = new ByteArrayOutputStream()) {
                    review.write(bytes);
                    results.add(new ProcessedFile("待复核清单.xlsx", bytes.toByteArray()));
                }
            }
        }
        return createZipFile(results);
    }

    private Map<TrackingRecipient, List<PrintedShipment>> readPrintedShipments(
            MultipartFile file, DataFormatter formatter) throws IOException {
        Map<TrackingRecipient, List<PrintedShipment>> shipments = new HashMap<>();
        try (Workbook workbook = openOrderWorkbook(file)) {
            Sheet sheet = workbook.getSheetAt(0);
            requireTrackingHeaders(sheet.getRow(0), formatter, "打单导出表第1行需包含 F、G、I、T 列表头", 5, 6, 8, 19);
            for (int index = 1; index <= sheet.getLastRowNum(); index++) {
                Row row = sheet.getRow(index);
                if (row == null) {
                    continue;
                }
                String name = StringCleaner.cleanForUniqueCode(getCellStringValue(row.getCell(5), formatter));
                String phone = StringCleaner.cleanForUniqueCode(trackingText(row.getCell(6), formatter));
                String regionText = getCellStringValue(row.getCell(7), formatter);
                String region = StringCleaner.cleanForUniqueCode(regionText);
                String address = StringCleaner.cleanForUniqueCode(getCellStringValue(row.getCell(8), formatter));
                if (name.isEmpty() || phone.isEmpty() || address.isEmpty()) {
                    continue;
                }
                List<String> regionLevels = readRegionLevels(regionText, region);
                address = normalizeRegionPrefix(address, region, regionLevels);
                String fullAddress = address.startsWith(region) ? address : region + address;
                String detail = fullAddress.substring(region.length());
                PrintedShipment shipment = new PrintedShipment(fullAddress, region, regionLevels, detail,
                        buildRegionPrefixPattern(regionLevels),
                        trackingText(row.getCell(19), formatter));
                shipments.computeIfAbsent(new TrackingRecipient(name, phone), key -> new ArrayList<>()).add(shipment);
            }
        }
        return shipments;
    }

    private TrackingMatch matchPrintedShipment(List<PrintedShipment> candidates, String name, String phone, String address) {
        if (name.isEmpty() || phone.isEmpty() || address.isEmpty()) {
            return new TrackingMatch(null, "原表姓名、电话或地址缺失");
        }
        if (candidates == null) {
            return new TrackingMatch(null, "未匹配到同名同电话的收件人");
        }
        List<PrintedShipment> matches = candidates.stream()
                .filter(shipment -> shipment.matchesFullAddress(address))
                .toList();
        if (matches.isEmpty()) {
            matches = candidates.stream().filter(shipment -> shipment.matchesShortAddress(address)).toList();
            if (matches.stream().map(PrintedShipment::fullAddress).distinct().count() > 1) {
                return new TrackingMatch(null, "地址匹配到多个收件地址");
            }
        }
        if (matches.isEmpty()) {
            return new TrackingMatch(null, "地址未匹配");
        }
        List<String> tracking = matches.stream().map(PrintedShipment::tracking)
                .filter(value -> !value.isBlank()).distinct().toList();
        if (tracking.isEmpty()) {
            return new TrackingMatch(null, "打单导出表 T 列为空");
        }
        if (tracking.size() > 1) {
            return new TrackingMatch(null, "同一收件人地址对应不同单号结果");
        }
        return new TrackingMatch(tracking.get(0), null);
    }

    private Workbook openOrderWorkbook(MultipartFile file) throws IOException {
        if (file == null || file.isEmpty()) {
            throw new IllegalArgumentException("请选择非空的 Excel 文件");
        }
        try (InputStream input = new BufferedInputStream(file.getInputStream())) {
            FileMagic format = FileMagic.valueOf(input);
            if (format != FileMagic.OLE2 && format != FileMagic.OOXML) {
                throw new IllegalArgumentException("请上传有效的 .xlsx 或 .xls 文件");
            }
            Workbook workbook = WorkbookFactory.create(input);
            if (workbook.getNumberOfSheets() == 0) {
                workbook.close();
                throw new IllegalArgumentException("Excel 文件中没有工作表");
            }
            return workbook;
        }
    }

    private void requireTrackingHeaders(Row header, DataFormatter formatter, String message, int... columns) {
        for (int column : columns) {
            if (header == null || formatter.formatCellValue(header.getCell(column)).isBlank()) {
                throw new IllegalArgumentException(message);
            }
        }
    }

    private String trackingText(Cell cell, DataFormatter formatter) {
        if (cell != null && cell.getCellType() == CellType.STRING) {
            return cell.getStringCellValue();
        }
        if (cell != null && cell.getCellType() == CellType.NUMERIC) {
            return org.apache.poi.ss.util.NumberToTextConverter.toText(cell.getNumericCellValue());
        }
        return getCellStringValue(cell, formatter);
    }

    private String trackingResultName(MultipartFile file, Workbook workbook, Set<String> entryNames) {
        String name = Objects.toString(file.getOriginalFilename(), "").replace('\\', '/');
        name = name.substring(name.lastIndexOf('/') + 1);
        int extensionIndex = name.lastIndexOf('.');
        String stem = extensionIndex > 0 ? name.substring(0, extensionIndex) : name;
        stem = stem.isBlank() ? "原始订单" : stem;
        String extension = workbook instanceof XSSFWorkbook ? ".xlsx" : ".xls";
        String candidate = stem + "-已回填" + extension;
        int duplicate = 2;
        while (!entryNames.add(candidate.toLowerCase(Locale.ROOT))) {
            candidate = stem + "-已回填-" + duplicate++ + extension;
        }
        return candidate;
    }

    private void addTrackingIssue(Sheet issues, String fileName, int rowNumber, String reason) {
        Row row = issues.createRow(issues.getLastRowNum() + 1);
        row.createCell(0).setCellValue(fileName);
        row.createCell(1).setCellValue(rowNumber);
        row.createCell(2).setCellValue(reason);
    }

    private record TrackingRecipient(String name, String phone) {}

    private static List<String> readRegionLevels(String regionText, String region) {
        List<String> levels = Arrays.stream(regionText.split("[\\s\\p{Z}/／,，、]+"))
                .map(StringCleaner::cleanForUniqueCode)
                .filter(level -> !level.isEmpty())
                .toList();
        if (levels.size() > 1) {
            return levels;
        }
        List<String> parsed = REGION_LEVEL.matcher(region).results().map(result -> result.group()).toList();
        return String.join("", parsed).equals(region) ? parsed : levels;
    }

    private static String normalizeRegionPrefix(String address, String region, List<String> levels) {
        if (region.isEmpty()) {
            return address;
        }
        int offset = 0;
        while (address.startsWith(region, offset)
                && address.startsWith(region, offset + region.length())) {
            offset += region.length();
        }
        String collapsed = address.substring(offset);
        int position = 0;
        for (String level : levels) {
            if (!collapsed.startsWith(level, position)) {
                return collapsed;
            }
            do {
                position += level.length();
            } while (collapsed.startsWith(level, position));
        }
        return region + collapsed.substring(position);
    }

    private static Pattern buildRegionPrefixPattern(List<String> levels) {
        StringBuilder pattern = new StringBuilder();
        for (int index = 0; index < levels.size(); index++) {
            String level = levels.get(index);
            pattern.append("(?:").append(Pattern.quote(level));
            if ("省直辖县级行政区划".equals(level)) {
                pattern.append("|省直辖县");
            } else if (index == levels.size() - 1 && !"其他区".equals(level)) {
                String shortName = level.replaceFirst("(街道|区|县|市)$", "");
                if (shortName.length() >= 2 && !shortName.equals(level)) {
                    pattern.append('|').append(Pattern.quote(shortName));
                }
            }
            pattern.append("其他区".equals(level) ? ")*+" : ")++");
        }
        return Pattern.compile("(?:" + pattern + ")++");
    }

    private static String normalizeDeliveryNotes(String address) {
        return address.replace("打电话", "打").replace("电话联系", "联系").replace("电话通知", "通知");
    }

    private record PrintedShipment(String fullAddress, String region, List<String> regionLevels,
                                   String detail, Pattern regionPrefixPattern, String tracking) {
        boolean matchesFullAddress(String address) {
            return fullAddress.equals(normalizeRegionPrefix(address, region, regionLevels));
        }

        boolean matchesShortAddress(String address) {
            String normalizedDetail = normalizeDeliveryNotes(detail);
            String normalizedAddress = normalizeDeliveryNotes(address);
            if (region.isEmpty() || normalizedDetail.isEmpty() || !normalizedAddress.endsWith(normalizedDetail)) {
                return false;
            }
            String prefix = normalizedAddress.substring(0, normalizedAddress.length() - normalizedDetail.length());
            return region.endsWith(prefix) || regionPrefixPattern.matcher(prefix).matches();
        }
    }

    private record TrackingMatch(String tracking, String issue) {}

    /**
     * 多文件合并商品明细：保留原列结构，D/N 写入商品*数量，R 写入总数量。
     */
    public byte[] mergeProductDetails(MultipartFile[] files) throws IOException {
        if (files == null || files.length == 0) {
            throw new IllegalArgumentException("至少需要上传一个Excel文件");
        }

        try (Workbook output = new XSSFWorkbook();
             ByteArrayOutputStream buffer = new ByteArrayOutputStream()) {
            Sheet result = output.createSheet("合并结果");
            Map<String, ProductMergeGroup> recipients = new LinkedHashMap<>();
            Map<String, CellStyle> formats = new HashMap<>();
            DataFormatter formatter = new DataFormatter();
            boolean headerCopied = false;

            for (MultipartFile file : files) {
                if (file == null || file.isEmpty()) {
                    throw new IllegalArgumentException("请上传非空的Excel文件");
                }
                try (InputStream input = new BufferedInputStream(file.getInputStream())) {
                    FileMagic format = FileMagic.valueOf(input);
                    if (format != FileMagic.OLE2 && format != FileMagic.OOXML) {
                        throw new IllegalArgumentException("请上传有效的 .xlsx 或 .xls 文件");
                    }
                    try (Workbook source = WorkbookFactory.create(input)) {
                        if (source.getNumberOfSheets() == 0) {
                            throw new IllegalArgumentException("Excel文件中没有工作表");
                        }
                        Sheet sheet = source.getSheetAt(0);
                        Row header = sheet.getRow(0);
                        if (header == null || header.getLastCellNum() < 18) {
                            throw new IllegalArgumentException("第1行需为表头，列结构至少包含D、J、K、L、N、R列");
                        }
                        FormulaEvaluator evaluator = source.getCreationHelper().createFormulaEvaluator();
                        if (!headerCopied) {
                            copyProductMergeRow(header, result.createRow(0), formatter, evaluator, formats);
                            for (int column = 0; column < header.getLastCellNum(); column++) {
                                result.setColumnWidth(column, sheet.getColumnWidth(column));
                                result.setColumnHidden(column, sheet.isColumnHidden(column));
                            }
                            headerCopied = true;
                        }

                        for (int index = 1; index <= sheet.getLastRowNum(); index++) {
                            Row row = sheet.getRow(index);
                            if (row == null) {
                                continue;
                            }
                            String contact = formatter.formatCellValue(row.getCell(9), evaluator).trim();
                            String phone = formatter.formatCellValue(row.getCell(10), evaluator).trim();
                            String address = formatter.formatCellValue(row.getCell(11), evaluator).trim();
                            String key = StringCleaner.cleanForUniqueCode(contact + phone + address);
                            if (key.isEmpty()) {
                                continue;
                            }
                            String product = formatter.formatCellValue(row.getCell(3), evaluator).trim();
                            BigDecimal quantity = getCellDecimal(row.getCell(17), formatter);
                            if (quantity == null) {
                                log.warn("商品明细合并：文件{}第{}行商品数量为空或无法解析，按0处理",
                                        file.getOriginalFilename(), index + 1);
                                quantity = BigDecimal.ZERO;
                            }
                            ProductMergeGroup group = recipients.get(key);
                            if (group == null) {
                                Row firstRow = result.createRow(recipients.size() + 1);
                                copyProductMergeRow(row, firstRow, formatter, evaluator, formats);
                                group = new ProductMergeGroup(firstRow);
                                recipients.put(key, group);
                            }
                            group.products.merge(product, quantity, BigDecimal::add);
                            group.total = group.total.add(quantity);
                        }
                    }
                }
            }

            for (ProductMergeGroup group : recipients.values()) {
                StringJoiner details = new StringJoiner("+");
                group.products.forEach((product, quantity) -> details.add(
                        product + "*" + quantity.stripTrailingZeros().toPlainString()));
                setCellValue(group.row, 3, details.toString());
                setCellValue(group.row, 13, details.toString());
                group.row.getCell(17, Row.MissingCellPolicy.CREATE_NULL_AS_BLANK)
                        .setCellValue(group.total.doubleValue());
            }
            result.createFreezePane(0, 1);
            output.write(buffer);
            log.info("商品明细合并完成，文件{}个，收件人{}个", files.length, recipients.size());
            return buffer.toByteArray();
        }
    }

    /** 复制首条记录的全部单元格值和数字格式；公式导出计算结果，避免合并后引用错位。 */
    private void copyProductMergeRow(Row source, Row target, DataFormatter formatter,
                                     FormulaEvaluator evaluator, Map<String, CellStyle> formats) {
        target.setHeight(source.getHeight());
        Workbook output = target.getSheet().getWorkbook();
        for (Cell cell : source) {
            Cell destination = target.createCell(cell.getColumnIndex());
            copyCellValuePlain(cell, destination, formatter, evaluator);
            String pattern = cell.getCellStyle().getDataFormatString();
            CellStyle style = formats.computeIfAbsent(pattern, value -> {
                CellStyle created = output.createCellStyle();
                created.setDataFormat(output.createDataFormat().getFormat(value));
                return created;
            });
            destination.setCellStyle(style);
        }
    }

    private static class ProductMergeGroup {
        private final Row row;
        private final Map<String, BigDecimal> products = new LinkedHashMap<>();
        private BigDecimal total = BigDecimal.ZERO;

        private ProductMergeGroup(Row row) {
            this.row = row;
        }
    }

    /**
     * 功能三：PDD导入模板转换
     * 
     * 读取第一个Sheet，第三行是表头，数据从第四行开始
     * 从J列(联系人)、K列(电话)、L列(收货地址)、D列(商品信息)、R列(商品数量)提取数据
     * 导出为新Excel：A:收件人, B:手机号, C:收货地址, D:商品信息, E:商品数量
     * 
     * @param file 源Excel文件
     * @return 转换后的Excel文件字节数组
     */
    public byte[] convertPDDTemplate(MultipartFile file) throws IOException {
        if (file == null || file.isEmpty()) {
            throw new IllegalArgumentException("文件不能为空");
        }
        
        // 读取源文件数据（第三行是表头，使用headRowNumber(2)）
        List<PDDSourceRow> sourceData = readPDDSource(file);
        log.info("PDD模板转换：读取{}行数据", sourceData.size());
        
        // 转换为目标格式
        List<PDDTemplateDTO> targetData = convertToPDDTemplate(sourceData);
        log.info("PDD模板转换：转换后{}行数据", targetData.size());
        
        // 生成新Excel文件
        return generatePDDExcel(targetData);
    }

    private static final int PACK_QUANTITY_COLUMN = 17;
    private static final Pattern ORDER_TOTAL_LINE = Pattern.compile("总共\\s*[:：]\\s*\\d+\\s*单");

    public byte[] splitOrderPacks(MultipartFile file, int maxPackQuantity) throws IOException {
        if (maxPackQuantity < 1) {
            throw new IllegalArgumentException("每包最多份数必须是正整数");
        }
        try (Workbook workbook = openOrderWorkbook(file);
             ByteArrayOutputStream output = new ByteArrayOutputStream()) {
            Sheet sheet = workbook.getSheetAt(0);
            DataFormatter formatter = new DataFormatter();
            Row header = findPackOrderHeader(sheet, formatter);
            int originalLastRow = sheet.getLastRowNum();
            int totalColumn = header.getLastCellNum();
            for (Row row : sheet) {
                totalColumn = Math.max(totalColumn, row.getLastCellNum());
            }
            List<CellRangeAddress> mergedRegions = sheet.getMergedRegions();
            for (CellRangeAddress region : mergedRegions) {
                totalColumn = Math.max(totalColumn, region.getLastColumn() + 1);
                originalLastRow = Math.max(originalLastRow, region.getLastRow());
            }
            if (totalColumn + 2 > workbook.getSpreadsheetVersion().getMaxColumns()) {
                throw new IllegalArgumentException("原表列数已接近 Excel 上限，无法追加两列");
            }

            List<PackOrderRow> rows = new ArrayList<>();
            NavigableMap<Integer, Integer> addedRowsBySplit = new TreeMap<>();
            int addedRows = 0;
            int orderCount = 0;
            for (Row row : sheet) {
                int index = row.getRowNum();
                if (index <= header.getRowNum()) {
                    continue;
                }
                int quantity = isPackOrderRow(row, formatter) ? readPackQuantity(row, formatter) : 0;
                int parts = quantity == 0 ? 1 : (quantity - 1) / maxPackQuantity + 1;
                rows.add(new PackOrderRow(row, index + addedRows, quantity, parts));
                if (quantity > 0) {
                    orderCount++;
                }
                if (parts > 1) {
                    long expandedLastRow = (long) originalLastRow + addedRows + parts - 1;
                    if (expandedLastRow > workbook.getSpreadsheetVersion().getLastRowIndex()) {
                        throw new IllegalArgumentException("拆分结果超过 Excel 行数上限，请提高每包最多份数");
                    }
                    addedRows += parts - 1;
                    addedRowsBySplit.put(index, addedRows);
                }
            }
            if (orderCount == 0) {
                throw new IllegalArgumentException("表头下没有可拆分的订单");
            }
            if (addedRows > 0) {
                freezePackFormulas(workbook, rows, addedRowsBySplit.firstKey());
            }
            List<CellRangeAddress> movedRegions = relocatePackMergedRegions(sheet, mergedRegions, addedRowsBySplit);

            CellStyle headerStyle = header.getCell(PACK_QUANTITY_COLUMN).getCellStyle();
            Cell totalHeader = header.createCell(totalColumn);
            totalHeader.setCellStyle(headerStyle);
            totalHeader.setCellValue("拆分前的总数量");
            Cell statusHeader = header.createCell(totalColumn + 1);
            statusHeader.setCellStyle(headerStyle);
            statusHeader.setCellValue("是否拆分");
            sheet.setColumnWidth(totalColumn, 20 * 256);
            sheet.setColumnWidth(totalColumn + 1, 12 * 256);
            CellStyle splitStyle = packStatusStyle(workbook, IndexedColors.LIGHT_GREEN);
            CellStyle unsplitStyle = packStatusStyle(workbook, IndexedColors.ROSE);

            // Work from the bottom so a new row never overwrites a source row still needed.
            for (int i = rows.size() - 1; i >= 0; i--) {
                PackOrderRow plan = rows.get(i);
                Row source = plan.source();
                for (int part = plan.parts() - 1; part >= 0; part--) {
                    int destination = plan.firstOutputIndex() + part;
                    Row result = destination == source.getRowNum()
                            ? source : copyPackOrderRow(source, sheet.createRow(destination));
                    if (plan.quantity() > 0) {
                        boolean split = plan.parts() > 1;
                        if (split) {
                            int partQuantity = Math.min(maxPackQuantity, plan.quantity() - part * maxPackQuantity);
                            result.getCell(PACK_QUANTITY_COLUMN).setCellValue(partQuantity);
                        }
                        result.createCell(totalColumn).setCellValue(plan.quantity());
                        Cell status = result.createCell(totalColumn + 1);
                        status.setCellValue(split ? "是" : "否");
                        status.setCellStyle(split ? splitStyle : unsplitStyle);
                    }
                }
                if (plan.firstOutputIndex() != source.getRowNum()) {
                    sheet.removeRow(source);
                }
            }
            movedRegions.forEach(sheet::addMergedRegion);

            List<PDDSourceRow> pddSource = new ArrayList<>(orderCount + addedRows);
            for (PackOrderRow plan : rows) {
                if (plan.quantity() == 0) {
                    continue;
                }
                for (int part = 0; part < plan.parts(); part++) {
                    Row row = sheet.getRow(plan.firstOutputIndex() + part);
                    PDDSourceRow data = new PDDSourceRow();
                    data.setProductInfo(getCellStringValue(row.getCell(3), formatter));
                    data.setContactPerson(getCellStringValue(row.getCell(9), formatter));
                    data.setPhone(trackingText(row.getCell(10), formatter));
                    data.setAddress(getCellStringValue(row.getCell(11), formatter));
                    data.setQuantity(Integer.toString(readPackQuantity(row, formatter)));
                    pddSource.add(data);
                }
            }
            workbook.write(output);
            String extension = workbook instanceof XSSFWorkbook ? ".xlsx" : ".xls";
            return createZipFile(List.of(
                    new ProcessedFile("拆分后的订单表" + extension, output.toByteArray()),
                    new ProcessedFile("PDD导入模板.xlsx", generatePDDExcel(convertToPDDTemplate(pddSource)))));
        }
    }

    private Row findPackOrderHeader(Sheet sheet, DataFormatter formatter) {
        for (int index = 0; index <= 1; index++) {
            Row row = sheet.getRow(index);
            if (row != null
                    && matchesPackHeader(row, 3, formatter, "商品名称", "商品信息")
                    && matchesPackHeader(row, 9, formatter, "联系人", "收件人", "收货人")
                    && matchesPackHeader(row, 10, formatter, "联系方式", "手机号", "手机号码", "电话", "联系电话")
                    && matchesPackHeader(row, 11, formatter, "收货地址", "详细地址")
                    && matchesPackHeader(row, PACK_QUANTITY_COLUMN, formatter, "实际发货数量", "发货数量")) {
                return row;
            }
        }
        throw new IllegalArgumentException("未在前两行识别到订单表头，请检查 D、J、K、L、R 列");
    }

    private boolean matchesPackHeader(Row row, int column, DataFormatter formatter, String... names) {
        String value = StringCleaner.cleanForUniqueCode(formatter.formatCellValue(row.getCell(column)));
        return Arrays.asList(names).contains(value);
    }

    private boolean isPackOrderRow(Row row, DataFormatter formatter) {
        if (isRowEffectivelyEmpty(row, formatter)) {
            return false;
        }
        return !(ORDER_TOTAL_LINE.matcher(getCellStringValue(row.getCell(4), formatter)).matches()
                && getCellStringValue(row.getCell(9), formatter).isBlank()
                && getCellStringValue(row.getCell(10), formatter).isBlank()
                && getCellStringValue(row.getCell(11), formatter).isBlank());
    }

    private int readPackQuantity(Row row, DataFormatter formatter) {
        Cell cell = row.getCell(PACK_QUANTITY_COLUMN);
        try {
            BigDecimal value = cell != null && (cell.getCellType() == CellType.NUMERIC
                    || cell.getCellType() == CellType.FORMULA)
                    ? getCellDecimal(cell, formatter)
                    : new BigDecimal(getCellStringValue(cell, formatter));
            int quantity = value == null ? 0 : value.intValueExact();
            if (quantity > 0) {
                return quantity;
            }
        } catch (NumberFormatException | ArithmeticException ignored) {
            // Report the location without exposing order contents.
        }
        throw new IllegalArgumentException("第 " + (row.getRowNum() + 1) + " 行 R 列的实际发货数量必须是正整数");
    }

    private List<CellRangeAddress> relocatePackMergedRegions(Sheet sheet, List<CellRangeAddress> regions,
                                                             NavigableMap<Integer, Integer> addedRowsBySplit) {
        if (addedRowsBySplit.isEmpty()) {
            return List.of();
        }
        List<CellRangeAddress> moved = new ArrayList<>();
        for (int i = regions.size() - 1; i >= 0; i--) {
            CellRangeAddress region = regions.get(i);
            int first = region.getFirstRow();
            int last = region.getLastRow();
            if (!addedRowsBySplit.subMap(first, true, last, true).isEmpty()) {
                throw new IllegalArgumentException("第 " + (first + 1) + " 行起的合并单元格覆盖了待拆订单，请先取消合并");
            }
            Map.Entry<Integer, Integer> offset = addedRowsBySplit.lowerEntry(first);
            if (offset != null) {
                sheet.removeMergedRegion(i);
                moved.add(new CellRangeAddress(first + offset.getValue(), last + offset.getValue(),
                        region.getFirstColumn(), region.getLastColumn()));
            }
        }
        return moved;
    }

    private void freezePackFormulas(Workbook workbook, List<PackOrderRow> rows, int firstSplitRow) {
        FormulaEvaluator evaluator = workbook.getCreationHelper().createFormulaEvaluator();
        for (PackOrderRow plan : rows) {
            if (plan.source().getRowNum() < firstSplitRow && plan.quantity() == 0) {
                continue;
            }
            for (Cell cell : plan.source()) {
                if (cell.getCellType() == CellType.FORMULA) {
                    if (cell.isPartOfArrayFormulaGroup()) {
                        throw new IllegalArgumentException("第 " + (cell.getRowIndex() + 1) + " 行有数组公式，请先粘贴为值");
                    }
                    try {
                        evaluator.evaluateInCell(cell);
                    } catch (RuntimeException e) {
                        throw new IllegalArgumentException("第 " + (cell.getRowIndex() + 1) + " 行公式无法计算，请先粘贴为值");
                    }
                }
            }
        }
    }

    private Row copyPackOrderRow(Row source, Row target) {
        target.setHeight(source.getHeight());
        target.setZeroHeight(source.getZeroHeight());
        if (source.isFormatted()) {
            target.setRowStyle(source.getRowStyle());
        }
        for (Cell cell : source) {
            Cell copy = target.createCell(cell.getColumnIndex(), cell.getCellType());
            copy.setCellStyle(cell.getCellStyle());
            switch (cell.getCellType()) {
                case STRING -> copy.setCellValue(cell.getRichStringCellValue());
                case NUMERIC -> copy.setCellValue(cell.getNumericCellValue());
                case BOOLEAN -> copy.setCellValue(cell.getBooleanCellValue());
                case ERROR -> copy.setCellErrorValue(cell.getErrorCellValue());
                default -> { }
            }
        }
        return target;
    }

    private CellStyle packStatusStyle(Workbook workbook, IndexedColors color) {
        CellStyle style = workbook.createCellStyle();
        style.setAlignment(HorizontalAlignment.CENTER);
        style.setFillForegroundColor(color.getIndex());
        style.setFillPattern(FillPatternType.SOLID_FOREGROUND);
        return style;
    }

    private record PackOrderRow(Row source, int firstOutputIndex, int quantity, int parts) {
    }

    /**
     * 按故障发生时间的自然日拆分：第一个 Sheet，第 1 行为表头，第 2 行起为数据；
     * 时间固定取 **E 列**（第 5 列，索引 4），不再根据表头文字识别；按该列日期（到天）分 Sheet，表名为 yyyy.M.d（如 2026.5.10）；
     * 无法解析日期的行写入「无有效故障时间」。输出为新的 xlsx：E/F 列未套日期样式但为 Excel 序列号时仍按时间写入并设显示格式；列自动加宽，单元格水平垂直居中（表头加粗）。
     */
    public AlarmSplitExportResult splitRowsByAlarmDayIntoSheets(MultipartFile file) throws IOException {
        if (file == null || file.isEmpty()) {
            throw new IllegalArgumentException("文件不能为空");
        }

        final int alarmCol = 4; // E 列

        try (InputStream inputStream = file.getInputStream();
             Workbook srcWorkbook = WorkbookFactory.create(inputStream);
             Workbook destWorkbook = new XSSFWorkbook();
             ByteArrayOutputStream outputStream = new ByteArrayOutputStream()) {

            if (srcWorkbook.getNumberOfSheets() < 1) {
                throw new IllegalArgumentException("Excel 中至少需要包含一个工作表");
            }

            Sheet srcSheet = srcWorkbook.getSheetAt(0);
            DataFormatter dataFormatter = new DataFormatter();
            FormulaEvaluator srcEvaluator = srcWorkbook.getCreationHelper().createFormulaEvaluator();

            Row headerRow = srcSheet.getRow(0);
            if (headerRow == null) {
                throw new IllegalArgumentException("第一行表头不能为空");
            }

            int lastColExclusive = computeLastColumnExclusive(srcSheet);
            SplitDayExportStyles splitStyles = createSplitDayExportStyles(destWorkbook);

            Map<LocalDate, List<Integer>> rowsByDay = new TreeMap<>();
            List<Integer> invalidDayRows = new ArrayList<>();

            for (int rowIndex = 1; rowIndex <= srcSheet.getLastRowNum(); rowIndex++) {
                Row row = srcSheet.getRow(rowIndex);
                if (row == null || isRowEffectivelyEmpty(row, dataFormatter)) {
                    continue;
                }
                Cell alarmCell = row.getCell(alarmCol);
                LocalDate day = parseAlarmOccurrenceLocalDate(alarmCell, dataFormatter);
                if (day == null) {
                    invalidDayRows.add(rowIndex);
                } else {
                    rowsByDay.computeIfAbsent(day, k -> new ArrayList<>()).add(rowIndex);
                }
            }

            if (rowsByDay.isEmpty() && invalidDayRows.isEmpty()) {
                throw new IllegalArgumentException("未找到可处理的数据行（请确认第 2 行起有数据，且 E 列时间为可解析的日期）");
            }

            for (Map.Entry<LocalDate, List<Integer>> e : rowsByDay.entrySet()) {
                String sheetName = formatAlarmDaySheetName(e.getKey());
                Sheet destSheet = destWorkbook.createSheet(safeUniqueSheetName(destWorkbook, sheetName));
                copyRowValueOnly(srcSheet, headerRow, destSheet, 0, dataFormatter, srcEvaluator, splitStyles, true);
                int outRow = 1;
                for (Integer srcRowIdx : e.getValue()) {
                    Row srcRow = srcSheet.getRow(srcRowIdx);
                    if (srcRow != null) {
                        copyRowValueOnly(srcSheet, srcRow, destSheet, outRow++, dataFormatter, srcEvaluator, splitStyles, false);
                    }
                }
                applySplitDaySheetLayout(destSheet, lastColExclusive);
                log.info("分表 {} 写入 {} 行数据", sheetName, e.getValue().size());
            }

            if (!invalidDayRows.isEmpty()) {
                String invalidSheetName = safeUniqueSheetName(destWorkbook, "无有效故障时间");
                Sheet destInvalid = destWorkbook.createSheet(invalidSheetName);
                copyRowValueOnly(srcSheet, headerRow, destInvalid, 0, dataFormatter, srcEvaluator, splitStyles, true);
                int outRow = 1;
                for (Integer srcRowIdx : invalidDayRows) {
                    Row srcRow = srcSheet.getRow(srcRowIdx);
                    if (srcRow != null) {
                        copyRowValueOnly(srcSheet, srcRow, destInvalid, outRow++, dataFormatter, srcEvaluator, splitStyles, false);
                    }
                }
                applySplitDaySheetLayout(destInvalid, lastColExclusive);
                log.info("分表「无有效故障时间」写入 {} 行", invalidDayRows.size());
            }

            int sheetCount = rowsByDay.size() + (invalidDayRows.isEmpty() ? 0 : 1);
            int dataRowCount = invalidDayRows.size();
            for (List<Integer> idxs : rowsByDay.values()) {
                dataRowCount += idxs.size();
            }

            destWorkbook.write(outputStream);
            return new AlarmSplitExportResult(outputStream.toByteArray(), sheetCount, dataRowCount);
        }
    }

    private BigDecimal getCellDecimal(Cell cell, DataFormatter formatter) {
        if (cell == null) {
            return null;
        }

        if (cell.getCellType() == CellType.NUMERIC) {
            return BigDecimal.valueOf(cell.getNumericCellValue());
        }
        if (cell.getCellType() == CellType.FORMULA) {
            try {
                FormulaEvaluator evaluator = cell.getSheet().getWorkbook().getCreationHelper().createFormulaEvaluator();
                CellValue cellValue = evaluator.evaluate(cell);
                if (cellValue == null) {
                    return getCachedFormulaDecimal(cell, formatter);
                }
                if (cellValue.getCellType() == CellType.NUMERIC) {
                    return BigDecimal.valueOf(cellValue.getNumberValue());
                }
                if (cellValue.getCellType() == CellType.STRING) {
                    return parseDecimal(cellValue.getStringValue());
                }
                return getCachedFormulaDecimal(cell, formatter);
            } catch (Exception e) {
                log.debug("公式数值解析失败，回退文本解析: {}", e.getMessage());
                BigDecimal cached = getCachedFormulaDecimal(cell, formatter);
                if (cached != null) {
                    return cached;
                }
            }
        }

        String text = formatter.formatCellValue(cell).trim();
        if (text.isEmpty()) {
            return null;
        }
        return parseDecimal(text);
    }

    private BigDecimal getCachedFormulaDecimal(Cell cell, DataFormatter formatter) {
        CellType cachedType = cell.getCachedFormulaResultType();
        if (cachedType == CellType.NUMERIC) {
            return BigDecimal.valueOf(cell.getNumericCellValue());
        }
        if (cachedType == CellType.STRING) {
            return parseDecimal(cell.getStringCellValue());
        }
        String displayText = formatter.formatCellValue(cell).trim();
        return displayText.isEmpty() ? null : parseDecimal(displayText);
    }

    private BigDecimal parseDecimal(String text) {
        if (text == null) {
            return null;
        }
        String cleaned = text.trim().replace("，", ".").replace(",", "");
        if (cleaned.isEmpty()) {
            return null;
        }
        try {
            return new BigDecimal(cleaned);
        } catch (NumberFormatException e) {
            return null;
        }
    }

    /**
     * 内部类：处理后的文件
     */
    private static class ProcessedFile {
        String fileName;
        byte[] content;
        
        ProcessedFile(String fileName, byte[] content) {
            this.fileName = fileName;
            this.content = content;
        }
    }

    /**
     * 创建ZIP文件
     */
    private byte[] createZipFile(List<ProcessedFile> processedFiles) throws IOException {
        try (ByteArrayOutputStream baos = new ByteArrayOutputStream();
             ZipOutputStream zos = new ZipOutputStream(baos)) {
            
            for (ProcessedFile file : processedFiles) {
                // 生成文件名（如果原文件名没有.xlsx后缀，添加它）
                String fileName = file.fileName;
                if (fileName == null || fileName.isEmpty()) {
                    fileName = "processed_" + System.currentTimeMillis() + ".xlsx";
                } else if (!fileName.toLowerCase().endsWith(".xlsx") && !fileName.toLowerCase().endsWith(".xls")) {
                    fileName = fileName + ".xlsx";
                }
                
                ZipEntry entry = new ZipEntry(fileName);
                zos.putNextEntry(entry);
                zos.write(file.content);
                zos.closeEntry();
            }
            
            zos.finish();
            return baos.toByteArray();
        }
    }

    /**
     * 读取PDD源文件数据
     * 第三行是表头，数据从第四行开始
     */
    private List<PDDSourceRow> readPDDSource(MultipartFile file) throws IOException {
        if (file == null || file.isEmpty()) {
            return new ArrayList<>();
        }
        
        List<PDDSourceRow> data = new ArrayList<>();
        try (InputStream inputStream = file.getInputStream()) {
            EasyExcel.read(inputStream, PDDSourceRow.class, new com.alibaba.excel.read.listener.ReadListener<PDDSourceRow>() {
                @Override
                public void invoke(PDDSourceRow row, com.alibaba.excel.context.AnalysisContext context) {
                    // 跳过第一行和第二行，第三行是表头（索引2），数据从第四行开始
                    // EasyExcel会自动跳过表头行，所以实际数据从第四行开始
                    if (row != null && isValidPDDSourceRow(row)) {
                        data.add(row);
                    }
                }
                
                @Override
                public void doAfterAllAnalysed(com.alibaba.excel.context.AnalysisContext context) {
                    // 读取完成
                }
            })
            .sheet(0) // 第一个Sheet
            .headRowNumber(2) // 第三行是表头（索引从0开始，所以是2）
            .doRead();
        }
        return data;
    }

    /**
     * 判断PDD源文件行是否有效
     */
    private boolean isValidPDDSourceRow(PDDSourceRow row) {
        // 至少有一个非空字段
        return (row.getContactPerson() != null && !row.getContactPerson().trim().isEmpty()) ||
               (row.getPhone() != null && !row.getPhone().trim().isEmpty()) ||
               (row.getAddress() != null && !row.getAddress().trim().isEmpty()) ||
               (row.getProductInfo() != null && !row.getProductInfo().trim().isEmpty());
    }

    /**
     * 转换为PDD模板格式
     */
    private List<PDDTemplateDTO> convertToPDDTemplate(List<PDDSourceRow> sourceData) {
        List<PDDTemplateDTO> targetData = new ArrayList<>();
        
        for (PDDSourceRow source : sourceData) {
            PDDTemplateDTO target = new PDDTemplateDTO();
            
            // J列 -> A列：联系人 -> 收件人
            target.setRecipient(source.getContactPerson() != null ? source.getContactPerson().trim() : "");
            
            // K列 -> B列：电话 -> 手机号
            target.setPhone(source.getPhone() != null ? source.getPhone().trim() : "");
            
            // L列 -> C列：收货地址 -> 收货地址
            target.setAddress(source.getAddress() != null ? source.getAddress().trim() : "");
            
            // D列 -> D列：商品信息 -> 商品信息
            target.setProductInfo(source.getProductInfo() != null ? source.getProductInfo().trim() : "");
            
            // R列 -> E列：商品数量 -> 商品数量
            target.setQuantity(source.getQuantity() != null ? source.getQuantity().toString().trim() : "");
            
            targetData.add(target);
        }
        
        return targetData;
    }

    /**
     * 生成PDD模板Excel文件
     * 设置列宽自适应，行高自适应
     */
    private byte[] generatePDDExcel(List<PDDTemplateDTO> data) throws IOException {
        try (ByteArrayOutputStream outputStream = new ByteArrayOutputStream()) {
            ExcelWriter excelWriter = EasyExcel.write(outputStream, PDDTemplateDTO.class)
                    .registerWriteHandler(new com.alibaba.excel.write.style.column.LongestMatchColumnWidthStyleStrategy()) // 列宽自适应
                    .build();
            WriteSheet writeSheet = EasyExcel.writerSheet(0, "Sheet1").build();
            excelWriter.write(data, writeSheet);
            excelWriter.finish();
            return outputStream.toByteArray();
        }
    }

    private void writeTrackingRows(Sheet sheet, Map<Integer, String> rowTrackingMap) {
        for (Map.Entry<Integer, String> entry : rowTrackingMap.entrySet()) {
            int rowIndex = entry.getKey();
            Row row = sheet.getRow(rowIndex);
            if (row == null) {
                row = sheet.createRow(rowIndex);
            }
            setCellValue(row, 18, entry.getValue());
        }
    }

    private void setCellValue(Row row, int cellIndex, String value) {
        Cell cell = row.getCell(cellIndex);
        if (cell == null) {
            cell = row.createCell(cellIndex);
        }
        cell.setCellValue(value != null ? value : "");
    }

    private String getCellStringValue(Cell cell, DataFormatter dataFormatter) {
        if (cell == null) {
            return "";
        }
        if (cell.getCellType() == CellType.FORMULA) {
            try {
                FormulaEvaluator evaluator = cell.getSheet().getWorkbook().getCreationHelper().createFormulaEvaluator();
                return dataFormatter.formatCellValue(cell, evaluator).trim();
            } catch (Exception e) {
                log.debug("公式文本解析失败，回退默认读取: {}", e.getMessage());
            }
        }
        return dataFormatter.formatCellValue(cell).trim();
    }

    private LocalDateTime parseDateTimeFromCell(Cell cell, DataFormatter dataFormatter) {
        if (cell == null) {
            return null;
        }

        if (cell.getCellType() == CellType.NUMERIC && DateUtil.isCellDateFormatted(cell)) {
            return cell.getLocalDateTimeCellValue();
        }

        String text = dataFormatter.formatCellValue(cell).trim().replaceAll("\\s+", " ");
        if (text.isEmpty()) {
            return null;
        }

        List<DateTimeFormatter> formatters = Arrays.asList(
                DateTimeFormatter.ofPattern("yyyy/M/d HH:mm:ss"),
                DateTimeFormatter.ofPattern("yyyy/M/d HH:mm"),
                DateTimeFormatter.ofPattern("yyyy/MM/dd HH:mm:ss"),
                DateTimeFormatter.ofPattern("yyyy/MM/dd HH:mm"),
                DateTimeFormatter.ofPattern("yyyy/M/d H:m:s"),
                DateTimeFormatter.ofPattern("yyyy-M-d H:m:s"),
                DateTimeFormatter.ofPattern("yyyy-MM-dd HH:mm:ss"),
                DateTimeFormatter.ofPattern("yyyy-MM-dd HH:mm")
        );

        for (DateTimeFormatter formatter : formatters) {
            try {
                return LocalDateTime.parse(text, formatter);
            } catch (DateTimeParseException ignored) {
                // 尝试下一个格式
            }
        }

        log.warn("无法解析时间: {}", text);
        return null;
    }

    private String formatAlarmDaySheetName(LocalDate day) {
        return day.getYear() + "." + day.getMonthValue() + "." + day.getDayOfMonth();
    }

    /**
     * Excel Sheet 名不能包含 : \ / ? * [ ]，且不超过 31 字符；重名时追加 (2)、(3)…
     */
    private String safeUniqueSheetName(Workbook wb, String desired) {
        String base = sanitizeSheetName(desired);
        String candidate = base;
        int suffix = 2;
        while (wb.getSheet(candidate) != null) {
            String extra = "(" + suffix + ")";
            int max = 31 - extra.length();
            String truncated = base.length() > max ? base.substring(0, Math.max(1, max)) : base;
            candidate = truncated + extra;
            suffix++;
            if (suffix > 1000) {
                candidate = "S" + System.currentTimeMillis();
                break;
            }
        }
        return candidate;
    }

    private static String sanitizeSheetName(String name) {
        if (name == null || name.isEmpty()) {
            return "Sheet1";
        }
        String cleaned = name.replace(':', ' ')
                .replace('\\', ' ')
                .replace('/', ' ')
                .replace('?', ' ')
                .replace('*', ' ')
                .replace('[', ' ')
                .replace(']', ' ')
                .trim();
        if (cleaned.isEmpty()) {
            cleaned = "Sheet1";
        }
        return cleaned.length() > 31 ? cleaned.substring(0, 31) : cleaned;
    }

    private LocalDate parseAlarmOccurrenceLocalDate(Cell cell, DataFormatter dataFormatter) {
        if (cell == null) {
            return null;
        }
        if (cell.getCellType() == CellType.NUMERIC) {
            if (DateUtil.isCellDateFormatted(cell)) {
                return cell.getLocalDateTimeCellValue().toLocalDate();
            }
            double v = cell.getNumericCellValue();
            // 未套「日期」单元格样式但实际为序列号（如 46023.72）
            if (DateUtil.isValidExcelDate(v) && v >= 38000) {
                Date d = DateUtil.getJavaDate(v);
                return LocalDateTime.ofInstant(d.toInstant(), ZoneId.systemDefault()).toLocalDate();
            }
        }
        LocalDateTime ldt = parseDateTimeFromCell(cell, dataFormatter);
        if (ldt != null) {
            return ldt.toLocalDate();
        }
        String text = getCellStringValue(cell, dataFormatter).trim().replaceAll("\\s+", " ");
        if (text.isEmpty()) {
            return null;
        }
        List<DateTimeFormatter> dateOnlyFormatters = Arrays.asList(
                DateTimeFormatter.ofPattern("yyyy-MM-dd"),
                DateTimeFormatter.ofPattern("yyyy-M-d"),
                DateTimeFormatter.ofPattern("yyyy/MM/dd"),
                DateTimeFormatter.ofPattern("yyyy/M/d"),
                DateTimeFormatter.ofPattern("yyyy年M月d日"),
                DateTimeFormatter.ofPattern("yyyy年MM月dd日")
        );
        for (DateTimeFormatter formatter : dateOnlyFormatters) {
            try {
                return LocalDate.parse(text, formatter);
            } catch (DateTimeParseException ignored) {
                // try next
            }
        }
        return null;
    }

    private boolean isRowEffectivelyEmpty(Row row, DataFormatter dataFormatter) {
        if (row == null) {
            return true;
        }
        short last = row.getLastCellNum();
        if (last < 0) {
            return true;
        }
        for (int c = 0; c < last; c++) {
            String v = getCellStringValue(row.getCell(c), dataFormatter).trim();
            if (!v.isEmpty()) {
                return false;
            }
        }
        return true;
    }

    private record SplitDayExportStyles(CellStyle header, CellStyle textCenter, CellStyle numberCenter,
                                        CellStyle dateTimeCenter) {
    }

    private SplitDayExportStyles createSplitDayExportStyles(Workbook wb) {
        CreationHelper ch = wb.getCreationHelper();
        DataFormat ddf = wb.createDataFormat();

        Font headerFont = wb.createFont();
        headerFont.setBold(true);

        CellStyle header = wb.createCellStyle();
        header.setAlignment(HorizontalAlignment.CENTER);
        header.setVerticalAlignment(VerticalAlignment.CENTER);
        header.setWrapText(true);
        header.setFont(headerFont);

        Font bodyFont = wb.createFont();
        bodyFont.setBold(false);

        CellStyle textCenter = wb.createCellStyle();
        textCenter.setAlignment(HorizontalAlignment.CENTER);
        textCenter.setVerticalAlignment(VerticalAlignment.CENTER);
        textCenter.setWrapText(true);
        textCenter.setFont(bodyFont);

        CellStyle numberCenter = wb.createCellStyle();
        numberCenter.cloneStyleFrom(textCenter);

        CellStyle dateTimeCenter = wb.createCellStyle();
        dateTimeCenter.cloneStyleFrom(textCenter);
        dateTimeCenter.setDataFormat(ddf.getFormat("yyyy/m/d hh:mm:ss"));

        return new SplitDayExportStyles(header, textCenter, numberCenter, dateTimeCenter);
    }

    private int computeLastColumnExclusive(Sheet sheet) {
        short m = 0;
        for (int r = 0; r <= sheet.getLastRowNum(); r++) {
            Row row = sheet.getRow(r);
            if (row != null) {
                short last = row.getLastCellNum();
                if (last > m) {
                    m = last;
                }
            }
        }
        return Math.max(m, 6);
    }

    private void applySplitDaySheetLayout(Sheet sheet, int lastColumnExclusive) {
        for (int c = 0; c < lastColumnExclusive; c++) {
            try {
                sheet.autoSizeColumn(c);
                int w = sheet.getColumnWidth(c);
                int padded = (int) Math.min((long) w + 1024, 255 * 256);
                sheet.setColumnWidth(c, padded);
            } catch (Exception ex) {
                sheet.setColumnWidth(c, 18 * 256);
            }
        }
    }

    private void copyRowValueOnly(Sheet srcSheet, Row srcRow, Sheet destSheet, int destRowIndex,
                                  DataFormatter dataFormatter, FormulaEvaluator srcEvaluator,
                                  SplitDayExportStyles styles, boolean headerRow) {
        if (srcRow == null) {
            return;
        }
        Row destRow = destSheet.createRow(destRowIndex);
        destRow.setHeight(srcRow.getHeight());
        int lastCell = Math.max((int) srcRow.getLastCellNum(), 0);
        for (int c = 0; c < lastCell; c++) {
            Cell srcCell = srcRow.getCell(c);
            if (srcCell == null) {
                continue;
            }
            Cell destCell = destRow.createCell(c);
            copyCellValueOnly(srcCell, destCell, dataFormatter, srcEvaluator, styles, c, headerRow);
        }
    }

    private void copyCellValueOnly(Cell srcCell, Cell destCell, DataFormatter dataFormatter,
                                   FormulaEvaluator srcEvaluator, SplitDayExportStyles styles,
                                   int colIndex, boolean headerRow) {
        if (headerRow) {
            copyCellValuePlain(srcCell, destCell, dataFormatter, srcEvaluator);
            destCell.setCellStyle(styles.header());
            return;
        }

        switch (srcCell.getCellType()) {
            case STRING -> {
                destCell.setCellValue(srcCell.getStringCellValue());
                destCell.setCellStyle(styles.textCenter());
            }
            case NUMERIC -> {
                double v = srcCell.getNumericCellValue();
                boolean timeCol = colIndex == 4 || colIndex == 5;
                if (DateUtil.isCellDateFormatted(srcCell)) {
                    destCell.setCellValue(srcCell.getLocalDateTimeCellValue());
                    destCell.setCellStyle(styles.dateTimeCenter());
                } else if (timeCol && DateUtil.isValidExcelDate(v) && v >= 38000) {
                    destCell.setCellValue(DateUtil.getJavaDate(v));
                    destCell.setCellStyle(styles.dateTimeCenter());
                } else {
                    destCell.setCellValue(v);
                    destCell.setCellStyle(styles.numberCenter());
                }
            }
            case BOOLEAN -> {
                destCell.setCellValue(srcCell.getBooleanCellValue());
                destCell.setCellStyle(styles.textCenter());
            }
            case FORMULA -> {
                try {
                    destCell.setCellValue(dataFormatter.formatCellValue(srcCell, srcEvaluator));
                } catch (Exception e) {
                    log.debug("公式按值复制失败，回退默认读取: {}", e.getMessage());
                    destCell.setCellValue(dataFormatter.formatCellValue(srcCell));
                }
                destCell.setCellStyle(styles.textCenter());
            }
            case BLANK -> {
                destCell.setCellValue("");
                destCell.setCellStyle(styles.textCenter());
            }
            default -> {
                destCell.setCellValue(dataFormatter.formatCellValue(srcCell));
                destCell.setCellStyle(styles.textCenter());
            }
        }
    }

    private void copyCellValuePlain(Cell srcCell, Cell destCell, DataFormatter dataFormatter,
                                    FormulaEvaluator srcEvaluator) {
        switch (srcCell.getCellType()) {
            case STRING -> destCell.setCellValue(srcCell.getStringCellValue());
            case NUMERIC -> {
                if (DateUtil.isCellDateFormatted(srcCell)) {
                    destCell.setCellValue(srcCell.getLocalDateTimeCellValue());
                } else {
                    destCell.setCellValue(srcCell.getNumericCellValue());
                }
            }
            case BOOLEAN -> destCell.setCellValue(srcCell.getBooleanCellValue());
            case FORMULA -> {
                try {
                    destCell.setCellValue(dataFormatter.formatCellValue(srcCell, srcEvaluator));
                } catch (Exception e) {
                    log.debug("公式按值复制失败，回退默认读取: {}", e.getMessage());
                    destCell.setCellValue(dataFormatter.formatCellValue(srcCell));
                }
            }
            case BLANK -> destCell.setCellValue("");
            default -> destCell.setCellValue(dataFormatter.formatCellValue(srcCell));
        }
    }

}
