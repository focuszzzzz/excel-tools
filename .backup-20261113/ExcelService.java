package com.dapeng.exceltools.service;

import com.alibaba.excel.EasyExcel;
import com.alibaba.excel.ExcelWriter;
import com.alibaba.excel.write.metadata.WriteSheet;
import com.dapeng.exceltools.dto.AlarmSplitExportResult;
import com.dapeng.exceltools.dto.MainTableRow;
import com.dapeng.exceltools.dto.MergeTableRow;
import com.dapeng.exceltools.dto.MergeTableRowV2;
import com.dapeng.exceltools.dto.MergeTableRowV2Export;
import com.dapeng.exceltools.dto.PDDSourceRow;
import com.dapeng.exceltools.dto.PDDTemplateDTO;
import com.dapeng.exceltools.dto.SourceDTO;
import com.dapeng.exceltools.dto.SourceDTOV2;
import com.dapeng.exceltools.dto.TargetDTO;
import com.dapeng.exceltools.dto.TargetDTOV2;
import com.dapeng.exceltools.dto.TrackingTableRow;
import com.dapeng.exceltools.util.AddressCleaner;
import com.dapeng.exceltools.util.PhoneMatcher;
import com.dapeng.exceltools.util.StringCleaner;
import lombok.extern.slf4j.Slf4j;
import org.springframework.stereotype.Service;
import org.springframework.web.multipart.MultipartFile;

import java.io.ByteArrayOutputStream;
import java.io.BufferedInputStream;
import java.io.IOException;
import java.io.InputStream;
import java.math.BigDecimal;
import java.math.RoundingMode;
import java.time.Duration;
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
    private static final Map<String, String> CITY_TO_PROVINCE_MAP = createCityToProvinceMap();
    private static final Pattern REGION_LEVEL = Pattern.compile(".+?(?:特别行政区|自治区|自治州|地区|省|市|区|县|旗|盟)");

    /**
     * 功能一：多文件合并与同类项汇总
     * 列结构：A:联系人, B:联系电话, C:收货地址, D:发货数量
     * 
     * 处理流程：
     * 1. 数据标准化：将A、B、C三列拼接后清洗，只保留汉字、字母和数字，生成E列唯一识别码
     * 2. 多表数据汇聚：汇总所有文件数据
     * 3. 去重与累加：以E列为基准合并，相同E列的行合并，D列累加
     * 4. 结果导出：输出A、B、C、D、E五列
     * 
     * @param files 多个Excel文件（Sheet1）
     * @return 处理后的Excel文件字节数组
     */
    public byte[] mergeAndAggregate(MultipartFile[] files) throws IOException {
        if (files == null || files.length == 0) {
            throw new IllegalArgumentException("至少需要上传一个Excel文件");
        }
        
        // 第一步：数据标准化和多表数据汇聚
        List<MergeTableRow> allData = new ArrayList<>();
        
        for (int i = 0; i < files.length; i++) {
            MultipartFile file = files[i];
            List<MergeTableRow> fileData = readMergeTable(file);
            log.info("文件{}读取{}行", i + 1, fileData.size());
            
            // 对每行数据进行标准化，生成E列唯一识别码
            for (MergeTableRow row : fileData) {
                // 将A、B、C三列拼接
                String combined = (row.getContactPerson() != null ? row.getContactPerson() : "") +
                                 (row.getPhone() != null ? row.getPhone() : "") +
                                 (row.getAddress() != null ? row.getAddress() : "");
                
                // 清洗：只保留汉字、字母和数字
                String uniqueCode = StringCleaner.cleanForUniqueCode(combined);
                row.setUniqueCode(uniqueCode);
            }
            
            allData.addAll(fileData);
        }
        
        log.info("所有文件汇总共{}行", allData.size());
        
        // 第三步：去重与累加
        List<MergeTableRow> mergedData = deduplicateAndAggregate(allData);
        log.info("合并后共{}行", mergedData.size());
        
        // 第四步：结果导出
        return generateMergeExcel(mergedData);
    }

    /**
     * 功能二：快递单号模糊回填
     * 
     * 源文件：A:联系人, B:电话, C:收货地址(短), D:快递单号
     * 待回填文件：A:联系人, B:电话, C:收货地址(全), D:快递单号列(待回填)
     * 
     * @param sourceFile 源文件（1个）
     * @param targetFiles 待回填文件（多个）
     * @return ZIP文件字节数组，包含所有处理后的待回填文件
     */
    public byte[] fillTrackingNumbers(MultipartFile sourceFile, MultipartFile[] targetFiles) throws IOException {
        if (sourceFile == null || sourceFile.isEmpty()) {
            throw new IllegalArgumentException("源文件不能为空");
        }
        if (targetFiles == null || targetFiles.length == 0) {
            throw new IllegalArgumentException("至少需要上传一个待回填文件");
        }
        
        // 第一步：数据标准化和内存加载
        List<SourceDTO> sourceData = readAndCleanSource(sourceFile);
        log.info("源文件读取{}行", sourceData.size());
        
        // 第二步：循环匹配每个待回填文件
        List<ProcessedFile> processedFiles = new ArrayList<>();
        
        for (int i = 0; i < targetFiles.length; i++) {
            MultipartFile targetFile = targetFiles[i];
            List<TargetDTO> targetData = readAndCleanTarget(targetFile);
            log.info("待回填文件{}读取{}行", i + 1, targetData.size());
            
            // 循环匹配
            int matchedCount = matchAndFill(sourceData, targetData);
            log.info("待回填文件{}匹配成功{}行", i + 1, matchedCount);
            
            // 生成处理后的Excel文件
            byte[] excelBytes = generateTargetExcel(targetData);
            processedFiles.add(new ProcessedFile(targetFile.getOriginalFilename(), excelBytes));
        }
        
        // 第三步：打包成ZIP
        return createZipFile(processedFiles);
    }

    /**
     * 功能五：快递单号模糊回填（升级版）
     * 
     * 源文件：F:收件人, G:电话号码, I:地址(短), T:快递单号
     * 第一行是表头，第二行开始是数据
     * 
     * 待回填文件：J:联系人, K:电话号, L:详细地址(长), S:待回填快递单号列
     * 第一行忽略，第二行是表头，第三行开始是数据
     * 
     * @param sourceFile 源文件（1个）
     * @param targetFiles 待回填文件（多个）
     * @return ZIP文件字节数组，包含所有处理后的待回填文件
     */
    public byte[] fillTrackingNumbersV2(MultipartFile sourceFile, MultipartFile[] targetFiles) throws IOException {
        if (sourceFile == null || sourceFile.isEmpty()) {
            throw new IllegalArgumentException("源文件不能为空");
        }
        if (targetFiles == null || targetFiles.length == 0) {
            throw new IllegalArgumentException("至少需要上传一个待回填文件");
        }
        
        // 第一步：数据标准化和内存加载（源文件：第一行表头，第二行开始数据）
        List<SourceDTOV2> sourceData = readAndCleanSourceV2(sourceFile);
        log.info("源文件读取{}行", sourceData.size());
        
        // 第二步：循环匹配每个待回填文件（待回填文件：第二行表头，第三行开始数据）
        List<ProcessedFile> processedFiles = new ArrayList<>();
        
        for (int i = 0; i < targetFiles.length; i++) {
            MultipartFile targetFile = targetFiles[i];
            List<TargetRowWithIndex> targetDataWithIndex = readAndCleanTargetV2(targetFile);
            log.info("待回填文件{}读取{}行", i + 1, targetDataWithIndex.size());
            
            // 循环匹配，返回行索引和快递单号的映射
            Map<Integer, String> rowTrackingMap = matchAndFillV2(sourceData, targetDataWithIndex);
            log.info("待回填文件{}匹配成功{}行", i + 1, rowTrackingMap.size());
            
            // 生成处理后的Excel文件（保留原始结构，只更新S列）
            byte[] excelBytes = generateTargetExcelV2(targetFile, rowTrackingMap);
            processedFiles.add(new ProcessedFile(targetFile.getOriginalFilename(), excelBytes));
        }
        
        // 第三步：打包成ZIP
        return createZipFile(processedFiles);
    }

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
     * 功能四：多文件合并与同类项汇总（升级版）
     * 列结构：J列(联系人), K列(电话), L列(收货地址), D列(商品信息), R列(商品数量)
     * 第三行是表头，数据从第四行开始（第一行和第二行忽略）
     * 
     * 处理流程：
     * 1. 数据标准化：将J、K、L三列拼接后清洗，只保留汉字、字母和数字，生成唯一识别码
     * 2. 多表数据汇聚：汇总所有文件数据
     * 3. 去重与累加：以唯一识别码为基准合并，相同识别码的行合并，R列累加
     * 4. 结果导出：输出联系人、电话、收货地址、商品信息、商品数量、唯一识别码（带表头）
     * 
     * @param files 多个Excel文件（Sheet1，第三行是表头，数据从第四行开始）
     * @return 处理后的Excel文件字节数组（带表头）
     */
    public byte[] mergeAndAggregateV2(MultipartFile[] files) throws IOException {
        if (files == null || files.length == 0) {
            throw new IllegalArgumentException("至少需要上传一个Excel文件");
        }
        
        // 第一步：数据标准化和多表数据汇聚
        List<MergeTableRowV2> allData = new ArrayList<>();
        
        for (int i = 0; i < files.length; i++) {
            MultipartFile file = files[i];
            List<MergeTableRowV2> fileData = readMergeTableV2(file);
            log.info("文件{}读取{}行", i + 1, fileData.size());
            
            allData.addAll(fileData);
        }
        
        log.info("所有文件汇总共{}行", allData.size());
        
        // 第二步：去重与累加
        List<MergeTableRowV2Export> mergedData = deduplicateAndAggregateV2(allData);
        log.info("合并后共{}行", mergedData.size());
        
        // 第三步：结果导出（带表头）
        return generateMergeExcelV2(mergedData);
    }

    /**
     * 单文件同类项合并：第一行是表头，从第二行读取，合并规则与升级版一致。
     */
    public byte[] mergeSingleTable(MultipartFile file) throws IOException {
        if (file == null || file.isEmpty()) {
            throw new IllegalArgumentException("请上传一个非空Excel文件");
        }

        try (InputStream input = new BufferedInputStream(file.getInputStream())) {
            FileMagic format = FileMagic.valueOf(input);
            if (format != FileMagic.OLE2 && format != FileMagic.OOXML) {
                throw new IllegalArgumentException("请上传有效的 .xlsx 或 .xls 文件");
            }
        }

        List<MergeTableRowV2> data = readMergeTableV2(file, 1);
        List<MergeTableRowV2Export> mergedData = deduplicateAndAggregateV2(data);
        log.info("单文件合并完成，读取{}行，合并后{}行", data.size(), mergedData.size());
        return generateMergeExcelV2(mergedData);
    }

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
     * 功能六：Sheet1 和 Sheet2 按学号匹配后输出平均分到 Sheet3
     *
     * 输入要求：
     * 1. 一个 Excel 文件，包含 Sheet1、Sheet2、Sheet3
     * 2. 三个 Sheet 都有表头，数据从第二行开始
     * 3. Sheet1 / Sheet2 的 A、B、C 列分别为：学号、姓名、成绩
     *
     * 处理规则：
     * 1. 先对 Sheet1 / Sheet2 的 A 列做去符号清洗
     * 2. 如果两个 Sheet 的清洗后学号一致，则取对应 C 列成绩相加后求平均值
     * 3. 将匹配结果写入 Sheet3：A 列学号、B 列姓名保持原样，C 列写平均成绩
     */
    public byte[] averageScoresToSheet3(MultipartFile file) throws IOException {
        if (file == null || file.isEmpty()) {
            throw new IllegalArgumentException("文件不能为空");
        }

        try (InputStream inputStream = file.getInputStream();
             Workbook workbook = WorkbookFactory.create(inputStream);
             ByteArrayOutputStream outputStream = new ByteArrayOutputStream()) {

            if (workbook.getNumberOfSheets() < 3) {
                throw new IllegalArgumentException("Excel 中至少需要包含 Sheet1、Sheet2、Sheet3 三个工作表");
            }

            Sheet sheet1 = workbook.getSheetAt(0);
            Sheet sheet2 = workbook.getSheetAt(1);
            Sheet sheet3 = workbook.getSheetAt(2);

            List<ScoreAverageRow> matchedRows = buildAverageScoreRows(sheet1, sheet2);
            writeAverageResultToSheet3(sheet3, matchedRows);

            workbook.write(outputStream);
            return outputStream.toByteArray();
        }
    }

    /**
     * 功能七：老杜专用计算任务耗时
     *
     * 规则：
     * 1. 读取第一个 Sheet，从第二行开始读取数据
     * 2. P列（索引15）作为任务下达时间，R列（索引17）作为任务完成时间
     * 3. 两列都有值且能解析时，在Y列（索引24）写入耗时
     * 4. 如果Y列表头为空，则自动写入“任务耗时”
     * 5. 耗时格式固定为：X天 HH:mm:ss（不足1天时为0天）
     */
    public byte[] calculateTaskDuration(MultipartFile file) throws IOException {
        if (file == null || file.isEmpty()) {
            throw new IllegalArgumentException("文件不能为空");
        }

        try (InputStream inputStream = file.getInputStream();
             Workbook workbook = WorkbookFactory.create(inputStream);
             ByteArrayOutputStream outputStream = new ByteArrayOutputStream()) {

            if (workbook.getNumberOfSheets() < 1) {
                throw new IllegalArgumentException("Excel 中至少需要包含一个工作表");
            }

            Sheet sheet = workbook.getSheetAt(0);
            DataFormatter dataFormatter = new DataFormatter();

            // 若 Y 列表头为空，自动写入表头“任务耗时”
            Row headerRow = sheet.getRow(0);
            if (headerRow == null) {
                headerRow = sheet.createRow(0);
            }
            Cell headerCell = headerRow.getCell(24);
            if (headerCell == null || dataFormatter.formatCellValue(headerCell).trim().isEmpty()) {
                setCellValue(headerRow, 24, "任务耗时");
            }

            int updatedCount = 0;
            for (int rowIndex = 1; rowIndex <= sheet.getLastRowNum(); rowIndex++) {
                Row row = sheet.getRow(rowIndex);
                if (row == null) {
                    continue;
                }

                LocalDateTime createdTime = parseDateTimeFromCell(row.getCell(15), dataFormatter);
                LocalDateTime finishedTime = parseDateTimeFromCell(row.getCell(17), dataFormatter);
                if (createdTime == null || finishedTime == null) {
                    continue;
                }

                Duration duration = Duration.between(createdTime, finishedTime);
                String durationText;
                if (duration.isNegative()) {
                    durationText = "完成时间早于下达时间";
                } else {
                    durationText = formatDuration(duration);
                }

                setCellValue(row, 24, durationText);
                updatedCount++;
            }

            log.info("任务耗时计算完成，共写入{}行", updatedCount);
            workbook.write(outputStream);
            return outputStream.toByteArray();
        }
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

    /**
     * 功能九：复核运费
     * 1. 读取订单文件“订单”Sheet（找不到则退回第一个Sheet）
     * 2. 读取价格文件：通达系快递 / 邮政快递 / 韵达快运
     * 3. 将结果写入AP列（表头：复核运费），并与AG列比对，不一致标红
     */
    public byte[] reviewShippingCost(MultipartFile orderFile, MultipartFile priceFile) throws IOException {
        if (orderFile == null || orderFile.isEmpty()) {
            throw new IllegalArgumentException("订单文件不能为空");
        }
        if (priceFile == null || priceFile.isEmpty()) {
            throw new IllegalArgumentException("价格文件不能为空");
        }

        try (InputStream orderInputStream = orderFile.getInputStream();
             InputStream priceInputStream = priceFile.getInputStream();
             Workbook orderWorkbook = WorkbookFactory.create(orderInputStream);
             Workbook priceWorkbook = WorkbookFactory.create(priceInputStream);
             ByteArrayOutputStream outputStream = new ByteArrayOutputStream()) {

            Sheet orderSheet = orderWorkbook.getSheet("订单");
            if (orderSheet == null) {
                orderSheet = findSheetByKeyword(orderWorkbook, "订单");
            }
            if (orderSheet == null) {
                if (orderWorkbook.getNumberOfSheets() < 1) {
                    throw new IllegalArgumentException("订单文件中未找到可处理的Sheet");
                }
                orderSheet = orderWorkbook.getSheetAt(0);
            }

            ShippingPriceIndex shippingPriceIndex = buildShippingPriceIndex(priceWorkbook);
            DataFormatter dataFormatter = new DataFormatter();
            CellStyle redCellStyle = createMismatchCellStyle(orderWorkbook);
            // 复核运费按约定模板固定列处理，避免表头文案差异导致识别误判
            ReviewShippingColumns columns = ReviewShippingColumns.defaultColumns();

            ensureReviewFreightHeader(orderSheet, columns);
            writeReviewedShippingCosts(orderSheet, shippingPriceIndex, dataFormatter, redCellStyle, columns);

            orderWorkbook.write(outputStream);
            return outputStream.toByteArray();
        }
    }

    private void ensureReviewFreightHeader(Sheet orderSheet, ReviewShippingColumns columns) {
        Row headerRow = orderSheet.getRow(0);
        if (headerRow == null) {
            headerRow = orderSheet.createRow(0);
        }
        Cell headerCell = headerRow.getCell(columns.outputCol);
        if (headerCell == null) {
            headerCell = headerRow.createCell(columns.outputCol);
        }
        headerCell.setCellValue("复核运费");
    }

    private CellStyle createMismatchCellStyle(Workbook workbook) {
        CellStyle style = workbook.createCellStyle();
        style.setFillForegroundColor(IndexedColors.RED.getIndex());
        style.setFillPattern(FillPatternType.SOLID_FOREGROUND);

        Font font = workbook.createFont();
        font.setColor(IndexedColors.WHITE.getIndex());
        style.setFont(font);
        return style;
    }

    private int writeReviewedShippingCosts(
            Sheet orderSheet,
            ShippingPriceIndex shippingPriceIndex,
            DataFormatter dataFormatter,
            CellStyle mismatchStyle,
            ReviewShippingColumns columns) {

        Map<String, List<Integer>> ydkyTrackingGroups = buildYdkyTrackingGroups(orderSheet, dataFormatter, columns);
        int filledCount = 0;
        int missingProvinceCount = 0;
        int missingExpressCount = 0;
        int missingRuleCount = 0;
        int missingWeightCount = 0;
        int otherCount = 0;
        Map<String, Integer> missingRuleProvinceCounter = new HashMap<>();

        for (int rowIndex = 1; rowIndex <= orderSheet.getLastRowNum(); rowIndex++) {
            Row row = orderSheet.getRow(rowIndex);
            if (row == null) {
                continue;
            }

            BigDecimal reviewedShipping = calculateReviewedShippingForRow(
                    orderSheet, rowIndex, row, shippingPriceIndex, dataFormatter, ydkyTrackingGroups, columns);
            if (reviewedShipping == null) {
                String reason = diagnoseReviewRowFailure(rowIndex, row, shippingPriceIndex, dataFormatter, columns);
                switch (reason) {
                    case "missingProvince":
                        missingProvinceCount++;
                        break;
                    case "missingExpress":
                        missingExpressCount++;
                        break;
                    case "missingRule":
                        missingRuleCount++;
                        String province = normalizeProvince(getCellStringValue(row.getCell(columns.provinceCol), dataFormatter));
                        missingRuleProvinceCounter.merge(province, 1, Integer::sum);
                        break;
                    case "missingWeight":
                        missingWeightCount++;
                        break;
                    default:
                        otherCount++;
                        break;
                }
                continue;
            }

            BigDecimal normalizedReviewed = reviewedShipping.setScale(2, RoundingMode.HALF_UP);
            Cell reviewCell = row.getCell(columns.outputCol);
            if (reviewCell == null) {
                reviewCell = row.createCell(columns.outputCol);
            }
            reviewCell.setCellType(CellType.NUMERIC);
            reviewCell.setCellValue(normalizedReviewed.doubleValue());
            filledCount++;

            BigDecimal agValue = getCellDecimal(row.getCell(columns.compareFeeCol), dataFormatter);
            if (agValue != null) {
                BigDecimal normalizedAg = agValue.setScale(2, RoundingMode.HALF_UP);
                if (normalizedReviewed.compareTo(normalizedAg) != 0) {
                    reviewCell.setCellStyle(mismatchStyle);
                }
            }
        }

        log.info("复核运费写入完成：总行数{}，成功写入{}，列映射 province={}, express={}, tracking={}, commonWeight={}, postWeight={}, compareFee={}, output={}",
                orderSheet.getLastRowNum(),
                filledCount,
                columns.provinceCol + 1,
                columns.expressCol + 1,
                columns.trackingCol + 1,
                columns.commonWeightCol + 1,
                columns.postWeightCol + 1,
                columns.compareFeeCol + 1,
                columns.outputCol + 1);
        log.info("复核运费未写入原因统计：省份空={}，快递空={}，无报价规则={}，重量空/<=0={}，其它={}",
                missingProvinceCount, missingExpressCount, missingRuleCount, missingWeightCount, otherCount);
        if (!missingRuleProvinceCounter.isEmpty()) {
            String topMissingProvinces = missingRuleProvinceCounter.entrySet().stream()
                    .sorted((a, b) -> Integer.compare(b.getValue(), a.getValue()))
                    .limit(10)
                    .map(e -> e.getKey() + ":" + e.getValue())
                    .collect(java.util.stream.Collectors.joining(", "));
            log.info("复核运费未匹配省份Top10：{}", topMissingProvinces);
        }
        return filledCount;
    }

    private String diagnoseReviewRowFailure(
            int rowIndex,
            Row row,
            ShippingPriceIndex shippingPriceIndex,
            DataFormatter dataFormatter,
            ReviewShippingColumns columns) {
        String province = normalizeProvince(getCellStringValue(row.getCell(columns.provinceCol), dataFormatter));
        if (province.isEmpty()) {
            return "missingProvince";
        }

        String expressType = normalizeExpressCompany(getCellStringValue(row.getCell(columns.expressCol), dataFormatter));
        if (expressType.isEmpty()) {
            return "missingExpress";
        }

        switch (expressType) {
            case "邮政": {
                PostRule rule = shippingPriceIndex.postRules.get(province);
                if (rule == null || rule.noService) {
                    return "missingRule";
                }
                BigDecimal weight = getCellDecimal(row.getCell(columns.postWeightCol), dataFormatter);
                if (weight == null || weight.compareTo(BigDecimal.ZERO) <= 0) {
                    weight = getCellDecimal(row.getCell(columns.commonWeightCol), dataFormatter);
                }
                return (weight == null || weight.compareTo(BigDecimal.ZERO) <= 0) ? "missingWeight" : "other";
            }
            case "韵达快运": {
                YdkyRule rule = shippingPriceIndex.ydkyRules.get(province);
                if (rule == null || rule.noService || rule.basePrice == null || rule.unitPrice == null) {
                    return "missingRule";
                }
                BigDecimal weight = getCellDecimal(row.getCell(columns.commonWeightCol), dataFormatter);
                return (weight == null || weight.compareTo(BigDecimal.ZERO) <= 0) ? "missingWeight" : "other";
            }
            default: {
                TongdaRule rule = shippingPriceIndex.tongdaRules.get(province);
                if (rule == null || rule.noService) {
                    return "missingRule";
                }
                BigDecimal weight = getCellDecimal(row.getCell(columns.commonWeightCol), dataFormatter);
                return (weight == null || weight.compareTo(BigDecimal.ZERO) <= 0) ? "missingWeight" : "other";
            }
        }
    }

    private Map<String, List<Integer>> buildYdkyTrackingGroups(
            Sheet orderSheet,
            DataFormatter dataFormatter,
            ReviewShippingColumns columns) {
        Map<String, List<Integer>> groups = new HashMap<>();

        for (int rowIndex = 1; rowIndex <= orderSheet.getLastRowNum(); rowIndex++) {
            Row row = orderSheet.getRow(rowIndex);
            if (row == null) {
                continue;
            }

            String expressRaw = getCellStringValue(row.getCell(columns.expressCol), dataFormatter);
            String expressType = normalizeExpressCompany(expressRaw);
            if (!"韵达快运".equals(expressType)) {
                continue;
            }

            String trackingNo = getCellStringValue(row.getCell(columns.trackingCol), dataFormatter);
            if (trackingNo.isEmpty()) {
                continue;
            }
            groups.computeIfAbsent(trackingNo, key -> new ArrayList<>()).add(rowIndex);
        }
        return groups;
    }

    private BigDecimal calculateReviewedShippingForRow(
            Sheet orderSheet,
            int rowIndex,
            Row row,
            ShippingPriceIndex shippingPriceIndex,
            DataFormatter dataFormatter,
            Map<String, List<Integer>> ydkyTrackingGroups,
            ReviewShippingColumns columns) {

        String province = normalizeProvince(getCellStringValue(row.getCell(columns.provinceCol), dataFormatter));
        if (province.isEmpty()) {
            return null;
        }

        String expressType = normalizeExpressCompany(getCellStringValue(row.getCell(columns.expressCol), dataFormatter));
        if (expressType.isEmpty()) {
            return null;
        }

        switch (expressType) {
            case "邮政":
                return calculatePostShipping(province, row, shippingPriceIndex.postRules, dataFormatter, columns);
            case "韵达快运":
                return calculateYdkyShipping(province, rowIndex, row, orderSheet, shippingPriceIndex.ydkyRules, dataFormatter, ydkyTrackingGroups, columns);
            default:
                return calculateTongdaShipping(province, row, shippingPriceIndex.tongdaRules, dataFormatter, columns);
        }
    }

    private BigDecimal calculateTongdaShipping(
            String province, Row row, Map<String, TongdaRule> tongdaRules, DataFormatter dataFormatter, ReviewShippingColumns columns) {

        TongdaRule rule = tongdaRules.get(province);
        if (rule == null || rule.noService) {
            return null;
        }

        BigDecimal weight = getCellDecimal(row.getCell(columns.commonWeightCol), dataFormatter);
        if (weight == null || weight.compareTo(BigDecimal.ZERO) <= 0) {
            return null;
        }

        if (weight.compareTo(new BigDecimal("1")) <= 0) {
            return rule.priceLe1Kg;
        } else if (weight.compareTo(new BigDecimal("2")) <= 0) {
            return rule.priceLe2Kg;
        } else if (weight.compareTo(new BigDecimal("3")) <= 0) {
            return rule.priceLe3Kg;
        } else if (weight.compareTo(new BigDecimal("30")) <= 0) {
            if (rule.basePrice == null || rule.extraPricePerKg == null) {
                return null;
            }
            return rule.basePrice.add(
                    weight.subtract(BigDecimal.ONE).multiply(rule.extraPricePerKg));
        }
        return null;
    }

    private BigDecimal calculatePostShipping(
            String province, Row row, Map<String, PostRule> postRules, DataFormatter dataFormatter, ReviewShippingColumns columns) {

        PostRule rule = postRules.get(province);
        if (rule == null || rule.noService) {
            return null;
        }

        BigDecimal weight = getCellDecimal(row.getCell(columns.postWeightCol), dataFormatter);
        if (weight == null || weight.compareTo(BigDecimal.ZERO) <= 0) {
            weight = getCellDecimal(row.getCell(columns.commonWeightCol), dataFormatter);
        }
        if (weight == null || weight.compareTo(BigDecimal.ZERO) <= 0) {
            return null;
        }

        if (weight.compareTo(new BigDecimal("1.3")) <= 0) {
            return rule.priceLe13Kg;
        } else if (weight.compareTo(new BigDecimal("2.3")) <= 0) {
            return rule.priceLe23Kg;
        } else if (weight.compareTo(new BigDecimal("3.3")) <= 0) {
            return rule.priceLe33Kg;
        }
        // 你确认邮政无超重单，超出3.3kg按无报价处理
        return null;
    }

    private BigDecimal calculateYdkyShipping(
            String province,
            int rowIndex,
            Row row,
            Sheet orderSheet,
            Map<String, YdkyRule> ydkyRules,
            DataFormatter dataFormatter,
            Map<String, List<Integer>> ydkyTrackingGroups,
            ReviewShippingColumns columns) {

        YdkyRule rule = ydkyRules.get(province);
        if (rule == null || rule.noService || rule.basePrice == null || rule.unitPrice == null) {
            return null;
        }

        BigDecimal weight = getCellDecimal(row.getCell(columns.commonWeightCol), dataFormatter);
        String trackingNo = getCellStringValue(row.getCell(columns.trackingCol), dataFormatter);
        List<Integer> groupRows = trackingNo.isEmpty() ? Collections.emptyList() : ydkyTrackingGroups.getOrDefault(trackingNo, Collections.emptyList());

        // 非拆单或无单号：按基础公式
        if (groupRows.size() <= 1) {
            if (weight == null || weight.compareTo(BigDecimal.ZERO) <= 0) {
                return null;
            }
            return rule.basePrice.add(weight.multiply(rule.unitPrice));
        }

        // 拆单：AF>0 的主单按公式，其余子单每条2元
        int mainRowIndex = findYdkyMainRowIndex(groupRows, orderSheet, dataFormatter, columns);
        if (mainRowIndex < 0) {
            return null;
        }

        if (rowIndex == mainRowIndex) {
            if (weight == null || weight.compareTo(BigDecimal.ZERO) <= 0) {
                return null;
            }
            return rule.basePrice.add(weight.multiply(rule.unitPrice));
        }
        return new BigDecimal("2");
    }

    private int findYdkyMainRowIndex(
            List<Integer> groupRows,
            Sheet orderSheet,
            DataFormatter dataFormatter,
            ReviewShippingColumns columns) {
        for (Integer candidate : groupRows) {
            Row candidateRow = orderSheet.getRow(candidate);
            if (candidateRow == null) {
                continue;
            }
            BigDecimal weight = getCellDecimal(candidateRow.getCell(columns.commonWeightCol), dataFormatter);
            if (weight != null && weight.compareTo(BigDecimal.ZERO) > 0) {
                return candidate;
            }
        }
        return -1;
    }

    private ShippingPriceIndex buildShippingPriceIndex(Workbook priceWorkbook) {
        Sheet tongdaSheet = findBestTongdaSheet(priceWorkbook);
        Sheet postSheet = findSheetByKeyword(priceWorkbook, "邮政");
        Sheet ydkySheet = findSheetByKeyword(priceWorkbook, "韵达快运");

        if (tongdaSheet == null) {
            throw new IllegalArgumentException("价格文件未找到“通达系快递”相关Sheet");
        }
        if (postSheet == null) {
            throw new IllegalArgumentException("价格文件未找到“邮政快递”相关Sheet");
        }
        if (ydkySheet == null) {
            throw new IllegalArgumentException("价格文件未找到“韵达快运”相关Sheet");
        }

        ShippingPriceIndex index = new ShippingPriceIndex();
        index.tongdaRules = parseTongdaRules(tongdaSheet);
        index.postRules = parsePostRules(postSheet);
        index.ydkyRules = parseYdkyRules(ydkySheet);
        log.info("价格规则加载完成：tongdaRules={}（sheet={}）, postRules={}（sheet={}）, ydkyRules={}（sheet={}）",
                index.tongdaRules.size(), tongdaSheet.getSheetName(),
                index.postRules.size(), postSheet.getSheetName(),
                index.ydkyRules.size(), ydkySheet.getSheetName());
        return index;
    }

    private Sheet findBestTongdaSheet(Workbook workbook) {
        Sheet bestSheet = null;
        int bestRuleCount = -1;

        for (int i = 0; i < workbook.getNumberOfSheets(); i++) {
            Sheet sheet = workbook.getSheetAt(i);
            String name = sheet.getSheetName();
            if (name == null || !name.contains("通达")) {
                continue;
            }
            int ruleCount = parseTongdaRules(sheet).size();
            if (ruleCount > bestRuleCount) {
                bestRuleCount = ruleCount;
                bestSheet = sheet;
            }
        }
        return bestSheet;
    }

    private Sheet findSheetByKeyword(Workbook workbook, String keyword) {
        for (int i = 0; i < workbook.getNumberOfSheets(); i++) {
            Sheet sheet = workbook.getSheetAt(i);
            if (sheet.getSheetName() != null && sheet.getSheetName().contains(keyword)) {
                return sheet;
            }
        }
        return null;
    }

    private Map<String, TongdaRule> parseTongdaRules(Sheet sheet) {
        Map<String, TongdaRule> rules = new HashMap<>();
        DataFormatter formatter = new DataFormatter();

        for (int rowIndex = 0; rowIndex <= sheet.getLastRowNum(); rowIndex++) {
            Row row = sheet.getRow(rowIndex);
            if (row == null) {
                continue;
            }

            // 兼容两种模板：
            // 1) A列=省份，B/C/D/E/F为价格列
            // 2) A列=序号，B列=省份，C/D/E/F/G为价格列
            String province = normalizeProvince(getCellStringValue(row.getCell(0), formatter));
            int valueStartCol = 1;
            if (province.isEmpty()) {
                province = normalizeProvince(getCellStringValue(row.getCell(1), formatter));
                valueStartCol = 2;
            }
            if (province.isEmpty()) {
                continue;
            }

            TongdaRule rule = new TongdaRule();
            rule.priceLe1Kg = getCellDecimal(row.getCell(valueStartCol), formatter);
            rule.priceLe2Kg = getCellDecimal(row.getCell(valueStartCol + 1), formatter);
            rule.priceLe3Kg = getCellDecimal(row.getCell(valueStartCol + 2), formatter);

            String mixedText = getCellStringValue(row.getCell(valueStartCol + 3), formatter).replace(" ", "");
            if (mixedText.contains("不发")) {
                rule.noService = true;
            } else if (mixedText.contains("+")) {
                String[] parts = mixedText.split("\\+");
                if (parts.length == 2) {
                    rule.basePrice = parseDecimal(parts[0]);
                    rule.extraPricePerKg = parseDecimal(parts[1]);
                }
            } else {
                rule.basePrice = getCellDecimal(row.getCell(valueStartCol + 3), formatter);
            }

            if (rule.hasAnyPrice() || rule.noService) {
                rules.put(province, rule);
            }
        }
        return rules;
    }

    private Map<String, PostRule> parsePostRules(Sheet sheet) {
        Map<String, PostRule> rules = new HashMap<>();
        DataFormatter formatter = new DataFormatter();

        for (int rowIndex = 0; rowIndex <= sheet.getLastRowNum(); rowIndex++) {
            Row row = sheet.getRow(rowIndex);
            if (row == null) {
                continue;
            }

            String province = normalizeProvince(getCellStringValue(row.getCell(1), formatter)); // B列
            if (province.isEmpty()) {
                continue;
            }

            PostRule rule = new PostRule();
            rule.priceLe33Kg = getCellDecimal(row.getCell(2), formatter); // C列
            rule.priceLe23Kg = getCellDecimal(row.getCell(3), formatter); // D列
            rule.priceLe13Kg = getCellDecimal(row.getCell(4), formatter); // E列

            String cText = getCellStringValue(row.getCell(2), formatter);
            String dText = getCellStringValue(row.getCell(3), formatter);
            String eText = getCellStringValue(row.getCell(4), formatter);
            if (cText.contains("不发") || dText.contains("不发") || eText.contains("不发")) {
                rule.noService = true;
            }

            if (rule.hasAnyPrice() || rule.noService) {
                rules.put(province, rule);
            }
        }
        return rules;
    }

    private Map<String, YdkyRule> parseYdkyRules(Sheet sheet) {
        Map<String, YdkyRule> rules = new HashMap<>();
        DataFormatter formatter = new DataFormatter();

        for (int rowIndex = 0; rowIndex <= sheet.getLastRowNum(); rowIndex++) {
            Row row = sheet.getRow(rowIndex);
            if (row == null) {
                continue;
            }

            String province = normalizeProvince(getCellStringValue(row.getCell(1), formatter)); // B列
            if (province.isEmpty()) {
                continue;
            }

            YdkyRule rule = new YdkyRule();
            rule.basePrice = getCellDecimal(row.getCell(2), formatter); // C列
            rule.unitPrice = getCellDecimal(row.getCell(3), formatter); // D列

            String cText = getCellStringValue(row.getCell(2), formatter);
            String dText = getCellStringValue(row.getCell(3), formatter);
            if (cText.contains("不发") || dText.contains("不发")) {
                rule.noService = true;
            }

            if (rule.basePrice != null || rule.unitPrice != null || rule.noService) {
                rules.put(province, rule);
            }
        }
        return rules;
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

    private String normalizeExpressCompany(String expressRaw) {
        if (expressRaw == null) {
            return "";
        }
        String express = expressRaw.trim();
        if (express.isEmpty()) {
            return "";
        }
        if (express.contains("韵达快运")) {
            return "韵达快运";
        }
        if (express.contains("邮政")) {
            return "邮政";
        }
        if (express.contains("韵达")) {
            return "韵达";
        }
        return "其它";
    }

    private String normalizeProvince(String provinceRaw) {
        if (provinceRaw == null) {
            return "";
        }
        String province = provinceRaw.trim();
        if (province.isEmpty()) {
            return "";
        }

        province = province
                .replace("壮族自治区", "")
                .replace("回族自治区", "")
                .replace("维吾尔自治区", "")
                .replace("自治区", "")
                .replace("特别行政区", "")
                .replace("省", "")
                .replace("市", "");

        String mappedProvince = CITY_TO_PROVINCE_MAP.get(province);
        if (mappedProvince != null) {
            return mappedProvince;
        }

        // 常见订单里是2字简称；保留“内蒙”用于对齐“内蒙古”报价表场景
        if (province.startsWith("内蒙古")) {
            return "内蒙";
        }
        if (province.length() > 2) {
            return province.substring(0, 2);
        }
        return province;
    }

    private static Map<String, String> createCityToProvinceMap() {
        Map<String, String> map = new HashMap<>();
        map.put("南京", "江苏");
        map.put("苏州", "江苏");
        map.put("无锡", "江苏");
        map.put("常州", "江苏");
        map.put("南通", "江苏");
        map.put("徐州", "江苏");
        map.put("杭州", "浙江");
        map.put("宁波", "浙江");
        map.put("温州", "浙江");
        map.put("嘉兴", "浙江");
        map.put("湖州", "浙江");
        map.put("绍兴", "浙江");
        map.put("合肥", "安徽");
        map.put("芜湖", "安徽");
        map.put("上海", "上海");
        map.put("北京", "北京");
        map.put("天津", "天津");
        map.put("重庆", "重庆");
        map.put("广州", "广东");
        map.put("深圳", "广东");
        map.put("东莞", "广东");
        map.put("佛山", "广东");
        map.put("中山", "广东");
        map.put("济南", "山东");
        map.put("青岛", "山东");
        map.put("郑州", "河南");
        map.put("武汉", "湖北");
        map.put("长沙", "湖南");
        map.put("南昌", "江西");
        map.put("福州", "福建");
        map.put("厦门", "福建");
        map.put("成都", "四川");
        map.put("西安", "陕西");
        map.put("沈阳", "辽宁");
        map.put("长春", "吉林");
        map.put("哈尔滨", "黑龙");
        map.put("昆明", "云南");
        map.put("贵阳", "贵州");
        map.put("南宁", "广西");
        map.put("海口", "海南");
        map.put("石家庄", "河北");
        map.put("太原", "山西");
        map.put("呼和浩特", "内蒙");
        map.put("乌鲁木齐", "新疆");
        map.put("银川", "宁夏");
        map.put("西宁", "青海");
        map.put("拉萨", "西藏");
        return map;
    }

    private static class ShippingPriceIndex {
        private Map<String, TongdaRule> tongdaRules = new HashMap<>();
        private Map<String, PostRule> postRules = new HashMap<>();
        private Map<String, YdkyRule> ydkyRules = new HashMap<>();
    }

    private static class ReviewShippingColumns {
        private int provinceCol = 15;      // P
        private int expressCol = 20;       // U
        private int trackingCol = 21;      // V
        private int postWeightCol = 19;    // T
        private int commonWeightCol = 31;  // AF
        private int compareFeeCol = 32;    // AG
        private int outputCol = 41;        // AP

        private static ReviewShippingColumns defaultColumns() {
            return new ReviewShippingColumns();
        }
    }

    private static class TongdaRule {
        private BigDecimal priceLe1Kg;
        private BigDecimal priceLe2Kg;
        private BigDecimal priceLe3Kg;
        private BigDecimal basePrice;
        private BigDecimal extraPricePerKg;
        private boolean noService;

        private boolean hasAnyPrice() {
            return priceLe1Kg != null || priceLe2Kg != null || priceLe3Kg != null || basePrice != null || extraPricePerKg != null;
        }
    }

    private static class PostRule {
        private BigDecimal priceLe13Kg;
        private BigDecimal priceLe23Kg;
        private BigDecimal priceLe33Kg;
        private boolean noService;

        private boolean hasAnyPrice() {
            return priceLe13Kg != null || priceLe23Kg != null || priceLe33Kg != null;
        }
    }

    private static class YdkyRule {
        private BigDecimal basePrice;
        private BigDecimal unitPrice;
        private boolean noService;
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

    private static class ScoreAverageRow {
        private String studentId;
        private String name;
        private String averageScore;
        private BigDecimal averageScoreValue;

        public String getStudentId() {
            return studentId;
        }

        public void setStudentId(String studentId) {
            this.studentId = studentId;
        }

        public String getName() {
            return name;
        }

        public void setName(String name) {
            this.name = name;
        }

        public String getAverageScore() {
            return averageScore;
        }

        public void setAverageScore(String averageScore) {
            this.averageScore = averageScore;
        }

        public BigDecimal getAverageScoreValue() {
            return averageScoreValue;
        }

        public void setAverageScoreValue(BigDecimal averageScoreValue) {
            this.averageScoreValue = averageScoreValue;
        }
    }

    /**
     * 读取主表数据（从Sheet1读取）
     */
    private List<MainTableRow> readMainTable(MultipartFile file) throws IOException {
        if (file == null || file.isEmpty()) {
            return new ArrayList<>();
        }
        
        List<MainTableRow> data = new ArrayList<>();
        try (InputStream inputStream = file.getInputStream()) {
            EasyExcel.read(inputStream, MainTableRow.class, new com.alibaba.excel.read.listener.ReadListener<MainTableRow>() {
                @Override
                public void invoke(MainTableRow row, com.alibaba.excel.context.AnalysisContext context) {
                    if (row != null && isValidRow(row)) {
                        data.add(row);
                    }
                }
                
                @Override
                public void doAfterAllAnalysed(com.alibaba.excel.context.AnalysisContext context) {
                    // 读取完成
                }
            }).sheet(0).doRead(); // Sheet1索引为0
        }
        return data;
    }

    /**
     * 判断行是否有效（至少有一个非空字段）
     */
    private boolean isValidRow(MainTableRow row) {
        return (row.getProductName() != null && !row.getProductName().trim().isEmpty()) ||
               (row.getContactPerson1() != null && !row.getContactPerson1().trim().isEmpty()) ||
               (row.getContactPerson2() != null && !row.getContactPerson2().trim().isEmpty());
    }

    /**
     * 读取单号表数据（从Sheet1读取）
     */
    private List<TrackingTableRow> readTrackingTable(MultipartFile file) throws IOException {
        if (file == null || file.isEmpty()) {
            return new ArrayList<>();
        }
        
        List<TrackingTableRow> data = new ArrayList<>();
        try (InputStream inputStream = file.getInputStream()) {
            EasyExcel.read(inputStream, TrackingTableRow.class, new com.alibaba.excel.read.listener.ReadListener<TrackingTableRow>() {
                @Override
                public void invoke(TrackingTableRow row, com.alibaba.excel.context.AnalysisContext context) {
                    if (row != null && isValidTrackingRow(row)) {
                        data.add(row);
                    }
                }
                
                @Override
                public void doAfterAllAnalysed(com.alibaba.excel.context.AnalysisContext context) {
                    // 读取完成
                }
                
                private boolean isValidTrackingRow(TrackingTableRow row) {
                    return (row.getRecipient() != null && !row.getRecipient().trim().isEmpty()) ||
                           (row.getPhone() != null && !row.getPhone().trim().isEmpty()) ||
                           (row.getAddress() != null && !row.getAddress().trim().isEmpty());
                }
            }).sheet(0).doRead(); // Sheet1索引为0
        }
        return data;
    }

    /**
     * 读取合并表数据（从Sheet1读取）
     * 列结构：A:联系人, B:联系电话, C:收货地址, D:发货数量
     */
    private List<MergeTableRow> readMergeTable(MultipartFile file) throws IOException {
        if (file == null || file.isEmpty()) {
            return new ArrayList<>();
        }
        
        List<MergeTableRow> data = new ArrayList<>();
        try (InputStream inputStream = file.getInputStream()) {
            EasyExcel.read(inputStream, MergeTableRow.class, new com.alibaba.excel.read.listener.ReadListener<MergeTableRow>() {
                @Override
                public void invoke(MergeTableRow row, com.alibaba.excel.context.AnalysisContext context) {
                    if (row != null && isValidMergeRow(row)) {
                        data.add(row);
                    }
                }
                
                @Override
                public void doAfterAllAnalysed(com.alibaba.excel.context.AnalysisContext context) {
                    // 读取完成
                }
            }).sheet(0).doRead(); // Sheet1索引为0
        }
        return data;
    }

    /**
     * 判断合并表行是否有效
     */
    private boolean isValidMergeRow(MergeTableRow row) {
        // 至少有一个非空字段
        return (row.getContactPerson() != null && !row.getContactPerson().trim().isEmpty()) ||
               (row.getPhone() != null && !row.getPhone().trim().isEmpty()) ||
               (row.getAddress() != null && !row.getAddress().trim().isEmpty());
    }

    /**
     * 去重与累加
     * 以E列（唯一识别码）为基准进行合并
     * 如果多行数据的E列文本完全一致，则只保留一行，并将这些行对应的D列（发货数量）进行数值累加
     */
    private List<MergeTableRow> deduplicateAndAggregate(List<MergeTableRow> allData) {
        // 使用Map进行分组，key为E列（唯一识别码）
        Map<String, MergeTableRow> mergedMap = new LinkedHashMap<>();
        
        for (MergeTableRow row : allData) {
            String uniqueCode = row.getUniqueCode();
            
            // 如果唯一识别码为空，跳过
            if (uniqueCode == null || uniqueCode.isEmpty()) {
                continue;
            }
            
            if (mergedMap.containsKey(uniqueCode)) {
                // 合并：累加数量
                MergeTableRow existing = mergedMap.get(uniqueCode);
                int existingQty = existing.getQuantity() != null ? existing.getQuantity() : 0;
                int newQty = row.getQuantity() != null ? row.getQuantity() : 0;
                existing.setQuantity(existingQty + newQty);
            } else {
                // 新建一行，保留原始数据
                MergeTableRow newRow = new MergeTableRow();
                newRow.setContactPerson(row.getContactPerson());
                newRow.setPhone(row.getPhone());
                newRow.setAddress(row.getAddress());
                newRow.setQuantity(row.getQuantity() != null ? row.getQuantity() : 0);
                newRow.setUniqueCode(uniqueCode);
                mergedMap.put(uniqueCode, newRow);
            }
        }
        
        return new ArrayList<>(mergedMap.values());
    }

    /**
     * 生成合并结果Excel文件
     */
    private byte[] generateMergeExcel(List<MergeTableRow> data) throws IOException {
        try (ByteArrayOutputStream outputStream = new ByteArrayOutputStream()) {
            ExcelWriter excelWriter = EasyExcel.write(outputStream, MergeTableRow.class).build();
            WriteSheet writeSheet = EasyExcel.writerSheet(0, "合并结果").build();
            excelWriter.write(data, writeSheet);
            excelWriter.finish();
            return outputStream.toByteArray();
        }
    }

    /**
     * 读取合并表数据V2（保留现有多文件功能跳过前两行的行为）
     * 列结构：J列(联系人), K列(电话), L列(收货地址), D列(商品信息), R列(商品数量)
     */
    private List<MergeTableRowV2> readMergeTableV2(MultipartFile file) throws IOException {
        // 保留现有多文件升级版的读取行为。
        return readMergeTableV2(file, 2);
    }

    private List<MergeTableRowV2> readMergeTableV2(MultipartFile file, int headRowNumber) throws IOException {
        if (file == null || file.isEmpty()) {
            return new ArrayList<>();
        }
        
        List<MergeTableRowV2> data = new ArrayList<>();
        try (InputStream inputStream = file.getInputStream()) {
            EasyExcel.read(inputStream, MergeTableRowV2.class, new com.alibaba.excel.read.listener.ReadListener<MergeTableRowV2>() {
                @Override
                public void invoke(MergeTableRowV2 row, com.alibaba.excel.context.AnalysisContext context) {
                    if (row != null && isValidMergeRowV2(row)) {
                        // 清洗和识别码生成统一在合并阶段处理。
                        data.add(row);
                    }
                }
                
                @Override
                public void doAfterAllAnalysed(com.alibaba.excel.context.AnalysisContext context) {
                    // 读取完成
                }
            })
            .sheet(0) // 第一个Sheet
            .headRowNumber(headRowNumber) // 跳过的表头行数，后续行作为数据读取
            .doRead();
        }
        return data;
    }

    /**
     * 判断合并表行V2是否有效
     */
    private boolean isValidMergeRowV2(MergeTableRowV2 row) {
        // 至少有一个非空字段
        return (row.getContactPerson() != null && !row.getContactPerson().trim().isEmpty()) ||
               (row.getPhone() != null && !row.getPhone().trim().isEmpty()) ||
               (row.getAddress() != null && !row.getAddress().trim().isEmpty());
    }

    /**
     * 去重与累加V2
     * 以唯一识别码为基准进行合并
     * 如果多行数据的唯一识别码文本完全一致，则只保留一行，并将这些行对应的R列（商品数量）进行数值累加
     */
    private List<MergeTableRowV2Export> deduplicateAndAggregateV2(List<MergeTableRowV2> allData) {
        // 使用Map进行分组，key为唯一识别码
        Map<String, MergeTableRowV2Export> mergedMap = new LinkedHashMap<>();
        
        for (MergeTableRowV2 row : allData) {
            // 生成唯一识别码
            String contactPerson = StringCleaner.trim(row.getContactPerson());
            String phone = StringCleaner.trim(row.getPhone());
            String address = StringCleaner.trim(row.getAddress());
            String combined = contactPerson + phone + address;
            String uniqueCode = StringCleaner.cleanForUniqueCode(combined);
            
            // 如果唯一识别码为空，跳过
            if (uniqueCode == null || uniqueCode.isEmpty()) {
                continue;
            }
            
            if (mergedMap.containsKey(uniqueCode)) {
                // 合并：累加数量
                MergeTableRowV2Export existing = mergedMap.get(uniqueCode);
                int existingQty = existing.getQuantity() != null ? existing.getQuantity() : 0;
                int newQty = 0;
                try {
                    if (row.getQuantity() != null && !row.getQuantity().trim().isEmpty()) {
                        newQty = Integer.parseInt(row.getQuantity().trim());
                    }
                } catch (NumberFormatException e) {
                    log.warn("无法解析商品数量: {}", row.getQuantity());
                }
                existing.setQuantity(existingQty + newQty);
            } else {
                // 新建一行，保留原始数据
                MergeTableRowV2Export newRow = new MergeTableRowV2Export();
                newRow.setContactPerson(contactPerson);
                newRow.setPhone(phone);
                newRow.setAddress(address);
                newRow.setProductInfo(StringCleaner.trim(row.getProductInfo()));
                
                int qty = 0;
                try {
                    if (row.getQuantity() != null && !row.getQuantity().trim().isEmpty()) {
                        qty = Integer.parseInt(row.getQuantity().trim());
                    }
                } catch (NumberFormatException e) {
                    log.warn("无法解析商品数量: {}", row.getQuantity());
                }
                newRow.setQuantity(qty);
                newRow.setUniqueCode(uniqueCode);
                mergedMap.put(uniqueCode, newRow);
            }
        }
        
        return new ArrayList<>(mergedMap.values());
    }

    /**
     * 生成合并结果Excel文件V2（带表头）
     */
    private byte[] generateMergeExcelV2(List<MergeTableRowV2Export> data) throws IOException {
        try (ByteArrayOutputStream outputStream = new ByteArrayOutputStream()) {
            ExcelWriter excelWriter = EasyExcel.write(outputStream, MergeTableRowV2Export.class)
                    .registerWriteHandler(new com.alibaba.excel.write.style.column.LongestMatchColumnWidthStyleStrategy()) // 列宽自适应
                    .build();
            WriteSheet writeSheet = EasyExcel.writerSheet(0, "合并结果").build();
            excelWriter.write(data, writeSheet);
            excelWriter.finish();
            return outputStream.toByteArray();
        }
    }

    /**
     * 快递单号模糊回填
     * 匹配条件：
     * 1. 姓名完全一致
     * 2. 电话完全一致（或后8位一致）
     * 3. 地址包含关系：主表的收货地址(L列)必须包含单号表的详细地址(C列)
     */
    private void fillTrackingNumbers(List<MainTableRow> mainData, List<TrackingTableRow> trackingData) {
        for (MainTableRow mainRow : mainData) {
            // 使用L列的收货地址进行匹配
            String mainAddress = mainRow.getDeliveryAddress2() != null ? mainRow.getDeliveryAddress2().trim() : "";
            String mainContact = mainRow.getContactPerson2() != null ? mainRow.getContactPerson2().trim() : "";
            String mainPhone = mainRow.getContactInfo2() != null ? mainRow.getContactInfo2().trim() : "";
            
            if (mainAddress.isEmpty() || mainContact.isEmpty() || mainPhone.isEmpty()) {
                continue;
            }
            
            // 清洗主表地址
            String cleanedMainAddress = AddressCleaner.clean(mainAddress);
            
            // 遍历单号表查找匹配
            for (TrackingTableRow trackingRow : trackingData) {
                String trackingRecipient = trackingRow.getRecipient() != null ? trackingRow.getRecipient().trim() : "";
                String trackingPhone = trackingRow.getPhone() != null ? trackingRow.getPhone().trim() : "";
                String trackingAddress = trackingRow.getAddress() != null ? trackingRow.getAddress().trim() : "";
                String trackingNumber = trackingRow.getTrackingNumber() != null ? trackingRow.getTrackingNumber().trim() : "";
                
                if (trackingRecipient.isEmpty() || trackingPhone.isEmpty() || trackingAddress.isEmpty() || trackingNumber.isEmpty()) {
                    continue;
                }
                
                // 匹配条件1：姓名完全一致
                if (!mainContact.equals(trackingRecipient)) {
                    continue;
                }
                
                // 匹配条件2：电话完全一致或后8位一致
                if (!PhoneMatcher.matches(mainPhone, trackingPhone)) {
                    continue;
                }
                
                // 匹配条件3：地址包含关系
                String cleanedTrackingAddress = AddressCleaner.clean(trackingAddress);
                if (cleanedMainAddress.contains(cleanedTrackingAddress)) {
                    // 匹配成功，回填单号
                    mainRow.setTrackingNumber(trackingNumber);
                    log.debug("匹配成功：{} - {}", mainContact, trackingNumber);
                    break; // 找到第一个匹配的就停止
                }
            }
        }
    }

    /**
     * 生成Excel文件
     */
    private byte[] generateExcel(List<MainTableRow> data) throws IOException {
        try (ByteArrayOutputStream outputStream = new ByteArrayOutputStream()) {
            ExcelWriter excelWriter = EasyExcel.write(outputStream, MainTableRow.class).build();
            WriteSheet writeSheet = EasyExcel.writerSheet(0, "处理结果").build();
            excelWriter.write(data, writeSheet);
            excelWriter.finish();
            return outputStream.toByteArray();
        }
    }

    /**
     * 读取并清洗源文件数据
     */
    private List<SourceDTO> readAndCleanSource(MultipartFile file) throws IOException {
        List<SourceDTO> data = new ArrayList<>();
        try (InputStream inputStream = file.getInputStream()) {
            EasyExcel.read(inputStream, SourceDTO.class, new com.alibaba.excel.read.listener.ReadListener<SourceDTO>() {
                @Override
                public void invoke(SourceDTO row, com.alibaba.excel.context.AnalysisContext context) {
                    if (row != null && isValidSourceRow(row)) {
                        // 保存原始数据，同时保存清洗后的数据用于匹配
                        row.setCleanedContactPerson(cleanData(row.getContactPerson()));
                        row.setCleanedPhone(cleanData(row.getPhone()));
                        row.setCleanedShortAddress(cleanData(row.getShortAddress()));
                        data.add(row);
                    }
                }
                
                @Override
                public void doAfterAllAnalysed(com.alibaba.excel.context.AnalysisContext context) {
                    // 读取完成
                }
            }).sheet(0).doRead();
        }
        return data;
    }

    /**
     * 读取并清洗待回填文件数据
     */
    private List<TargetDTO> readAndCleanTarget(MultipartFile file) throws IOException {
        List<TargetDTO> data = new ArrayList<>();
        try (InputStream inputStream = file.getInputStream()) {
            EasyExcel.read(inputStream, TargetDTO.class, new com.alibaba.excel.read.listener.ReadListener<TargetDTO>() {
                @Override
                public void invoke(TargetDTO row, com.alibaba.excel.context.AnalysisContext context) {
                    if (row != null && isValidTargetRow(row)) {
                        // 保存原始数据，同时保存清洗后的数据用于匹配
                        row.setCleanedContactPerson(cleanData(row.getContactPerson()));
                        row.setCleanedPhone(cleanData(row.getPhone()));
                        row.setCleanedFullAddress(cleanData(row.getFullAddress()));
                        data.add(row);
                    }
                }
                
                @Override
                public void doAfterAllAnalysed(com.alibaba.excel.context.AnalysisContext context) {
                    // 读取完成
                }
            }).sheet(0).doRead();
        }
        return data;
    }

    /**
     * 判断源文件行是否有效
     */
    private boolean isValidSourceRow(SourceDTO row) {
        return (row.getContactPerson() != null && !row.getContactPerson().trim().isEmpty()) ||
               (row.getPhone() != null && !row.getPhone().trim().isEmpty()) ||
               (row.getShortAddress() != null && !row.getShortAddress().trim().isEmpty());
    }

    /**
     * 判断待回填文件行是否有效
     */
    private boolean isValidTargetRow(TargetDTO row) {
        return (row.getContactPerson() != null && !row.getContactPerson().trim().isEmpty()) ||
               (row.getPhone() != null && !row.getPhone().trim().isEmpty()) ||
               (row.getFullAddress() != null && !row.getFullAddress().trim().isEmpty());
    }

    /**
     * 数据标准化：清洗函数
     * 利用正则表达式将所有联系人、电话、地址列中除了汉字和字母和数字以外的所有字符（含空格、标点、特殊符号）全部剔除
     */
    private String cleanData(String data) {
        if (data == null) {
            return "";
        }
        // 先移除"电话"这两个字（因为源文件的短地址中"电话"可能被第三方处理成空格）
        String cleaned = data.replace("电话", "");
        // 只保留汉字、字母和数字
        return cleaned.replaceAll("[^\\u4e00-\\u9fa5a-zA-Z0-9]", "");
    }

    /**
     * 循环匹配并回填
     * 返回匹配成功的行数
     */
    private int matchAndFill(List<SourceDTO> sourceData, List<TargetDTO> targetData) {
        int matchedCount = 0;
        
        for (TargetDTO targetRow : targetData) {
            for (SourceDTO sourceRow : sourceData) {
                // 地址比对：TargetRow.清洗后完整地址 包含 SourceRow.清洗后短地址
                if (!targetRow.getCleanedFullAddress().contains(sourceRow.getCleanedShortAddress())) {
                    continue;
                }
                
                // 身份校验：姓名和电话都相等（使用清洗后的数据）
                if (!targetRow.getCleanedContactPerson().equals(sourceRow.getCleanedContactPerson()) ||
                    !targetRow.getCleanedPhone().equals(sourceRow.getCleanedPhone())) {
                    continue;
                }
                
                // 结果回填：将SourceRow.快递单号写入TargetRow的D列
                targetRow.setTrackingNumber(sourceRow.getTrackingNumber());
                matchedCount++;
                break; // 找到第一个匹配的就停止
            }
        }
        
        return matchedCount;
    }

    /**
     * 生成待回填文件的Excel
     */
    private byte[] generateTargetExcel(List<TargetDTO> data) throws IOException {
        try (ByteArrayOutputStream outputStream = new ByteArrayOutputStream()) {
            ExcelWriter excelWriter = EasyExcel.write(outputStream, TargetDTO.class).build();
            WriteSheet writeSheet = EasyExcel.writerSheet(0, "Sheet1").build();
            excelWriter.write(data, writeSheet);
            excelWriter.finish();
            return outputStream.toByteArray();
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

    /**
     * 读取并清洗源文件数据V2（第一行是表头，第二行开始是数据）
     */
    private List<SourceDTOV2> readAndCleanSourceV2(MultipartFile file) throws IOException {
        List<SourceDTOV2> data = new ArrayList<>();
        try (InputStream inputStream = file.getInputStream()) {
            EasyExcel.read(inputStream, SourceDTOV2.class, new com.alibaba.excel.read.listener.ReadListener<SourceDTOV2>() {
                @Override
                public void invoke(SourceDTOV2 row, com.alibaba.excel.context.AnalysisContext context) {
                    if (row != null && isValidSourceRowV2(row)) {
                        // 保存原始数据，同时保存清洗后的数据用于匹配
                        row.setCleanedRecipient(cleanData(row.getRecipient()));
                        row.setCleanedPhone(cleanData(row.getPhone()));
                        row.setCleanedShortAddress(cleanData(row.getShortAddress()));
                        data.add(row);
                    }
                }
                
                @Override
                public void doAfterAllAnalysed(com.alibaba.excel.context.AnalysisContext context) {
                    // 读取完成
                }
            })
            .sheet(0) // 第一个Sheet
            .headRowNumber(0) // 第一行是表头（索引从0开始，所以是0），数据从第二行开始
            .doRead();
        }
        return data;
    }

    /**
     * 读取并清洗待回填文件数据V2（第二行是表头，第三行开始是数据）
     * 返回的数据和对应的Excel行索引（用于后续更新Excel）
     */
    private static class TargetRowWithIndex {
        TargetDTOV2 row;
        int excelRowIndex; // Excel中的实际行索引（从0开始）
    }
    
    private List<TargetRowWithIndex> readAndCleanTargetV2(MultipartFile file) throws IOException {
        List<TargetRowWithIndex> data = new ArrayList<>();
        try (InputStream inputStream = file.getInputStream()) {
            EasyExcel.read(inputStream, TargetDTOV2.class, new com.alibaba.excel.read.listener.ReadListener<TargetDTOV2>() {
                @Override
                public void invoke(TargetDTOV2 row, com.alibaba.excel.context.AnalysisContext context) {
                    if (row != null && isValidTargetRowV2(row)) {
                        // 保存原始数据，同时保存清洗后的数据用于匹配
                        row.setCleanedContactPerson(cleanData(row.getContactPerson()));
                        row.setCleanedPhone(cleanData(row.getPhone()));
                        row.setCleanedFullAddress(cleanData(row.getFullAddress()));
                        
                        // 获取Excel中的实际行索引
                        // headRowNumber(1)表示第二行（索引1）是表头
                        // context.readRowHolder().getRowIndex() 返回的是Excel中的实际行索引（从0开始）
                        // 所以直接使用这个值即可
                        int excelRowIndex = context.readRowHolder().getRowIndex();
                        
                        TargetRowWithIndex rowWithIndex = new TargetRowWithIndex();
                        rowWithIndex.row = row;
                        rowWithIndex.excelRowIndex = excelRowIndex;
                        data.add(rowWithIndex);
                    }
                }
                
                @Override
                public void doAfterAllAnalysed(com.alibaba.excel.context.AnalysisContext context) {
                    // 读取完成
                }
            })
            .sheet(0) // 第一个Sheet
            .headRowNumber(1) // 第二行是表头（索引从0开始，所以是1），数据从第三行开始
            .doRead();
        }
        return data;
    }

    /**
     * 判断源文件行V2是否有效
     */
    private boolean isValidSourceRowV2(SourceDTOV2 row) {
        return (row.getRecipient() != null && !row.getRecipient().trim().isEmpty()) ||
               (row.getPhone() != null && !row.getPhone().trim().isEmpty()) ||
               (row.getShortAddress() != null && !row.getShortAddress().trim().isEmpty());
    }

    /**
     * 判断待回填文件行V2是否有效
     */
    private boolean isValidTargetRowV2(TargetDTOV2 row) {
        return (row.getContactPerson() != null && !row.getContactPerson().trim().isEmpty()) ||
               (row.getPhone() != null && !row.getPhone().trim().isEmpty()) ||
               (row.getFullAddress() != null && !row.getFullAddress().trim().isEmpty());
    }

    /**
     * 循环匹配并回填V2
     * 返回行索引和快递单号的映射（行索引是Excel中的实际行索引，从0开始）
     */
    private Map<Integer, String> matchAndFillV2(List<SourceDTOV2> sourceData, List<TargetRowWithIndex> targetDataWithIndex) {
        Map<Integer, String> rowTrackingMap = new HashMap<>();
        
        for (TargetRowWithIndex targetRowWithIndex : targetDataWithIndex) {
            TargetDTOV2 targetRow = targetRowWithIndex.row;
            int excelRowIndex = targetRowWithIndex.excelRowIndex; // 直接使用从EasyExcel获取的实际行索引
            
            for (SourceDTOV2 sourceRow : sourceData) {
                // 地址比对：TargetRow.清洗后完整地址 包含 SourceRow.清洗后短地址
                if (!targetRow.getCleanedFullAddress().contains(sourceRow.getCleanedShortAddress())) {
                    continue;
                }
                
                // 身份校验：姓名和电话都相等（使用清洗后的数据）
                if (!targetRow.getCleanedContactPerson().equals(sourceRow.getCleanedRecipient()) ||
                    !targetRow.getCleanedPhone().equals(sourceRow.getCleanedPhone())) {
                    continue;
                }
                
                // 结果回填：记录行索引和快递单号
                rowTrackingMap.put(excelRowIndex, sourceRow.getTrackingNumber());
                break; // 找到第一个匹配的就停止
            }
        }
        
        return rowTrackingMap;
    }

    /**
     * 生成待回填文件的Excel V2
     * 保留原始文件的所有列和结构，只更新S列（索引18）的快递单号
     */
    private byte[] generateTargetExcelV2(MultipartFile originalFile, Map<Integer, String> rowTrackingMap) throws IOException {
        try (InputStream inputStream = originalFile.getInputStream();
             Workbook workbook = WorkbookFactory.create(inputStream);
             ByteArrayOutputStream outputStream = new ByteArrayOutputStream()) {
            
            writeTrackingRows(workbook.getSheetAt(0), rowTrackingMap);
            // 写入到输出流
            workbook.write(outputStream);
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

    private List<ScoreAverageRow> buildAverageScoreRows(Sheet sheet1, Sheet sheet2) {
        Map<String, RowScoreData> sheet2DataMap = new LinkedHashMap<>();
        DataFormatter dataFormatter = new DataFormatter();

        for (int rowIndex = 1; rowIndex <= sheet2.getLastRowNum(); rowIndex++) {
            Row row = sheet2.getRow(rowIndex);
            if (row == null) {
                continue;
            }

            String rawStudentId = getCellStringValue(row.getCell(0), dataFormatter);
            String cleanedStudentId = StringCleaner.cleanForUniqueCode(rawStudentId);
            if (cleanedStudentId.isEmpty()) {
                continue;
            }

            BigDecimal score = parseScore(row.getCell(2), dataFormatter);
            if (score == null) {
                continue;
            }

            sheet2DataMap.putIfAbsent(cleanedStudentId, new RowScoreData(rawStudentId, score));
        }

        List<ScoreAverageRow> result = new ArrayList<>();
        for (int rowIndex = 1; rowIndex <= sheet1.getLastRowNum(); rowIndex++) {
            Row row = sheet1.getRow(rowIndex);
            if (row == null) {
                continue;
            }

            String rawStudentId = getCellStringValue(row.getCell(0), dataFormatter);
            String cleanedStudentId = StringCleaner.cleanForUniqueCode(rawStudentId);
            if (cleanedStudentId.isEmpty()) {
                continue;
            }

            RowScoreData sheet2Row = sheet2DataMap.get(cleanedStudentId);
            if (sheet2Row == null) {
                continue;
            }

            BigDecimal sheet1Score = parseScore(row.getCell(2), dataFormatter);
            if (sheet1Score == null) {
                continue;
            }

            BigDecimal averageScore = sheet1Score.add(sheet2Row.score)
                    .divide(BigDecimal.valueOf(2), 2, RoundingMode.HALF_UP)
                    .stripTrailingZeros();

            ScoreAverageRow averageRow = new ScoreAverageRow();
            averageRow.setStudentId(rawStudentId);
            averageRow.setName(getCellStringValue(row.getCell(1), dataFormatter));
            averageRow.setAverageScore(averageScore.toPlainString());
            averageRow.setAverageScoreValue(averageScore);
            result.add(averageRow);
        }

        result.sort(Comparator.comparing(ScoreAverageRow::getAverageScoreValue,
                Comparator.nullsLast(BigDecimal::compareTo)).reversed());

        return result;
    }

    private void writeAverageResultToSheet3(Sheet sheet3, List<ScoreAverageRow> matchedRows) {
        clearSheetData(sheet3);

        Row headerRow = sheet3.getRow(0);
        if (headerRow == null) {
            headerRow = sheet3.createRow(0);
        }
        setCellValue(headerRow, 0, "学号");
        setCellValue(headerRow, 1, "姓名");
        setCellValue(headerRow, 2, "平均成绩");

        for (int i = 0; i < matchedRows.size(); i++) {
            ScoreAverageRow data = matchedRows.get(i);
            Row row = sheet3.getRow(i + 1);
            if (row == null) {
                row = sheet3.createRow(i + 1);
            }
            setCellValue(row, 0, data.getStudentId());
            setCellValue(row, 1, data.getName());
            setCellValue(row, 2, data.getAverageScore());
        }
    }

    private void clearSheetData(Sheet sheet) {
        for (int rowIndex = sheet.getLastRowNum(); rowIndex >= 0; rowIndex--) {
            Row row = sheet.getRow(rowIndex);
            if (row != null) {
                sheet.removeRow(row);
            }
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

    private BigDecimal parseScore(Cell cell, DataFormatter dataFormatter) {
        String scoreText = getCellStringValue(cell, dataFormatter);
        if (scoreText.isEmpty()) {
            return null;
        }

        try {
            return new BigDecimal(scoreText);
        } catch (NumberFormatException e) {
            log.warn("无法解析成绩: {}", scoreText);
            return null;
        }
    }

    private static class RowScoreData {
        private final String studentId;
        private final BigDecimal score;

        private RowScoreData(String studentId, BigDecimal score) {
            this.studentId = studentId;
            this.score = score;
        }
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

    private String formatDuration(Duration duration) {
        long totalSeconds = duration.getSeconds();
        long days = totalSeconds / 86400;
        long remainSeconds = totalSeconds % 86400;
        long hours = remainSeconds / 3600;
        long minutes = (remainSeconds % 3600) / 60;
        long seconds = remainSeconds % 60;

        return String.format("%d天 %02d:%02d:%02d", days, hours, minutes, seconds);
    }
}
