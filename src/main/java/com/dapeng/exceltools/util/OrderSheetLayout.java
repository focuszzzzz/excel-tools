package com.dapeng.exceltools.util;

import org.apache.poi.ss.usermodel.*;
import java.text.Normalizer;
import java.util.*;

/** Recognize a header by several labels, while keeping the documented column contract. */
public final class OrderSheetLayout {
    private OrderSheetLayout() {}

    private static final Map<Integer, List<String>> ORDER = Map.of(
            3, List.of("商品名称", "商品信息"),
            9, List.of("联系人", "收件人", "收货人"),
            10, List.of("联系方式", "手机号", "手机号码", "电话", "联系电话", "收件人联系方式"),
            11, List.of("收货地址", "详细地址", "收件人详细地址"),
            17, List.of("实际发货数量", "发货数量", "商品数量"));
    private static final Map<Integer, List<String>> PRINTED = Map.of(
            5, List.of("收件人", "联系人", "收货人"),
            6, ORDER.get(10),
            7, List.of("省市区", "收件人省市区"),
            8, ORDER.get(11),
            19, List.of("快递单号", "物流单号", "运单号"));

    public static Row orderHeader(Sheet sheet, DataFormatter formatter, boolean tracking) {
        Map<Integer, List<String>> labels = new TreeMap<>(ORDER);
        if (tracking) {
            // Old order templates can omit product columns. Report cross-check availability separately.
            labels.keySet().retainAll(List.of(9, 10, 11));
        }
        Row row = find(sheet, formatter, labels, "订单表");
        if (tracking) {
            optional(row, formatter, 3, ORDER.get(3));
            optional(row, formatter, 17, ORDER.get(17));
            optional(row, formatter, 18, List.of("快递单号", "物流单号", "运单号"));
        }
        return row;
    }

    public static Row printedHeader(Sheet sheet, DataFormatter formatter) {
        Map<Integer, List<String>> labels = new TreeMap<>(PRINTED);
        labels.remove(7); // Some exports contain full addresses in I and no region column.
        Row row = find(sheet, formatter, labels, "打单导出表");
        optional(row, formatter, 7, PRINTED.get(7));
        optional(row, formatter, 14, List.of("规格信息", "商品规格"));
        optional(row, formatter, 15, List.of("商品数量", "数量"));
        return row;
    }

    private static String label(Row row, int col, DataFormatter formatter) {
        return StringCleaner.cleanForUniqueCode(Normalizer.normalize(
                formatter.formatCellValue(row.getCell(col)), Normalizer.Form.NFKC));
    }

    private static void optional(Row row, DataFormatter formatter, int col, List<String> names) {
        String value = label(row, col, formatter);
        if (!value.isEmpty() && !names.contains(value)) {
            throw new IllegalArgumentException("第 " + (row.getRowNum() + 1) + " 行 "
                    + org.apache.poi.ss.util.CellReference.convertNumToColString(col)
                    + " 列表头不符，预期：" + String.join("/", names));
        }
    }

    private static Row find(Sheet sheet, DataFormatter formatter,
                            Map<Integer, List<String>> labels, String type) {
        List<Row> found = new ArrayList<>();
        for (int i = 0; i < 20 && i <= sheet.getLastRowNum(); i++) {
            Row row = sheet.getRow(i);
            if (row != null && labels.entrySet().stream()
                    .allMatch(e -> e.getValue().contains(label(row, e.getKey(), formatter)))) {
                found.add(row);
            }
        }
        if (found.size() > 1) {
            throw new IllegalArgumentException(type + "前20行存在多个表头候选（第"
                    + String.join("、", found.stream().map(r -> Integer.toString(r.getRowNum() + 1)).toList())
                    + "行），请保留一个明确表头");
        }
        if (found.isEmpty()) {
            throw new IllegalArgumentException(type + "前20行未识别到表头，请检查关键列："
                    + String.join("，", labels.entrySet().stream().map(e ->
                    org.apache.poi.ss.util.CellReference.convertNumToColString(e.getKey())
                            + "=" + String.join("/", e.getValue())).toList()));
        }
        return found.get(0);
    }
}
