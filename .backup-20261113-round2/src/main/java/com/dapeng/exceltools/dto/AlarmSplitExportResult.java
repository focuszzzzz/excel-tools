package com.dapeng.exceltools.dto;

/**
 * 按故障日拆分导出结果（文件字节 + 统计，供响应头返回前端）
 */
public record AlarmSplitExportResult(byte[] fileBytes, int sheetCount, int dataRowCount) {
}
