package com.dapeng.exceltools.dto;

import lombok.Data;
import com.alibaba.excel.annotation.ExcelProperty;

/**
 * 功能五：快递单号模糊回填（升级版）- 源文件DTO
 * 第一行是表头，第二行开始是数据
 * F:收件人, G:电话号码, I:地址(短), T:快递单号
 */
@Data
public class SourceDTOV2 {
    @ExcelProperty(index = 5)
    private String recipient; // F:收件人（原始）

    @ExcelProperty(index = 6)
    private String phone; // G:电话号码（原始）

    @ExcelProperty(index = 8)
    private String shortAddress; // I:地址(短)（原始）

    @ExcelProperty(index = 19)
    private String trackingNumber; // T:快递单号

    // 清洗后的数据（用于匹配，不写入Excel）
    private String cleanedRecipient;
    private String cleanedPhone;
    private String cleanedShortAddress;
}

