package com.dapeng.exceltools.dto;

import lombok.Data;
import com.alibaba.excel.annotation.ExcelProperty;

/**
 * 源文件DTO
 * A:联系人, B:电话, C:收货地址(短), D:快递单号
 */
@Data
public class SourceDTO {
    @ExcelProperty(index = 0)
    private String contactPerson; // A:联系人（原始）

    @ExcelProperty(index = 1)
    private String phone; // B:电话（原始）

    @ExcelProperty(index = 2)
    private String shortAddress; // C:收货地址(短)（原始）

    @ExcelProperty(index = 3)
    private String trackingNumber; // D:快递单号
    
    // 清洗后的数据（用于匹配，不写入Excel）
    private String cleanedContactPerson;
    private String cleanedPhone;
    private String cleanedShortAddress;
}

