package com.dapeng.exceltools.dto;

import lombok.Data;
import com.alibaba.excel.annotation.ExcelProperty;

/**
 * 待回填文件DTO
 * A:联系人, B:电话, C:收货地址(全), D:快递单号列(待回填)
 */
@Data
public class TargetDTO {
    @ExcelProperty(index = 0, value = "联系人")
    private String contactPerson; // A:联系人（原始）

    @ExcelProperty(index = 1, value = "电话")
    private String phone; // B:电话（原始）

    @ExcelProperty(index = 2, value = "收货地址(全)")
    private String fullAddress; // C:收货地址(全)（原始）

    @ExcelProperty(index = 3, value = "快递单号")
    private String trackingNumber; // D:快递单号列(待回填)
    
    // 清洗后的数据（用于匹配，不写入Excel）
    private String cleanedContactPerson;
    private String cleanedPhone;
    private String cleanedFullAddress;
}

