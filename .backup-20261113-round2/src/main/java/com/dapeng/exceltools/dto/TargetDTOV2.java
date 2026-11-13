package com.dapeng.exceltools.dto;

import lombok.Data;
import com.alibaba.excel.annotation.ExcelProperty;

/**
 * 功能五：快递单号模糊回填（升级版）- 待回填文件DTO
 * 第一行忽略，第二行是表头，第三行开始是数据
 * J:联系人, K:电话号, L:详细地址(长), S:待回填快递单号列
 */
@Data
public class TargetDTOV2 {
    @ExcelProperty(index = 9)
    private String contactPerson; // J:联系人（原始）

    @ExcelProperty(index = 10)
    private String phone; // K:电话号（原始）

    @ExcelProperty(index = 11)
    private String fullAddress; // L:详细地址(长)（原始）

    @ExcelProperty(index = 18)
    private String trackingNumber; // S:待回填快递单号列

    // 清洗后的数据（用于匹配，不写入Excel）
    private String cleanedContactPerson;
    private String cleanedPhone;
    private String cleanedFullAddress;
}

