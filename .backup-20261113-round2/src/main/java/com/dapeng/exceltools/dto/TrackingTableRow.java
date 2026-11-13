package com.dapeng.exceltools.dto;

import lombok.Data;
import com.alibaba.excel.annotation.ExcelProperty;

/**
 * 单号表行数据
 */
@Data
public class TrackingTableRow {
    @ExcelProperty(index = 0)
    private String recipient; // A:收件人

    @ExcelProperty(index = 1)
    private String phone; // B:联系电话

    @ExcelProperty(index = 2)
    private String address; // C:详细地址

    @ExcelProperty(index = 3)
    private String trackingNumber; // D:快递单号
}

