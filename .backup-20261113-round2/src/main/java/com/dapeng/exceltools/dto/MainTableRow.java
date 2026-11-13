package com.dapeng.exceltools.dto;

import lombok.Data;
import com.alibaba.excel.annotation.ExcelProperty;

/**
 * 主表行数据
 */
@Data
public class MainTableRow {
    @ExcelProperty(index = 0)
    private String productName; // A:商品名称

    @ExcelProperty(index = 1)
    private String contactPerson1; // B:联系人

    @ExcelProperty(index = 2)
    private String contactInfo1; // C:联系方式

    @ExcelProperty(index = 3)
    private String deliveryAddress1; // D:收货地址

    @ExcelProperty(index = 4)
    private Integer actualQuantity; // E:实际发货数量

    @ExcelProperty(index = 9)
    private String contactPerson2; // J:联系人

    @ExcelProperty(index = 10)
    private String contactInfo2; // K:联系方式

    @ExcelProperty(index = 11)
    private String deliveryAddress2; // L:收货地址

    @ExcelProperty(index = 18)
    private String trackingNumber; // S:快递单号
}

