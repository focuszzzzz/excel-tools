package com.dapeng.exceltools.dto;

import lombok.Data;
import com.alibaba.excel.annotation.ExcelProperty;

/**
 * PDD导入模板DTO
 * A:收件人, B:手机号, C:收货地址, D:商品信息, E:商品数量
 */
@Data
public class PDDTemplateDTO {
    @ExcelProperty(value = "收件人", index = 0)
    private String recipient; // A:收件人

    @ExcelProperty(value = "手机号", index = 1)
    private String phone; // B:手机号

    @ExcelProperty(value = "收货地址", index = 2)
    private String address; // C:收货地址

    @ExcelProperty(value = "商品信息", index = 3)
    private String productInfo; // D:商品信息

    @ExcelProperty(value = "商品数量", index = 4)
    private String quantity; // E:商品数量
}

