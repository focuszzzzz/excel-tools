package com.dapeng.exceltools.dto;

import lombok.Data;
import com.alibaba.excel.annotation.ExcelProperty;

/**
 * PDD模板转换 - 源文件行数据
 * 表头位置由服务自动识别，数据从表头下一行开始
 * 需要读取：J列(联系人), K列(电话), L列(收货地址), D列(商品信息), R列(商品数量)
 */
@Data
public class PDDSourceRow {
    @ExcelProperty(index = 3)
    private String productInfo; // D:商品信息

    @ExcelProperty(index = 9)
    private String contactPerson; // J:联系人

    @ExcelProperty(index = 10)
    private String phone; // K:电话

    @ExcelProperty(index = 11)
    private String address; // L:收货地址

    @ExcelProperty(index = 17)
    private String quantity; // R:商品数量（可能是数字或字符串）
}

