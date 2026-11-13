package com.dapeng.exceltools.dto;

import lombok.Data;
import com.alibaba.excel.annotation.ExcelProperty;

/**
 * 功能四：多文件合并与同类项汇总（升级版）- 源文件行数据
 * 第三行是表头，数据从第四行开始
 * 需要读取：J列(联系人), K列(电话), L列(收货地址), D列(商品信息), R列(商品数量)
 */
@Data
public class MergeTableRowV2 {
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

