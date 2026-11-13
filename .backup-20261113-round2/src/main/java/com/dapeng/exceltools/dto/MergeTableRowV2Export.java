package com.dapeng.exceltools.dto;

import lombok.Data;
import com.alibaba.excel.annotation.ExcelProperty;

/**
 * 功能四：多文件合并与同类项汇总（升级版）- 导出数据
 * A:联系人, B:电话, C:收货地址, D:商品信息, E:商品数量, F:唯一识别码
 */
@Data
public class MergeTableRowV2Export {
    @ExcelProperty(value = "联系人", index = 0)
    private String contactPerson; // A:联系人

    @ExcelProperty(value = "电话", index = 1)
    private String phone; // B:电话

    @ExcelProperty(value = "收货地址", index = 2)
    private String address; // C:收货地址

    @ExcelProperty(value = "商品信息", index = 3)
    private String productInfo; // D:商品信息

    @ExcelProperty(value = "商品数量", index = 4)
    private Integer quantity; // E:商品数量

    @ExcelProperty(value = "唯一识别码", index = 5)
    private String uniqueCode; // F:唯一识别码（清洗后的联系人+电话+收货地址）
}

