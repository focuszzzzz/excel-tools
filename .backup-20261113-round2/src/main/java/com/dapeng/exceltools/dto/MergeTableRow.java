package com.dapeng.exceltools.dto;

import lombok.Data;
import com.alibaba.excel.annotation.ExcelProperty;

/**
 * 两表合并行数据
 * A:联系人, B:联系电话, C:收货地址, D:发货数量, E:唯一识别码（清洗后的A+B+C）
 */
@Data
public class MergeTableRow {
    @ExcelProperty(index = 0, value = "联系人")
    private String contactPerson; // A:联系人

    @ExcelProperty(index = 1, value = "联系电话")
    private String phone; // B:联系电话

    @ExcelProperty(index = 2, value = "收货地址")
    private String address; // C:收货地址

    @ExcelProperty(index = 3, value = "发货数量")
    private Integer quantity; // D:发货数量

    @ExcelProperty(index = 4, value = "唯一识别码")
    private String uniqueCode; // E:唯一识别码（清洗后的A+B+C）
}

