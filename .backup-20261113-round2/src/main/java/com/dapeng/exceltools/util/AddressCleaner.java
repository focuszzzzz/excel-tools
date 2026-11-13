package com.dapeng.exceltools.util;

/**
 * 地址清洗工具类
 * 去除干扰符号，用于地址匹配
 */
public class AddressCleaner {
    
    /**
     * 清洗地址，去除所有干扰符号
     * 包括：空格、中英文逗号、中英文感叹号、中英文括号()[]【】、中英文冒号、中英文引号、斜杠/、点·.、句号。、分号;；、尖括号<>
     */
    public static String clean(String address) {
        if (address == null) {
            return "";
        }
        
        return address
            .replaceAll("\\s+", "") // 去除所有空格
            .replaceAll("，", "") // 中文逗号
            .replaceAll(",", "") // 英文逗号
            .replaceAll("！", "") // 中文感叹号
            .replaceAll("!", "") // 英文感叹号
            .replaceAll("\\(", "") // 英文左括号
            .replaceAll("\\)", "") // 英文右括号
            .replaceAll("\\[", "") // 英文左方括号
            .replaceAll("\\]", "") // 英文右方括号
            .replaceAll("【", "") // 中文左方括号
            .replaceAll("】", "") // 中文右方括号
            .replaceAll("：", "") // 中文冒号
            .replaceAll(":", "") // 英文冒号
            .replaceAll("\"", "") // 英文双引号
            .replaceAll("\u201C", "") // 中文左双引号
            .replaceAll("\u201D", "") // 中文右双引号
            .replaceAll("'", "") // 英文单引号
            .replaceAll("\u2018", "") // 中文左单引号
            .replaceAll("\u2019", "") // 中文右单引号
            .replaceAll("/", "") // 斜杠
            .replaceAll("·", "") // 中文点
            .replaceAll("\\.", "") // 英文点
            .replaceAll("。", "") // 中文句号
            .replaceAll(";", "") // 英文分号
            .replaceAll("；", "") // 中文分号
            .replaceAll("<", "") // 左尖括号
            .replaceAll(">", ""); // 右尖括号
    }
}

