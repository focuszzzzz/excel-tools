package com.dapeng.exceltools.util;

/**
 * 字符串清洗工具类
 * 去除空格等特殊符号
 */
public class StringCleaner {
    
    /**
     * 清洗字符串，去除所有空格和特殊符号
     * 包括：空格、中英文逗号、中英文感叹号、中英文括号()[]【】、中英文冒号、中英文引号、斜杠/、点·.、句号。、分号;；、尖括号<>
     */
    public static String clean(String str) {
        if (str == null) {
            return "";
        }
        
        return str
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
    
    /**
     * 仅去除左右空格
     */
    public static String trim(String str) {
        return str == null ? "" : str.trim();
    }
    
    /**
     * 清洗字符串，只保留汉字、字母和数字
     * 剔除所有标点符号、特殊字符、全角/半角空格及换行符
     * 用于生成唯一识别码
     */
    public static String cleanForUniqueCode(String str) {
        if (str == null) {
            return "";
        }
        
        // 使用正则表达式，只保留汉字、字母和数字
        // \u4e00-\u9fa5 是汉字的Unicode范围
        // a-zA-Z0-9 是字母和数字
        return str.replaceAll("[^\\u4e00-\\u9fa5a-zA-Z0-9]", "");
    }
}

