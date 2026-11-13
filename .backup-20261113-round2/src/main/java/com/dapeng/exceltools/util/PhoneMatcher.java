package com.dapeng.exceltools.util;

/**
 * 电话匹配工具类
 */
public class PhoneMatcher {
    
    /**
     * 判断两个电话号码是否匹配
     * 完全一致 或 后8位一致
     */
    public static boolean matches(String phone1, String phone2) {
        if (phone1 == null || phone2 == null) {
            return false;
        }
        
        String p1 = phone1.trim();
        String p2 = phone2.trim();
        
        // 完全一致
        if (p1.equals(p2)) {
            return true;
        }
        
        // 后8位一致
        if (p1.length() >= 8 && p2.length() >= 8) {
            String suffix1 = p1.substring(p1.length() - 8);
            String suffix2 = p2.substring(p2.length() - 8);
            if (suffix1.equals(suffix2)) {
                return true;
            }
        }
        
        return false;
    }
}

