package com.dapeng.exceltools.util;

import java.text.Normalizer;
import java.util.List;
import java.util.regex.Pattern;

/** 匹配时兼容拼多多的标点过滤，同时保留字段边界和数字分段，避免不同门牌清洗后相同。 */
public record OrderIdentity(String name, String phone, String address, List<String> numbers) {
    private static final Pattern DIGITS = Pattern.compile("[0-9]+");

    public static String normalize(String text) {
        return Normalizer.normalize(text == null ? "" : text, Normalizer.Form.NFKC);
    }

    public static String clean(String text) {
        return StringCleaner.cleanForUniqueCode(normalize(text));
    }

    public static List<String> numbers(String address) {
        return DIGITS.matcher(normalize(address)).results().map(r -> r.group()).toList();
    }

    public static OrderIdentity of(String name, String phone, String address) {
        return new OrderIdentity(clean(name), clean(phone), clean(address), numbers(address));
    }

    public boolean complete() {
        return !name.isEmpty() && !phone.isEmpty() && !address.isEmpty();
    }
}
