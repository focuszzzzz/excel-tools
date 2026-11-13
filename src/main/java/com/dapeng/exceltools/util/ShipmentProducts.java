package com.dapeng.exceltools.util;

import java.math.BigDecimal;
import java.util.*;
import java.util.regex.Pattern;

/** Product names stay exact: punctuation and internal spaces may identify different SKUs. */
public final class ShipmentProducts {
    private static final Pattern ITEM = Pattern.compile("(.+)\\*([0-9]+(?:\\.[0-9]+)?)");
    private final Map<String, BigDecimal> products = new LinkedHashMap<>();
    private boolean unavailable;

    public void add(String product, BigDecimal quantity) {
        if (product == null || product.isBlank() || quantity == null || quantity.signum() <= 0) {
            unavailable = true;
        } else {
            products.merge(product.trim(), quantity, BigDecimal::add);
        }
    }

    public static ShipmentProducts parse(String detail) {
        ShipmentProducts result = new ShipmentProducts();
        if (detail == null || detail.isBlank()) return null;
        for (String part : detail.split("\\+", -1)) {
            var match = ITEM.matcher(part.trim());
            if (!match.matches()) return null;
            result.add(match.group(1), new BigDecimal(match.group(2)));
        }
        return result.unavailable ? null : result;
    }

    public int productCount() { return products.size(); }

    public String singleProductDetail(int quantity) {
        if (products.size() != 1) throw new IllegalStateException("需要单品明细");
        return products.keySet().iterator().next() + "*" + quantity;
    }

    public BigDecimal total() {
        return products.values().stream().reduce(BigDecimal.ZERO, BigDecimal::add);
    }

    public record Check(boolean conflict, String message) {}

    public Check compare(String printedDetails, BigDecimal printedQuantity) {
        ShipmentProducts expected = parse(printedDetails);
        if (unavailable || products.isEmpty() || expected == null
                || printedQuantity == null || printedQuantity.signum() <= 0) {
            return new Check(false, "校验不足：缺少有效商品明细或数量");
        }
        if (expected.total().compareTo(printedQuantity) != 0) {
            return new Check(true, "打单表规格明细合计与商品数量不一致");
        }
        for (var entry : products.entrySet()) {
            BigDecimal expectedQuantity = expected.products.get(entry.getKey());
            if (expectedQuantity == null || entry.getValue().compareTo(expectedQuantity) > 0) {
                return new Check(true, "原订单商品或汇总数量与打单表冲突");
            }
        }
        if (total().compareTo(printedQuantity) < 0) {
            // 用户可能只上传某个商品的原表；已上传明细是打单明细的子集，不等同于错单。
            return new Check(false, "校验不足：原订单仅覆盖部分商品或数量，请确认上传范围");
        }
        return new Check(false, "商品明细及数量一致");
    }
}
