package com.example.kaoshi0506.model;

import lombok.Data;
import lombok.NoArgsConstructor;
import lombok.AllArgsConstructor;
import lombok.Builder;

/**
 * 统一的订单数据模型，所有模板解析后映射到此结构
 */
@Data
@NoArgsConstructor
@AllArgsConstructor
@Builder
public class OrderRow {
    /** 行号（从1开始，对应Excel数据行） */
    private int rowIndex;

    /** 外部编码 / 客户单号（选填） */
    private String externalCode;

    /** 发件人姓名 */
    private String senderName;

    /** 发件人电话 */
    private String senderPhone;

    /** 发件人地址 */
    private String senderAddress;

    /** 收件人姓名 */
    private String receiverName;

    /** 收件人电话 */
    private String receiverPhone;

    /** 收件人地址 */
    private String receiverAddress;

    /** 重量(kg) */
    private Double weight;

    /** 件数 */
    private Integer quantity;

    /** 温层：常温 / 冷藏 / 冷冻 */
    private String tempZone;

    /** 备注 */
    private String remark;

    /** 该行是否有校验错误 */
    private boolean hasError;

    /** 错误信息描述 */
    private String errorMessage;
}
