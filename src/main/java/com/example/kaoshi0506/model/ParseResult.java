package com.example.kaoshi0506.model;

import lombok.Data;
import lombok.NoArgsConstructor;
import lombok.AllArgsConstructor;
import lombok.Builder;

import java.util.List;

/**
 * Excel 解析结果
 */
@Data
@NoArgsConstructor
@AllArgsConstructor
@Builder
public class ParseResult {
    /** 识别到的模板类型描述 */
    private String templateType;

    /** 解析出的所有订单行（含错误行） */
    private List<OrderRow> rows;

    /** 总行数 */
    private int totalCount;

    /** 有效行数（无错误） */
    private int validCount;

    /** 错误行数 */
    private int errorCount;
}
