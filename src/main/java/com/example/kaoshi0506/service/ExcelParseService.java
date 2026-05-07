package com.example.kaoshi0506.service;

import com.example.kaoshi0506.model.OrderRow;
import com.example.kaoshi0506.model.ParseResult;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.springframework.stereotype.Service;
import org.springframework.web.multipart.MultipartFile;

import java.io.IOException;
import java.io.InputStream;
import java.util.*;

/**
 * Excel 多模板解析服务
 *
 * 支持的模板格式：
 *   template1 - 标准格式：第1行表头，Sheet名"订单导入"
 *   template2 - 电商格式：前2行说明，第3行表头，列名含"发货人/收货人"
 *   template3 - 英文表头：Sheet名"Import"，第2行空行
 *   template4 - 分组表头：双行表头（第1行分组，第2行字段），Sheet名"批量下单"
 *   template5 - 多Sheet：含"填写说明"和"订单数据"两个Sheet
 */
@Service
public class ExcelParseService {

    public ParseResult parse(MultipartFile file) throws IOException {
        try (InputStream is = file.getInputStream();
             Workbook workbook = new XSSFWorkbook(is)) {

            // 识别模板类型并选择对应Sheet
            TemplateInfo info = detectTemplate(workbook);
            Sheet sheet = workbook.getSheet(info.sheetName);
            if (sheet == null) {
                sheet = workbook.getSheetAt(0);
            }

            List<OrderRow> rows = parseSheet(sheet, info);

            long validCount = rows.stream().filter(r -> !r.isHasError()).count();
            long errorCount = rows.stream().filter(OrderRow::isHasError).count();

            return ParseResult.builder()
                    .templateType(info.description)
                    .rows(rows)
                    .totalCount(rows.size())
                    .validCount((int) validCount)
                    .errorCount((int) errorCount)
                    .build();
        }
    }

    // -------------------------------------------------------------------------
    // 模板识别
    // -------------------------------------------------------------------------

    private TemplateInfo detectTemplate(Workbook workbook) {
        List<String> sheetNames = new ArrayList<>();
        for (int i = 0; i < workbook.getNumberOfSheets(); i++) {
            sheetNames.add(workbook.getSheetName(i));
        }

        // template5：含"填写说明"Sheet
        if (sheetNames.contains("填写说明")) {
            return new TemplateInfo("template5", "订单数据", 0, ColumnMapping.STANDARD, "多Sheet模板（含填写说明）");
        }

        // template4：Sheet名"批量下单"
        if (sheetNames.contains("批量下单")) {
            return new TemplateInfo("template4", "批量下单", 1, ColumnMapping.GROUPED, "分组表头模板");
        }

        // template3：Sheet名"Import"
        if (sheetNames.contains("Import")) {
            return new TemplateInfo("template3", "Import", 0, ColumnMapping.ENGLISH, "英文表头模板");
        }

        // template1 / template2：检查第一个Sheet的表头行位置
        Sheet firstSheet = workbook.getSheetAt(0);
        String sheetName = workbook.getSheetName(0);

        // template2：第3行（index=2）是表头，且含"发货人"
        Row row2 = firstSheet.getRow(2);
        if (row2 != null) {
            String cell0 = getCellString(row2.getCell(0));
            if (cell0.contains("外部订单号") || cell0.contains("发货人") || cell0.contains("收货人")) {
                return new TemplateInfo("template2", sheetName, 2, ColumnMapping.ECOMMERCE, "电商格式模板（含说明行）");
            }
        }

        // template1：第1行（index=0）是表头
        return new TemplateInfo("template1", sheetName, 0, ColumnMapping.STANDARD, "标准格式模板");
    }

    // -------------------------------------------------------------------------
    // Sheet 解析
    // -------------------------------------------------------------------------

    private List<OrderRow> parseSheet(Sheet sheet, TemplateInfo info) {
        List<OrderRow> result = new ArrayList<>();

        // 找到表头行
        Row headerRow = sheet.getRow(info.headerRowIndex);
        if (headerRow == null) {
            return result;
        }

        // 建立列名 -> 列索引映射
        Map<String, Integer> colIndex = buildColumnIndex(headerRow, info.mapping);

        // 对于 template4 分组表头，实际字段在第二行（headerRowIndex+1）
        if (info.mapping == ColumnMapping.GROUPED) {
            Row fieldRow = sheet.getRow(info.headerRowIndex + 1);
            if (fieldRow != null) {
                colIndex = buildColumnIndex(fieldRow, info.mapping);
            }
        }

        // 数据起始行
        int dataStartRow = info.headerRowIndex + 1;
        if (info.mapping == ColumnMapping.GROUPED) {
            dataStartRow = info.headerRowIndex + 2;
        }
        // template3 第2行是空行，数据从第3行开始
        if (info.mapping == ColumnMapping.ENGLISH) {
            dataStartRow = info.headerRowIndex + 2;
        }

        int dataRowNum = 1;
        for (int i = dataStartRow; i <= sheet.getLastRowNum(); i++) {
            Row row = sheet.getRow(i);
            if (row == null || isRowEmpty(row)) {
                continue;
            }
            OrderRow orderRow = extractRow(row, colIndex, dataRowNum++);
            result.add(orderRow);
        }

        return result;
    }

    /**
     * 根据表头行和列映射规则，建立字段名 -> 列索引的映射
     */
    private Map<String, Integer> buildColumnIndex(Row headerRow, ColumnMapping mapping) {
        Map<String, Integer> index = new HashMap<>();
        for (int c = 0; c <= headerRow.getLastCellNum(); c++) {
            Cell cell = headerRow.getCell(c);
            if (cell == null) continue;
            String header = getCellString(cell).trim();
            String field = mapping.mapHeader(header);
            if (field != null) {
                index.put(field, c);
            }
        }
        return index;
    }

    /**
     * 从一行数据中提取 OrderRow，并做字段校验
     */
    private OrderRow extractRow(Row row, Map<String, Integer> colIndex, int dataRowNum) {
        OrderRow.OrderRowBuilder builder = OrderRow.builder();
        builder.rowIndex(dataRowNum);

        builder.externalCode(getString(row, colIndex, "externalCode"));
        builder.senderName(getString(row, colIndex, "senderName"));
        builder.senderPhone(getString(row, colIndex, "senderPhone"));
        builder.senderAddress(getString(row, colIndex, "senderAddress"));
        builder.receiverName(getString(row, colIndex, "receiverName"));
        builder.receiverPhone(getString(row, colIndex, "receiverPhone"));
        builder.receiverAddress(getString(row, colIndex, "receiverAddress"));
        builder.tempZone(getString(row, colIndex, "tempZone"));
        builder.remark(getString(row, colIndex, "remark"));

        // 重量
        Double weight = getDouble(row, colIndex, "weight");
        builder.weight(weight);

        // 件数
        Integer quantity = getInteger(row, colIndex, "quantity");
        builder.quantity(quantity);

        OrderRow orderRow = builder.build();

        // 校验
        List<String> errors = new ArrayList<>();
        if (isBlank(orderRow.getSenderName()))    errors.add("发件人姓名必填");
        if (isBlank(orderRow.getSenderPhone()))   errors.add("发件人电话必填");
        if (isBlank(orderRow.getSenderAddress())) errors.add("发件人地址必填");
        if (isBlank(orderRow.getReceiverName()))  errors.add("收件人姓名必填");
        if (isBlank(orderRow.getReceiverPhone())) errors.add("收件人电话必填");
        if (isBlank(orderRow.getReceiverAddress())) errors.add("收件人地址必填");
        if (weight == null || weight <= 0)        errors.add("重量必须为正数");
        if (quantity == null || quantity <= 0)    errors.add("件数必须为正整数");
        if (isBlank(orderRow.getTempZone()))      errors.add("温层必填");
        else if (!Set.of("常温", "冷藏", "冷冻").contains(orderRow.getTempZone()))
            errors.add("温层只能为：常温/冷藏/冷冻");

        if (!errors.isEmpty()) {
            orderRow.setHasError(true);
            orderRow.setErrorMessage(String.join("；", errors));
        }

        return orderRow;
    }

    // -------------------------------------------------------------------------
    // 工具方法
    // -------------------------------------------------------------------------

    private String getString(Row row, Map<String, Integer> colIndex, String field) {
        Integer idx = colIndex.get(field);
        if (idx == null) return "";
        Cell cell = row.getCell(idx);
        return getCellString(cell);
    }

    private Double getDouble(Row row, Map<String, Integer> colIndex, String field) {
        Integer idx = colIndex.get(field);
        if (idx == null) return null;
        Cell cell = row.getCell(idx);
        if (cell == null) return null;
        if (cell.getCellType() == CellType.NUMERIC) {
            return cell.getNumericCellValue();
        }
        String s = getCellString(cell).trim();
        try { return Double.parseDouble(s); } catch (NumberFormatException e) { return null; }
    }

    private Integer getInteger(Row row, Map<String, Integer> colIndex, String field) {
        Double d = getDouble(row, colIndex, field);
        if (d == null) return null;
        return d.intValue();
    }

    private String getCellString(Cell cell) {
        if (cell == null) return "";
        return switch (cell.getCellType()) {
            case STRING  -> cell.getStringCellValue().trim();
            case NUMERIC -> {
                double v = cell.getNumericCellValue();
                // 避免整数显示为 1.0
                yield v == Math.floor(v) ? String.valueOf((long) v) : String.valueOf(v);
            }
            case BOOLEAN -> String.valueOf(cell.getBooleanCellValue());
            case FORMULA -> {
                try { yield String.valueOf(cell.getNumericCellValue()); }
                catch (Exception e) { yield cell.getStringCellValue(); }
            }
            default -> "";
        };
    }

    private boolean isRowEmpty(Row row) {
        for (int c = row.getFirstCellNum(); c <= row.getLastCellNum(); c++) {
            Cell cell = row.getCell(c);
            if (cell != null && cell.getCellType() != CellType.BLANK
                    && !getCellString(cell).isEmpty()) {
                return false;
            }
        }
        return true;
    }

    private boolean isBlank(String s) {
        return s == null || s.trim().isEmpty();
    }

    // -------------------------------------------------------------------------
    // 内部数据结构
    // -------------------------------------------------------------------------

    private static class TemplateInfo {
        final String type;
        final String sheetName;
        final int headerRowIndex;
        final ColumnMapping mapping;
        final String description;

        TemplateInfo(String type, String sheetName, int headerRowIndex,
                     ColumnMapping mapping, String description) {
            this.type = type;
            this.sheetName = sheetName;
            this.headerRowIndex = headerRowIndex;
            this.mapping = mapping;
            this.description = description;
        }
    }

    /**
     * 列名映射规则：将各模板的表头文字映射到统一字段名
     */
    enum ColumnMapping {
        STANDARD {
            @Override public String mapHeader(String h) {
                return switch (h) {
                    case "外部编码", "客户单号" -> "externalCode";
                    case "发件人姓名", "发件人" -> "senderName";
                    case "发件人电话", "发件电话" -> "senderPhone";
                    case "发件人地址", "发件地址" -> "senderAddress";
                    case "收件人姓名", "收件人" -> "receiverName";
                    case "收件人电话", "收件电话" -> "receiverPhone";
                    case "收件人地址", "收件地址" -> "receiverAddress";
                    case "重量(kg)", "重量(KG)" -> "weight";
                    case "件数" -> "quantity";
                    case "温层" -> "tempZone";
                    case "备注" -> "remark";
                    default -> null;
                };
            }
        },
        ECOMMERCE {
            @Override public String mapHeader(String h) {
                return switch (h) {
                    case "外部订单号" -> "externalCode";
                    case "发货人" -> "senderName";
                    case "发货电话" -> "senderPhone";
                    case "发货地址" -> "senderAddress";
                    case "收货人" -> "receiverName";
                    case "收货电话" -> "receiverPhone";
                    case "收货地址" -> "receiverAddress";
                    case "重量(kg)" -> "weight";
                    case "数量" -> "quantity";
                    case "温度要求" -> "tempZone";
                    case "附言" -> "remark";
                    default -> null;
                };
            }
        },
        ENGLISH {
            @Override public String mapHeader(String h) {
                return switch (h) {
                    case "Ref Code" -> "externalCode";
                    case "Sender" -> "senderName";
                    case "Sender Tel" -> "senderPhone";
                    case "Sender Address" -> "senderAddress";
                    case "Receiver" -> "receiverName";
                    case "Receiver Tel" -> "receiverPhone";
                    case "Receiver Address" -> "receiverAddress";
                    case "Weight(kg)" -> "weight";
                    case "Qty" -> "quantity";
                    case "Temp Zone" -> "tempZone";
                    case "Note" -> "remark";
                    default -> null;
                };
            }
        },
        GROUPED {
            @Override public String mapHeader(String h) {
                return switch (h) {
                    case "外部编码" -> "externalCode";
                    case "发件人" -> "senderName";
                    case "发件电话" -> "senderPhone";
                    case "发件地址" -> "senderAddress";
                    case "收件人" -> "receiverName";
                    case "收件电话" -> "receiverPhone";
                    case "收件地址" -> "receiverAddress";
                    case "重量(kg)" -> "weight";
                    case "件数" -> "quantity";
                    case "温层" -> "tempZone";
                    case "备注" -> "remark";
                    default -> null;
                };
            }
        };

        public abstract String mapHeader(String header);
    }
}
