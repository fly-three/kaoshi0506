package com.example.kaoshi0506.controller;

import com.example.kaoshi0506.model.ParseResult;
import com.example.kaoshi0506.service.ExcelParseService;
import org.springframework.http.ResponseEntity;
import org.springframework.web.bind.annotation.*;
import org.springframework.web.multipart.MultipartFile;

import java.io.IOException;
import java.util.Map;

@RestController
@RequestMapping("/api/orders")
public class OrderController {

    private final ExcelParseService excelParseService;

    public OrderController(ExcelParseService excelParseService) {
        this.excelParseService = excelParseService;
    }

    /**
     * 上传并解析 Excel 文件
     * POST /api/orders/parse
     */
    @PostMapping("/parse")
    public ResponseEntity<?> parseExcel(@RequestParam("file") MultipartFile file) {
        if (file.isEmpty()) {
            return ResponseEntity.badRequest().body(Map.of("error", "请选择文件"));
        }

        String filename = file.getOriginalFilename();
        if (filename == null || (!filename.endsWith(".xlsx") && !filename.endsWith(".xls"))) {
            return ResponseEntity.badRequest().body(Map.of("error", "只支持 .xlsx 或 .xls 格式"));
        }

        try {
            ParseResult result = excelParseService.parse(file);
            return ResponseEntity.ok(result);
        } catch (IOException e) {
            return ResponseEntity.internalServerError()
                    .body(Map.of("error", "文件解析失败：" + e.getMessage()));
        }
    }
}
