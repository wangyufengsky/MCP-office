package com.sonnet.wyf.mcpoffice.office.model;

public record ExcelMarkdownRequest(
        String filePath,
        String sheetName
) {
}
