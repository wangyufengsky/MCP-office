package com.sonnet.wyf.mcpoffice.office.model;

public record PdfMarkdownRequest(
        String filePath,
        Integer startPage,
        Integer endPage
) {
}
