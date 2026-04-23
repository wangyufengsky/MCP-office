package com.sonnet.wyf.mcpoffice.office.model;

public record MarkdownWordRequest(
        String markdownFilePath,
        String templateFilePath,
        String templateName
) {
}
