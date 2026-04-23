package com.sonnet.wyf.mcpoffice.office.model;

import java.nio.file.Path;

public record LocalFileMetadata(
        Path path,
        String originalFilename,
        String contentType,
        long size,
        String extension
) {
}
