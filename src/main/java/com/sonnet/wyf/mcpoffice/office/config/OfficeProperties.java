package com.sonnet.wyf.mcpoffice.office.config;

import java.nio.file.Path;
import java.util.LinkedHashSet;
import java.util.List;
import java.util.Set;
import java.util.stream.Collectors;
import org.springframework.boot.context.properties.ConfigurationProperties;

@ConfigurationProperties(prefix = "app.mcp.office")
public record OfficeProperties(
        List<String> allowedExtensions,
        long maxFileSizeBytes,
        String tempDir,
        String templateDir
) {

    public OfficeProperties {
        allowedExtensions = allowedExtensions == null ? List.of("xls", "xlsx", "pdf", "docx", "md", "markdown") : List.copyOf(allowedExtensions);
        maxFileSizeBytes = maxFileSizeBytes <= 0 ? 10 * 1024 * 1024 : maxFileSizeBytes;
        tempDir = tempDir == null || tempDir.isBlank() ? Path.of(System.getProperty("java.io.tmpdir"), "mcp-office").toString() : tempDir;
        templateDir = templateDir == null || templateDir.isBlank() ? "template" : templateDir;
    }

    public Set<String> allowedExtensionSet() {
        return allowedExtensions.stream()
                .map(String::trim)
                .map(String::toLowerCase)
                .collect(Collectors.toCollection(LinkedHashSet::new));
    }

    public Path rootDir() {
        return Path.of(tempDir);
    }

    public Path uploadDir() {
        return rootDir().resolve("uploads");
    }

    public Path resultDir() {
        return rootDir().resolve("results");
    }

    public Path outputDir() {
        return rootDir().resolve("outputs");
    }

    public Path templateDirPath() {
        return Path.of(templateDir);
    }

}
