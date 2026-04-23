package com.sonnet.wyf.mcpoffice.office.service;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertThrows;

import com.sonnet.wyf.mcpoffice.common.exception.ToolException;
import com.sonnet.wyf.mcpoffice.office.config.OfficeProperties;
import com.sonnet.wyf.mcpoffice.office.model.LocalFileMetadata;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.List;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

class LocalPathServiceTest {

    @TempDir
    Path tempDir;

    @Test
    void shouldReadLocalMarkdownMetadata() throws Exception {
        Path file = tempDir.resolve("README.md");
        Files.writeString(file, "# title", StandardCharsets.UTF_8);

        LocalPathService localPathService = new LocalPathService(new OfficeProperties(
                List.of("md", "markdown", "docx"),
                10 * 1024 * 1024,
                tempDir.resolve("storage").toString(),
                tempDir.resolve("template").toString()
        ));

        LocalFileMetadata metadata = localPathService.readMetadata(file.toString(), "md", "markdown");

        assertEquals(file.toAbsolutePath().normalize(), metadata.path());
        assertEquals("README.md", metadata.originalFilename());
        assertEquals(7, metadata.size());
    }

    @Test
    void shouldRejectUnsupportedExtension() throws Exception {
        Path file = tempDir.resolve("report.txt");
        Files.writeString(file, "hello", StandardCharsets.UTF_8);

        LocalPathService localPathService = new LocalPathService(new OfficeProperties(
                List.of("md", "markdown"),
                10 * 1024 * 1024,
                tempDir.resolve("storage").toString(),
                tempDir.resolve("template").toString()
        ));

        ToolException exception = assertThrows(
                ToolException.class,
                () -> localPathService.readMetadata(file.toString(), "md", "markdown")
        );

        assertEquals("Unsupported file extension: txt", exception.getMessage());
    }
}
