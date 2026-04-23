package com.sonnet.wyf.mcpoffice.office.service;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertThrows;
import static org.junit.jupiter.api.Assertions.assertTrue;

import com.sonnet.wyf.mcpoffice.common.exception.ToolException;
import com.sonnet.wyf.mcpoffice.office.config.OfficeProperties;
import com.sonnet.wyf.mcpoffice.office.model.OutputFileResponse;
import java.io.InputStream;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.List;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

class MarkdownWordServiceTest {

    @TempDir
    Path tempDir;

    @Test
    void shouldNumberHeadingsInGeneratedDocx() throws Exception {
        OfficeProperties properties = new OfficeProperties(
                List.of("md", "markdown", "docx"),
                10 * 1024 * 1024,
                tempDir.resolve("storage").toString(),
                tempDir.resolve("template").toString()
        );
        Files.createDirectories(properties.templateDirPath());

        LocalPathService localPathService = new LocalPathService(properties);
        MarkdownWordService markdownWordService = new MarkdownWordService(localPathService, properties);

        Path markdownFile = tempDir.resolve("outline.md");
        Files.writeString(markdownFile, "# 项目概述\n\n## 范围说明\n\n正文内容", StandardCharsets.UTF_8);

        OutputFileResponse response = markdownWordService.markdownToWord(markdownFile.toString(), null, null);

        try (InputStream inputStream = Files.newInputStream(Path.of(response.outputFilePath()));
             XWPFDocument document = new XWPFDocument(inputStream)) {
            List<String> paragraphs = document.getParagraphs().stream()
                    .map(paragraph -> paragraph.getText())
                    .filter(text -> text != null && !text.isBlank())
                    .toList();

            assertEquals("1 项目概述", paragraphs.getFirst());
            assertEquals("1.1 范围说明", paragraphs.get(1));
            assertEquals("正文内容", paragraphs.get(2));
        }
    }

    @Test
    void shouldFailWhenNamedTemplateCannotBeFound() throws Exception {
        OfficeProperties properties = new OfficeProperties(
                List.of("md", "markdown", "docx"),
                10 * 1024 * 1024,
                tempDir.resolve("storage").toString(),
                tempDir.resolve("template").toString()
        );
        Files.createDirectories(properties.templateDirPath());

        LocalPathService localPathService = new LocalPathService(properties);
        MarkdownWordService markdownWordService = new MarkdownWordService(localPathService, properties);

        Path markdownFile = tempDir.resolve("outline.md");
        Files.writeString(markdownFile, "# 项目概述", StandardCharsets.UTF_8);

        ToolException exception = assertThrows(
                ToolException.class,
                () -> markdownWordService.markdownToWord(markdownFile.toString(), null, "不存在的模板")
        );

        assertTrue(exception.getMessage().contains("未找到相应模版"));
    }
}
