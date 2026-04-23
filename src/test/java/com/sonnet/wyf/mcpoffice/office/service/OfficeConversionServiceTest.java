package com.sonnet.wyf.mcpoffice.office.service;

import static org.junit.jupiter.api.Assertions.assertEquals;
import static org.junit.jupiter.api.Assertions.assertTrue;

import com.sonnet.wyf.mcpoffice.office.model.OutputFileResponse;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.api.io.TempDir;

class OfficeConversionServiceTest {

    @TempDir
    Path tempDir;

    @Test
    void shouldWriteMarkdownNextToExcelSourceFile() throws Exception {
        Path excelFile = tempDir.resolve("report.xlsx");
        try (XSSFWorkbook workbook = new XSSFWorkbook()) {
            var sheet = workbook.createSheet("Sheet1");
            var row = sheet.createRow(0);
            row.createCell(0).setCellValue("name");
            row.createCell(1).setCellValue("value");
            var row2 = sheet.createRow(1);
            row2.createCell(0).setCellValue("a");
            row2.createCell(1).setCellValue(1);
            try (var outputStream = Files.newOutputStream(excelFile)) {
                workbook.write(outputStream);
            }
        }

        OfficeConversionService officeConversionService = new OfficeConversionService(
                new LocalPathService(new com.sonnet.wyf.mcpoffice.office.config.OfficeProperties(
                        java.util.List.of("xls", "xlsx", "pdf", "docx", "md", "markdown"),
                        10 * 1024 * 1024,
                        tempDir.resolve("storage").toString(),
                        tempDir.resolve("template").toString()
                ))
        );

        OutputFileResponse response = officeConversionService.excelToMarkdown(excelFile.toString(), "Sheet1");

        Path outputFile = Path.of(response.outputFilePath());
        assertEquals(tempDir.resolve("report.md"), outputFile);
        assertTrue(Files.exists(outputFile));
        assertTrue(Files.readString(outputFile, StandardCharsets.UTF_8).contains("| name | value |"));
    }
}
