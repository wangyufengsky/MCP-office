package com.sonnet.wyf.mcpoffice.office.tool;

import com.sonnet.wyf.mcpoffice.common.util.ToolExecutionTemplate;
import com.sonnet.wyf.mcpoffice.office.service.OfficeConversionService;
import com.sonnet.wyf.mcpoffice.office.service.MarkdownWordService;
import org.springframework.ai.mcp.annotation.McpTool;
import org.springframework.ai.mcp.annotation.McpToolParam;
import org.springframework.stereotype.Component;

@Component
public class OfficeTools {

    private final OfficeConversionService officeConversionService;
    private final MarkdownWordService markdownWordService;

    public OfficeTools(
            OfficeConversionService officeConversionService,
            MarkdownWordService markdownWordService) {
        this.officeConversionService = officeConversionService;
        this.markdownWordService = markdownWordService;
    }

    @McpTool(name = "office_excel_to_markdown", description = "Convert a local Excel file referenced by absolute filePath to a Markdown file in the same directory, then return the generated file path")
    public Object excelToMarkdown(
            @McpToolParam(description = "Absolute local Excel file path", required = true) String filePath,
            @McpToolParam(description = "Optional sheet name", required = false) String sheetName) {
        return ToolExecutionTemplate.execute(
                "office_excel_to_markdown",
                "filePath=" + filePath + ", sheetName=" + sheetName,
                () -> officeConversionService.excelToMarkdown(filePath, sheetName)
        );
    }

    @McpTool(name = "office_pdf_to_markdown", description = "Convert a local PDF file referenced by absolute filePath to a Markdown file in the same directory, then return the generated file path")
    public Object pdfToMarkdown(
            @McpToolParam(description = "Absolute local PDF file path", required = true) String filePath,
            @McpToolParam(description = "Optional start page, 1-based", required = false) Integer startPage,
            @McpToolParam(description = "Optional end page, inclusive", required = false) Integer endPage) {
        return ToolExecutionTemplate.execute(
                "office_pdf_to_markdown",
                "filePath=" + filePath + ", startPage=" + startPage + ", endPage=" + endPage,
                () -> officeConversionService.pdfToMarkdown(filePath, startPage, endPage)
        );
    }

    @McpTool(name = "office_word_to_markdown", description = "Convert a local Word document referenced by absolute filePath to a Markdown file in the same directory, then return the generated file path")
    public Object wordToMarkdown(
            @McpToolParam(description = "Absolute local Word document path", required = true) String filePath) {
        return ToolExecutionTemplate.execute(
                "office_word_to_markdown",
                "filePath=" + filePath,
                () -> officeConversionService.wordToMarkdown(filePath)
        );
    }

    @McpTool(name = "office_markdown_to_word", description = "Convert a local Markdown file referenced by absolute markdownFilePath to a DOCX file in the same directory. Optional templateFilePath uses a local DOCX template. Optional templateName searches similar templates under the project template directory.")
    public Object markdownToWord(
            @McpToolParam(description = "Absolute local markdown file path", required = true) String markdownFilePath,
            @McpToolParam(description = "Optional absolute local DOCX template file path. Takes precedence over templateName when provided.", required = false) String templateFilePath,
            @McpToolParam(description = "Optional common template name to search under the project template directory when templateFilePath is not provided.", required = false) String templateName) {
        return ToolExecutionTemplate.execute(
                "office_markdown_to_word",
                "markdownFilePath=" + markdownFilePath + ", templateFilePath=" + templateFilePath + ", templateName=" + templateName,
                () -> markdownWordService.markdownToWord(markdownFilePath, templateFilePath, templateName)
        );
    }
}
