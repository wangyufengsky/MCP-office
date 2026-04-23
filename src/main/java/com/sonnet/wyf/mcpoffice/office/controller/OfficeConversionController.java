package com.sonnet.wyf.mcpoffice.office.controller;

import com.sonnet.wyf.mcpoffice.office.model.ExcelMarkdownRequest;
import com.sonnet.wyf.mcpoffice.office.model.MarkdownWordRequest;
import com.sonnet.wyf.mcpoffice.office.model.OutputFileResponse;
import com.sonnet.wyf.mcpoffice.office.model.PdfMarkdownRequest;
import com.sonnet.wyf.mcpoffice.office.model.WordMarkdownRequest;
import com.sonnet.wyf.mcpoffice.office.service.MarkdownWordService;
import com.sonnet.wyf.mcpoffice.office.service.OfficeConversionService;
import org.springframework.web.bind.annotation.PostMapping;
import org.springframework.web.bind.annotation.RequestBody;
import org.springframework.web.bind.annotation.RequestMapping;
import org.springframework.web.bind.annotation.RestController;

@RestController
@RequestMapping("/api/office")
public class OfficeConversionController {

    private final OfficeConversionService officeConversionService;
    private final MarkdownWordService markdownWordService;

    public OfficeConversionController(
            OfficeConversionService officeConversionService,
            MarkdownWordService markdownWordService
    ) {
        this.officeConversionService = officeConversionService;
        this.markdownWordService = markdownWordService;
    }

    @PostMapping("/excel/to-markdown")
    public OutputFileResponse excelToMarkdown(@RequestBody ExcelMarkdownRequest request) {
        return officeConversionService.excelToMarkdown(request.filePath(), request.sheetName());
    }

    @PostMapping("/pdf/to-markdown")
    public OutputFileResponse pdfToMarkdown(@RequestBody PdfMarkdownRequest request) {
        return officeConversionService.pdfToMarkdown(request.filePath(), request.startPage(), request.endPage());
    }

    @PostMapping("/word/to-markdown")
    public OutputFileResponse wordToMarkdown(@RequestBody WordMarkdownRequest request) {
        return officeConversionService.wordToMarkdown(request.filePath());
    }

    @PostMapping("/markdown/to-word")
    public OutputFileResponse markdownToWord(@RequestBody MarkdownWordRequest request) {
        return markdownWordService.markdownToWord(
                request.markdownFilePath(),
                request.templateFilePath(),
                request.templateName()
        );
    }
}
