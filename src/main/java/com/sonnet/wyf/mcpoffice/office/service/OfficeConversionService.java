package com.sonnet.wyf.mcpoffice.office.service;

import com.sonnet.wyf.mcpoffice.common.exception.ToolException;
import com.sonnet.wyf.mcpoffice.office.model.LocalFileMetadata;
import com.sonnet.wyf.mcpoffice.office.model.OutputFileResponse;
import java.io.InputStream;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.ArrayList;
import java.util.Collections;
import java.util.List;
import java.util.Locale;
import java.util.Objects;
import java.util.stream.Collectors;
import org.apache.pdfbox.Loader;
import org.apache.pdfbox.pdmodel.PDDocument;
import org.apache.pdfbox.text.PDFTextStripper;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.DataFormatter;
import org.apache.poi.ss.usermodel.FormulaEvaluator;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;
import org.apache.poi.xwpf.usermodel.IBodyElement;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.XWPFParagraph;
import org.apache.poi.xwpf.usermodel.XWPFTable;
import org.apache.poi.xwpf.usermodel.XWPFTableCell;
import org.apache.poi.xwpf.usermodel.XWPFTableRow;
import org.springframework.stereotype.Service;

@Service
public class OfficeConversionService {

    private static final String PDF_TABLE_SPLIT_REGEX = "\\s{2,}|\\t";
    private static final int MIN_TABLE_COLUMNS = 2;
    private static final int MIN_TABLE_ROWS = 2;

    private final LocalPathService localPathService;
    private final DataFormatter dataFormatter = new DataFormatter();

    public OfficeConversionService(LocalPathService localPathService) {
        this.localPathService = localPathService;
    }

    public OutputFileResponse excelToMarkdown(String filePath, String sheetName) {
        LocalFileMetadata metadata = localPathService.readMetadata(filePath, "xls", "xlsx");
        try (InputStream inputStream = localPathService.openStream(filePath, "xls", "xlsx");
             Workbook workbook = WorkbookFactory.create(inputStream)) {
            Sheet sheet = resolveSheet(workbook, sheetName);
            FormulaEvaluator formulaEvaluator = workbook.getCreationHelper().createFormulaEvaluator();
            String markdown = "# " + sheet.getSheetName() + "\n\n" + toExcelMarkdownTable(sheet, formulaEvaluator);
            return buildResponse(metadata, markdown, "md", sheet.getSheetName(), null);
        }
        catch (ToolException ex) {
            throw ex;
        }
        catch (Exception ex) {
            throw new ToolException("Failed to convert Excel to Markdown", ex);
        }
    }

    public OutputFileResponse pdfToMarkdown(String filePath, Integer startPage, Integer endPage) {
        LocalFileMetadata metadata = localPathService.readMetadata(filePath, "pdf");
        try (InputStream inputStream = localPathService.openStream(filePath, "pdf");
             PDDocument document = Loader.loadPDF(inputStream.readAllBytes())) {
            PDFTextStripper stripper = new PDFTextStripper();
            int firstPage = startPage == null || startPage <= 0 ? 1 : startPage;
            int lastPage = endPage == null || endPage <= 0 ? document.getNumberOfPages() : Math.min(endPage, document.getNumberOfPages());
            if (firstPage > lastPage) {
                throw new ToolException("Invalid page range: " + firstPage + "-" + lastPage);
            }
            stripper.setStartPage(firstPage);
            stripper.setEndPage(lastPage);
            stripper.setSortByPosition(true);
            String markdown = toPdfMarkdown(stripper.getText(document));
            return buildResponse(metadata, markdown, "md", null, firstPage + "-" + lastPage);
        }
        catch (ToolException ex) {
            throw ex;
        }
        catch (Exception ex) {
            throw new ToolException("Failed to convert PDF to Markdown", ex);
        }
    }

    public OutputFileResponse wordToMarkdown(String filePath) {
        LocalFileMetadata metadata = localPathService.readMetadata(filePath, "docx");
        try (InputStream inputStream = localPathService.openStream(filePath, "docx");
             XWPFDocument document = new XWPFDocument(inputStream)) {
            StringBuilder markdown = new StringBuilder();
            for (IBodyElement bodyElement : document.getBodyElements()) {
                if (bodyElement instanceof XWPFParagraph paragraph) {
                    appendParagraph(markdown, paragraph);
                }
                else if (bodyElement instanceof XWPFTable table) {
                    appendTable(markdown, table);
                }
            }
            return buildResponse(metadata, sanitize(markdown.toString()), "md", null, null);
        }
        catch (ToolException ex) {
            throw ex;
        }
        catch (Exception ex) {
            throw new ToolException("Failed to convert Word to Markdown", ex);
        }
    }

    private OutputFileResponse buildResponse(LocalFileMetadata metadata, String content, String targetExtension, String sheetName, String pageRange) {
        Path outputPath = localPathService.siblingOutputPath(metadata.path().toString(), targetExtension);
        writeOutputFile(outputPath, content);
        return new OutputFileResponse(outputPath.toString());
    }

    private void writeOutputFile(Path outputPath, String content) {
        try {
            Files.writeString(outputPath, content == null ? "" : content, StandardCharsets.UTF_8);
        }
        catch (Exception ex) {
            throw new ToolException("Failed to write output file: " + outputPath, ex);
        }
    }

    private Sheet resolveSheet(Workbook workbook, String sheetName) {
        if (sheetName == null || sheetName.isBlank()) {
            return workbook.getSheetAt(0);
        }
        Sheet sheet = workbook.getSheet(sheetName);
        if (sheet == null) {
            throw new ToolException("Sheet not found: " + sheetName);
        }
        return sheet;
    }

    private String toExcelMarkdownTable(Sheet sheet, FormulaEvaluator formulaEvaluator) {
        List<List<String>> rows = new ArrayList<>();
        int maxColumns = 0;
        for (Row row : sheet) {
            List<String> cells = new ArrayList<>();
            int lastCell = Math.max(row.getLastCellNum(), 0);
            maxColumns = Math.max(maxColumns, lastCell);
            for (int i = 0; i < lastCell; i++) {
                Cell cell = row.getCell(i, Row.MissingCellPolicy.RETURN_BLANK_AS_NULL);
                cells.add(cell == null ? "" : dataFormatter.formatCellValue(cell, formulaEvaluator));
            }
            rows.add(cells);
        }
        if (rows.isEmpty() || maxColumns == 0) {
            return "";
        }
        int finalMaxColumns = maxColumns;
        List<List<String>> normalizedRows = rows.stream()
                .map(row -> normalizeRow(row, finalMaxColumns))
                .toList();
        return toMarkdownTable(normalizedRows);
    }

    private String toPdfMarkdown(String rawText) {
        List<String> lines = sanitize(rawText).lines().toList();
        StringBuilder markdown = new StringBuilder();
        List<List<String>> tableBuffer = new ArrayList<>();

        for (String line : lines) {
            if (line.isBlank()) {
                flushPdfTable(markdown, tableBuffer);
                if (!markdown.isEmpty() && markdown.charAt(markdown.length() - 1) != '\n') {
                    markdown.append('\n');
                }
                markdown.append('\n');
                continue;
            }

            List<String> cells = splitPdfTableRow(line);
            if (cells.size() >= MIN_TABLE_COLUMNS) {
                if (!tableBuffer.isEmpty() && !isCompatibleTableRow(tableBuffer, cells)) {
                    flushPdfTable(markdown, tableBuffer);
                }
                tableBuffer.add(cells);
                continue;
            }

            flushPdfTable(markdown, tableBuffer);
            markdown.append(formatPdfLine(line)).append('\n');
        }

        flushPdfTable(markdown, tableBuffer);
        return markdown.toString().trim();
    }

    private void flushPdfTable(StringBuilder markdown, List<List<String>> tableBuffer) {
        if (tableBuffer.isEmpty()) {
            return;
        }
        if (tableBuffer.size() < MIN_TABLE_ROWS) {
            for (List<String> row : tableBuffer) {
                markdown.append(formatPdfLine(String.join(" ", row))).append('\n');
            }
            tableBuffer.clear();
            return;
        }
        markdown.append(toMarkdownTable(tableBuffer)).append("\n\n");
        tableBuffer.clear();
    }

    private boolean isCompatibleTableRow(List<List<String>> tableBuffer, List<String> candidateRow) {
        int referenceColumnCount = tableBuffer.get(0).size();
        return Math.abs(referenceColumnCount - candidateRow.size()) <= 1;
    }

    private List<String> splitPdfTableRow(String line) {
        return java.util.Arrays.stream(line.strip().split(PDF_TABLE_SPLIT_REGEX))
                .map(String::trim)
                .filter(part -> !part.isEmpty())
                .toList();
    }

    private String toMarkdownTable(List<List<String>> rows) {
        if (rows.isEmpty()) {
            return "";
        }
        int maxColumns = rows.stream().mapToInt(List::size).max().orElse(0);
        List<String> headers = normalizeRow(rows.get(0), maxColumns);
        StringBuilder markdown = new StringBuilder()
                .append("| ")
                .append(headers.stream().map(this::escapeTableCell).collect(Collectors.joining(" | ")))
                .append(" |\n| ")
                .append(String.join(" | ", Collections.nCopies(maxColumns, "---")))
                .append(" |");
        rows.stream().skip(1)
                .map(row -> normalizeRow(row, maxColumns))
                .forEach(row -> markdown.append("\n| ")
                        .append(row.stream().map(this::escapeTableCell).collect(Collectors.joining(" | ")))
                        .append(" |"));
        return markdown.toString();
    }

    private List<String> normalizeRow(List<String> row, int maxColumns) {
        List<String> normalized = new ArrayList<>(row);
        while (normalized.size() < maxColumns) {
            normalized.add("");
        }
        return normalized;
    }

    private String formatPdfLine(String line) {
        String trimmed = line == null ? "" : line.strip();
        if (trimmed.isBlank()) {
            return "";
        }
        if (trimmed.matches("^[0-9]+[.)].*")) {
            return "- " + trimmed;
        }
        if (trimmed.length() <= 30 && trimmed.equals(trimmed.toUpperCase(Locale.ROOT))) {
            return "## " + trimmed;
        }
        return trimmed;
    }

    private void appendParagraph(StringBuilder markdown, XWPFParagraph paragraph) {
        String text = paragraph.getText();
        if (text == null || text.isBlank()) {
            return;
        }
        String style = paragraph.getStyle();
        if (style != null && style.toLowerCase(Locale.ROOT).contains("heading")) {
            int level = extractHeadingLevel(style);
            markdown.append("#".repeat(level)).append(' ').append(text.strip());
        }
        else if (paragraph.getNumID() != null) {
            markdown.append("- ").append(text.strip());
        }
        else {
            markdown.append(text.strip());
        }
        markdown.append("\n\n");
    }

    private int extractHeadingLevel(String style) {
        String digits = style.replaceAll("\\D", "");
        if (digits.isBlank()) {
            return 1;
        }
        int level = Integer.parseInt(digits);
        return Math.max(1, Math.min(level, 6));
    }

    private void appendTable(StringBuilder markdown, XWPFTable table) {
        List<List<String>> rows = table.getRows().stream()
                .map(XWPFTableRow::getTableCells)
                .map(cells -> cells.stream().map(XWPFTableCell::getText).filter(Objects::nonNull).toList())
                .toList();
        if (!rows.isEmpty()) {
            markdown.append(toMarkdownTable(rows)).append("\n\n");
        }
    }

    private String sanitize(String input) {
        if (input == null || input.isBlank()) {
            return "";
        }
        return input.replace("\r\n", "\n")
                .replace('\r', '\n')
                .lines()
                .map(String::stripTrailing)
                .collect(Collectors.joining("\n"))
                .replaceAll("\n{3,}", "\n\n")
                .trim();
    }

    private String escapeTableCell(String value) {
        if (value == null) {
            return "";
        }
        return value.replace("|", "\\|").replace("\n", "<br/>");
    }

}
