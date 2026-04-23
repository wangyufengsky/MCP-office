package com.sonnet.wyf.mcpoffice.office.service;

import com.sonnet.wyf.mcpoffice.common.exception.ToolException;
import com.sonnet.wyf.mcpoffice.office.config.OfficeProperties;
import com.sonnet.wyf.mcpoffice.office.model.LocalFileMetadata;
import com.sonnet.wyf.mcpoffice.office.model.OutputFileResponse;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.util.ArrayList;
import java.util.Comparator;
import java.util.List;
import java.util.Locale;
import java.util.Objects;
import java.util.regex.Matcher;
import java.util.regex.Pattern;
import java.util.stream.Stream;
import org.apache.poi.xwpf.usermodel.ParagraphAlignment;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.XWPFParagraph;
import org.apache.poi.xwpf.usermodel.XWPFRun;
import org.apache.poi.xwpf.usermodel.XWPFTable;
import org.apache.poi.xwpf.usermodel.XWPFTableRow;
import org.apache.poi.xwpf.usermodel.XWPFStyle;
import org.apache.poi.xwpf.usermodel.XWPFStyles;
import org.springframework.stereotype.Service;

@Service
public class MarkdownWordService {

    private static final Pattern HEADING_PATTERN = Pattern.compile("^(#{1,6})\\s+(.*\\S)\\s*$");
    private static final Pattern BULLET_PATTERN = Pattern.compile("^[-*+]\\s+(.*\\S)\\s*$");
    private static final Pattern ORDERED_PATTERN = Pattern.compile("^\\d+[.)]\\s+(.*\\S)\\s*$");
    private static final Pattern INLINE_PATTERN = Pattern.compile("(\\*\\*|__)(.+?)\\1|(`)(.+?)`|\\[(.+?)]\\((.+?)\\)|(\\*|_)(.+?)\\7");
    private static final List<String> TEMPLATE_EXTENSIONS = List.of("docx");

    private final LocalPathService localPathService;
    private final OfficeProperties officeProperties;

    public MarkdownWordService(LocalPathService localPathService, OfficeProperties officeProperties) {
        this.localPathService = localPathService;
        this.officeProperties = officeProperties;
    }

    public OutputFileResponse markdownToWord(String markdownFilePath, String templateFilePath, String templateName) {
        LocalFileMetadata markdownMetadata = localPathService.readMetadata(markdownFilePath, "md", "markdown");
        TemplateSource templateSource = resolveTemplateSource(templateFilePath, templateName);
        String markdown = readMarkdown(markdownMetadata.path().toString());
        Path outputPath = localPathService.siblingOutputPath(markdownMetadata.path().toString(), "docx");

        try (XWPFDocument document = createDocument(templateSource)) {
            clearDocumentBody(document);
            StyleContext styleContext = StyleContext.from(document);
            renderMarkdown(document, parseMarkdown(markdown), styleContext);

            ByteArrayOutputStream outputStream = new ByteArrayOutputStream();
            document.write(outputStream);
            Files.write(outputPath, outputStream.toByteArray());
            return new OutputFileResponse(outputPath.toString());
        }
        catch (ToolException ex) {
            throw ex;
        }
        catch (Exception ex) {
            throw new ToolException("Failed to convert Markdown to Word", ex);
        }
    }

    private String readMarkdown(String markdownFilePath) {
        try (InputStream inputStream = localPathService.openStream(markdownFilePath, "md", "markdown")) {
            return new String(inputStream.readAllBytes(), StandardCharsets.UTF_8);
        }
        catch (ToolException ex) {
            throw ex;
        }
        catch (Exception ex) {
            throw new ToolException("Failed to read markdown file: " + markdownFilePath, ex);
        }
    }

    private XWPFDocument createDocument(TemplateSource templateSource) throws IOException {
        if (templateSource == null) {
            return new XWPFDocument();
        }
        try (InputStream inputStream = Files.newInputStream(templateSource.path())) {
            return new XWPFDocument(inputStream);
        }
    }

    private void clearDocumentBody(XWPFDocument document) {
        while (!document.getBodyElements().isEmpty()) {
            document.removeBodyElement(0);
        }
    }

    private TemplateSource resolveTemplateSource(String templateFilePath, String templateName) {
        if (templateFilePath != null && !templateFilePath.isBlank()) {
            LocalFileMetadata metadata = localPathService.readMetadata(templateFilePath, "docx");
            return new TemplateSource(metadata.originalFilename(), metadata.path());
        }
        if (templateName == null || templateName.isBlank()) {
            return null;
        }

        Path templateRoot = officeProperties.templateDirPath().toAbsolutePath().normalize();
        if (!Files.exists(templateRoot) || !Files.isDirectory(templateRoot)) {
            throw new ToolException("Template directory not found: " + templateRoot);
        }

        String expected = normalizeTemplateName(templateName);
        try (Stream<Path> stream = Files.walk(templateRoot)) {
            return stream
                    .filter(Files::isRegularFile)
                    .filter(this::isSupportedTemplateFile)
                    .map(path -> new TemplateCandidate(path, similarityScore(expected, normalizeTemplateName(stripExtension(path.getFileName().toString())))))
                    .filter(candidate -> candidate.score() > 0.45d)
                    .max(Comparator.comparingDouble(TemplateCandidate::score))
                    .map(candidate -> new TemplateSource(candidate.path().getFileName().toString(), candidate.path()))
                    .orElseThrow(() -> new ToolException("未找到相应模版: " + templateName));
        }
        catch (ToolException ex) {
            throw ex;
        }
        catch (Exception ex) {
            throw new ToolException("Failed to search template directory", ex);
        }
    }

    private boolean isSupportedTemplateFile(Path path) {
        String extension = extensionOf(path.getFileName().toString());
        return TEMPLATE_EXTENSIONS.contains(extension);
    }

    private String toOutputFilename(String markdownFilename) {
        return stripExtension(markdownFilename) + ".docx";
    }

    private String stripExtension(String filename) {
        int dotIndex = filename == null ? -1 : filename.lastIndexOf('.');
        return dotIndex <= 0 ? Objects.requireNonNullElse(filename, "document") : filename.substring(0, dotIndex);
    }

    private String extensionOf(String filename) {
        int dotIndex = filename == null ? -1 : filename.lastIndexOf('.');
        if (dotIndex < 0 || dotIndex == filename.length() - 1) {
            return "";
        }
        return filename.substring(dotIndex + 1).toLowerCase(Locale.ROOT);
    }

    private String normalizeTemplateName(String value) {
        return value == null ? "" : value.toLowerCase(Locale.ROOT).replaceAll("[^a-z0-9\\u4e00-\\u9fa5]+", "");
    }

    private double similarityScore(String left, String right) {
        if (left.isBlank() || right.isBlank()) {
            return 0d;
        }
        if (left.equals(right)) {
            return 1d;
        }
        if (left.contains(right) || right.contains(left)) {
            return (double) Math.min(left.length(), right.length()) / Math.max(left.length(), right.length());
        }
        int distance = levenshteinDistance(left, right);
        int maxLength = Math.max(left.length(), right.length());
        return maxLength == 0 ? 1d : 1d - ((double) distance / maxLength);
    }

    private int levenshteinDistance(String left, String right) {
        int[] previous = new int[right.length() + 1];
        int[] current = new int[right.length() + 1];
        for (int j = 0; j <= right.length(); j++) {
            previous[j] = j;
        }
        for (int i = 1; i <= left.length(); i++) {
            current[0] = i;
            for (int j = 1; j <= right.length(); j++) {
                int substitutionCost = left.charAt(i - 1) == right.charAt(j - 1) ? 0 : 1;
                current[j] = Math.min(
                        Math.min(current[j - 1] + 1, previous[j] + 1),
                        previous[j - 1] + substitutionCost
                );
            }
            int[] swap = previous;
            previous = current;
            current = swap;
        }
        return previous[right.length()];
    }

    private List<MarkdownBlock> parseMarkdown(String markdown) {
        List<MarkdownBlock> blocks = new ArrayList<>();
        List<String> lines = sanitize(markdown).lines().toList();
        List<String> paragraphBuffer = new ArrayList<>();

        for (int i = 0; i < lines.size(); i++) {
            String line = lines.get(i);
            if (line.isBlank()) {
                flushParagraph(blocks, paragraphBuffer);
                continue;
            }

            Matcher headingMatcher = HEADING_PATTERN.matcher(line);
            if (headingMatcher.matches()) {
                flushParagraph(blocks, paragraphBuffer);
                blocks.add(new HeadingBlock(headingMatcher.group(1).length(), headingMatcher.group(2).trim()));
                continue;
            }

            Matcher bulletMatcher = BULLET_PATTERN.matcher(line);
            if (bulletMatcher.matches()) {
                flushParagraph(blocks, paragraphBuffer);
                blocks.add(new ListItemBlock(false, bulletMatcher.group(1).trim()));
                continue;
            }

            Matcher orderedMatcher = ORDERED_PATTERN.matcher(line);
            if (orderedMatcher.matches()) {
                flushParagraph(blocks, paragraphBuffer);
                blocks.add(new ListItemBlock(true, orderedMatcher.group(1).trim()));
                continue;
            }

            if (isTableLine(line)) {
                flushParagraph(blocks, paragraphBuffer);
                List<List<String>> rows = new ArrayList<>();
                while (i < lines.size() && isTableLine(lines.get(i))) {
                    List<String> cells = parseTableRow(lines.get(i));
                    if (!isSeparatorRow(cells)) {
                        rows.add(cells);
                    }
                    i++;
                }
                i--;
                if (!rows.isEmpty()) {
                    blocks.add(new TableBlock(rows));
                }
                continue;
            }

            paragraphBuffer.add(line.trim());
        }

        flushParagraph(blocks, paragraphBuffer);
        return blocks;
    }

    private void flushParagraph(List<MarkdownBlock> blocks, List<String> paragraphBuffer) {
        if (paragraphBuffer.isEmpty()) {
            return;
        }
        blocks.add(new ParagraphBlock(String.join(" ", paragraphBuffer)));
        paragraphBuffer.clear();
    }

    private boolean isTableLine(String line) {
        String trimmed = line.trim();
        return trimmed.startsWith("|") && trimmed.endsWith("|") && trimmed.length() >= 2;
    }

    private List<String> parseTableRow(String line) {
        String trimmed = line.trim();
        String content = trimmed.substring(1, trimmed.length() - 1);
        String[] parts = content.split("\\|", -1);
        List<String> cells = new ArrayList<>(parts.length);
        for (String part : parts) {
            cells.add(part.trim());
        }
        return cells;
    }

    private boolean isSeparatorRow(List<String> cells) {
        return !cells.isEmpty() && cells.stream().allMatch(cell -> cell.matches(":?-{3,}:?"));
    }

    private void renderMarkdown(XWPFDocument document, List<MarkdownBlock> blocks, StyleContext styleContext) {
        int[] headingCounters = new int[6];
        boolean titleUsed = false;

        for (MarkdownBlock block : blocks) {
            if (block instanceof HeadingBlock headingBlock) {
                XWPFParagraph paragraph = document.createParagraph();
                String numberedText = buildHeadingNumber(headingBlock.level(), headingCounters) + " " + simplifyInlineMarkdown(headingBlock.text());
                if (!titleUsed && headingBlock.level() == 1 && styleContext.titleStyleId() != null) {
                    paragraph.setStyle(styleContext.titleStyleId());
                    titleUsed = true;
                }
                else if (styleContext.headingStyleId(headingBlock.level()) != null) {
                    paragraph.setStyle(styleContext.headingStyleId(headingBlock.level()));
                }
                else if (styleContext.bodyStyleId() != null) {
                    paragraph.setStyle(styleContext.bodyStyleId());
                }
                XWPFRun run = paragraph.createRun();
                run.setText(numberedText);
                if (paragraph.getStyle() == null) {
                    run.setBold(true);
                }
            }
            else if (block instanceof ParagraphBlock paragraphBlock) {
                XWPFParagraph paragraph = document.createParagraph();
                if (styleContext.bodyStyleId() != null) {
                    paragraph.setStyle(styleContext.bodyStyleId());
                }
                appendInlineRuns(paragraph, paragraphBlock.text());
            }
            else if (block instanceof ListItemBlock listItemBlock) {
                XWPFParagraph paragraph = document.createParagraph();
                if (styleContext.bodyStyleId() != null) {
                    paragraph.setStyle(styleContext.bodyStyleId());
                }
                appendInlineRuns(paragraph, (listItemBlock.ordered() ? "1. " : "• ") + listItemBlock.text());
            }
            else if (block instanceof TableBlock tableBlock) {
                renderTable(document, tableBlock);
            }
        }
    }

    private void renderTable(XWPFDocument document, TableBlock tableBlock) {
        List<List<String>> rows = tableBlock.rows();
        if (rows.isEmpty()) {
            return;
        }
        int columnCount = rows.stream().mapToInt(List::size).max().orElse(0);
        XWPFTable table = document.createTable(rows.size(), Math.max(columnCount, 1));
        for (int rowIndex = 0; rowIndex < rows.size(); rowIndex++) {
            XWPFTableRow row = table.getRow(rowIndex);
            List<String> cells = rows.get(rowIndex);
            for (int columnIndex = 0; columnIndex < columnCount; columnIndex++) {
                String cellText = columnIndex < cells.size() ? simplifyInlineMarkdown(cells.get(columnIndex)) : "";
                row.getCell(columnIndex).removeParagraph(0);
                XWPFParagraph paragraph = row.getCell(columnIndex).addParagraph();
                if (rowIndex == 0) {
                    paragraph.setAlignment(ParagraphAlignment.CENTER);
                }
                XWPFRun run = paragraph.createRun();
                run.setText(cellText);
                if (rowIndex == 0) {
                    run.setBold(true);
                }
            }
        }
    }

    private String buildHeadingNumber(int level, int[] headingCounters) {
        headingCounters[level - 1]++;
        for (int i = level; i < headingCounters.length; i++) {
            headingCounters[i] = 0;
        }
        StringBuilder builder = new StringBuilder();
        for (int i = 0; i < level; i++) {
            if (headingCounters[i] == 0) {
                break;
            }
            if (!builder.isEmpty()) {
                builder.append('.');
            }
            builder.append(headingCounters[i]);
        }
        return builder.toString();
    }

    private void appendInlineRuns(XWPFParagraph paragraph, String text) {
        String source = text == null ? "" : text;
        Matcher matcher = INLINE_PATTERN.matcher(source);
        int cursor = 0;
        while (matcher.find()) {
            appendPlainRun(paragraph, source.substring(cursor, matcher.start()));
            if (matcher.group(2) != null) {
                XWPFRun run = paragraph.createRun();
                run.setBold(true);
                run.setText(matcher.group(2));
            }
            else if (matcher.group(4) != null) {
                XWPFRun run = paragraph.createRun();
                run.setFontFamily("Courier New");
                run.setText(matcher.group(4));
            }
            else if (matcher.group(5) != null) {
                appendPlainRun(paragraph, matcher.group(5) + " (" + matcher.group(6) + ")");
            }
            else if (matcher.group(8) != null) {
                XWPFRun run = paragraph.createRun();
                run.setItalic(true);
                run.setText(matcher.group(8));
            }
            cursor = matcher.end();
        }
        appendPlainRun(paragraph, source.substring(cursor));
    }

    private void appendPlainRun(XWPFParagraph paragraph, String text) {
        if (text == null || text.isEmpty()) {
            return;
        }
        paragraph.createRun().setText(text);
    }

    private String simplifyInlineMarkdown(String text) {
        if (text == null || text.isBlank()) {
            return "";
        }
        return text
                .replaceAll("\\[(.+?)]\\((.+?)\\)", "$1 ($2)")
                .replaceAll("(\\*\\*|__)(.+?)\\1", "$2")
                .replaceAll("(`)(.+?)`", "$2")
                .replaceAll("(\\*|_)(.+?)\\1", "$2")
                .trim();
    }

    private String sanitize(String input) {
        if (input == null || input.isBlank()) {
            return "";
        }
        return input.replace("\r\n", "\n")
                .replace('\r', '\n')
                .replace('\t', ' ')
                .lines()
                .map(String::stripTrailing)
                .reduce((left, right) -> left + "\n" + right)
                .orElse("")
                .trim();
    }

    private record TemplateSource(String displayName, Path path) {
    }

    private record TemplateCandidate(Path path, double score) {
    }

    private sealed interface MarkdownBlock permits HeadingBlock, ParagraphBlock, ListItemBlock, TableBlock {
    }

    private record HeadingBlock(int level, String text) implements MarkdownBlock {
    }

    private record ParagraphBlock(String text) implements MarkdownBlock {
    }

    private record ListItemBlock(boolean ordered, String text) implements MarkdownBlock {
    }

    private record TableBlock(List<List<String>> rows) implements MarkdownBlock {
    }

    private record StyleContext(String titleStyleId, String bodyStyleId, List<String> headingStyleIds) {

        private static StyleContext from(XWPFDocument document) {
            XWPFStyles styles = document.getStyles();
            if (styles == null) {
                return new StyleContext(null, null, new ArrayList<>(java.util.Collections.nCopies(6, null)));
            }
            List<String> headingIds = new ArrayList<>(6);
            for (int level = 1; level <= 6; level++) {
                headingIds.add(findStyleId(styles, "Heading" + level, "heading " + level, "标题 " + level));
            }
            return new StyleContext(
                    findStyleId(styles, "Title", "title", "标题"),
                    findStyleId(styles, "Normal", "normal", "正文"),
                    headingIds
            );
        }

        private String headingStyleId(int level) {
            if (level <= 0 || level > headingStyleIds.size()) {
                return null;
            }
            return headingStyleIds.get(level - 1);
        }

        private static String findStyleId(XWPFStyles styles, String... candidates) {
            for (String candidate : candidates) {
                XWPFStyle style = styles.getStyle(candidate);
                if (style != null) {
                    return style.getStyleId();
                }
                XWPFStyle styleWithName = styles.getStyleWithName(candidate);
                if (styleWithName != null) {
                    return styleWithName.getStyleId();
                }
            }
            return styles.getStyles().stream()
                    .filter(Objects::nonNull)
                    .filter(style -> {
                        String styleId = style.getStyleId();
                        String styleName = style.getName();
                        for (String candidate : candidates) {
                            if (candidate.equalsIgnoreCase(styleId) || (styleName != null && candidate.equalsIgnoreCase(styleName))) {
                                return true;
                            }
                        }
                        return false;
                    })
                    .map(XWPFStyle::getStyleId)
                    .findFirst()
                    .orElse(null);
        }
    }
}
