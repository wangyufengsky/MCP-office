package com.sonnet.wyf.mcpoffice.office.service;

import com.sonnet.wyf.mcpoffice.common.exception.ToolException;
import com.sonnet.wyf.mcpoffice.office.config.OfficeProperties;
import com.sonnet.wyf.mcpoffice.office.model.LocalFileMetadata;
import java.io.InputStream;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.StandardOpenOption;
import java.util.List;
import java.util.Locale;
import org.springframework.stereotype.Service;

@Service
public class LocalPathService {

    private final OfficeProperties officeProperties;

    public LocalPathService(OfficeProperties officeProperties) {
        this.officeProperties = officeProperties;
    }

    public LocalFileMetadata readMetadata(String absolutePath, String... allowedExtensions) {
        Path path = normalizeAbsolutePath(absolutePath, true);
        String extension = extensionOf(path);
        validateExtension(extension, allowedExtensions);

        try {
            long size = Files.size(path);
            if (size > officeProperties.maxFileSizeBytes()) {
                throw new ToolException("File exceeds max size limit: " + officeProperties.maxFileSizeBytes());
            }
            return new LocalFileMetadata(
                    path,
                    path.getFileName().toString(),
                    Files.probeContentType(path),
                    size,
                    extension
            );
        }
        catch (Exception ex) {
            throw new ToolException("Failed to read local file metadata: " + path, ex);
        }
    }

    public InputStream openStream(String absolutePath, String... allowedExtensions) {
        LocalFileMetadata metadata = readMetadata(absolutePath, allowedExtensions);
        try {
            return Files.newInputStream(metadata.path(), StandardOpenOption.READ);
        }
        catch (Exception ex) {
            throw new ToolException("Failed to open local file: " + metadata.path(), ex);
        }
    }

    public Path prepareOutputPath(String absolutePath, String fallbackFilename) {
        Path path;
        if (absolutePath == null || absolutePath.isBlank()) {
            path = officeProperties.outputDir().resolve(fallbackFilename);
        }
        else {
            path = normalizeAbsolutePath(absolutePath, false);
        }

        validateExtension(extensionOf(path), "docx");
        try {
            Path parent = path.getParent();
            if (parent == null) {
                throw new ToolException("Output file path must include a parent directory: " + path);
            }
            Files.createDirectories(parent);
            return path;
        }
        catch (ToolException ex) {
            throw ex;
        }
        catch (Exception ex) {
            throw new ToolException("Failed to prepare output path: " + path, ex);
        }
    }

    public Path siblingOutputPath(String sourceFilePath, String newExtension) {
        Path sourcePath = normalizeAbsolutePath(sourceFilePath, true);
        Path parent = sourcePath.getParent();
        if (parent == null) {
            throw new ToolException("Source file path must include a parent directory: " + sourcePath);
        }

        String filename = sourcePath.getFileName().toString();
        int dotIndex = filename.lastIndexOf('.');
        String baseName = dotIndex <= 0 ? filename : filename.substring(0, dotIndex);
        String normalizedExtension = newExtension == null ? "" : newExtension.strip();
        if (normalizedExtension.startsWith(".")) {
            normalizedExtension = normalizedExtension.substring(1);
        }
        if (normalizedExtension.isBlank()) {
            throw new ToolException("Output file extension is required");
        }

        Path outputPath = parent.resolve(baseName + "." + normalizedExtension).normalize();
        try {
            Files.createDirectories(parent);
            return outputPath;
        }
        catch (Exception ex) {
            throw new ToolException("Failed to prepare output path: " + outputPath, ex);
        }
    }

    private Path normalizeAbsolutePath(String absolutePath, boolean mustExist) {
        if (absolutePath == null || absolutePath.isBlank()) {
            throw new ToolException("Absolute file path is required");
        }
        Path rawPath = Path.of(absolutePath);
        if (!rawPath.isAbsolute()) {
            throw new ToolException("Only absolute file paths are supported: " + absolutePath);
        }
        Path path = rawPath.normalize();
        if (mustExist && (!Files.exists(path) || !Files.isRegularFile(path))) {
            throw new ToolException("Local file not found: " + path);
        }
        return path;
    }

    private void validateExtension(String extension, String... allowedExtensions) {
        List<String> candidates = allowedExtensions == null || allowedExtensions.length == 0
                ? List.copyOf(officeProperties.allowedExtensionSet())
                : java.util.Arrays.stream(allowedExtensions).map(value -> value.toLowerCase(Locale.ROOT)).toList();
        if (!candidates.contains(extension)) {
            throw new ToolException("Unsupported file extension: " + extension);
        }
    }

    private String extensionOf(Path path) {
        String filename = path == null || path.getFileName() == null ? "" : path.getFileName().toString();
        int dotIndex = filename.lastIndexOf('.');
        if (dotIndex < 0 || dotIndex == filename.length() - 1) {
            throw new ToolException("File extension is required: " + filename);
        }
        return filename.substring(dotIndex + 1).toLowerCase(Locale.ROOT);
    }
}
