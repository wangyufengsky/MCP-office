# MCP-office

一个基于 Spring Boot 4 + Spring AI MCP Server 的本地 Office 文档转换服务。

项目现在只保留本地部署语义：请求仍然走 HTTP / MCP，但所有输入都必须是本地绝对路径。服务直接读取本地文件，在原文件所在目录生成转换后的文件，响应只返回生成文件的绝对路径，不再返回文件内容，也不再支持上传、下载、`fileId`、`resultId` 这类远程中转模型。

## 功能

- 将本地 Word 文档转换为同目录下的 Markdown 文件
- 将本地 PDF 指定页范围转换为同目录下的 Markdown 文件
- 将本地 Excel 指定工作表转换为同目录下的 Markdown 文件
- 将本地 Markdown 转换为同目录下的 Word (`docx`) 文件
- 支持通过模板文件绝对路径或模板名称生成 Word 文档
- 对输入文件扩展名做白名单校验

## MCP 工具列表

- `office_word_to_markdown(filePath)`
- `office_pdf_to_markdown(filePath, startPage, endPage)`
- `office_excel_to_markdown(filePath, sheetName)`
- `office_markdown_to_word(markdownFilePath, templateFilePath, templateName)`

说明：

- 所有路径都应传绝对路径
- 输出文件直接生成在源文件同目录下
- 返回结果只包含生成文件路径

## HTTP 接口

### 1. Excel 转 Markdown

`POST /api/office/excel/to-markdown`

```json
{
  "filePath": "/absolute/path/report.xlsx",
  "sheetName": "Sheet1"
}
```

返回示例：

```json
{
  "outputFilePath": "/absolute/path/report.md"
}
```

### 2. PDF 转 Markdown

`POST /api/office/pdf/to-markdown`

```json
{
  "filePath": "/absolute/path/report.pdf",
  "startPage": 1,
  "endPage": 3
}
```

### 3. Word 转 Markdown

`POST /api/office/word/to-markdown`

```json
{
  "filePath": "/absolute/path/report.docx"
}
```

### 4. Markdown 转 Word

`POST /api/office/markdown/to-word`

```json
{
  "markdownFilePath": "/absolute/path/report.md",
  "templateFilePath": "/absolute/path/template.docx",
  "templateName": "corporate-template"
}
```

规则：

- `markdownFilePath` 必填，且必须是本地 `md` 或 `markdown` 文件
- `templateFilePath` 选填，传入后优先使用该本地模板
- `templateName` 选填，仅在未传 `templateFilePath` 时生效
- `templateName` 会递归遍历项目根目录下 `template/` 目录中的模板文档，按相似名称匹配
- 输出文件固定写入源 Markdown 同目录，文件名同名改后缀为 `.docx`

返回示例：

```json
{
  "outputFilePath": "/absolute/path/report.docx"
}
```

## 启动

```bash
./mvnw spring-boot:run
```

默认端口：

- HTTP: `http://127.0.0.1:8092`
- MCP: `http://127.0.0.1:8092/mcp`

## 配置

主要配置位于 [application.yaml](/Users/wangyufeng/IdeaProjects/MCP-office/src/main/resources/application.yaml:1)：

- `app.mcp.office.allowed-extensions`: 允许处理的扩展名
- `app.mcp.office.max-file-size-bytes`: 单文件大小上限
- `app.mcp.office.temp-dir`: 服务临时目录
- `app.mcp.office.template-dir`: 通用模板目录，默认是项目根目录下的 `template`

## Opencode 配置

仓库根目录已提供 [opencode.json](/Users/wangyufeng/IdeaProjects/MCP-office/opencode.json:1) 示例，可直接连接本机 HTTP MCP 服务。

## 验证

```bash
./mvnw -q test
```
