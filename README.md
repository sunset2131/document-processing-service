# 通用文档处理服务

供纳管平台及其他业务系统复用的同步 HTTP 服务。调用方上传单个文件，获取带原文位置的结构化 JSON、可选 Markdown 或 PDF 预览，并自行归档原件和结果。服务实现、v1 设计和接口契约均位于本仓库。

| 输入 | `POST /v1/office/parse` | `POST /v1/office/preview.pdf` |
| --- | --- | --- |
| `.docx` | 全文、段落、表格、图片和附件标记 | LibreOffice 排版，正文图片随文档渲染，可选附件附录 |
| `.xlsx` | 工作表、原始行号、单元格和全文 | LibreOffice 按工作簿打印设置生成 PDF |
| `.pdf` | 读取已有文字层，返回页码和页内位置 | 调用方可直接预览原 PDF |
| `.doc`、`.xls` | `415` | `415` |

每个调用系统使用独立的 Bearer Token。两条接口都用 `multipart/form-data` 的 `file` 字段。解析请求加 `includeMarkdown=true` 时，JSON 同时返回 `doc.text`、`doc.markdown` 和带原文位置的 `blocks`。页面可使用支持 GFM 表格的 Markdown 渲染器；需要查看版式和正文图片时使用 PDF。

```bash
curl --fail-with-body -H "Authorization: Bearer $OFFICE_SERVICE_TOKEN" \
  -F 'file=@清单.xlsx' \
  "$OFFICE_SERVICE_URL/v1/office/parse?includeMarkdown=true" -o result.json

curl --fail-with-body -H "Authorization: Bearer $OFFICE_SERVICE_TOKEN" \
  -F 'file=@材料.docx' \
  "$OFFICE_SERVICE_URL/v1/office/preview.pdf?renderAttachments=true&download=true" \
  -o preview.pdf
```

技术栈为 Python、FastAPI、Uvicorn、python-docx、openpyxl、pdfplumber、LibreOffice、pypdf 和 Pillow。Markdown 由 Python 从解析结果生成。Linux 单容器从 **2 vCPU、2 GiB、同时处理 1 个文件**起步，生产容量以代表材料压测结果为准。

| 目录 | 内容 |
| --- | --- |
| [docs/superpowers/specs](docs/superpowers/specs/2026-12-10-document-processing-v1-design.md) | v1 设计、默认值和验收条件 |
| [api](api/office-service.openapi.yaml) | OpenAPI 契约 |
| `src/`、`tests/`、[deploy](deploy/README.md) | 服务代码、测试和容器部署说明 |
