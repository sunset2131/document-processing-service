# 通用文档处理服务

供纳管平台及其他业务系统复用的同步 HTTP 服务。调用方上传单个文件，获取带原文位置的结构化 JSON、可选 Markdown 或 PDF 预览，并自行归档原件和结果。服务实现、v1 设计和接口契约均位于本仓库。

| 输入 | `POST /v1/office/parse` | `POST /v1/office/preview.pdf` |
| --- | --- | --- |
| `.docx` | 全文、段落、表格、图片和附件标记 | LibreOffice 排版，正文图片随文档渲染，可选附件附录 |
| `.xlsx` | 工作表、原始行号、单元格和全文 | LibreOffice 按工作簿打印设置生成 PDF |
| `.pdf` | 读取已有文字层，返回页码和页内位置 | 调用方可直接预览原 PDF |
| `.txt` | 纯文本与原始行号 | `415` |
| `.doc`、`.xls` | `415` | `415` |

每个调用系统使用独立的 Bearer Token。两条接口都用 `multipart/form-data` 的 `file` 字段。解析请求加 `includeMarkdown=true` 时，JSON 同时返回 `doc.text`、`doc.markdown` 和带原文位置的 `blocks`。页面可使用支持 GFM 表格的 Markdown 渲染器；需要查看版式和正文图片时使用 PDF。

Word 保留插入及移入的内容，跳过删除及移出的内容、整条删除行和当前标记为删除的单元格。可见表格内容沿用原始物理行号和列号。删除或移出的段落标记会合并同一块容器内的相邻段落，合并段返回原段落的 XML 路径。文本框跟随宿主段落，页眉页脚在正文之后按节输出，同一部件只提取一次。Excel 附件锚点可用时返回 A1 坐标，缺失时保留工作表位置并返回警告。TXT 支持 UTF-8、GB18030（含 GBK 和 GB2312）及带 BOM 的 UTF-8、UTF-16、UTF-32，统一换行后仍按原始行号定位。

`GET /health/live` 检查进程，`GET /health/ready` 检查 LibreOffice 能否运行版本查询。探针无需 Bearer Token。转换进程异常或未生成可用 PDF 时返回 `503 CONVERSION_ENGINE_FAILED`，调用方可用 `X-Request-ID` 关联日志。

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
