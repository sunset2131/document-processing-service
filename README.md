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

## 容器拓扑与文档处理流程

```mermaid
---
config:
  flowchart:
    subGraphTitleMargin:
      top: 8
      bottom: 20
---
flowchart TD
    caller["纳管平台 / 工作流 / 其他调用方"]
    host["宿主机端口 127.0.0.1:8000（默认）"]

    subgraph container["文档处理服务容器"]
        api["FastAPI / Uvicorn<br/>校验 Bearer Token 与请求名额"]
        upload["流式接收一个文件<br/>检查上传大小和时限，暂存到 /work"]
        worker["独立作业进程<br/>校验文件实际格式并按接口分流"]
        parse["/v1/office/parse<br/>提取全文、结构和原文位置"]
        office["DOCX 用 python-docx 读取 OOXML<br/>XLSX 用 openpyxl 和工作表 XML 提取表格"]
        textfiles["PDF 用 pdfplumber 读取文字层<br/>TXT 解码后保留原始行号"]
        json["结构化 JSON<br/>可选 Markdown 和第一层附件解析"]
        preview["/v1/office/preview.pdf<br/>LibreOffice 转换 DOCX、XLSX"]
        output["PDF<br/>pypdf 按需合并第一层附件附录"]
        response["FastAPI 发送 HTTP 响应<br/>结束后清理临时文件并释放请求名额"]

        api --> upload --> worker
        worker --> parse
        worker --> preview --> output --> response
        parse --> office --> json
        parse --> textfiles --> json
        json --> response
    end

    caller -->|"单文件 multipart/form-data"| host
    host --> api
```

图中是成功请求的处理路径。解析接口和预览接口都通过原来的 HTTP 请求返回结果。解析接口仅在设置 `includeMarkdown=true` 时从结构化结果生成 Markdown，设置 `parseAttachments=true` 时尝试解析 Office 的第一层嵌入附件。预览接口通过 `renderAttachments=true` 将可渲染的第一层附件加入 PDF 附录。

宿主机端口默认仅绑定回环地址。跨机部署可由宿主机的 HTTPS 反向代理转发到该端口。调用方按需保存原件和返回结果。[部署说明](deploy/README.md)

## 用 Docker Compose 启动

在装有 Docker Compose 和 OpenSSL 的 Linux 或 WSL 中，从仓库根目录执行。下面为纳管平台和工作流系统各生成一个 Token。

```bash
PLATFORM_TOKEN="$(openssl rand -hex 32)"
WORKFLOW_TOKEN="$(openssl rand -hex 32)"
export DOCUMENT_CLIENT_TOKENS="{\"platform\":\"$PLATFORM_TOKEN\",\"workflow\":\"$WORKFLOW_TOKEN\"}"
export OFFICE_SERVICE_URL="http://127.0.0.1:${DOCUMENT_HOST_PORT:-8000}"
export OFFICE_SERVICE_TOKEN="$PLATFORM_TOKEN"

docker compose -f deploy/compose.yaml up --build -d
docker compose -f deploy/compose.yaml ps
```

等容器显示 `healthy` 后，执行 `curl -fsS "$OFFICE_SERVICE_URL/health/ready"`。返回 `{"status":"ok"}` 表示服务已就绪。

`DOCUMENT_CLIENT_TOKENS` 的键是调用方名称，值是对应的独立 Token。每次请求在 `Authorization: Bearer <token>` 中发送自己的 Token。纳管平台的 `DOCUMENT_SERVICE_TOKEN` 填 `PLATFORM_TOKEN` 的值，工作流系统使用 `WORKFLOW_TOKEN` 的值。只有一个调用方时，JSON 中保留一项即可。

通过部署环境保存实际 Token。新增或轮换时，更新 JSON 并保留仍在使用的条目，再执行 `docker compose -f deploy/compose.yaml up -d` 加载配置。端口默认是 `8000`，可在启动前通过 `DOCUMENT_HOST_PORT` 修改。[容器部署说明](deploy/README.md)

## 调用示例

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
