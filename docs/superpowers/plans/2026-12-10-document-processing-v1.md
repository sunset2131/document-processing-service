# 通用文档处理服务 v1 实施计划

**目标**　交付可独立部署的 Linux 容器，通过两个 HTTP 接口提取全文和原文位置、生成可选 Markdown，以及生成 PDF 预览。

**架构**　FastAPI 进程在读取上传前鉴权和预留名额，完成流式落盘后交给单个可终止的作业进程。作业根据输入类型调用解析器或 LibreOffice，完整校验结果后交给 HTTP 进程响应。纳管平台通过 HTTP 接入并保留审核和归档职责。

**技术栈**　Python、FastAPI、Uvicorn、python-docx、openpyxl、pdfplumber、LibreOffice Writer 与 Calc、pypdf、Pillow、Docker、pytest。

**依据**　[v1 设计](../specs/2026-12-10-document-processing-v1-design.md) · [OpenAPI](../../../api/office-service.openapi.yaml)

## 共同约束

- 两个公开业务接口使用单文件 multipart 的 `file` 字段和分调用方的 Bearer Token。解析支持 DOCX、XLSX、文本层 PDF，预览支持 DOCX、XLSX。旧格式返回 `415`。扫描 PDF 延续 `PDF_NO_TEXT_LAYER` 契约。
- 从 2 vCPU、2 GiB、1 个执行槽位、2 个等候名额起步。每调用方最多持有 1 个请求名额，全局最多 3 个，上传完成后最多排队 5 秒。处理预算 60 秒，包含 Markdown 和附件。
- 单文件 25 MiB。OOXML 累计展开 128 MiB、单部件 32 MiB、最多 5,000 项。Excel 最多遍历 50 万单元格。附件按开关展开一层，最多 8 个进入处理。PDF 每次合计最多 200 页输入或输出，按操作计。UTF-8 JSON 32 MiB，PDF 64 MiB。
- 文档处理在独立作业进程内执行，转换有独立 LibreOffice 配置。关闭宏、阻止文档进程主动出网和外链拉取。完成、断开和失败时回收进程与文件。请求日志保留请求标识和结果统计。
- 第一个可演示的里程碑是用同一份 DOCX 实际调用解析和回传 PDF。在本仓库可用合成样本先完成独立服务，平台正式切换前再对照可访问的现有解析代码和脱敏材料。

## 实施任务

### 1. 建立 HTTP 入口，跑通 DOCX 解析

**文件**　`pyproject.toml`，以及 `src/document_service/` 下的 `app.py`、`config.py`、`errors.py`、`admission.py`、`ingest.py`、`jobs.py`、`models.py`、`parsers/docx.py`。测试位于 `tests/test_http_parse.py`、`tests/test_job_lifecycle.py`。

**接口**　`create_app(settings: Settings) -> FastAPI`。`stage_upload(request: Request, workspace: Path, limit: int) -> Upload` 返回基本文件名、真实格式和临时路径。`run_job(job: Job, workspace: Path, timeout_s: float) -> JobResult` 返回已验证的结果文件路径及媒体类型。`parse_docx(path: Path, budget: Budget) -> ParsedDocument` 返回文档元数据、全文、结构块、附件标记和警告。后续解析器复用 `ParsedDocument`。

- [ ] 声明依赖和 src 布局，安装本地开发依赖。运行 `python -m pip install -e '.[test]'`，确认测试可导入包。
- [ ] 写端到端测试。合法凭证上传中文 DOCX 返回 `200`、请求标识和有序段落及表格。无效凭证 `401`，少传或多传文件 `400`，旧格式及格式伪装 `415`，上传或解包超限 `413`，加密和损坏文档分别返回对应的 `422` 错误码。先运行 `python -m pytest tests/test_http_parse.py -q` 确认用例能揭示缺失的行为。
- [ ] 实现入口、错误映射、上传及 DOCX 解析。鉴权和占位在消费请求体之前完成，按读入量检查大小并验证 OOXML。通过可替换的解析器入口接入能取得的现有解析逻辑。正文保留交错块序、空块位置、合并格和图片标记。普通解析默认省略 Markdown。
- [ ] 增加生命周期用例。验证同调用方超额 `429`、全局繁忙或等待超时 `503`、作业执行超时 `504`。模拟客户端断开和作业异常后重新提交，确认临时目录、作业进程及其子进程被回收。执行槽可在结果就绪时释放，请求名额在响应结束及清理后释放。
- [ ] 实现作业进程监管及结果校验。运行 `python -m pytest tests/test_http_parse.py tests/test_job_lifecycle.py -q`，通过后提交这一段。

### 2. 在 Linux 容器中跑通 Office → PDF

**文件**　`src/document_service/preview.py`、`deploy/Dockerfile`、`deploy/compose.yaml`、`tests/test_http_preview.py`。

**接口**　`render_office(path: Path, workspace: Path, budget: Budget) -> Path` 返回校验后的 PDF 文件。预览路由通过同一 `Job` 执行边界调用它。

- [ ] 写预览集成用例并运行，确认能捕获缺失行为。DOCX 多图样本返回有效 PDF，XLSX 尊重工作表打印设置。`download=true` 改用附件响应，旧格式返回 `415`。
- [ ] 使用 Writer 或 Calc 无界面转换，配置目录和输出目录按请求隔离，使用固定版本和中文字体。保持同样的请求标识、错误响应及资源上限。
- [ ] 构建非 root 镜像并运行容器转换实测。运行 `docker compose -f deploy/compose.yaml build`，在运行中的容器调用两个 HTTP 接口。用真实 LibreOffice 的集成测试核对中文可读、图片可见、表单的打印范围以及下载响应。通过后提交。

### 3. 补齐 XLSX 和文字层 PDF 解析

**文件**　`src/document_service/parsers/xlsx.py`、`src/document_service/parsers/pdf.py`、`src/document_service/jobs.py`、`tests/test_xlsx_parse.py`、`tests/test_pdf_parse.py`。

**接口**　`parse_xlsx(path: Path, budget: Budget) -> ParsedDocument`、`parse_pdf(path: Path, budget: Budget) -> ParsedDocument`。在作业分派处按已验证的文件格式接入。

- [ ] 写 XLSX 用例并运行。原文件的 `C8` 仍以第 8 行定位，隐藏工作表和行保留结构标记但省略于全文，公式缓存存在时返回已有结果，否则为空。覆盖合并范围、日期、尾部稀疏行和单元格上限。
- [ ] 写 PDF 用例并运行。原页码和旋转后裁剪区坐标可在浏览器对齐，部分页面无提取文字时返回页级警告，整份无文字返回 `422 PDF_NO_TEXT_LAYER`。覆盖普通多页、旋转裁剪、PDF 表格识别、加密及损坏。
- [ ] 实现解析与分派。XLSX 按原件坐标读取并区分公式与缓存。PDF 按页归一化坐标并记录尺寸。在 `python -m pytest tests/test_xlsx_parse.py tests/test_pdf_parse.py -q` 通过后提交。

### 4. 生成可选 Markdown

**文件**　`src/document_service/markdown.py`、`src/document_service/models.py`、`src/document_service/jobs.py`、`tests/test_markdown.py`。

**接口**　`render_markdown(document: ParsedDocument, budget: Budget) -> str`。作业只在 `includeMarkdown=true` 时加入 Markdown。

- [ ] 写开关及内容用例。默认响应省略 `doc.markdown`，开启后纯文本、结构和坐标一致。覆盖 Word 标题、列表、嵌套和合并格，Excel 原始行号及公式，PDF 原页码与表格去重，以及 HTML、链接及 GFM 表格特殊字符。构造同一输入启用 Markdown 后越过响应阈值的情况，期望 `422 RESULT_LIMIT_EXCEEDED`。
- [ ] 从解析模型生成 CommonMark 与 GFM 表格，对文字标记转义。稳定排序、按实际列生成表格，保留不确定 PDF 表格的原文字块。序列化时跟踪完整 JSON 字节预算。
- [ ] 运行 `python -m pytest tests/test_markdown.py -q`，用启用和关闭选项的响应核对 OpenAPI。通过后提交。

### 5. 实现一层附件解析与预览附录

**文件**　`src/document_service/attachments.py`、`src/document_service/preview.py`、`src/document_service/jobs.py`、`tests/test_attachments.py`。

**接口**　`find_attachments(path: Path, format: str, budget: Budget) -> list[EmbeddedAttachment]` 交付宿主位置、可读名称及受控提取的载荷。解析附件复用前三种解析器，预览附件复用 `render_office`，pypdf 和 Pillow 负责 PDF 页面合并和图片转页。

- [ ] 写附件用例并运行。覆盖有效的直接嵌入文件、已知 OLE 包装、外链、不可读取对象、下级附件、图片附件、组合开关和部分失败。`parseAttachments` 与 `includeMarkdown` 同时开启时，主文件 Markdown 仍独立，已解析附件有自己的 Markdown。
- [ ] 实现宿主关系查找和受限提取，按源顺序逐个分派。预览生成正文、附录索引、附件页面，页码范围应与最终 PDF 一致。单个附件失败写入附录或警告。PDF 合并只保留需要的页面内容，检查脚本、动作和附件没有带入结果。
- [ ] 运行 `python -m pytest tests/test_attachments.py tests/test_http_preview.py -q`，在容器中抽查附录顺序和失败提示。通过后提交。

### 6. 交付部署、压测和纳管接入验收

**文件**　`deploy/README.md`、`tests/test_limits.py`、`tests/test_container_smoke.py`。

- [ ] 加入单位和集成用例，覆盖双调用方并发、等待超时、乱序断开、体积上限、超限后再次成功。使用缩小的测试限制重现相同的边界，再在真实上限下跑代表性文件。
- [ ] 完成部署说明和观测。记录执行及排队耗时、失败和降级计数、峰值内存及 OOM。用 Docker 配置实际限制 2 vCPU 和 2 GiB，记录 DOCX、XLSX、PDF 和附件样本的耗时及成功率。
- [ ] 运行 `python -m pytest -q` 并进行容器黑盒复测。API 结果需通过 OpenAPI 结构校验，并验证 60 秒超时及断连后容器还能处理下一份文件。
- [ ] 用现有纳管平台的脱敏材料对照审核全文、Excel 原始行号、Word 段落和 PDF 高亮。核对现有 ZIP 成员 100 MiB 上限和服务 25 MiB 的差异，验证历史材料回查及故障映射。需要平台仓库或脱敏样本时在接入阶段补齐。此项结果决定是否切换正式流量。

## 首轮重点复核

- 同一调用方的多个慢上传会受上传前配额控制，断开后下一次调用可成功。
- 图片型 Word 仍有可定位标记；没有文字层的整份 PDF 按契约报错。
- 稀疏或含隐藏行的 XLSX 位置对得上原文件，生成 Markdown 不扩大到空白列范围。
- PDF 旋转及裁剪后的坐标可用于画回高亮，表格 Markdown 不重复同一页内已识别文字。
- 处理坏附件和超大响应时，PDF 附录或 JSON 错误符合契约，作业超时后没有孤儿进程和遗留临时文件。
