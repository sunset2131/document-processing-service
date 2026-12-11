# Linux 容器部署

服务使用一个 Uvicorn worker。Compose 默认设置为 2 vCPU、2 GiB 和一个处理任务，并将端口绑定到宿主机的 127.0.0.1。跨机器调用时在宿主机配置 HTTPS 反向代理。让代理透传请求体且沿用服务的上传限制，避免在代理层无界缓存大请求。

上线验收时，在启用容器 cgroup 资源管理的 Linux 主机核对容器内 `memory.max` 和 `cpu.max`，再采集内存峰值。只读取 Docker 的配置值无法证明运行时已落实配额。

为每个系统生成独立随机令牌，将下面的变量作为运行环境配置注入。避免把实际令牌写入 Git 或镜像。更新令牌后重新创建容器。

```bash
export DOCUMENT_CLIENT_TOKENS='{"platform":"replace-with-platform-token","workflow":"replace-with-workflow-token"}'
docker compose -f deploy/compose.yaml up --build -d
```

`DOCUMENT_HOST_PORT` 可修改绑定端口，默认 8000。`DOCUMENT_SERVICE_IMAGE` 指定构建的镜像标签，默认 `document-processing-service:local`。`DOCUMENT_UPLOAD_BYTES` 和 `DOCUMENT_PAGES` 直接传入容器，默认 26214400 字节（25 MiB）和 200 页。接入方按已验收的样本容量配置单文件上限，并单独公布平台的 ZIP 整包上限。

应用还支持 `DOCUMENT_EXPANDED_BYTES`、`DOCUMENT_PART_BYTES`、`DOCUMENT_ARCHIVE_ENTRIES`、`DOCUMENT_CELLS`、`DOCUMENT_ATTACHMENTS`、`DOCUMENT_IMAGE_PIXELS`、`DOCUMENT_JSON_BYTES`、`DOCUMENT_PDF_BYTES`、`DOCUMENT_REQUESTS`，以及 `DOCUMENT_UPLOAD_SECONDS`、`DOCUMENT_WAIT_SECONDS`、`DOCUMENT_JOB_SECONDS`、`DOCUMENT_SEND_SECONDS`。用 Compose override 传入这些变量。默认上传 30 秒、排队 5 秒、作业 60 秒、结果发送 30 秒。调用方和代理的超时应覆盖这四个阶段。发送超时会结束未完成的 HTTP 响应，释放请求名额并清理临时文件。

`GET /health/live` 返回进程状态，`GET /health/ready` 在 2 秒内尝试 `soffice --version`。探针无需调用凭证，Compose 使用就绪探针作为健康检查。用真实转换冒烟确认 Writer、Calc 和字体均可用。

LibreOffice Writer 和 Calc 版本通过 Docker 构建参数 `LIBREOFFICE_VERSION` 固定。更新转换引擎或字体后，重新运行中文 Office 样本。容器使用非 root 用户、只读根文件系统和临时工作区。文档作业在独立进程组运行，通过 Linux libseccomp 限制 IP 套接字创建。LibreOffice 使用单独配置目录，删除包内外链关系并禁用宏。生产部署可按平台网络策略进一步限制容器主动出网。

请求日志按阶段提供上传、排队、处理耗时及结果码。无法从输入确认的引擎故障返回 `503 CONVERSION_ENGINE_FAILED`。日志使用请求 ID、退出码与结果摘要定位，同样遵循令牌、文件名和正文的日志约束。通过容器运行时观察峰值内存与 OOM。将合成样本及纳管脱敏样本的测量结果用于上线容量判断。

## 验证

```bash
python -m pip install -e '.[test]'
python -m pytest -q
```

安装本地 LibreOffice 和中文字体后，测试套件会运行实际的 Writer 和 Calc 转换。在 Linux 测试宿主机启动 Compose 后，可以运行容器黑盒测试。

```bash
DOCUMENT_E2E_URL=http://127.0.0.1:8000 \
DOCUMENT_E2E_TOKEN=replace-with-platform-token \
python -m pytest tests/test_container_smoke.py -q -s
```
