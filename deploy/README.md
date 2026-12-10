# Linux 容器部署

服务使用一个 Uvicorn worker。Compose 默认设置为 2 vCPU、2 GiB 和一个处理任务，并将端口绑定到宿主机的 127.0.0.1。跨机器调用时在宿主机配置 HTTPS 反向代理。让代理透传请求体且沿用服务的上传限制，避免在代理层无界缓存大请求。

上线验收时，在启用容器 cgroup 资源管理的 Linux 主机核对容器内 `memory.max` 和 `cpu.max`，再采集内存峰值。只读取 Docker 的配置值无法证明运行时已落实配额。

为每个系统生成独立随机令牌，将下面的变量作为运行环境配置注入。避免把实际令牌写入 Git 或镜像。更新令牌后重新创建容器。

```bash
export DOCUMENT_CLIENT_TOKENS='{"platform":"replace-with-platform-token","workflow":"replace-with-workflow-token"}'
docker compose -f deploy/compose.yaml up --build -d
```

`DOCUMENT_HOST_PORT` 可修改绑定端口，默认 8000。应用支持 `DOCUMENT_UPLOAD_BYTES`、`DOCUMENT_EXPANDED_BYTES`、`DOCUMENT_PART_BYTES`、`DOCUMENT_ARCHIVE_ENTRIES`、`DOCUMENT_CELLS`、`DOCUMENT_ATTACHMENTS`、`DOCUMENT_PAGES`、`DOCUMENT_IMAGE_PIXELS`、`DOCUMENT_JSON_BYTES`、`DOCUMENT_PDF_BYTES`、`DOCUMENT_REQUESTS`，以及 `DOCUMENT_UPLOAD_SECONDS`、`DOCUMENT_WAIT_SECONDS` 和 `DOCUMENT_JOB_SECONDS` 环境变量。用 Compose 部署时，可通过自己的 override 将这些变量传给容器。默认上传时限 30 秒、排队 5 秒、作业 60 秒。调用方和代理的超时要留出上传、等待、处理和发送结果的时间。

LibreOffice Writer 和 Calc 版本通过 Docker 构建参数 `LIBREOFFICE_VERSION` 固定。更新转换引擎或字体后，重新运行中文 Office 样本。容器使用非 root 用户、只读根文件系统和临时工作区。文档作业在独立进程组运行，通过 Linux libseccomp 限制 IP 套接字创建。LibreOffice 使用单独配置目录，删除包内外链关系并禁用宏。生产部署可按平台网络策略进一步限制容器主动出网。

请求日志按阶段提供上传、排队、处理耗时及结果码，不记录令牌、文件名或正文。通过容器运行时观察峰值内存与 OOM。将合成样本及纳管脱敏样本的测量结果用于上线容量判断。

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
