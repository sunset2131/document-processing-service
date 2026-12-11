# Word 删除单元格修订的解析与验收方案

在服务提交 `9db523f` 的 Linux 镜像上，含两个单元格的 DOCX 返回 HTTP 200。活动删除单元格的旧值 `RemovedCell` 在全文、结构化块和 Markdown 中各出现一次，且警告为空。调用方提供的 111 份 `.docx` 后缀材料均未检出此标记，本次修复用合成样本验收。

## 解析规则

- 在 `WordParser.read_table` 中检查当前单元格的直接属性 `w:tcPr/w:cellDel`。按 `gridBefore` 和 `gridSpan` 计算原始列位置后跳过整格，后续可见单元格保留原始 `column_number`。历史属性 `tcPrChange` 中的标记只描述历史状态。[微软对单元格删除的定义](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.celldeletion?view=openxml-3.0.1)
- 在处理纵向合并和读取子内容前执行过滤。删除格里的正文、嵌套表格、图片、文本框和附件均不生成输出。可见行上已删除的续格中断该列的合并，删除的起点也不建立锚点。
- 省略全部实际单元格均已删除的行。只含有效纵向合并续格的行仍计入可见跨度。整行也标记为删除时，按既有整行删除规则跨过该行保留纵向合并锚点，该行不计入跨度。表中所有行均已删除时沿用既有空表行为。按最终显示处理的删除修订无需警告。

## 验收

1. 使用 `POST /v1/office/parse?includeMarkdown=true&parseAttachments=true` 请求两格样本。断言旧值在全文、递归结构块和 Markdown 中均不存在，可见值在这三种表示中各出现一次，保留第 2 列来源坐标，警告为空。
2. 对照活动和历史标记，覆盖横向跨度、删除的纵向合并起点和续格、全部删除、合法续合并行及删除格内对象。验证附件列表和其余格的来源位置。
3. 在 Linux 上运行完整服务测试，通过真实 HTTP 重跑同一两格复现。由主代理审查实现、测试与契约说明后记录结果。
