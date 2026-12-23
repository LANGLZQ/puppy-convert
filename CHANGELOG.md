# Changelog

## v1.1.1 - 2026-12-23
- 修 Windows 上 PPTX 讲者备注丢失：zip 条目路径改用 PurePosixPath 拼接（Windows Path 拼反斜杠与 zip 内正斜杠不匹配）。
## v1.1.0 - 2026-12-23
- 新增 EPUB 转换：container.xml→OPF，按 spine 顺序转章节，带书名/作者，跳过 linear=no。
- 新增 ZIP 遍历转换：包内支持文档合并一篇 Markdown，嵌套 zip 不递归，逐文件失败只标注不中断。
- 资源上限（学 MarkItDown v0.1.10）：单文件 100MB、zip 条目 2000、解压后 200MB，超限拒绝防解压炸弹。
- HTML 补任务列表 checkbox（[x]/[ ]）与删除线 ~~。
## v1.0.0 - 2026-12-22
- 新建小狗文档转换：txt/md/html/csv/tsv/json/xml/docx/xlsx/pptx/pdf 转 Markdown，纯标准库零依赖。
- docx/xlsx/pptx 自写 zipfile+XML 解析（只读内存、路径防穿越）；PDF 文本流粗提取并标注扫描件不支持。
- 批量递归转换（跳过报告、输出不覆盖）、CLI（convert/batch/formats/demo）、tkinter GUI（分组、深浅主题）。
