# Changelog

## 未发布（小优化不升版）- 2026-12-29
- docx 批注保留（此前不提取）：自写标准库解析 word/comments.xml + commentsExtended.xml，默认在锚点处加 `[批注N]` 标记、文末「## 批注」逐条列作者/日期/锚定文本/批注正文/回复层级（缩进）/已解决状态；孤儿批注（有正文无锚点）明示无锚点、锚点 id 缺失明示正文缺失、坏 comments.xml/commentsExtended.xml 只警告不崩溃（正文照常转换）；无批注不加噪音。新增 `--comments {include,omit}`（CLI convert/batch 及核心 convert_docx/convert_bytes/convert_file/batch_convert、zip/eml 内嵌透传；默认 include，非法值报错）。
- docx 修订三模式（此前只有接受口径）：新增 `--track-changes {accept,reject,all}`（CLI convert/batch、核心 convert_docx/convert_bytes/convert_file/batch_convert、zip/eml 内嵌透传、GUI 选项区下拉；默认 accept 与此前行为一致，非法值报错）。reject 去掉插入/移入、恢复删除/移出（delText 与 t 都读）；all 双保留并以【插入/删除/移入/移出：作者@日期】…标记区分（作者/日期缺失明示未知、原文冒充标记序列转义）。moveFrom/moveTo、move/customXml 范围标记（all 含 name）、嵌套修订（祖先取「与」）、段落标记（accept/reject 按口径与下一段合并、all 分段标记）、表格行/单元格修订同口径处理；格式变更（rPrChange/pPrChange 等）三模式都不还原旧格式、只计数警告；未配对/未闭合范围标记计数警告。正文/页眉/页脚/脚注/尾注/批注正文同一口径，计数警告汇总各已转换部分并按模式说明；与 --comments 正交、批注默认不变。
- docx 修订痕迹不再静默吞：插入修订（w:ins/moveTo）文字按「接受全部修订」纳入正文、删除修订（w:del/moveFrom）省略，输出中计数警告并明示口径（不保留删除文本与修订作者/时间，无 accept/reject/all 三模式，见 README 短板）。

## 未发布（小优化不升版）- 2026-12-27
- xlsx 公式缓存明示：新增 `--formulas {value,formula,both}`（CLI convert/batch 及核心 convert_xlsx/convert_bytes/convert_file/batch_convert、zip/eml 内嵌透传；默认 value 兼容旧输出，非法值报错）。value=缓存值（无缓存明示 `=公式`）、formula=只出公式、both=缓存值后附公式（如 `20（=A2*B2）`）。含公式格的工作表在表后加一行统计：公式格总数/有缓存/无缓存/缓存为错误值数及错误类型计数，并警告缓存可能过期、本工具不重算；共享/数组公式从属格无公式文本时明示、无公式表不加噪音。
- xlsx 隐藏工作表：解析 workbook.xml 的 state（hidden/veryHidden），默认标题明示「⚠ 隐藏工作表」并加警告后照常输出（不静默泄露也不静默丢）；CLI convert/batch 新增 --skip-hidden 跳过隐藏表并在输出注明跳过哪几张，核心 convert_xlsx/convert_bytes/convert_file/batch_convert 及 zip/eml 内嵌转换同步透传。
- xlsx 合并单元格：解析 mergeCells，非左上角单元格填充左上角值，避免合并表头/分组值被吃成空（填充口径与重复计数提醒见 README；单表填充上限 50000 格，超限截断并明示）。
- docx 页眉/页脚：提取 word/header*.xml、footer*.xml（段落/表格），输出末尾「## 页眉」「## 页脚」分节，相同内容去重、空页眉不输出。

## v1.2.0 - 2026-12-23
- 新增 OpenDocument：.odt（标题/列表/表格/链接/加粗斜体/书名作者）、.ods（多工作表→表，重复空行列裁剪防膨胀）、.odp（每页+讲者备注），content.xml 自写解析、只读内存。
- 新增 .eml：标准库 email 解析，主题/发件人/收件人/日期+正文（优先 HTML 转 Markdown）+附件清单，支持格式的附件内联转换（限深 2、最多 10 个）。
- 新增 .rtf：自写扫描器，段落/加粗/斜体/删除线/\u Unicode/\'xx 按 ansicpg 解码（936 等），跳过字体表/样式/图片等 destination。
- docx 补脚注/尾注（GFM [^1] 定义，跳过分隔线）、文本框（紧随段落、Choice/Fallback 去重）、删除线。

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
