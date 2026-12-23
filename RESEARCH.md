# 调研：文档转 Markdown（2026-12-22，网络 + GitHub）

只学优点、自写实现，不复制任何项目代码；守许可证（下列多为 MIT/Apache/GPL，均未引入其代码与依赖）。

## 1. Microsoft MarkItDown（重点）— github.com/microsoft/markitdown，MIT
- 搜到：轻量 Python 工具，PDF/PowerPoint/Word/Excel/图片/音频/HTML/CSV/JSON/XML/ZIP/YouTube/EPUB 转 Markdown，面向 LLM；可选依赖按格式装 `[pdf,docx,pptx]`；插件与 OCR（LLM Vision）、Azure 文档智能；CLI 单文件 `-o` 输出；安全提示（以进程权限做 I/O、不可信输入要限路径）。
- 抽什么/落地：①「一入口多格式→Markdown」定位与格式清单（本工具覆盖其中 txt/md/html/csv/json/xml/docx/xlsx/pptx/pdf）；②标题/列表/表格结构保留、pptx 讲者备注、xlsx 多表；③CLI `convert -o` 习惯；④不可信文件安全意识→zip 路径防穿越、只读内存解析。
- 没做：图片说明/OCR、音频转写、YouTube、EPUB、ZIP 遍历、云端文档智能、插件体系（零依赖约束下不做）；它单文件为主，本工具补了目录递归批量+跳过报告。

## 2. Pandoc — pandoc.org / Debian manpage，GPL
- 搜到：「文档转换瑞士军刀」，读者→AST→写者模块化，几十种格式互转，Markdown 扩展（表格/脚注/任务列表/YAML 元数据），reference-doc 模板，PDF 需外部引擎。
- 抽什么/落地：①中间结构化再输出的思想（各格式先解析成块/行再拼 Markdown）；②表格转义、标题层级规范；③CLI 明确输入输出。
- 没做：多格式互转（只做→Markdown）、模板套版、脚注/公式/引用、PDF 生成。

## 3. Mammoth — pypi.org/project/mammoth，BSD
- 搜到：docx→HTML（也可 Markdown，早期阶段），按语义样式映射（Heading 1→h1）忽略版式细节，style_map 自定义，图片可内嵌，extract_raw_text，转换消息/警告。
- 抽什么/落地：①docx 按标题样式映射而非字号猜测；②语义优先、丢版式；③加粗斜体/链接/图片引用保留。
- 没做：自定义 style_map、图片内嵌 data URI、警告消息列表（仅批量报告失败原因）。

## 4. pdfplumber / pdfminer.six — MIT
- 搜到：基于字符坐标/字体/线条的版式分析，有框表格检测、字号推标题、多栏 XY-cut 阅读顺序；本身不产 Markdown 需自拼；扫描件无字符需 OCR。
- 抽什么/落地：①诚实标注 PDF 能力边界；②文本层才可提取、扫描件明确不支持的提示文案。
- 没做：坐标版式、表格几何检测、字号标题、多栏顺序——纯标准库只做文本流 Tj/TJ 粗提取，这是本工具最大短板。

## 5. Unstructured — Apache-2.0
- 搜到：多格式元素分区（partition）+元素元数据，高清模式依赖重，面向 RAG 切分。
- 抽什么/落地：①按元素/块组织输出（标题/段落/表格分块）；②批量时逐文件报告状态。
- 没做：元素元数据、RAG 切分、hi-res/OCR 管线。

## 6. Docling / Marker — MIT / 模型权重另有许可
- 搜到：Docling（IBM 起源）版式+表格+公式+OCR 深度理解、多格式、Markdown/JSON 输出，首次下模型；Marker PDF→Markdown 保真与速度强、可选 LLM。两者都重、需模型。
- 抽什么/落地：①复杂 PDF 应走版式/OCR 模型的结论写进短板；②结构化输出（标题层级）目标。
- 没做：ML 版式/OCR/公式识别（零依赖、离线轻量定位冲突）。

## 结论
定位=零依赖离线轻量版 markitdown 核心子集：Office 三件套自写 zip+xml 解析、文本类格式结构化、PDF 粗提取并诚实标注；批量不覆盖+跳过报告是相对单文件工具的补强。

## 2026-12-23 中午轮复搜（逐家列名）
- Microsoft MarkItDown（github.com/microsoft/markitdown/releases，MIT）：v0.1.10（2026-12-03）新增可配置资源上限（archive expansion / OCR / PDF 转换限额）、Document Intelligence 模型与结构化输出；v0.1.9 修大文件解码、DOCX/PPTX 边界。学到→落地：给 zip/Office 解析加条目数+解压总量+单文件大小上限，超限明确拒绝；EPUB/ZIP 遍历是其格式清单里本工具缺的，本轮补上。没做：OCR/音频/Azure 云端（零依赖离线定位冲突）。
- Pandoc（jgm/pandoc，GPL）：3.8.3（2025-12-01）新增 asciidoc/xlsx/pptx 输入、bbcode 输出；3.8 新增 XML AST 格式。学到：xlsx/pptx 输入已成主流转换器标配（本工具已有）；EPUB 是其经典输入，本轮补。没做：多格式互转/模板/引用。
- Docling（IBM，MIT）/ Marker（Apache-2.0 代码、模型权重另许可）：Docling 近期加 ODF(.odt/.ods/.odp)、邮件 .eml/.msg、视频转写、图表理解，版式/表格/阅读顺序强；Marker 强在公式与 GPU 吞吐。学到：ODF/邮件是下一候选格式；PDF 版式仍是本工具最大短板（如实保留）。没做：ML 版式/OCR 模型。
- Mammoth（mwilliamson/python-mammoth，BSD，1.13.1）：docx→语义 HTML，Markdown 输出已弃用、建议 HTML 再转。学到：语义优先路线不变；本工具 docx 直转 Markdown 保持。
- Unstructured（Apache-2.0，0.27.40，2026-12-20）：修 docx 浮动文本框段落被丢、HTML 注释跳过等。学到：文本框内容不该静默丢——记入短板（本工具 docx 仍不还原文本框）。没做：元素元数据/RAG 切分。
- 对比评测（MarkItDown vs Pandoc / Docling vs Marker 多家 2026 评测）：共识是 EPUB/ZIP 遍历为文档转 Markdown 标配、PDF 表格/扫描是分水岭。本轮据此补 EPUB+ZIP，PDF 维持粗提取并诚实标注。
