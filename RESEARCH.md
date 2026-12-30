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

## 2026-12-23 晚轮复搜（逐家列名，学什么/落地/没做）
- Microsoft MarkItDown（github.com/microsoft/markitdown，MIT，v0.1.10 2026-12-03）：格式 PDF/Word/Excel/PPT/图片/音频/HTML/CSV/JSON/XML/ZIP/YouTube/EPUB/Outlook .msg；评测指出其 PDF 表格拍平、DOCX 表格多空表头。学到：.msg/邮件是标配缺口——本轮先做标准库可达的 .eml，.msg（OLE 复合文件）记短板。没做：OCR/音频/YouTube/Azure。
- Docling（github.com/docling-project/docling，MIT，IBM 起源）：新增 ODF(.odt/.ods/.odp)、邮件 .eml/.msg、日历 .ics、视频转写、Apple iWork，版式/表格/阅读顺序强。学到→落地：ODF+EML 是本轮主补（均为 zip+xml / MIME，标准库可自写）。没做：ML 版式/OCR/公式/视频。
- Pandoc（GPL，3.14）：输入含 ODT、RTF、EPUB、docx、ipynb、rst 等 50+ 格式。学到→落地：RTF 仍是通用转换器标配，本轮自写 RTF 扫描器补上。没做：多格式互转/模板/引用体系。
- Marker（Datalab，Apache-2.0 代码/模型权重另许可）/ MinerU（OpenDataLab）：PDF 公式/多栏/复杂表最强，需 GPU/模型；MinerU 评测中丢脚注正文。学到：脚注正文不能丢——本轮 docx 脚注/尾注转 GFM [^1]。没做：模型版式/OCR。
- Kreuzberg / Xberg（MIT，75~101 格式）：.odt/.ods/.odp、.eml/.msg、.rtf、.yaml/.toml、归档递归。学到：ODF/EML/RTF 三件套是广覆盖工具的共同分母，本轮全补；yaml/toml 记下一候选。没做：OCR 后端/97 格式全覆盖。
- Unstructured（Apache-2.0）：partition 支持 .eml（可含头/处理附件）、.odt（经 pandoc 转 docx）、.rtf、.msg。学到→落地：EML 要带头信息+处理附件——本轮附件清单+支持格式内联转换（限深限量）。没做：元素元数据/RAG 切分。
- Mammoth / word-to-markdown（benbalter/word-to-markdown-js，基于 Mammoth.js）：docx 脚注/尾注→GFM [^1]、文本框作段落、删除线/上下标、编号列表。学到→落地：脚注 GFM 化、文本框紧随段落（Choice/Fallback 去重）、docx 删除线。没做：图片 base64 内嵌/公式转 LaTeX/批注。
- OpenDocKit（GitHub，MIT）/ all2md（MIT，40+ 格式）/ dungmark（PyPI，MIT，标准库基座含 ODT/RTF/.eml/.msg/zip）：共同点是 ODF+RTF+邮件进基础包、无需 GPU。学到：这三类用标准库自写可行且值得，与本工具零依赖定位一致。没做：HWP/CHM/FB2、MCP 服务。
- odfdo（PyPI，ODF 库，含 odfdo-markdown 工具）/ striprtf（PyPI，RTF→纯文本，cp1252 默认）/ eml-to-md（GitHub，HTML 邮件优先、附件清单带大小）：学到→落地：ODF 读 content.xml 即可；RTF 要处理 ansicpg 编码（本轮含 936 中文）；EML 优先 HTML 正文+附件清单。均只学思路、自写实现，未引入其代码/依赖。
- 对比评测（pdfmarkdown.app 9 工具实测、KolmoPDF/LlamaIndex 2026 榜单）：共识仍是扫描/公式/多栏 PDF 需版式模型，轻量工具胜在零安装与格式广度。本轮以格式广度补强，PDF 粗提取短板如实保留。

## 2026-12-27 轮复搜（muse 已真实联网搜，逐家列名；本轮据其结果落地）
| 竞品（来源） | 搜到/实测短板 | 学到→抽哪条 | 本轮落地 / 没做 |
|---|---|---|---|
| Microsoft MarkItDown（raw.githubusercontent.com 文件格式参考、synopolis.com、johal.in 实测） | xlsx 读全部工作表、隐藏表也进输出有泄露风险；合并单元格毁表头；公式无缓存出 NaN；数字格式丢失（如 7.5% 变 0.075）；docx 页眉页脚/批注被丢 | 隐藏表不能静默泄露；合并表头不能被吃成空；页眉页脚不能静默丢 | 落地：隐藏表默认明示标注警告 + `--skip-hidden` 跳过并注明；合并非左上角填充左上角值；docx 页眉/页脚末尾分节去重。没做：公式计算、数字/日期格式还原、批注（留短板） |
| Docling（markdown.land、itechguides.com、docs.rs docling-core） | docx 有 header/footer sections、comment back-refs；隐藏表被丢但静默 | 页眉页脚应成独立分节；丢弃也必须明示、不能静默 | 落地：页眉/页脚独立分节（## 页眉/## 页脚）；跳过隐藏表时在输出注明表名。没做：批注 back-refs、版式模型 |
| Pandoc（markdown.land） | docx 结构好；不读 xlsx/pdf | docx 结构化分节值得学；xlsx 覆盖是本工具相对优势要守住 | 落地：页眉页脚结构化分节；xlsx 隐藏表/合并继续补强。没做：多格式互转 |

## 2026-12-28 轮：xlsx 公式缓存（muse 已真实联网搜，逐家列名；只学思路、自写实现）
| 竞品（来源域名） | 搜到什么 | 学到→抽哪条 | 本轮落地 / 没做 |
|---|---|---|---|
| xlsx skill（skills.trueorfalse.dev） | xlsx 公式格 `<f>` 是公式、`<v>` 是上次计算的缓存值，两者是两回事 | 转换器读到的数字可能只是旧缓存，必须与公式本身区分明示 | 落地：`--formulas value/formula/both` 三口径 + 表后统计警告。没做：公式求值引擎 |
| XlsxWriter 缓存值说明（python-excel-automation.com） | 脚本生成文件常把缓存写成 0（或无缓存），Excel 打开会重算、但转换器不会，于是读出 0/空白冒充结果 | 无缓存不能出空白、缓存 0 不能当真值默默输出，要计数明示 | 落地：无缓存明示 `=公式`；统计行报有缓存/无缓存数并警告缓存可能过期。没做：判定缓存是否过期（无从判定，如实写短板） |
| DeepTutor xlsx（tessl.io） | 同上：公式与缓存值分离，读缓存前要意识到它可能缺失/过期 | 错误缓存（#DIV/0!/#REF!/#VALUE!/#NAME?/#N/A）也是缓存的一种，要单独计数提示而非混在数字里 | 落地：统计行单列缓存为错误值数及错误类型计数（t="e" 判定，t="str" 字符串结果不误报）。没做：错误成因诊断 |
| datahacks.dev（xlsx 公式/缓存相关） | 脚本生成文件无缓存时读出空、或缓存过期，打开 Excel 才重算 | 「静默输出缓存」是数据可信度问题，转换输出必须自带口径说明 | 落地：含公式格的表后一行明示总数/有缓存/无缓存/错误数 + 当前口径；无公式表不加噪音；共享/数组公式从属格无公式文本时明示。没做：重算、等效公式还原 |

## 2026-12-29 轮：docx 批注与修订痕迹（muse 已真实联网搜，逐家列名；只学思路、自写实现）
| 竞品（来源域名） | 搜到什么 | 学到→抽哪条 | 本轮落地 / 没做 |
|---|---|---|---|
| Pandoc（blog.mnmnote.com、hubnx.com） | docx 默认按 accept 处理修订且忽略批注，`--track-changes=all` 才保留插入/删除/批注及作者时间 | 默认丢批注是主流转换器的通病；保留时必须带作者/时间且锚点可定位 | 落地：批注默认保留（锚点 `[批注N]`+文末批注节含作者/日期/锚定文本），`--comments omit` 对应「忽略」口径；修订按 accept 转换并计数警告。没做：reject/all 三模式、删除文本与修订作者/时间保留 |
| Mammoth / MarkItDown（lensup.ai 实测） | 两者默认丢 docx 批注，转换后批注无声消失 | 「静默丢」是短板本身：要么保留，要么明示，不能无声 | 落地：批注默认保留；孤儿批注、锚点 id 缺失、坏 comments.xml 一律明示而非静默丢。没做：无 |
| docx-md-comments（PyPI） | 专门保 comment anchors、threaded replies、active/resolved 状态 | 批注的完整信息=锚点+回复串+已解决状态，缺一不可；回复靠 commentsExtended.xml 的 paraIdParent、状态靠 done | 落地：自写解析 comments.xml+commentsExtended.xml，回复缩进成串、已解决/未解决按 done 列出（无记录不推断）。没做：批注内图片/格式还原、@提及解析 |

## 2026-12-29 轮（续）：docx 修订三模式 accept/reject/all（muse 已真实联网搜，逐家列名；只学思路、自写实现）
| 竞品（来源域名） | 搜到什么 | 学到→抽哪条 | 本轮落地 / 没做 |
|---|---|---|---|
| Pandoc（pandoc.org MANUAL、manpages.debian.org、man.archlinux.org） | `--track-changes=accept\|reject\|all`：accept 默认纳入插入忽略删除，reject 相反，all 两者都保留并带 author/time，段落插入/删除有 paragraph-insertion/deletion 标记；accept/reject 忽略批注 | 三模式命名与默认口径照此；段落标记修订要单独处理不能当普通 run；批注与修订在本工具已有独立 `--comments` 开关，保持正交、不改批注默认（与 Pandoc 把批注绑进 track-changes 不同，如实说明） | 落地：`--track-changes accept/reject/all` 贯穿核心/CLI/GUI/zip/eml 内嵌，默认 accept 与此前一致；段落标记 accept/reject 合并下一段、all 分段标记。没做：把批注并入 track-changes（保持正交是刻意选择） |
| fileformats.org（DOCX revisions） | w:ins/w:del 带 w:id/w:author/w:date（date 可缺），删除文本在 w:delText 不是 w:t；moveFrom/moveTo 成对，range markers 带 name；段落标记修订在 w:pPr/w:rPr 的 w:ins/w:del；表格行修订在 w:trPr | 作者/日期缺失必须明示未知不编造；删除文本要读 delText；move 与 range markers 不能静默丢、all 标记应带 name；行修订在 trPr、单元格在 tcPr（cellIns/cellDel） | 落地：all 标记【插入/删除/移入/移出：作者@日期】（缺失明示未知）；moveFrom/moveTo 与 move/customXml 范围标记三模式处理、all 含 name；行/单元格修订按口径保留/去掉、all 标记。没做：无 |
| recursiveai.org（onedocument revisions）、codexskills.dev | Accept：ins/moveTo 保留、del/moveFrom 去掉；Reject 相反，delText 还原；moveFrom 内文本可能是 w:t 也可能是 w:delText，读取两者都接受；rPrChange/pPrChange 存旧格式 | moveFrom 双读 t/delText；嵌套修订按祖先语义取「与」（ins 内 del、del 内 ins）；格式变更存的是旧格式、还原需格式引擎，轻量工具应计数明示而非假装 | 落地：moveFrom 双读；嵌套取「与」并有测试；格式变更（*Change）三模式只计数警告不还原旧格式。没做：旧格式还原、修订的 Word 级回写（标记为纯文本） |
