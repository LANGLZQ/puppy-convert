# 小狗文档转换 puppy-convert v1.2.0

文档转 Markdown，本地转换，无广告、无 360 式捆绑、无会员。纯 Python 标准库 + tkinter，零第三方依赖；docx/xlsx/pptx 用 zipfile + XML 自写解析（只读内存、不解压落盘，zip 内路径防穿越）。

## 支持格式
| 格式 | 转换 |
|---|---|
| .txt / .md | 直通整理（换行/空行规范化） |
| .html / .htm | 标题、链接、图片、表格、代码块、列表、引用、加粗斜体 |
| .csv / .tsv | Markdown 表格（自动嗅探分隔符，竖线转义） |
| .json | 标题层级 + 对象数组转表格 / 列表 |
| .xml | 标题层级 + 属性 + 文本 |
| .docx | 段落、标题样式、加粗/斜体/删除线、列表、表格、超链接、图片引用、脚注/尾注、文本框、页眉/页脚（末尾分节、相同去重）、批注（默认保留：锚点 `[批注N]` + 文末「## 批注」含作者/日期/锚定文本/回复层级/已解决状态，`--comments omit` 省略）、修订三模式 `--track-changes accept/reject/all`（默认 accept 接受修订；reject 恢复删除；all 双保留标记作者/日期）+计数警告 |
| .xlsx | 多工作表 → Markdown 表（共享/内联字符串；公式三口径 `--formulas value/formula/both` + 表后缓存统计警告；合并单元格填充左上角值；隐藏表默认明示标注警告，`--skip-hidden` 跳过并注明） |
| .pptx | 每页标题 + 正文要点 + 表格 + 图片引用 + 讲者备注 |
| .pdf | **粗提取**：标准库解析文本流/Tj/TJ 操作符 |
| .epub | 按 OPF spine 顺序转章节（书名/作者，跳过 linear=no 导航） |
| .zip | 遍历包内支持文档合并一篇（不递归嵌套 zip，逐文件失败标注） |
| .odt / .ods / .odp | OpenDocument：正文标题/列表/表格、多工作表、每页+备注 |
| .eml | 主题/发件人/日期 + 正文 + 附件清单（支持附件内联转换） |
| .rtf | 段落、加粗/斜体/删除线、Unicode（自写扫描器） |

批量：目录递归转换，保留相对路径，跳过不支持格式并报告，输出重名自动加 `-1` 不覆盖。
HTML 任务列表（checkbox）与删除线保留。资源上限：单文件 ≤100MB、zip 条目 ≤2000、解压后 ≤200MB（防解压炸弹），超限明确拒绝。

## 用法
```bash
python puppy_convert.py                 # 打开 GUI
python puppy_convert.py convert 报告.docx -o 报告.md
python puppy_convert.py convert a.html --stdout
python puppy_convert.py convert 表.xlsx --skip-hidden   # 跳过隐藏工作表
python puppy_convert.py convert 表.xlsx --formulas both  # 公式格：缓存值后附公式（value 默认/formula 只出公式）
python puppy_convert.py convert 报告.docx --comments omit  # 省略 docx 批注（默认 include 保留）
python puppy_convert.py convert 报告.docx --track-changes reject  # 拒绝全部修订：去插入、恢复删除（默认 accept）
python puppy_convert.py convert 报告.docx --track-changes all     # 双保留修订，【插入/删除：作者@日期】标记区分
python puppy_convert.py batch ./文档 -o ./markdown [--skip-hidden] [--formulas value|formula|both] [--comments include|omit] [--track-changes accept|reject|all]
python puppy_convert.py formats
python puppy_convert.py demo -o ./demo   # 生成样例并转换
python -m unittest discover -s tests -v
python build.py                          # PyInstaller 打包（需 pip install pyinstaller）
```

## 诚实短板
- **PDF 只是粗提取**：不做版式/多栏/表格结构还原，不保证阅读顺序；**扫描件（无文本层）不支持，需 OCR**；加密、特殊字体编码（无 ToUnicode 的 CID）可能乱码或提取不到。
- docx：页眉/页脚只提取文字与表格并在末尾分节去重，不区分首页/奇偶页类型，页码等域代码不还原；不还原浮动图片位置、复杂编号（有序列表统一为无序）、表格合并单元格；图片只保留引用路径，不导出图片文件。批注默认保留（锚点标记+文末批注节，孤儿批注明示无锚点、坏 comments.xml 警告后继续正文），回复层级/已解决状态只在 commentsExtended.xml 有记录时列出、无记录不推断，锚定文本超 300 字截断并明示，`--comments omit` 可省略（CLI 开关，GUI 默认保留）。修订痕迹（tracked changes）三模式 `--track-changes`（GUI 选项区有同名下拉）：accept（默认）插入/移入纳入、删除/移出去掉，不保留被去掉一侧的文本与作者/时间；reject 相反（删除文本从 delText/t 恢复）；all 双保留并以【插入/删除/移入/移出：作者@日期】…【/插入】等纯文本标记区分（作者/日期缺失明示未知，标记不是 Word 修订、删标记即得混合文本）。moveFrom/moveTo、move/customXml 范围标记、嵌套修订（按祖先语义取「与」）、段落标记（accept/reject 按口径合并下一段、all 分段标记）、表格行/单元格修订（按口径保留/去掉整行整格、all 标记）同口径处理，正文/页眉/页脚/脚注/尾注/批注正文一致，计数警告汇总。短板：格式变更（rPrChange/pPrChange 等存的旧格式）三模式都不还原、只计数；未配对/未闭合的范围标记只计数警告、其界定作用按已见标记处理；段落合并为直接拼接不补空格；脚注/批注正文为纯文本（不还原其中加粗/链接/图片）；批注锚点只扫正文与页眉/页脚（脚注内锚点不定位）。
- xlsx：**不重算公式**——`<f>` 是公式、`<v>` 只是上次计算的缓存值，脚本生成文件常无缓存或缓存 0/过期，缓存是否过期无法判定。`--formulas value`（默认）出缓存值、无缓存明示 `=公式`，`formula` 只出公式，`both` 出 `缓存值（=公式）`；含公式格的表后附统计行（总数/有缓存/无缓存/错误缓存及类型，如 #DIV/0!、#N/A）。共享/数组公式从属格常无公式文本，只能明示「见主公式格」、不还原其等效公式。不还原数字/日期格式（如 7.5% 可能显示 0.075）、图表不处理。合并单元格口径：非左上角格重复填充左上角值（便于筛选/喂 AI，但求和、计数会重复，统计时注意；单表填充上限 50000 格，超限截断并在输出明示）。隐藏工作表（hidden/veryHidden）默认明示标注警告并包含内容，`--skip-hidden` 跳过内容并注明表名（表名本身仍出现在输出中）。
- pptx：不还原动画、图表数据、SmartArt、母版占位顺序可能与视觉顺序不同。
- HTML：不执行 JS，复杂嵌套表格/布局降级为普通表格或文本。
- 不支持旧格式 .doc/.xls/.ppt、Outlook .msg、图片 OCR、音频转写、YouTube（markitdown 有，本工具没有）；EPUB 只转 spine 章节文本，不导出图片/样式，DRM 书不支持；zip 内嵌套 zip 不递归。
- ODF：不还原图表/公式计算/合并单元格跨度/母版样式，加密 ODF 不支持；EML 附件只内联转换支持格式（限深限量），不落盘提取；RTF 不还原表格结构（单元格降级为制表符）、图片与域代码。
- 输出面向阅读/喂给 AI 整理，不保证能无损转回原格式。
