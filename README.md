# 小狗文档转换 puppy-convert v1.1.1

文档转 Markdown，本地转换，无广告、无 360 式捆绑、无会员。纯 Python 标准库 + tkinter，零第三方依赖；docx/xlsx/pptx 用 zipfile + XML 自写解析（只读内存、不解压落盘，zip 内路径防穿越）。

## 支持格式
| 格式 | 转换 |
|---|---|
| .txt / .md | 直通整理（换行/空行规范化） |
| .html / .htm | 标题、链接、图片、表格、代码块、列表、引用、加粗斜体 |
| .csv / .tsv | Markdown 表格（自动嗅探分隔符，竖线转义） |
| .json | 标题层级 + 对象数组转表格 / 列表 |
| .xml | 标题层级 + 属性 + 文本 |
| .docx | 段落、标题样式、加粗/斜体、列表、表格、超链接、图片引用 |
| .xlsx | 多工作表 → Markdown 表（共享字符串、内联字符串、公式缓存值） |
| .pptx | 每页标题 + 正文要点 + 表格 + 图片引用 + 讲者备注 |
| .pdf | **粗提取**：标准库解析文本流/Tj/TJ 操作符 |
| .epub | 按 OPF spine 顺序转章节（书名/作者，跳过 linear=no 导航） |
| .zip | 遍历包内支持文档合并一篇（不递归嵌套 zip，逐文件失败标注） |

批量：目录递归转换，保留相对路径，跳过不支持格式并报告，输出重名自动加 `-1` 不覆盖。
HTML 任务列表（checkbox）与删除线保留。资源上限：单文件 ≤100MB、zip 条目 ≤2000、解压后 ≤200MB（防解压炸弹），超限明确拒绝。

## 用法
```bash
python puppy_convert.py                 # 打开 GUI
python puppy_convert.py convert 报告.docx -o 报告.md
python puppy_convert.py convert a.html --stdout
python puppy_convert.py batch ./文档 -o ./markdown
python puppy_convert.py formats
python puppy_convert.py demo -o ./demo   # 生成样例并转换
python -m unittest discover -s tests -v
python build.py                          # PyInstaller 打包（需 pip install pyinstaller）
```

## 诚实短板
- **PDF 只是粗提取**：不做版式/多栏/表格结构还原，不保证阅读顺序；**扫描件（无文本层）不支持，需 OCR**；加密、特殊字体编码（无 ToUnicode 的 CID）可能乱码或提取不到。
- docx：不还原页眉页脚、脚注、文本框、浮动图片位置、复杂编号（有序列表统一为无序）、合并单元格；图片只保留引用路径，不导出图片文件。
- xlsx：不计算公式（只用缓存值，无缓存显示公式）、不还原数字/日期格式、合并单元格与图表不处理，隐藏工作表也会转换（转换前请检查敏感表）。
- pptx：不还原动画、图表数据、SmartArt、母版占位顺序可能与视觉顺序不同。
- HTML：不执行 JS，复杂嵌套表格/布局降级为普通表格或文本。
- 不支持旧格式 .doc/.xls/.ppt、图片 OCR、音频转写、YouTube（markitdown 有，本工具没有）；EPUB 只转 spine 章节文本，不导出图片/样式，DRM 书不支持；zip 内嵌套 zip 不递归。
- 输出面向阅读/喂给 AI 整理，不保证能无损转回原格式。
