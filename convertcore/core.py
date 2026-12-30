"""小狗文档转换核心：纯标准库，文档 -> Markdown。自写实现，不依赖第三方。"""
import csv, email, io, json, posixpath, re, zipfile, zlib
from email import policy
from email.parser import BytesParser
from urllib.parse import unquote
from html.parser import HTMLParser
from pathlib import Path, PurePosixPath
from xml.etree import ElementTree as ET

VERSION = "1.2.0"
MAX_INPUT_BYTES = 100 * 1024 * 1024
MAX_ZIP_ENTRIES = 2000
MAX_ZIP_UNCOMPRESSED = 200 * 1024 * 1024
MAX_ZIP_FILES_CONVERTED = 500
SUPPORTED = {".txt",".md",".markdown",".html",".htm",".csv",".tsv",".json",".xml",".docx",".xlsx",".pptx",".pdf",".epub",".zip",".odt",".ods",".odp",".eml",".rtf"}
FORMATS = [
 (".txt/.md","纯文本/Markdown 直通整理"),(".html/.htm","标题/链接/图片/表格/代码/列表"),
 (".csv/.tsv","Markdown 表格"),(".json","标题层级+表格/列表"),(".xml","标题层级+属性"),
 (".docx","段落/标题样式/加粗斜体/表格/图片引用/超链接/脚注/页眉页脚/批注（--comments include|omit）/修订（--track-changes accept|reject|all）"),
 (".xlsx","多工作表->Markdown 表（隐藏表标注/--skip-hidden、合并单元格填充、公式 --formulas value/formula/both）"),(".pptx","每页标题+正文+表格+备注"),
 (".pdf","粗提取文本流（扫描件不支持）"),
 (".epub","按 OPF spine 顺序转章节（书名/作者）"),
 (".zip","遍历包内支持文档合并（不递归嵌套 zip，带资源上限）"),
 (".odt/.ods/.odp","OpenDocument：标题/列表/表格/每页+备注（content.xml 自写解析）"),
 (".eml","邮件：主题/发件人/日期+正文+附件清单（支持附件内联转换）"),
 (".rtf","富文本：段落/加粗斜体删除线/Unicode（自写扫描器）"),
]

def decode(data: bytes) -> str:
    for enc in ("utf-8-sig","utf-8","gb18030"):
        try: return data.decode(enc)
        except UnicodeDecodeError: pass
    return data.decode("utf-8","replace")

def clean_md(s: str) -> str:
    s = s.replace("\r\n","\n").replace("\r","\n")
    s = "\n".join(line.rstrip() for line in s.split("\n"))
    s = re.sub(r"\n{3,}","\n\n",s)
    return s.strip() + ("\n" if s.strip() else "")

def escape_cell(v) -> str:
    return str(v if v is not None else "").replace("\\","\\\\").replace("|","\\|").replace("\r\n","<br>").replace("\n","<br>").strip()

def md_table(rows):
    rows = [[escape_cell(c) for c in r] for r in rows if any(str(c).strip() for c in r)]
    if not rows: return ""
    width = max(len(r) for r in rows)
    rows = [r + [""]*(width-len(r)) for r in rows]
    out = ["| " + " | ".join(rows[0]) + " |", "| " + " | ".join(["---"]*width) + " |"]
    out += ["| " + " | ".join(r) + " |" for r in rows[1:]]
    return "\n".join(out)

# ---------- txt / csv / json / xml ----------
def convert_text(data): return clean_md(decode(data))

def convert_csv(data, ext=".csv"):
    text = decode(data)
    delim = "\t" if ext == ".tsv" else ","
    if ext == ".csv":
        try: delim = csv.Sniffer().sniff(text[:4096], delimiters=",;\t|").delimiter
        except Exception: pass
    rows = list(csv.reader(io.StringIO(text), delimiter=delim))
    return clean_md(md_table(rows)) if rows else ""

def _json_md(v, level=2):
    lines=[]
    if isinstance(v, dict):
        if not v: return "（空对象）"
        for k,val in v.items():
            if isinstance(val,(dict,list)) and val:
                lines += ["#"*min(level,6)+" "+str(k), "", _json_md(val, level+1), ""]
            else:
                lines.append(f"- **{k}**：{_scalar(val)}")
        return "\n".join(lines)
    if isinstance(v, list):
        if not v: return "（空列表）"
        if all(isinstance(x,dict) for x in v):
            keys=[]
            for x in v:
                for k in x:
                    if k not in keys: keys.append(k)
            if keys and all(not isinstance(x.get(k),(dict,list)) for x in v for k in keys):
                return md_table([keys]+[[_scalar(x.get(k,"")) for k in keys] for x in v])
        out=[]
        for i,x in enumerate(v,1):
            if isinstance(x,(dict,list)):
                out += [f"### 第 {i} 项" if level<=3 else f"**第 {i} 项**","",_json_md(x,level+1),""]
            else: out.append(f"- {_scalar(x)}")
        return "\n".join(out)
    return _scalar(v)

def _scalar(v):
    if v is None: return "null"
    if isinstance(v,bool): return "true" if v else "false"
    if isinstance(v,(dict,list)): return "`"+json.dumps(v,ensure_ascii=False)+"`"
    return str(v)

def convert_json(data):
    obj=json.loads(decode(data))
    if isinstance(obj,(dict,list)): return clean_md(_json_md(obj))
    return clean_md(f"```json\n{json.dumps(obj,ensure_ascii=False,indent=2)}\n```")

def _local(tag): return tag.rsplit("}",1)[-1]
def _xml_md(el, level=2):
    lines=[]
    title=_local(el.tag)
    attrs=", ".join(f"{_local(k)}={v}" for k,v in el.attrib.items())
    lines.append("#"*min(level,6)+" "+title+(f"（{attrs}）" if attrs else ""))
    text=(el.text or "").strip()
    if text: lines += ["",text]
    for child in el:
        lines += ["",_xml_md(child,level+1)]
        tail=(child.tail or "").strip()
        if tail: lines += ["",tail]
    return "\n".join(lines)

def convert_xml(data):
    root=ET.fromstring(data)
    return clean_md(_xml_md(root))

# ---------- HTML ----------
class _HTML(HTMLParser):
    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.out=[]; self.skip=0; self.list_stack=[]; self.link=None; self.link_text=[]
        self.in_pre=False; self.pre=[]; self.table=None; self.row=None; self.cell=None
        self.bold=0; self.italic=0; self.code=0; self.quote=0
    def _add(self,s):
        if self.cell is not None: self.cell.append(s)
        elif self.link is not None: self.link_text.append(s)
        elif self.in_pre: self.pre.append(s)
        else: self.out.append(s)
    def handle_starttag(self,tag,attrs):
        a=dict(attrs)
        if tag in ("script","style","head"): self.skip+=1; return
        if self.skip: return
        if tag in ("h1","h2","h3","h4","h5","h6"): self._add("\n\n"+"#"*int(tag[1])+" ")
        elif tag=="p": self._add("\n\n")
        elif tag=="br": self._add("\n")
        elif tag=="hr": self._add("\n\n---\n\n")
        elif tag in ("strong","b"): self.bold+=1; self._add("**")
        elif tag in ("em","i"): self.italic+=1; self._add("*")
        elif tag=="code" and not self.in_pre: self.code+=1; self._add("`")
        elif tag in ("del","s","strike"): self._add("~~")
        elif tag=="input" and a.get("type","").lower()=="checkbox":
            self._add("[x] " if "checked" in a else "[ ] ")
        elif tag=="pre": self.in_pre=True; self.pre=[]
        elif tag=="blockquote": self.quote+=1; self._add("\n\n> ")
        elif tag in ("ul","ol"): self.list_stack.append([tag,0]); self._add("\n")
        elif tag=="li":
            indent="  "*max(0,len(self.list_stack)-1)
            if self.list_stack and self.list_stack[-1][0]=="ol":
                self.list_stack[-1][1]+=1; marker=f"{self.list_stack[-1][1]}. "
            else: marker="- "
            self._add(f"\n{indent}{marker}")
        elif tag=="a": self.link=a.get("href",""); self.link_text=[]
        elif tag=="img":
            alt=a.get("alt","图片"); src=a.get("src","")
            if src: self._add(f"![{alt}]({src})")
        elif tag=="table": self.table=[]
        elif tag=="tr" and self.table is not None: self.row=[]
        elif tag in ("th","td") and self.row is not None: self.cell=[]
    def handle_endtag(self,tag):
        if tag in ("script","style","head"):
            if self.skip: self.skip-=1
            return
        if self.skip: return
        if tag in ("h1","h2","h3","h4","h5","h6","p"): self._add("\n\n")
        elif tag in ("strong","b"): self._add("**")
        elif tag in ("em","i"): self._add("*")
        elif tag=="code" and not self.in_pre: self._add("`")
        elif tag in ("del","s","strike"): self._add("~~")
        elif tag=="pre":
            self.in_pre=False
            self.out.append("\n\n```\n"+"".join(self.pre).strip("\n")+"\n```\n\n")
        elif tag=="blockquote": self.quote=max(0,self.quote-1); self._add("\n\n")
        elif tag in ("ul","ol"):
            if self.list_stack: self.list_stack.pop()
            self._add("\n")
        elif tag=="a":
            text="".join(self.link_text).strip() or self.link
            href=self.link; self.link=None; self.link_text=[]
            self._add(f"[{text}]({href})" if href else text)
        elif tag in ("th","td") and self.cell is not None:
            self.row.append("".join(self.cell).strip()); self.cell=None
        elif tag=="tr" and self.table is not None and self.row is not None:
            if self.row: self.table.append(self.row)
            self.row=None
        elif tag=="table" and self.table is not None:
            self.out.append("\n\n"+md_table(self.table)+"\n\n"); self.table=None
    def handle_data(self,data):
        if self.skip: return
        if self.in_pre or self.cell is not None or self.link is not None: self._add(data)
        else: self._add(re.sub(r"[ \t]+"," ",data))

def convert_html(data):
    p=_HTML(); p.feed(decode(data)); p.close()
    return clean_md("".join(p.out))

# ---------- OOXML helpers ----------
def is_safe_zip_name(name):
    return bool(name) and not name.startswith(("/","\\")) and ".." not in Path(name).parts and ":" not in name.split("/")[0]

def _zip(data):
    z=zipfile.ZipFile(io.BytesIO(data))
    infos=z.infolist()
    if len(infos)>MAX_ZIP_ENTRIES:
        raise ValueError(f"zip 条目过多（{len(infos)} > {MAX_ZIP_ENTRIES}），已拒绝（防解压炸弹）")
    total=sum(i.file_size for i in infos)
    if total>MAX_ZIP_UNCOMPRESSED:
        raise ValueError(f"zip 解压后过大（{total} > {MAX_ZIP_UNCOMPRESSED} 字节），已拒绝（防解压炸弹）")
    for n in z.namelist():
        if not is_safe_zip_name(n): raise ValueError(f"zip 内含不安全路径，已拒绝：{n}")
    return z

def _rels(z, path):
    out={}
    if path not in z.namelist(): return out
    root=ET.fromstring(z.read(path))
    for el in root:
        out[el.get("Id","")] = el.get("Target","")
    return out

def _attr(el, name):
    for k,v in el.attrib.items():
        if _local(k)==name: return v
    return ""

# ---------- DOCX ----------
COMMENT_MODES = ("include", "omit")

def _validate_comments(comments):
    if comments not in COMMENT_MODES:
        raise ValueError(f"非法 comments 参数：{comments!r}（应为 include/omit 之一）")
    return comments

TRACK_CHANGES_MODES = ("accept", "reject", "all")
# 修订元素 -> (类型, 中文标记)：insert 类 accept/all 保留、reject 去掉；
# delete 类 reject/all 保留（恢复）、accept 去掉。moveTo 属 insert、moveFrom 属 delete。
_REV_KINDS = {"ins": ("insert", "插入"), "moveTo": ("insert", "移入"),
              "del": ("delete", "删除"), "moveFrom": ("delete", "移出"),
              "cellIns": ("insert", "单元格插入"), "cellDel": ("delete", "单元格删除")}
# 范围标记（空元素成对界定一段内容，内容本身不被包裹；带 w:name/author/date）
_REV_RANGE_START = {"moveToRangeStart": ("insert", "移入"), "moveFromRangeStart": ("delete", "移出"),
                    "customXmlMoveToRangeStart": ("insert", "移入"),
                    "customXmlMoveFromRangeStart": ("delete", "移出"),
                    "customXmlInsRangeStart": ("insert", "插入"),
                    "customXmlDelRangeStart": ("delete", "删除")}
_REV_RANGE_END = {"moveToRangeEnd": "移入", "moveFromRangeEnd": "移出",
                  "customXmlMoveToRangeEnd": "移入", "customXmlMoveFromRangeEnd": "移出",
                  "customXmlInsRangeEnd": "插入", "customXmlDelRangeEnd": "删除"}

def _validate_track_changes(track_changes):
    if track_changes not in TRACK_CHANGES_MODES:
        raise ValueError(f"非法 track_changes 参数：{track_changes!r}"
                         "（应为 accept/reject/all 之一）")
    return track_changes

def _rev_meta(el):
    """修订作者/日期：属性缺失明示未知，不编造。"""
    return _attr(el, "author") or "作者未知", _attr(el, "date") or "日期未知"

def _rev_sanitize_meta(s):
    # 作者/日期进标记头：去掉会破坏标记结构的字符（全角括号、@ 分隔符、换行、竖线）
    return re.sub(r"\s+", " ", s.replace("【", "〔").replace("】", "〕")
                  .replace("@", "＠").replace("|", "｜")).strip()

def _rev_escape_inner(s):
    """all 模式标记内文转义：只处理会冒充标记边界的序列，保留内文原有 Markdown
    （加粗/链接/批注标记等）；竖线在表格里由 md_table 的 escape_cell 统一转义。"""
    return re.sub(r"【(?=/?(?:插入|删除|移入|移出|段落标记|行插入|行删除|"
                  r"单元格插入|单元格删除))", "【 ", s)

def _rev_wrap(label, author, date, inner, name=""):
    head = f"【{label}：{_rev_sanitize_meta(author)}@{_rev_sanitize_meta(date)}"
    if name: head += f" name={_rev_sanitize_meta(name)}"
    head += "】"
    if not inner.strip(): inner = inner + "（空）"
    # 内文不整体转义：内层修订标记是本工具生成的、须保留；原文里冒充标记的序列
    # 已在 run/纯文本源头按 all 模式转义（见 _docx_run/_docx_plain_text）
    return head + inner + f"【/{label}】"

def _rev_open(label, author, date, name=""):
    head = f"【{label}：{_rev_sanitize_meta(author)}@{_rev_sanitize_meta(date)}"
    if name: head += f" name={_rev_sanitize_meta(name)}"
    return head + "】"

def _rev_visible(rev_stack, mode):
    """rev_stack 为祖先修订类型列表（insert/delete，含范围标记）。
    accept 只留 insert、reject 只留 delete、all 全留；嵌套按「与」判定：
    如 ins 内嵌 del，accept 下删除部分仍去掉、reject 下整段插入去掉。"""
    if mode == "all": return True
    want = "insert" if mode == "accept" else "delete"
    return all(t == want for t in rev_stack)

def _para_mark_revisions(p):
    """段落标记修订：w:pPr/w:rPr 下的 w:ins/w:del/moveFrom/moveTo（空元素，
    表示段落标记本身被插入/删除）。返回 [(类型, 标记, 作者, 日期)]。"""
    out = []
    for el in p:
        if _local(el.tag) != "pPr": continue
        for sub in el:
            if _local(sub.tag) != "rPr": continue
            for rev in sub:
                ln = _local(rev.tag)
                if ln in _REV_KINDS and ln not in ("cellIns", "cellDel"):
                    kind, label = _REV_KINDS[ln]
                    author, date = _rev_meta(rev)
                    out.append((kind, label, author, date))
    return out

def _docx_plain_text(el, mode, ctx=None):
    """纯文本渲染（脚注/尾注/批注正文用）：与正文同一修订口径——accept 留插入去删除、
    reject 相反（delText 与 t 都读）、all 双保留带标记；范围标记同样处理。
    不产出批注/脚注标记与图片（与此前脚注/批注的纯文本口径一致）。"""
    range_stack = []  # [(类型, 标记)]
    def walk(node, rev_stack):
        ln = _local(node.tag)
        if ln == "Fallback": return ""
        if ln in _REV_RANGE_START:
            kind, label = _REV_RANGE_START[ln]
            author, date = _rev_meta(node)
            range_stack.append((kind, label))
            return _rev_open(label, author, date, _attr(node, "name")) if mode == "all" else ""
        if ln in _REV_RANGE_END:
            label = _REV_RANGE_END[ln]
            for i in range(len(range_stack) - 1, -1, -1):
                if range_stack[i][1] == label:
                    del range_stack[i]
                    return f"【/{label}】" if mode == "all" else ""
            if ctx is not None: ctx["rev_unmatched_range_ends"] += 1
            return f"【/{label}（无对应开始）】" if mode == "all" else ""
        if ln in _REV_KINDS and ln not in ("cellIns", "cellDel"):
            kind, label = _REV_KINDS[ln]
            inner = "".join(walk(c, rev_stack + [kind]) for c in node)
            if mode == "all":
                author, date = _rev_meta(node)
                return _rev_wrap(label, author, date, inner)
            return inner
        if ln in ("t", "delText"):
            stack = [k for k, _ in range_stack] + rev_stack
            if not _rev_visible(stack, mode): return ""
            text = node.text or ""
            return _rev_escape_inner(text) if mode == "all" else text
        if ln in ("tab", "br", "cr"):
            stack = [k for k, _ in range_stack] + rev_stack
            return " " if _rev_visible(stack, mode) else ""
        if ln in ("pPr", "rPr", "commentReference", "footnoteReference",
                  "endnoteReference", "drawing", "pict"):
            return ""
        return "".join(walk(c, rev_stack) for c in node)
    text = walk(el, [])
    if range_stack and ctx is not None:
        ctx["rev_unclosed_ranges"] += len(range_stack)
    return text

def _scan_revisions(root, counts):
    """计数一处 XML（正文/页眉/页脚/脚注/批注）里的修订，分类不静默丢：
    内容插入/删除/移入/移出、段落标记、表格行/单元格、范围标记、格式变更
    （*Change 存旧格式，三模式都不还原旧格式，只计数警告）。Fallback 副本不重复计数。"""
    def walk(el, parent_ln, grandparent_ln):
        ln = _local(el.tag)
        if ln == "Fallback": return
        if ln in ("ins", "del", "moveTo", "moveFrom"):
            if parent_ln == "rPr" and grandparent_ln == "pPr":
                counts["para_mark_" + ("ins" if _REV_KINDS[ln][0] == "insert" else "del")] += 1
            elif parent_ln == "trPr":
                counts["row_" + ("ins" if _REV_KINDS[ln][0] == "insert" else "del")] += 1
            elif parent_ln == "tcPr":
                counts["cell_" + ("ins" if _REV_KINDS[ln][0] == "insert" else "del")] += 1
            elif parent_ln == "rPr":
                counts["format_change"] += 1  # run 属性里的 ins/del 属格式层，不还原
            else:
                counts[ln] += 1
        elif ln in ("cellIns", "cellDel"):
            counts["cell_" + ("ins" if ln == "cellIns" else "del")] += 1
        elif ln in _REV_RANGE_START:
            counts["range"] += 1
        elif ln.endswith("Change") and ln not in ("trackRevisions",):
            counts["format_change"] += 1
        for child in el: walk(child, ln, parent_ln)
    walk(root, "", "")
    return counts

def _new_rev_counts():
    return {k: 0 for k in ("ins", "del", "moveTo", "moveFrom", "para_mark_ins",
                           "para_mark_del", "row_ins", "row_del", "cell_ins",
                           "cell_del", "range", "format_change")}

def _comment_marker(ctx, cid):
    """正文锚点处的可读标记 [批注N]；omit 模式（ctx['comments'] 为 None）不留标记。
    同一批注只标记一次（rangeEnd 与 commentReference 谁先到谁标记）。"""
    if ctx is None or ctx.get("comments") is None: return ""
    if cid in ctx["comment_marked"]: return ""
    ctx["comment_marked"].add(cid)
    if cid not in ctx["comment_labels"]:
        ctx["comment_labels"][cid] = len(ctx["comment_labels"]) + 1
    return f"[批注{ctx['comment_labels'][cid]}]"

def _docx_comments(z, track_changes="accept", ctx=None):
    """解析 word/comments.xml（+ commentsExtended.xml 的回复层级/已解决状态），自写标准库解析。
    批注正文里的修订按 track_changes 同一口径处理（与 --comments 正交）。
    返回 (records, warnings, comments_root)；文件缺失返回空，XML 损坏只警告不崩溃。"""
    records, warnings = [], []
    names = set(z.namelist())
    if "word/comments.xml" not in names: return records, warnings, None
    try:
        root = ET.fromstring(z.read("word/comments.xml"))
    except Exception as e:
        warnings.append(f"⚠ 批注解析失败：word/comments.xml 不是有效的 XML（{e}），"
                        "批注正文未能提取；正文照常转换，批注锚点在正文中以 [批注N] 标记。")
        return records, warnings, None
    seen = set()
    for el in root:
        if _local(el.tag) != "comment": continue
        cid = _attr(el, "id")
        if cid in seen:
            warnings.append(f"⚠ word/comments.xml 中批注 id={cid} 重复，后一条已忽略。")
            continue
        seen.add(cid)
        paras, para_ids = [], []
        for p in el:
            if _local(p.tag) != "p": continue
            if _attr(p, "paraId"): para_ids.append(_attr(p, "paraId"))
            text = _docx_plain_text(p, track_changes, ctx)
            if text.strip(): paras.append(text.strip())
        if not paras:  # 批注内嵌表格等非段落结构时兜底取全部文本，不静默丢
            text = _docx_plain_text(el, track_changes, ctx).strip()
            if text: paras.append(text)
        records.append({"id": cid, "author": _attr(el, "author"), "date": _attr(el, "date"),
                        "initials": _attr(el, "initials"), "paras": paras, "para_ids": para_ids,
                        "parent_id": None, "parent_raw": "", "resolved": None})
    if "word/commentsExtended.xml" in names:
        try:
            ex_root = ET.fromstring(z.read("word/commentsExtended.xml"))
        except Exception as e:
            warnings.append(f"⚠ word/commentsExtended.xml 解析失败（{e}），批注的回复层级/已解决"
                            "状态未能提取；批注正文照常列出。")
            return records, warnings, root
        para_to_id, by_id = {}, {r["id"]: r for r in records}
        for r in records:
            for pid in r["para_ids"]: para_to_id.setdefault(pid, r["id"])
        for el in ex_root.iter():
            if _local(el.tag) != "commentEx": continue
            rec = by_id.get(para_to_id.get(_attr(el, "paraId"), ""))
            if rec is None: continue
            done = _attr(el, "done")
            if done != "": rec["resolved"] = done.lower() in ("1", "true", "on")
            parent_raw = _attr(el, "paraIdParent")
            if parent_raw:
                rec["parent_raw"] = parent_raw
                parent_id = para_to_id.get(parent_raw)
                if parent_id and parent_id != rec["id"]: rec["parent_id"] = parent_id
    return records, warnings, root

def _scan_comment_anchors(root, ctx):
    """预扫一处正文（document/页眉/页脚）：记录批注锚点 id 与被锚定的文本。
    锚定文本按当前 track_changes 口径取（accept 不含删除文本、reject 不含插入文本、
    all 两者都含，delText 与 t 都读）；锚点本身与修订口径正交，始终记录。"""
    active = []
    mode = ctx.get("track_changes", "accept")
    range_stack = []
    def note_anchor(cid):
        if cid not in ctx["comment_anchor_ids"]:
            ctx["comment_anchor_ids"].add(cid); ctx["comment_anchor_order"].append(cid)
    def walk(el, rev_stack):
        ln = _local(el.tag)
        if ln == "Fallback": return  # 备选副本不算锚定文本
        if ln in _REV_RANGE_START:
            range_stack.append(_REV_RANGE_START[ln]); return
        if ln in _REV_RANGE_END:
            label = _REV_RANGE_END[ln]
            for i in range(len(range_stack) - 1, -1, -1):
                if range_stack[i][1] == label: del range_stack[i]; break
            return
        if ln == "commentRangeStart":
            cid = _attr(el, "id"); note_anchor(cid)
            ctx["comment_range_ids"].add(cid); active.append(cid); return
        if ln == "commentRangeEnd":
            cid = _attr(el, "id"); note_anchor(cid)
            if cid in active: active.remove(cid)
            return
        if ln == "commentReference":
            note_anchor(_attr(el, "id")); return
        if ln in ("t", "delText", "tab", "br", "cr"):
            stack = [k for k, _ in range_stack] + rev_stack
            if _rev_visible(stack, mode):
                text = (el.text or "") if ln in ("t", "delText") else " "
                for cid in active:
                    ctx["comment_anchor_text"].setdefault(cid, []).append(text)
            return
        if ln in _REV_KINDS and ln not in ("cellIns", "cellDel"):
            rev_stack = rev_stack + [_REV_KINDS[ln][0]]
        for child in el: walk(child, rev_stack)
    walk(root, [])

def _docx_comments_section(ctx):
    """文末「## 批注」：逐条列作者/日期/锚定文本/正文/回复层级/已解决状态。
    孤儿批注（有正文、无锚点）明示无锚点；锚点 id 在 comments.xml 中缺失也明示，不静默丢。"""
    if ctx.get("comments") is None: return []
    records = list(ctx["comment_records"]); by_id = dict(ctx["comments"])
    for cid in ctx["comment_anchor_order"]:  # 有锚点但批注正文缺失（文件缺失/损坏/无此 id）
        if cid not in by_id:
            pseudo = {"id": cid, "author": "", "date": "", "initials": "", "paras": [],
                      "para_ids": [], "parent_id": None, "parent_raw": "", "resolved": None,
                      "unknown": True}
            records.append(pseudo); by_id[cid] = pseudo
    if not records: return []
    labels = ctx["comment_labels"]
    for cid in ctx["comment_anchor_order"]:  # 有锚点但正文未落标记（如只有 rangeStart）
        if cid not in labels: labels[cid] = len(labels) + 1
    children = {}
    for r in records:
        if r["parent_id"] and r["parent_id"] in by_id and r["parent_id"] != r["id"]:
            children.setdefault(r["parent_id"], []).append(r)
    roots = [r for r in records if not (r["parent_id"] and r["parent_id"] in by_id
                                        and r["parent_id"] != r["id"])]
    for r in roots:  # 孤儿批注（无锚点的独立批注）排在有锚点者之后编号
        if r["id"] not in labels: labels[r["id"]] = len(labels) + 1
    roots.sort(key=lambda r: labels[r["id"]])
    lines, visited = [], set()
    def render(rec, depth):
        if rec["id"] in visited: return
        visited.add(rec["id"])
        indent = "  " * depth
        head = f"[批注{labels[rec['id']]}]" if rec["id"] in labels else "回复"
        author = rec["author"] or rec["initials"] or "（未注明）"
        meta = f"作者：{author}"
        if rec["date"]: meta += f"；日期：{rec['date']}"
        if rec["resolved"] is not None:
            meta += "；状态：" + ("已解决" if rec["resolved"] else "未解决")
        if depth and rec["id"] in labels: meta += "；回复"
        lines.append(f"{indent}- **{head}** {meta}")
        anchored = re.sub(r"\s+", " ", "".join(
            ctx["comment_anchor_text"].get(rec["id"], []))).strip()
        if len(anchored) > 300: anchored = anchored[:300] + "…（锚定文本过长，已截断）"
        if rec["id"] in ctx["comment_range_ids"] and anchored:
            lines.append(f"{indent}  - 锚定文本：「{anchored}」")
        elif rec["id"] in ctx["comment_range_ids"]:
            lines.append(f"{indent}  - 锚定文本：（锚定范围为空，或锚定文本在当前修订口径下不显示）")
        elif rec["id"] in ctx["comment_anchor_ids"]:
            lines.append(f"{indent}  - 锚定文本：（点锚点，无锚定文本）")
        elif depth:
            lines.append(f"{indent}  - 锚点：同上级批注（本条为回复，未单独锚定）")
        else:
            lines.append(f"{indent}  - 锚定文本：（无锚点——正文中未找到该批注的锚点标记）")
        if rec.get("unknown"):
            lines.append(f"{indent}  - 批注：（正文缺失——word/comments.xml 中无此批注，"
                         "或批注文件缺失/损坏）")
        elif rec["paras"]:
            lines.append(f"{indent}  - 批注：{rec['paras'][0]}")
            lines.extend(f"{indent}    {p}" for p in rec["paras"][1:])
        else:
            lines.append(f"{indent}  - 批注：（空批注）")
        if rec["parent_raw"] and not rec["parent_id"]:
            lines.append(f"{indent}  - 回复对象：未能定位（commentsExtended 的 paraIdParent "
                         "无对应批注），按独立批注列出。")
        for child in children.get(rec["id"], []): render(child, depth + 1)
    for r in roots: render(r, 0)
    for r in records:  # 回复关系成环等异常时兜底，不丢批注
        if r["id"] not in visited: render(r, 0)
    return ["## 批注\n\n" + "\n".join(lines)]

def _docx_run(r, rels, ctx=None):
    parts=[]; bold=italic=strike=False
    for el in r.iter():
        ln=_local(el.tag)
        if ln=="b" and _attr(el,"val") not in ("0","false"): bold=True
        elif ln=="i" and _attr(el,"val") not in ("0","false"): italic=True
        elif ln=="strike" and _attr(el,"val") not in ("0","false","none"): strike=True
    for el in r:
        ln=_local(el.tag)
        if ln in ("t","delText"):
            # 删除文本在 delText；moveFrom 内 t/delText 都读（可见性由段落层按模式判定）
            text = el.text or ""
            if ctx is not None and ctx.get("track_changes") == "all":
                text = _rev_escape_inner(text)  # 原文冒充标记边界的序列转义，不破坏 all 标记结构
            parts.append(text)
        elif ln=="tab": parts.append("\t")
        elif ln in ("br","cr"): parts.append("\n")
        elif ln=="commentReference":
            parts.append(_comment_marker(ctx,_attr(el,"id")))
        elif ln in ("footnoteReference","endnoteReference") and ctx is not None:
            key=(ln,_attr(el,"id"))
            if key in ctx["notes"]:
                if key not in ctx["labels"]: ctx["labels"][key]=len(ctx["labels"])+1
                parts.append(f"[^{ctx['labels'][key]}]")
        elif ln=="drawing" or ln=="pict":
            for sub in el.iter():
                if _local(sub.tag)=="blip":
                    rid=_attr(sub,"embed"); target=rels.get(rid,"图片")
                    parts.append(f"![图片]({target})")
    text="".join(parts)
    if text.strip() and not text.startswith("!["):
        core=text.strip()
        if bold and italic: core=f"***{core}***"
        elif bold: core=f"**{core}**"
        elif italic: core=f"*{core}*"
        if strike: core=f"~~{core}~~"
        # preserve surrounding spaces roughly
        text=(" " if text[:1].isspace() else "")+core+(" " if text[-1:].isspace() else "")
    return text

def _docx_para(p, rels, ctx=None, rev_stack=()):
    style=""; ilvl=None; is_list=False
    for el in p.iter():
        ln=_local(el.tag)
        if ln=="pStyle": style=_attr(el,"val")
        elif ln=="numPr": is_list=True
        elif ln=="ilvl":
            try: ilvl=int(_attr(el,"val"))
            except Exception: ilvl=0
    mode=ctx.get("track_changes","accept") if ctx else "accept"
    # 范围标记状态存 ctx，跨段落/表格保留（move 范围常跨段）；无 ctx 时段内局部
    range_stack=ctx.setdefault("rev_range_stack",[]) if ctx is not None else []
    def visible(stack):
        return _rev_visible([k for k,_ in range_stack]+list(stack), mode)
    def render(children, stack):
        out=[]
        for child in children:
            ln=_local(child.tag)
            if ln=="r":
                if visible(stack): out.append(_docx_run(child,rels,ctx))
            elif ln=="hyperlink":
                rid=_attr(child,"id"); target=rels.get(rid,"")
                inner=render(child,stack).strip()
                if inner: out.append(f"[{inner}]({target})" if target else inner)
            elif ln in ("smartTag","sdt","sdtContent","customXml","fldSimple"):
                out.append(render(child,stack))
            elif ln in _REV_KINDS and ln not in ("cellIns","cellDel"):
                kind,label=_REV_KINDS[ln]
                inner=render(child,stack+(kind,))
                if mode=="all":
                    author,date=_rev_meta(child)
                    out.append(_rev_wrap(label,author,date,inner))
                else:
                    out.append(inner)  # 可见性已在 run 层按祖先栈判定（嵌套取「与」）
            elif ln in _REV_RANGE_START:
                kind,label=_REV_RANGE_START[ln]
                range_stack.append((kind,label))
                if mode=="all":
                    author,date=_rev_meta(child)
                    out.append(_rev_open(label,author,date,_attr(child,"name")))
            elif ln in _REV_RANGE_END:
                label=_REV_RANGE_END[ln]
                for i in range(len(range_stack)-1,-1,-1):
                    if range_stack[i][1]==label:
                        del range_stack[i]
                        if mode=="all": out.append(f"【/{label}】")
                        break
                else:
                    if ctx is not None: ctx["rev_unmatched_range_ends"]+=1
                    if mode=="all": out.append(f"【/{label}（无对应开始）】")
            elif ln=="commentRangeEnd":
                if visible(stack): out.append(_comment_marker(ctx,_attr(child,"id")))
            # commentRangeStart/bookmark*/proofErr/pPr 不产出文本
        return "".join(out)
    text=render(p,rev_stack).strip()
    if mode=="all":  # 段落标记修订在 all 下明示（accept/reject 的合并语义见 _docx_blocks）
        marks="".join(f"【段落标记{label}：{_rev_sanitize_meta(author)}@{_rev_sanitize_meta(date)}】"
                      for _kind,label,author,date in _para_mark_revisions(p))
        if marks: text=(text+marks) if text else marks
    if not text: return ""
    m=re.match(r"(?:Heading|标题)\s*([1-6])",style,re.I)
    if m: return "#"*int(m.group(1))+" "+re.sub(r"\*+","",text)
    if style.lower() in ("title","标题"): return "# "+re.sub(r"\*+","",text)
    if is_list: return "  "*(ilvl or 0)+"- "+text
    return text

def _revision_warning(counts, mode, ctx):
    """修订计数警告（三模式口径）：无修订不加噪音；格式变更/未配对范围标记如实计数。"""
    ins_n=counts["ins"]+counts["moveTo"]
    del_n=counts["del"]+counts["moveFrom"]
    extra=[]
    if counts["para_mark_ins"] or counts["para_mark_del"]:
        extra.append(f"段落标记修订 插入 {counts['para_mark_ins']} 处/删除 {counts['para_mark_del']} 处"
                     "（accept 下标记被删段落与下一段合并、reject 下标记被插入段落与下一段合并、"
                     "all 下分段保留并标记）")
    if counts["row_ins"] or counts["row_del"]:
        extra.append(f"表格行修订 插入 {counts['row_ins']} 行/删除 {counts['row_del']} 行"
                     "（按当前口径保留/去掉整行，all 下首格标记）")
    if counts["cell_ins"] or counts["cell_del"]:
        extra.append(f"单元格修订 插入 {counts['cell_ins']} 格/删除 {counts['cell_del']} 格"
                     "（按当前口径保留/去掉该格，all 下格内标记）")
    if counts["range"]:
        extra.append(f"范围标记修订 {counts['range']} 处（move/customXml range，"
                     "按当前口径处理其界定内容，all 下标记含 name）")
    if counts["format_change"]:
        extra.append(f"格式变更 {counts['format_change']} 处（rPrChange/pPrChange 等存旧格式，"
                     "三模式都不还原旧格式、只计数）")
    if ctx.get("rev_unmatched_range_ends"):
        extra.append(f"无对应开始的范围结束标记 {ctx['rev_unmatched_range_ends']} 处（已忽略其界定作用）")
    if ctx.get("rev_unclosed_ranges"):
        extra.append(f"未闭合的范围开始标记 {ctx['rev_unclosed_ranges']} 处"
                     "（其后内容按该修订类型处理到该部分结束）")
    if not (ins_n or del_n or extra): return None
    head=(f"> ⚠ 修订痕迹（tracked changes）：插入 {ins_n} 处（含移入 {counts['moveTo']} 处）、"
          f"删除 {del_n} 处（含移出 {counts['moveFrom']} 处）。")
    if mode=="accept":
        body=("本工具按「接受全部修订」（--track-changes accept，默认）口径转换："
              "插入/移入文字已纳入正文，删除/移出文字已省略"
              "（未保留删除文本及修订作者/时间；--track-changes reject 可恢复删除、"
              "all 可双保留并标记作者/日期）。")
    elif mode=="reject":
        body=("本工具按「拒绝全部修订」（--track-changes reject）口径转换："
              "插入/移入文字已去掉，删除/移出文字已恢复进正文"
              "（未保留插入文本及修订作者/时间；--track-changes accept 为接受口径、"
              "all 可双保留并标记作者/日期）。")
    else:
        body=("本工具按「保留全部修订」（--track-changes all）口径转换："
              "插入/移入与删除/移出文字都保留在正文，分别以【插入/移入：作者@日期】…【/插入】、"
              "【删除/移出：作者@日期】…【/删除】标记区分（作者/日期缺失明示未知；"
              "标记为纯文本，不是 Word 修订，删除标记即得混合文本）。")
    tail="；".join(extra)
    return head+body+(f"另：{tail}。" if tail else "")+"如需核对原文请在 Word 中查看修订。"

def convert_docx(data, comments="include", track_changes="accept"):
    """docx 转 Markdown。comments=include（默认）保留批注：锚点处 [批注N] 标记 +
    文末「## 批注」逐条列作者/日期/锚定文本/正文/回复层级/已解决状态，孤儿批注
    明示无锚点，坏 comments.xml 只警告不崩溃；comments=omit 省略批注标记与批注节。
    track_changes 与 comments 正交：accept（默认）接受全部修订（插入纳入、删除省略，
    与此前行为一致）、reject 拒绝全部修订（插入去掉、删除恢复，delText 与 t 都读）、
    all 双保留并以【插入/删除：作者@日期】标记区分（moveTo/moveFrom、范围标记、
    段落标记/行/单元格修订同口径；格式变更只计数不还原旧格式）。正文/页眉/页脚/
    脚注/尾注/批注正文同一口径，计数警告汇总各已转换部分。"""
    _validate_comments(comments); _validate_track_changes(track_changes)
    z=_zip(data)
    if "word/document.xml" not in z.namelist(): raise ValueError("不是有效的 docx（缺 word/document.xml）")
    rels=_rels(z,"word/_rels/document.xml.rels")
    ctx={"notes":{},"labels":{},"track_changes":track_changes,
         "comments": None, "comment_records": [], "comment_labels": {},
         "comment_marked": set(), "comment_anchor_ids": set(),
         "comment_anchor_order": [], "comment_range_ids": set(),
         "comment_anchor_text": {}, "rev_range_stack": [],
         "rev_unmatched_range_ends": 0, "rev_unclosed_ranges": 0}
    counts=_new_rev_counts()
    if comments=="include":
        comment_records, comment_warnings, comments_root=_docx_comments(z,track_changes,ctx)
        ctx["comments"]={r["id"]: r for r in comment_records}
        ctx["comment_records"]=comment_records
        if comments_root is not None: _scan_revisions(comments_root,counts)
    else:
        comment_warnings=[]
    for part,kind in (("word/footnotes.xml","footnoteReference"),("word/endnotes.xml","endnoteReference")):
        if part in z.namelist():
            notes_root=ET.fromstring(z.read(part))
            _scan_revisions(notes_root,counts)
            for note in notes_root:
                if _attr(note,"type") in ("separator","continuationSeparator","continuationNotice"): continue
                txt=" ".join(filter(None,(_docx_plain_text(para,track_changes,ctx).strip()
                                           for para in note if _local(para.tag)=="p")))
                if txt: ctx["notes"][(kind,_attr(note,"id"))]=txt
    root=ET.fromstring(z.read("word/document.xml"))
    body=next((e for e in root if _local(e.tag)=="body"),root)
    _scan_revisions(body,counts)
    if comments=="include": _scan_comment_anchors(body,ctx)
    blocks=_docx_blocks(body,rels,ctx)
    if ctx["rev_range_stack"]:
        ctx["rev_unclosed_ranges"]+=len(ctx["rev_range_stack"]); ctx["rev_range_stack"]=[]
    # 页眉/页脚：word/header*.xml、footer*.xml，输出末尾分节，相同内容去重
    # （不区分首页/奇偶页类型，页码等域代码不还原，见 README 短板）；
    # 先渲染再组装，使修订计数警告能汇总页眉/页脚（与正文同一渲染路径、同一口径）
    header_blocks=[]
    for kind,label in (("header","页眉"),("footer","页脚")):
        seen=[]; seen_raw=set()
        parts=sorted((n for n in z.namelist() if re.fullmatch(rf"word/{kind}\d*\.xml",n)),
                     key=lambda n:int(re.search(r"(\d*)\.xml$",n).group(1) or 0))
        for part in parts:
            raw=z.read(part)
            if raw in seen_raw: continue  # 相同页眉/页脚只输出一次，修订计数也不重复
            seen_raw.add(raw)
            hroot=ET.fromstring(raw)
            _scan_revisions(hroot,counts)
            hrels=_rels(z,f"word/_rels/{Path(part).name}.rels")
            if comments=="include": _scan_comment_anchors(hroot,ctx)
            text="\n\n".join(_docx_blocks(hroot,hrels,ctx)).strip()
            if ctx["rev_range_stack"]:
                ctx["rev_unclosed_ranges"]+=len(ctx["rev_range_stack"]); ctx["rev_range_stack"]=[]
            if text and text not in seen: seen.append(text)
        if seen:
            header_blocks.append(f"## {label}")
            header_blocks.extend(seen)
    warning=_revision_warning(counts,track_changes,ctx)
    if warning: blocks.append(warning)
    blocks += [f"> {w}" for w in comment_warnings]
    for key,label in sorted(ctx["labels"].items(),key=lambda kv:kv[1]):
        blocks.append(f"[^{label}]: {ctx['notes'][key]}")
    blocks += header_blocks
    blocks += _docx_comments_section(ctx)
    return clean_md("\n\n".join(blocks))

def _row_cell_revisions(el, prop_ln):
    """表格行/单元格修订：w:trPr 或 w:tcPr 下的 ins/del/moveFrom/moveTo/cellIns/cellDel。
    返回 [(类型, 标记, 作者, 日期)]。"""
    out=[]
    for prop in el:
        if _local(prop.tag)!=prop_ln: continue
        for rev in prop:
            ln=_local(rev.tag)
            if ln in _REV_KINDS:
                kind,label=_REV_KINDS[ln]
                author,date=_rev_meta(rev)
                out.append((kind,label,author,date))
    return out

def _docx_blocks(container, rels, ctx=None, rev_stack=()):
    """块级渲染：段落/表格/文本框，以及包裹块的修订与块级范围标记。
    段落标记修订：accept 下标记被删的段落与下一段合并、reject 下标记被插入的段落
    与下一段合并（段落标记本身即分段符），all 下分段保留并加标记（见 _docx_para）。
    行/单元格修订：accept 留插入行/格去删除行/格，reject 相反，all 全留并在首格标记。"""
    mode=ctx.get("track_changes","accept") if ctx else "accept"
    range_stack=ctx.setdefault("rev_range_stack",[]) if ctx is not None else []
    blocks=[]; merge_next=False
    def add_block(t):
        nonlocal merge_next
        if not t: return
        if merge_next and blocks:
            blocks[-1]=blocks[-1].rstrip()+t.lstrip()
        else:
            blocks.append(t)
        merge_next=False
    for child in container:
        ln=_local(child.tag)
        if ln=="p":
            t=_docx_para(child,rels,ctx,rev_stack)
            if t: add_block(t)
            marks=_para_mark_revisions(child)
            if (mode=="accept" and any(k=="delete" for k,_,_,_ in marks)) or \
               (mode=="reject" and any(k=="insert" for k,_,_,_ in marks)):
                merge_next=True  # 本段段落标记在当前口径下不存在，与下一段合并
            seen=set()
            for box in child.iter():
                if _local(box.tag)=="txbxContent":  # 文本框：紧随所在段落单独成段（Choice/Fallback 重复去重）
                    bt="\n".join(filter(None,(_docx_para(pp,rels,ctx,rev_stack)
                                               for pp in box if _local(pp.tag)=="p")))
                    if bt and bt not in seen:
                        seen.add(bt); blocks.append(bt); merge_next=False
        elif ln=="tbl":
            merge_next=False
            rows=[]
            for tr in child:
                if _local(tr.tag)!="tr": continue
                row_revs=_row_cell_revisions(tr,"trPr")
                if mode!="all" and row_revs and not _rev_visible(
                        list(rev_stack)+[k for k,_,_,_ in row_revs],mode):
                    continue  # 整行在当前口径下不存在
                row=[]
                for tc in tr:
                    if _local(tc.tag)!="tc": continue
                    cell_revs=_row_cell_revisions(tc,"tcPr")
                    if mode!="all" and cell_revs and not _rev_visible(
                            list(rev_stack)+[k for k,_,_,_ in cell_revs],mode):
                        continue  # 该单元格在当前口径下不存在（列数随之减少，与 Word 接受/拒绝一致）
                    cell=" ".join(_docx_blocks(tc,rels,ctx,rev_stack))
                    if mode=="all" and cell_revs:
                        cell="".join(f"【{label}：{_rev_sanitize_meta(a)}@{_rev_sanitize_meta(d)}】"
                                     for _k,label,a,d in cell_revs)+cell
                    row.append(cell)
                if mode=="all" and row_revs:
                    mark="".join(f"【行{label}：{_rev_sanitize_meta(a)}@{_rev_sanitize_meta(d)}】"
                                 for _k,label,a,d in row_revs)
                    if row: row[0]=mark+row[0]
                    else: row=[mark]
                if row: rows.append(row)
            if rows: blocks.append(md_table(rows))
        elif ln in _REV_KINDS and ln not in ("cellIns","cellDel"):
            kind,label=_REV_KINDS[ln]
            sub=_docx_blocks(child,rels,ctx,rev_stack+(kind,))
            if mode=="all":
                author,date=_rev_meta(child)
                # 标记独立成块，避免拼到标题/表格首行破坏 Markdown 结构
                sub=([_rev_open(label,author,date)]+sub+[f"【/{label}】"] if sub
                     else [_rev_wrap(label,author,date,"")])
            for t in sub: add_block(t)
        elif ln in ("smartTag","sdt","sdtContent","customXml"):
            for t in _docx_blocks(child,rels,ctx,rev_stack): add_block(t)
        elif ln in _REV_RANGE_START:
            kind,label=_REV_RANGE_START[ln]
            range_stack.append((kind,label))
            if mode=="all":
                author,date=_rev_meta(child)
                add_block(_rev_open(label,author,date,_attr(child,"name")))
        elif ln in _REV_RANGE_END:
            label=_REV_RANGE_END[ln]
            for i in range(len(range_stack)-1,-1,-1):
                if range_stack[i][1]==label:
                    del range_stack[i]
                    if mode=="all": add_block(f"【/{label}】")
                    break
            else:
                if ctx is not None: ctx["rev_unmatched_range_ends"]+=1
                if mode=="all": add_block(f"【/{label}（无对应开始）】")
        # sectPr/bookmark* 等不产出块
    return blocks

# ---------- XLSX ----------
def _col_index(ref):
    m=re.match(r"([A-Z]+)",ref or "")
    if not m: return 0
    n=0
    for ch in m.group(1): n=n*26+(ord(ch)-64)
    return n-1

def _cell_pos(ref):
    m=re.match(r"([A-Z]+)(\d+)$",(ref or "").upper())
    if not m: return None
    return int(m.group(2))-1,_col_index(m.group(1))

FORMULA_MODES = ("value", "formula", "both")

def _validate_formulas(formulas):
    if formulas not in FORMULA_MODES:
        raise ValueError(f"非法 formulas 参数：{formulas!r}（应为 value/formula/both 之一）")
    return formulas

def convert_xlsx(data, skip_hidden=False, formulas="value"):
    """多工作表转表。隐藏表（state=hidden/veryHidden）默认明示标注警告后照常输出，
    skip_hidden=True 时跳过其内容并在输出注明跳过哪几张；合并单元格非左上角
    填充左上角值（口径见 README，统计时注意重复计数）。
    公式格口径 formulas：value=缓存值（无缓存明示公式）、formula==公式、
    both=缓存值后附公式；本工具不重算公式，缓存可能过期（见表后统计警告）。"""
    _validate_formulas(formulas)
    z=_zip(data); names=set(z.namelist())
    shared=[]
    if "xl/sharedStrings.xml" in names:
        root=ET.fromstring(z.read("xl/sharedStrings.xml"))
        for si in root:
            shared.append("".join(t.text or "" for t in si.iter() if _local(t.tag)=="t"))
    if "xl/workbook.xml" not in names: raise ValueError("不是有效的 xlsx（缺 xl/workbook.xml）")
    wb=ET.fromstring(z.read("xl/workbook.xml"))
    rels=_rels(z,"xl/_rels/workbook.xml.rels")
    sheets=[]
    for el in wb.iter():
        if _local(el.tag)=="sheet":
            rid=_attr(el,"id"); target=rels.get(rid,"")
            if target.startswith("/"): path=target.lstrip("/")
            elif target.startswith("xl/"): path=target
            else: path="xl/"+target.lstrip("./")
            sheets.append((el.get("name","工作表"),path,el.get("state","visible")))
    if not sheets:  # fallback sorted sheet files（无 workbook 清单时无从判断隐藏状态）
        sheets=[(Path(n).stem,n,"visible") for n in sorted(names) if re.match(r"xl/worksheets/sheet\d+\.xml$",n)]
    blocks=[]
    for name,path,state in sheets:
        hidden=state in ("hidden","veryHidden")
        label="深度隐藏工作表（veryHidden）" if state=="veryHidden" else "隐藏工作表"
        if hidden and skip_hidden:
            blocks.append(f"## {name}（{label}，已跳过）")
            blocks.append(f"> 已按 --skip-hidden 跳过隐藏工作表「{name}」，未输出其内容。")
            continue
        blocks.append(f"## {name}"+(f"（⚠ {label}）" if hidden else ""))
        if hidden:
            blocks.append(f"> ⚠ 警告：此为{label}，内容默认包含在输出中，可能含敏感数据；"
                          "如需跳过请用 --skip-hidden。")
        if path not in names:
            blocks.append("（工作表文件缺失）"); continue
        root=ET.fromstring(z.read(path)); grid={}; seq=0
        f_total=f_cached=f_no_text=0; f_errors={}
        for row_el in root.iter():
            if _local(row_el.tag)!="row": continue
            r_attr=row_el.get("r","")
            row_idx=int(r_attr)-1 if r_attr.isdigit() else seq
            seq=max(seq,row_idx+1)
            for c in row_el:
                if _local(c.tag)!="c": continue
                pos=_cell_pos(c.get("r",""))
                r_idx,c_idx=pos if pos else (row_idx,_col_index(c.get("r","")))
                t=c.get("t",""); v=""; formula=None; f_kind=""; has_cache=False
                for sub in c:
                    ln=_local(sub.tag)
                    if ln=="v": v=sub.text or ""; has_cache=True
                    elif ln=="f": formula=sub.text or ""; f_kind=sub.get("t","")
                    elif ln=="is":
                        v="".join(x.text or "" for x in sub.iter() if _local(x.tag)=="t")
                        has_cache=True
                if t=="s" and v!="":
                    try: v=shared[int(v)]
                    except Exception: pass
                elif t=="b" and has_cache and v!="": v="TRUE" if v=="1" else "FALSE"
                # t="str" 缓存即字符串结果、t="e" 缓存即错误值（如 #DIV/0!），均原样保留
                if formula is not None:
                    # <f> 是公式、<v> 是上次计算的缓存值；脚本生成文件常无缓存或缓存 0/过期
                    f_total+=1
                    if has_cache: f_cached+=1
                    if t=="e" and has_cache:
                        err=v or "（未知错误）"; f_errors[err]=f_errors.get(err,0)+1
                    f_note=""
                    if formula:
                        f_disp="="+formula.lstrip("=")
                    else:  # 共享/数组公式的从属格常无公式文本，明示而非空白
                        f_no_text+=1
                        kind={"shared":"共享公式","array":"数组公式"}.get(f_kind,"公式")
                        f_note=f"{kind}，公式文本见主公式格" if f_kind else "公式文本缺失"
                        f_disp=f"=（{f_note}）"
                    if formulas=="formula" or not has_cache:
                        v=f_disp
                    elif formulas=="both":
                        suffix=f_note or f_disp
                        v=f"{v}（{suffix}）" if v else f"（{suffix}）"
                    # formulas=="value" 且有缓存：保留缓存值（现行为）
                grid.setdefault(r_idx,{})[c_idx]=v
        # 合并单元格：非左上角填充左上角值，避免表头/分组值被吃成空
        filled=0; truncated=False
        for el in root.iter():
            if _local(el.tag)!="mergeCell": continue
            ends=(el.get("ref","") or "").split(":")
            if len(ends)!=2: continue
            p1,p2=_cell_pos(ends[0]),_cell_pos(ends[1])
            if not p1 or not p2: continue
            r1,r2=sorted((p1[0],p2[0])); c1,c2=sorted((p1[1],p2[1]))
            val=grid.get(r1,{}).get(c1,"")
            if not val: continue
            for r in range(r1,r2+1):
                for cidx in range(c1,c2+1):
                    if (r,cidx)==(r1,c1): continue
                    if filled>=50000: truncated=True; break
                    grid.setdefault(r,{})[cidx]=val; filled+=1
                if truncated: break
            if truncated: break
        rows=[[grid[r].get(i,"") for i in range(max(grid[r])+1)]
              for r in sorted(grid) if grid[r]]
        blocks.append(md_table(rows) if rows else "（空工作表）")
        if f_total:
            err_total=sum(f_errors.values())
            err_detail="（"+"、".join(f"{k} ×{n}" for k,n in sorted(f_errors.items()))+"）" if f_errors else ""
            no_text=f"、公式文本缺失 {f_no_text} 个" if f_no_text else ""
            blocks.append(f"> ⚠ 公式格 {f_total} 个：有缓存 {f_cached} 个、无缓存 {f_total-f_cached} 个、"
                          f"缓存为错误值 {err_total} 个{err_detail}{no_text}；缓存是上次计算保存的值，"
                          f"可能已过期，本工具不重算公式（当前口径 --formulas {formulas}，"
                          "value=缓存值/formula=公式/both=两者）。")
        if truncated:
            blocks.append("> ⚠ 合并区域过大，合并填充已在 50000 格处截断，其余合并格未填充。")
    return clean_md("\n\n".join(blocks))

# ---------- PPTX ----------
def _pptx_texts(root):
    """return list of (is_title, level, text) and tables/images handled by caller via rels"""
    paras=[]
    for sp in root.iter():
        if _local(sp.tag) not in ("sp","graphicFrame"): continue
        # tables
        for tbl in sp.iter():
            if _local(tbl.tag)=="tbl":
                rows=[]
                for tr in tbl:
                    if _local(tr.tag)!="tr": continue
                    row=[]
                    for tc in tr:
                        if _local(tc.tag)!="tc": continue
                        row.append(" ".join(t.text or "" for t in tc.iter() if _local(t.tag)=="t").strip())
                    if row: rows.append(row)
                if rows: paras.append(("table",0,md_table(rows)))
        is_title=False
        for ph in sp.iter():
            if _local(ph.tag)=="ph" and ph.get("type") in ("title","ctrTitle"): is_title=True
        for p in sp.iter():
            if _local(p.tag)!="p": continue
            # only paragraphs directly under txBody (avoid table cells double)
            text="".join(t.text or "" for t in p.iter() if _local(t.tag)=="t").strip()
            if not text: continue
            # skip if inside a table cell: check ancestors not available; table text already captured,
            # detect by seeing if this p is within tc via identity set built below
            paras.append(("title" if is_title else "body",0,text))
    return paras

def _pptx_slide(z, path):
    root=ET.fromstring(z.read(path))
    rels=_rels(z, str(PurePosixPath(path).parent/"_rels"/(PurePosixPath(path).name+".rels")))
    # table-cell paragraph ids to skip
    tc_para_ids=set()
    for tc in root.iter():
        if _local(tc.tag)=="tc":
            for p in tc.iter():
                if _local(p.tag)=="p": tc_para_ids.add(id(p))
    title=""; body=[]; tables=[]
    for sp in root.iter():
        if _local(sp.tag)=="graphicFrame":
            for tbl in sp.iter():
                if _local(tbl.tag)=="tbl":
                    rows=[]
                    for tr in tbl:
                        if _local(tr.tag)!="tr": continue
                        row=[" ".join(t.text or "" for t in tc.iter() if _local(t.tag)=="t").strip()
                             for tc in tr if _local(tc.tag)=="tc"]
                        if row: rows.append(row)
                    if rows: tables.append(md_table(rows))
            continue
        if _local(sp.tag)!="sp": continue
        is_title=any(_local(ph.tag)=="ph" and ph.get("type") in ("title","ctrTitle") for ph in sp.iter())
        for p in sp.iter():
            if _local(p.tag)!="p" or id(p) in tc_para_ids: continue
            text="".join(t.text or "" for t in p.iter() if _local(t.tag)=="t").strip()
            if not text: continue
            lvl=0
            for pPr in p:
                if _local(pPr.tag)=="pPr":
                    try: lvl=int(pPr.get("lvl","0"))
                    except Exception: lvl=0
            if is_title and not title: title=text
            elif is_title: body.append(text)
            else: body.append("  "*lvl+"- "+text)
    images=[]
    for blip in root.iter():
        if _local(blip.tag)=="blip":
            target=rels.get(_attr(blip,"embed"),"")
            if target: images.append(f"![图片]({target})")
    notes=""
    for rid,target in rels.items():
        if "notesSlide" in target:
            npath=str(PurePosixPath(path).parent.parent/"notesSlides"/PurePosixPath(target).name)  # zip 条目恒用 /，Windows Path 会拼出反斜杠查不到备注
            if npath in z.namelist():
                nroot=ET.fromstring(z.read(npath))
                texts=[]
                for sp in nroot.iter():
                    if _local(sp.tag)!="sp": continue
                    if any(_local(ph.tag)=="ph" and ph.get("type")=="sldNum" for ph in sp.iter()): continue
                    for p in sp.iter():
                        if _local(p.tag)=="p":
                            t="".join(x.text or "" for x in p.iter() if _local(x.tag)=="t").strip()
                            if t: texts.append(t)
                notes="\n".join(texts)
    return title,body,tables,images,notes

def convert_pptx(data):
    z=_zip(data)
    slides=sorted([n for n in z.namelist() if re.match(r"ppt/slides/slide\d+\.xml$",n)],
                  key=lambda n:int(re.search(r"(\d+)",Path(n).stem).group(1)))
    if not slides: raise ValueError("不是有效的 pptx（缺 ppt/slides/）")
    blocks=[]
    for i,path in enumerate(slides,1):
        title,body,tables,images,notes=_pptx_slide(z,path)
        blocks.append(f"## 第 {i} 页" + (f"：{title}" if title else ""))
        if body: blocks.append("\n".join(body))
        blocks += tables + images
        if notes: blocks.append(f"> 备注：{notes}")
    return clean_md("\n\n".join(blocks))

# ---------- PDF 粗提取 ----------
def _pdf_literal(s: bytes) -> str:
    out=bytearray(); i=0
    while i < len(s):
        c=s[i]
        if c==0x5c and i+1<len(s):
            n=s[i+1]
            mapping={ord('n'):10,ord('r'):13,ord('t'):9,ord('b'):8,ord('f'):12,ord('('):40,ord(')'):41,ord('\\'):92}
            if n in mapping: out.append(mapping[n]); i+=2
            elif 48<=n<=55:
                j=i+1; oct_digits=b""
                while j<len(s) and j<i+4 and 48<=s[j]<=55: oct_digits+=bytes([s[j]]); j+=1
                out.append(int(oct_digits,8)&0xff); i=j
            elif n in (10,13):
                i+=2
                if n==13 and i<len(s) and s[i]==10: i+=1
            else: out.append(n); i+=2
        else: out.append(c); i+=1
    raw=bytes(out)
    if raw.startswith(b"\xfe\xff"):
        try: return raw[2:].decode("utf-16-be")
        except Exception: pass
    if raw.count(b"\x00")>len(raw)//4 and len(raw)>2:
        try: return raw.decode("utf-16-be")
        except Exception: pass
    return decode(raw)

def _pdf_hex(s: bytes) -> str:
    s=re.sub(rb"\s+",b"",s)
    if len(s)%2: s+=b"0"
    try: raw=bytes.fromhex(s.decode())
    except Exception: return ""
    if raw.startswith(b"\xfe\xff"):
        try: return raw[2:].decode("utf-16-be")
        except Exception: pass
    if raw.count(b"\x00")>len(raw)//4 and len(raw)>2:
        try: return raw.decode("utf-16-be")
        except Exception: pass
    return decode(raw)

def convert_pdf(data):
    if not data.startswith(b"%PDF"): raise ValueError("不是有效的 PDF（缺 %PDF 头）")
    lines=[]
    for m in re.finditer(rb"stream\r?\n(.*?)\r?\nendstream",data,re.S):
        raw=m.group(1)
        try: content=zlib.decompress(raw)
        except Exception: content=raw
        # scan tokens in order: literal/hex strings followed by Tj/'/"/TJ, and T*/Td/TD newlines
        pos=0; cur=""
        token_re=re.compile(rb"\((?:\\.|[^\\()])*\)\s*(?:Tj|'|\")|\[(?:[^\]])*\]\s*TJ|<([0-9A-Fa-f\s]+)>\s*Tj|\bT\*|\bTd\b|\bTD\b",re.S)
        for tm in token_re.finditer(content):
            tok=tm.group(0)
            if tok in (b"T*",b"Td",b"TD"):
                if cur.strip(): lines.append(cur.strip()); cur=""
                continue
            texts=[]
            for lm in re.finditer(rb"\((?:\\.|[^\\()])*\)",tok,re.S):
                texts.append(_pdf_literal(lm.group(0)[1:-1]))
            if not texts and tm.group(1):
                texts.append(_pdf_hex(tm.group(1)))
            cur+="".join(texts)
            if tok.rstrip().endswith((b"'",b'"')):
                if cur.strip(): lines.append(cur.strip()); cur=""
        if cur.strip(): lines.append(cur.strip())
    header="> 注：PDF 为标准库粗提取（文本流/Tj 操作符），版式/表格/多栏顺序不保证；扫描件（无文本层）不支持，需 OCR。\n"
    if not lines:
        return clean_md(header+"\n（未提取到文本：可能是扫描件或加密/特殊编码 PDF。）")
    return clean_md(header+"\n"+"\n\n".join(lines))

# ---------- EPUB / ZIP ----------
def convert_epub(data):
    """EPUB：container.xml -> OPF，按 spine 顺序转 XHTML 章节；只读内存。"""
    z=_zip(data); names=set(z.namelist())
    opf_path=None
    if "META-INF/container.xml" in names:
        root=ET.fromstring(z.read("META-INF/container.xml"))
        for el in root.iter():
            if _local(el.tag)=="rootfile" and el.get("full-path"):
                opf_path=el.get("full-path"); break
    if not opf_path:
        opfs=[n for n in names if n.lower().endswith(".opf")]
        opf_path=sorted(opfs)[0] if opfs else None
    blocks=[]
    if opf_path and opf_path in names:
        root=ET.fromstring(z.read(opf_path))
        base=posixpath.dirname(opf_path)
        title=creator=""
        manifest={}
        for el in root.iter():
            ln=_local(el.tag)
            if ln=="title" and not title: title=(el.text or "").strip()
            elif ln=="creator" and not creator: creator=(el.text or "").strip()
            elif ln=="item" and el.get("id"):
                manifest[el.get("id")]=(el.get("href",""),el.get("media-type",""))
        if title: blocks.append("# "+title)
        if creator: blocks.append(f"作者：{creator}")
        spine=[]
        for el in root.iter():
            if _local(el.tag)=="itemref" and el.get("linear","yes")!="no":
                href,media=manifest.get(el.get("idref",""),("",""))
                if href and ("html" in media or href.lower().endswith((".xhtml",".html",".htm"))):
                    spine.append(href)
        for href in spine:
            path=posixpath.normpath(posixpath.join(base,unquote(href.split("#")[0]))) if base else unquote(href.split("#")[0])
            if path in names:
                md=convert_html(z.read(path))
                if md.strip(): blocks.append(md.strip())
    if not blocks:  # 无 OPF/spine 时按文件名顺序转包内网页章节
        for n in sorted(names):
            if n.lower().endswith((".xhtml",".html",".htm")):
                md=convert_html(z.read(n))
                if md.strip(): blocks.append(md.strip())
    if not blocks: raise ValueError("不是有效的 EPUB（未找到可读章节）")
    return clean_md("\n\n".join(blocks))

def convert_zip(data, skip_hidden=False, formulas="value", comments="include", track_changes="accept"):
    """ZIP：遍历包内支持格式合并为一篇 Markdown；不递归嵌套 zip，逐文件失败只标注。"""
    _validate_formulas(formulas); _validate_comments(comments); _validate_track_changes(track_changes); z=_zip(data)
    blocks=[]; converted=skipped=failed=0
    for info in sorted(z.infolist(),key=lambda i:i.filename):
        name=info.filename
        if info.is_dir() or name.startswith("__MACOSX/"): continue
        ext=Path(name).suffix.lower()
        if ext==".zip":
            blocks.append(f"## {name}\n\n（嵌套 zip 不递归展开，请单独转换）"); skipped+=1; continue
        if ext not in SUPPORTED:
            skipped+=1; continue
        if converted>=MAX_ZIP_FILES_CONVERTED:
            blocks.append(f"（包内文档超过 {MAX_ZIP_FILES_CONVERTED} 个，后续已跳过）"); break
        try:
            md=convert_bytes(name,z.read(name),skip_hidden=skip_hidden,formulas=formulas,comments=comments,track_changes=track_changes)
            blocks.append(f"## {name}\n\n{md.strip()}" if md.strip() else f"## {name}\n\n（空）")
            converted+=1
        except Exception as e:
            blocks.append(f"## {name}\n\n（转换失败：{e}）"); failed+=1
    if not blocks: raise ValueError("zip 内没有可转换的文档")
    head=f"> zip 遍历转换：成功 {converted}，跳过 {skipped}，失败 {failed}。\n"
    return clean_md(head+"\n"+"\n\n".join(blocks))

# ---------- ODF (.odt/.ods/.odp) ----------
def _odf_styles(root):
    raw={}
    for el in root.iter():
        if _local(el.tag)=="style" and _attr(el,"name"):
            bold=italic=False
            for sub in el:
                if _local(sub.tag)=="text-properties":
                    if _attr(sub,"font-weight") in ("bold","700","800","900"): bold=True
                    if _attr(sub,"font-style") in ("italic","oblique"): italic=True
            raw[_attr(el,"name")]=(bold,italic,_attr(el,"parent-style-name"))
    def resolve(name,seen=()):
        if name not in raw or name in seen: return (False,False)
        b,i,parent=raw[name]; pb,pi=resolve(parent,seen+(name,))
        return (b or pb,i or pi)
    return {n:resolve(n) for n in raw}

def _odf_inline(el,styles):
    parts=[el.text or ""]
    for child in el:
        ln=_local(child.tag)
        if ln=="span":
            inner=_odf_inline(child,styles); core=inner.strip()
            if core:
                bold,italic=styles.get(_attr(child,"style-name"),(False,False))
                if bold and italic: core=f"***{core}***"
                elif bold: core=f"**{core}**"
                elif italic: core=f"*{core}*"
                inner=(" " if inner[:1].isspace() else "")+core+(" " if inner[-1:].isspace() else "")
            parts.append(inner)
        elif ln=="a":
            inner=_odf_inline(child,styles).strip(); href=_attr(child,"href")
            parts.append(f"[{inner}]({href})" if href and inner else inner)
        elif ln=="s":
            try: n=min(int(_attr(child,"c") or 1),20)
            except Exception: n=1
            parts.append(" "*n)
        elif ln=="tab": parts.append("\t")
        elif ln=="line-break": parts.append("\n")
        elif ln=="note":
            body=" ".join(_odf_inline(p,styles).strip() for p in child.iter() if _local(p.tag)=="p")
            if body.strip(): parts.append(f"（注：{body.strip()}）")
        elif ln in ("frame","image"):
            href=_attr(child,"href")
            if not href:
                href=next((_attr(x,"href") for x in child.iter() if _local(x.tag)=="image" and _attr(x,"href")),"")
            box=[_odf_inline(p,styles).strip() for p in child.iter() if _local(p.tag)=="p"]
            box=[b for b in box if b]
            if box: parts.append(" ".join(box))
            elif href: parts.append(f"![图片]({href})")
        elif ln in ("bookmark","bookmark-start","bookmark-end","tracked-changes"): pass
        else: parts.append(_odf_inline(child,styles))
        parts.append(child.tail or "")
    return "".join(parts)

def _odf_list(el,styles,depth=0):
    lines=[]
    for item in el:
        if _local(item.tag) not in ("list-item","list-header"): continue
        first=True
        for child in item:
            ln=_local(child.tag)
            if ln in ("p","h"):
                t=_odf_inline(child,styles).strip()
                if t: lines.append(("  "*depth+"- "+t) if first else ("  "*(depth+1)+t)); first=False
            elif ln=="list": lines+=_odf_list(child,styles,depth+1)
            elif ln=="table":
                t=_odf_table(child,styles)
                if t: lines.append(t)
    return lines

def _odf_cell_text(cell,styles):
    paras=[_odf_inline(p,styles).strip() for p in cell if _local(p.tag) in ("p","h")]
    text="\n".join(p for p in paras if p)
    if not text:
        text=(_attr(cell,"value") or _attr(cell,"date-value") or _attr(cell,"time-value")
              or _attr(cell,"boolean-value") or _attr(cell,"formula"))
    return text

def _odf_rows(el,styles,rows):
    for child in el:
        ln=_local(child.tag)
        if ln in ("table-header-rows","table-rows","table-row-group"):
            _odf_rows(child,styles,rows)
        elif ln=="table-row":
            cells=[]
            for cell in child:
                if _local(cell.tag) not in ("table-cell","covered-table-cell"): continue
                text="" if _local(cell.tag)=="covered-table-cell" else _odf_cell_text(cell,styles)
                try: rep=max(1,min(int(_attr(cell,"number-columns-repeated") or 1),256))
                except Exception: rep=1
                if not text and rep>1: rep=1  # 大量空重复列只留一列，尾部空列随后裁掉
                cells+=[text]*rep
                if len(cells)>=256: break
            while cells and not cells[-1]: cells.pop()
            if not any(cells): continue
            try: rep=max(1,min(int(_attr(child,"number-rows-repeated") or 1),100))
            except Exception: rep=1
            for _ in range(rep):
                if len(rows)>=10000: return
                rows.append(list(cells))
    return rows

def _odf_table(el,styles):
    return md_table(_odf_rows(el,styles,[]))

def _odf_blocks(el,styles):
    blocks=[]
    for child in el:
        ln=_local(child.tag)
        if ln=="h":
            try: lvl=max(1,min(int(_attr(child,"outline-level") or 1),6))
            except Exception: lvl=1
            t=_odf_inline(child,styles).strip()
            if t: blocks.append("#"*lvl+" "+re.sub(r"\*+","",t))
        elif ln=="p":
            t=_odf_inline(child,styles).strip()
            if t: blocks.append(t)
        elif ln=="list":
            lines=_odf_list(child,styles)
            if lines: blocks.append("\n".join(lines))
        elif ln=="table":
            t=_odf_table(child,styles)
            if t: blocks.append(t)
        elif ln in ("section","text-box","frame"):
            t=_odf_inline(child,styles).strip() if ln!="section" else ""
            if ln=="section": blocks+=_odf_blocks(child,styles)
            elif t: blocks.append(t)
        # tracked-changes / forms / settings 等非正文跳过
    return blocks

def convert_odf(data):
    """ODF：zip 内 content.xml 自写解析（odt 正文 / ods 多表 / odp 每页+备注），只读内存。"""
    z=_zip(data); names=set(z.namelist())
    if "content.xml" not in names:
        raise ValueError("不是有效的 OpenDocument（缺 content.xml，加密文件不支持）")
    root=ET.fromstring(z.read("content.xml")); styles=_odf_styles(root)
    body=next((e for e in root.iter() if _local(e.tag)=="body"),None)
    if body is None or len(body)==0: raise ValueError("不是有效的 OpenDocument（缺 office:body）")
    inner=body[0]; kind=_local(inner.tag); blocks=[]
    if "meta.xml" in names:
        try:
            meta=ET.fromstring(z.read("meta.xml"))
            title=next(((e.text or "").strip() for e in meta.iter() if _local(e.tag)=="title" and (e.text or "").strip()),"")
            creator=next(((e.text or "").strip() for e in meta.iter() if _local(e.tag)=="creator" and (e.text or "").strip()),"")
            if title and kind!="spreadsheet": blocks.append("# "+title)
            if creator and kind!="spreadsheet": blocks.append(f"作者：{creator}")
        except Exception: pass
    if kind=="spreadsheet":
        for tbl in inner:
            if _local(tbl.tag)!="table": continue
            blocks.append(f"## {_attr(tbl,'name') or '工作表'}")
            blocks.append(_odf_table(tbl,styles) or "（空工作表）")
    elif kind=="presentation":
        pages=[e for e in inner if _local(e.tag)=="page"]
        for i,page in enumerate(pages,1):
            name=_attr(page,"name")
            blocks.append(f"## 第 {i} 页"+(f"：{name}" if name else ""))
            notes=[]
            for frame in page:
                if _local(frame.tag)=="notes":
                    notes=[_odf_inline(p,styles).strip() for p in frame.iter() if _local(p.tag)=="p"]
                    continue
                blocks+=_odf_frame_blocks(frame,styles)
            notes=[n for n in notes if n]
            if notes: blocks.append("> 备注："+" ".join(notes))
    else:
        blocks+=_odf_blocks(inner,styles)
    if not [b for b in blocks if b.strip()]: raise ValueError("OpenDocument 内未找到可读内容")
    return clean_md("\n\n".join(blocks))

def _odf_frame_blocks(frame,styles):
    """odp 画框：直接子级里找 p/list/table（避免 iter 把嵌套段落重复）。"""
    out=[]
    def walk(el):
        for child in el:
            ln=_local(child.tag)
            if ln in ("p","h"):
                t=_odf_inline(child,styles).strip()
                if t: out.append("- "+t if ln=="p" else t)
            elif ln=="list":
                lines=_odf_list(child,styles)
                if lines: out.append("\n".join(lines))
            elif ln=="table":
                t=_odf_table(child,styles)
                if t: out.append(t)
            elif ln in ("frame","g","text-box","custom-shape"): walk(child)
    walk(frame)
    return out

# ---------- EML ----------
def _fmt_size(n):
    return f"{n/1024:.1f} KB" if n>=1024 else f"{n} B"

def convert_eml(data,depth=0,skip_hidden=False,formulas="value",comments="include",track_changes="accept"):
    """EML：标准库 email 解析；主题/头信息+正文（优先 HTML 转 Markdown）+附件清单，支持附件内联转换（限深）。"""
    _validate_formulas(formulas); _validate_comments(comments); _validate_track_changes(track_changes)
    msg=BytesParser(policy=policy.default).parsebytes(data)
    if not any(msg.get(h) for h in ("Subject","From","To","Date","Content-Type")):
        raise ValueError("不是有效的 .eml（缺邮件头）")
    subject=str(msg.get("Subject","")).strip()
    blocks=["# "+(subject or "（无主题）")]
    meta=[]
    for label,header in (("发件人","From"),("收件人","To"),("抄送","Cc"),("日期","Date")):
        v=str(msg.get(header,"")).strip()
        if v: meta.append(f"- **{label}**：{v}")
    if meta: blocks.append("\n".join(meta))
    plain=html_body=None; attachments=[]
    for part in msg.walk():
        ctype=part.get_content_type(); disp=part.get_content_disposition()
        fname=part.get_filename()
        if ctype=="message/rfc822":
            payload=part.get_payload()
            sub=payload[0] if isinstance(payload,list) and payload else None
            attachments.append((fname or "内嵌邮件.eml",len(sub.as_bytes()) if sub else 0,ctype,
                                sub.as_bytes() if sub else b""))
            continue
        if disp=="attachment" or fname:
            try: payload=part.get_payload(decode=True) or b""
            except Exception: payload=b""
            attachments.append((fname or "未命名附件",len(payload),ctype,payload))
        elif ctype=="text/plain" and plain is None:
            try: plain=part.get_content()
            except Exception: plain=decode(part.get_payload(decode=True) or b"")
        elif ctype=="text/html" and html_body is None:
            try: html_body=part.get_content()
            except Exception: html_body=decode(part.get_payload(decode=True) or b"")
    body=""
    if html_body:
        body=convert_html(html_body.encode("utf-8","replace")).strip()
    if not body and plain: body=clean_md(plain).strip()
    blocks.append(body or "（无正文）")
    if attachments:
        lines=["## 附件"]
        for fname,size,ctype,_ in attachments:
            lines.append(f"- `{fname}`（{ctype}，{_fmt_size(size)}）")
        blocks.append("\n".join(lines))
        inlined=0
        for fname,size,ctype,payload in attachments:
            ext=Path(fname).suffix.lower()
            if depth>=2 or inlined>=10 or ext not in SUPPORTED or ext==".zip" or not payload: continue
            try:
                md=convert_bytes(fname,payload,_depth=depth+1,skip_hidden=skip_hidden,formulas=formulas,comments=comments,track_changes=track_changes)
            except Exception as e:
                blocks.append(f"### 附件：{fname}\n\n（转换失败：{e}）"); inlined+=1; continue
            if md.strip():
                blocks.append(f"### 附件：{fname}\n\n{md.strip()}"); inlined+=1
    return clean_md("\n\n".join(blocks))

# ---------- RTF ----------
_RTF_SKIP={"fonttbl","colortbl","stylesheet","info","pict","object","header","footer","headerl",
 "headerr","footerl","footerr","listtable","listoverridetable","rsidtbl","generator","themedata",
 "colorschememapping","latentstyles","datastore","xmlnstbl","listtext","pntext","field","fldinst",
 "nonshppict","shpinst","do","bkmkstart","bkmkend"}
_RTF_SYMBOLS={"bullet":"• ","lquote":"‘","rquote":"’","ldblquote":"“","rdblquote":"”",
 "emdash":"—","endash":"–","tab":"\t","line":"\n","cell":"\t","row":"\n"}

def convert_rtf(data):
    """RTF：自写扫描器（跳过字体/样式/图片等 destination，保留段落/加粗/斜体/删除线/Unicode）。"""
    try: text=data.decode("utf-8")  # 现代工具写的 RTF 可能含 UTF-8 原始字节
    except UnicodeDecodeError: text=data.decode("latin-1")
    if not text.lstrip().startswith("{\\rtf"): raise ValueError("不是有效的 RTF（缺 {\\rtf 头）")
    codec="cp1252"; uc=1; pending_skip=0; hexbuf=bytearray()
    # state: [bold,italic,strike,skip,fresh]
    stack=[[False,False,False,False,True]]
    segments=[]  # (text,bold,italic,strike) ; "\n\n" paragraph marker as plain
    def flush_hex():
        nonlocal hexbuf
        if hexbuf:
            try: t=bytes(hexbuf).decode(codec)
            except Exception: t=bytes(hexbuf).decode("cp1252","replace")
            hexbuf=bytearray(); emit(t)
    def emit(t):
        nonlocal pending_skip
        if not t or stack[-1][3]: return
        if pending_skip:
            t=t[pending_skip:]; pending_skip=0
            if not t: return
        segments.append((t,stack[-1][0],stack[-1][1],stack[-1][2]))
    token_re=re.compile(r"\\'([0-9a-fA-F]{2})|\\([a-zA-Z]+)(-?\d+)? ?|\\(.)|([{}])|([^\\{}]+)",re.S)
    for m in token_re.finditer(text):
        hexpart,word,param,symbol,brace,plain=m.groups()
        if hexpart is not None:
            if stack[-1][3]: continue
            if pending_skip: pending_skip-=1; continue
            hexbuf+=bytes.fromhex(hexpart); continue
        flush_hex()
        if brace=="{":
            stack.append([stack[-1][0],stack[-1][1],stack[-1][2],stack[-1][3],True]); continue
        if brace=="}":
            if len(stack)>1: stack.pop()
            continue
        if plain is not None:
            emit(plain.replace("\r","").replace("\n",""))
            stack[-1][4]=False; continue
        if symbol is not None:
            if symbol=="*" and stack[-1][4]: stack[-1][3]=True
            elif not stack[-1][3]:
                emit({"~":"\u00a0","-":"","_":"-"}.get(symbol,symbol))
            stack[-1][4]=False; continue
        # control word
        fresh=stack[-1][4]; stack[-1][4]=False
        if fresh and word in _RTF_SKIP: stack[-1][3]=True; continue
        if stack[-1][3]: continue
        num=int(param) if param else None
        if word=="ansicpg" and num:
            codec={936:"gbk",950:"big5",932:"shift_jis",949:"euc_kr",1252:"cp1252",
                   1251:"cp1251",65001:"utf-8"}.get(num,"cp1252")
        elif word=="uc" and num is not None: uc=max(0,num)
        elif word=="u" and num is not None:
            emit(chr(num if num>=0 else num+65536)); pending_skip=uc
        elif word in ("par","sect"): segments.append(("\n\n",False,False,False))
        elif word in _RTF_SYMBOLS: emit(_RTF_SYMBOLS[word])
        elif word=="b": stack[-1][0]=(num!=0)
        elif word=="i": stack[-1][1]=(num!=0)
        elif word=="strike": stack[-1][2]=(num!=0)
        elif word=="plain": stack[-1][0]=stack[-1][1]=stack[-1][2]=False
        elif word=="pard": pass
    flush_hex()
    out=[]
    for t,bold,italic,strike in segments:
        if t=="\n\n" or not t.strip():
            out.append(t); continue
        core=t.strip()
        if bold and italic: core=f"***{core}***"
        elif bold: core=f"**{core}**"
        elif italic: core=f"*{core}*"
        if strike: core=f"~~{core}~~"
        out.append((" " if t[:1].isspace() else "")+core+(" " if t[-1:].isspace() else ""))
    return clean_md("".join(out))

# ---------- dispatch / files / batch ----------
def convert_bytes(name, data: bytes, _depth=0, skip_hidden=False, formulas="value", comments="include", track_changes="accept") -> str:
    _validate_formulas(formulas); _validate_comments(comments); _validate_track_changes(track_changes)
    if len(data)>MAX_INPUT_BYTES:
        raise ValueError(f"文件过大（{len(data)} > {MAX_INPUT_BYTES} 字节），已拒绝（资源上限）")
    ext=Path(name).suffix.lower()
    if ext not in SUPPORTED: raise ValueError(f"不支持的格式：{ext or name}（支持 {', '.join(sorted(SUPPORTED))}）")
    if ext in (".txt",".md",".markdown"): return convert_text(data)
    if ext in (".html",".htm"): return convert_html(data)
    if ext in (".csv",".tsv"): return convert_csv(data,ext)
    if ext==".json": return convert_json(data)
    if ext==".xml": return convert_xml(data)
    if ext==".docx": return convert_docx(data,comments=comments,track_changes=track_changes)
    if ext==".xlsx": return convert_xlsx(data,skip_hidden=skip_hidden,formulas=formulas)
    if ext==".pptx": return convert_pptx(data)
    if ext==".pdf": return convert_pdf(data)
    if ext==".epub": return convert_epub(data)
    if ext==".zip": return convert_zip(data,skip_hidden=skip_hidden,formulas=formulas,comments=comments,track_changes=track_changes)
    if ext in (".odt",".ods",".odp"): return convert_odf(data)
    if ext==".eml": return convert_eml(data,_depth,skip_hidden=skip_hidden,formulas=formulas,comments=comments,track_changes=track_changes)
    if ext==".rtf": return convert_rtf(data)
    raise ValueError(ext)

def unique_path(path: Path) -> Path:
    if not path.exists(): return path
    for i in range(1,10000):
        cand=path.with_name(f"{path.stem}-{i}{path.suffix}")
        if not cand.exists(): return cand
    raise RuntimeError("无法生成不覆盖的输出名")

def convert_file(src, out=None, overwrite=False, skip_hidden=False, formulas="value", comments="include", track_changes="accept"):
    _validate_formulas(formulas); _validate_comments(comments); _validate_track_changes(track_changes)
    src=Path(src)
    if not src.is_file(): raise FileNotFoundError(f"文件不存在：{src}")
    md=convert_bytes(src.name, src.read_bytes(),skip_hidden=skip_hidden,formulas=formulas,comments=comments,track_changes=track_changes)
    if out is None: out=src.with_suffix(".md")
    out=Path(out)
    if out.is_dir(): out=out/(src.stem+".md")
    if out.exists() and not overwrite: out=unique_path(out)
    out.parent.mkdir(parents=True,exist_ok=True)
    out.write_text(md,encoding="utf-8")
    return {"src":str(src),"out":str(out),"chars":len(md),"markdown":md}

def batch_convert(src_dir, out_dir, recursive=True, skip_hidden=False, formulas="value", comments="include", track_changes="accept"):
    _validate_formulas(formulas); _validate_comments(comments); _validate_track_changes(track_changes)
    src_dir, out_dir = Path(src_dir), Path(out_dir)
    if not src_dir.is_dir(): raise FileNotFoundError(f"目录不存在：{src_dir}")
    out_dir.mkdir(parents=True,exist_ok=True)
    files=sorted(src_dir.rglob("*") if recursive else src_dir.glob("*"))
    converted,skipped,failed=[],[],[]
    for f in files:
        if not f.is_file(): continue
        if f.suffix.lower() not in SUPPORTED:
            skipped.append({"src":str(f),"reason":"不支持的格式"}); continue
        rel=f.relative_to(src_dir)
        target=out_dir/rel.with_suffix(".md")
        try:
            r=convert_file(f,target,overwrite=False,skip_hidden=skip_hidden,formulas=formulas,comments=comments,track_changes=track_changes)
            converted.append({"src":str(f),"out":r["out"],"chars":r["chars"]})
        except Exception as e:
            failed.append({"src":str(f),"error":str(e)})
    return {"converted":converted,"skipped":skipped,"failed":failed,
            "summary":f"转换 {len(converted)}，跳过 {len(skipped)}，失败 {len(failed)}"}
